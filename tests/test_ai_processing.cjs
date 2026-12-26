const assert = require("node:assert/strict");
const test = require("node:test");

const {
  buildRequestRecord,
  isJsonModeUnsupportedError,
  parseRetryAfter,
  processRecords,
  requestJson,
  requestJsonWithCompatibilityFallback,
} = require("../static/ai-processing.js");

test("processes records with a concurrency limit and reports each status", async () => {
  const records = [
    { id: 1, status: "pending" },
    { id: 2, status: "pending" },
    { id: 3, status: "pending" },
    { id: 4, status: "pending" },
  ];
  let active = 0;
  let maximumActive = 0;
  const updates = [];

  const result = await processRecords(records, {
    concurrency: 2,
    classify: async (record) => {
      active += 1;
      maximumActive = Math.max(maximumActive, active);
      await new Promise((resolve) => setTimeout(resolve, 4));
      active -= 1;
      return { id: record.id };
    },
    onChange: (record) => updates.push(`${record.id}:${record.status}`),
  });

  assert.equal(maximumActive, 2);
  assert.equal(result.completed, 4);
  assert.equal(result.failed, 0);
  assert.ok(updates.includes("1:processing"));
  assert.ok(updates.includes("4:completed"));
  assert.deepEqual(records.map((record) => record.result.id), [1, 2, 3, 4]);
});

test("keeps failed records visible while workers continue", async () => {
  const records = [
    { id: "bad", status: "pending" },
    { id: "good", status: "pending" },
  ];

  const result = await processRecords(records, {
    concurrency: 1,
    classify: async (record) => {
      if (record.id === "bad") throw new Error("接口返回 401");
      return { category: "采购" };
    },
  });

  assert.deepEqual(result, { completed: 1, failed: 1, stopped: 0, pending: 0 });
  assert.equal(records[0].status, "failed");
  assert.equal(records[0].error, "接口返回 401");
  assert.equal(records[1].status, "completed");
});

test("pauses queued work after a permanent model response error", async () => {
  const records = [
    { id: 1, status: "pending" },
    { id: 2, status: "pending" },
    { id: 3, status: "pending" },
  ];
  const controller = new AbortController();

  const result = await processRecords(records, {
    concurrency: 1,
    signal: controller.signal,
    classify: async () => {
      const error = new Error("authentication failed");
      error.status = 401;
      throw error;
    },
    shouldStopOnError: (error) => error.status >= 400,
    onFatalError: () => controller.abort(),
  });

  assert.equal(records[0].status, "failed");
  assert.deepEqual(records.slice(1).map((record) => record.status), ["pending", "pending"]);
  assert.deepEqual(result, { completed: 0, failed: 1, stopped: 0, pending: 2 });
});

test("stops the active record and leaves queued records available to continue", async () => {
  const records = [
    { id: 1, status: "pending" },
    { id: 2, status: "pending" },
    { id: 3, status: "pending" },
  ];
  const controller = new AbortController();
  let markStarted;
  const started = new Promise((resolve) => { markStarted = resolve; });

  const task = processRecords(records, {
    concurrency: 1,
    signal: controller.signal,
    classify: async (_record, signal) => {
      markStarted();
      return new Promise((resolve, reject) => {
        signal.addEventListener("abort", () => reject(new DOMException("stopped", "AbortError")), { once: true });
      });
    },
  });
  await started;
  controller.abort();
  const result = await task;

  assert.equal(records[0].status, "stopped");
  assert.deepEqual(records.slice(1).map((record) => record.status), ["pending", "pending"]);
  assert.deepEqual(result, { completed: 0, failed: 0, stopped: 1, pending: 2 });
});

test("retries transient model errors and returns the next valid JSON response", async () => {
  let requests = 0;
  const payload = { choices: [{ message: { content: "{\"ok\":true}" } }] };
  const response = { ok: true, status: 200, json: async () => payload };
  const result = await requestJson({
    url: "https://model.example/v1/chat/completions",
    apiKey: "local-test-key",
    body: { model: "test" },
    retryBaseDelayMs: 0,
    fetchImpl: async () => {
      requests += 1;
      if (requests === 1) {
        return {
          ok: false,
          status: 429,
          json: async () => ({ error: { message: "slow down" } }),
        };
      }
      return response;
    },
  });

  assert.equal(requests, 2);
  assert.equal(result.choices[0].message.content, "{\"ok\":true}");
});

test("does not retry permanent authentication errors", async () => {
  let requests = 0;
  await assert.rejects(
    requestJson({
      url: "https://model.example/v1/chat/completions",
      apiKey: "local-test-key",
      body: { model: "test" },
      retryBaseDelayMs: 0,
      fetchImpl: async () => {
        requests += 1;
        return {
          ok: false,
          status: 401,
          json: async () => ({ error: { message: "authentication failed" } }),
        };
      },
    }),
    /authentication failed/,
  );
  assert.equal(requests, 1);
});

test("uses Retry-After when scheduling a retry", async () => {
  const retryUpdates = [];
  let requests = 0;
  const result = await requestJson({
    url: "https://model.example/v1/chat/completions",
    apiKey: "local-test-key",
    body: { model: "test" },
    retryBaseDelayMs: 0,
    fetchImpl: async () => {
      requests += 1;
      if (requests === 1) {
        return {
          ok: false,
          status: 429,
          headers: { get: () => "0" },
          json: async () => ({ error: { message: "slow down" } }),
        };
      }
      return { ok: true, status: 200, json: async () => ({ choices: [] }) };
    },
    onRetry: (update) => retryUpdates.push(update),
  });

  assert.deepEqual(result, { choices: [] });
  assert.deepEqual(retryUpdates, [{ nextAttempt: 2, maxAttempts: 4, delayMs: 0, status: 429 }]);
});

test("parses Retry-After seconds and HTTP dates", () => {
  const now = Date.UTC(2024, 11, 1, 10, 0, 0);

  assert.equal(parseRetryAfter("2.5", now), 2500);
  assert.equal(parseRetryAfter(new Date(now + 5000).toUTCString(), now), 5000);
  assert.equal(parseRetryAfter("not a date", now), null);
});

test("detects explicit JSON mode incompatibility only for client errors", () => {
  assert.equal(isJsonModeUnsupportedError({
    status: 400,
    message: "response_format is not supported",
    param: "response_format",
  }), true);
  assert.equal(isJsonModeUnsupportedError({ status: 401, message: "response_format is not supported" }), false);
  assert.equal(isJsonModeUnsupportedError({ status: 400, message: "invalid model" }), false);
});

test("retries once without response_format after an explicit compatibility error", async () => {
  const requestBodies = [];
  const result = await requestJsonWithCompatibilityFallback({
    url: "https://model.example/v1/chat/completions",
    apiKey: "local-test-key",
    body: { model: "test", response_format: { type: "json_object" } },
    fetchImpl: async (_url, options) => {
      requestBodies.push(JSON.parse(options.body));
      if (requestBodies.length === 1) {
        return {
          ok: false,
          status: 400,
          json: async () => ({ error: { message: "response_format is not supported", param: "response_format" } }),
        };
      }
      return { ok: true, status: 200, json: async () => ({ choices: [{ message: { content: "{}" } }] }) };
    },
  });

  assert.equal(result.usedJsonFallback, true);
  assert.equal(Object.hasOwn(requestBodies[0], "response_format"), true);
  assert.equal(Object.hasOwn(requestBodies[1], "response_format"), false);
});

test("builds model input with selected fields and the source row number", () => {
  const input = buildRequestRecord({
    sheetName: "留言",
    rowNumber: 3,
    sourceRowNumber: 41,
    sourceFields: [
      { fieldKey: "message", header: "留言内容", value: "询问报价" },
      { fieldKey: "email", header: "邮箱", value: "person@example.invalid" },
    ],
  }, new Set(["message"]));

  assert.deepEqual(input, {
    工作表名: "留言",
    实际行号: 41,
    来源字段: [{ header: "留言内容", value: "询问报价" }],
  });
});

test("falls back to the processed row number for legacy records", () => {
  assert.deepEqual(buildRequestRecord({
    sheetName: "旧筛选结果",
    rowNumber: 2,
    sourceFields: [],
  }, new Set()), {
    工作表名: "旧筛选结果",
    实际行号: 2,
    来源字段: [],
  });
});
