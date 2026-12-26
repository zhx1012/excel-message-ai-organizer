"use strict";

(function exposeAiProcessing(root, factory) {
  const processing = factory();
  if (typeof module !== "undefined" && module.exports) {
    module.exports = processing;
  }
  if (root) {
    root.MergedAiProcessing = processing;
  }
})(typeof window !== "undefined" ? window : globalThis, function createAiProcessing() {
  const DEFAULT_CONCURRENCY = 3;
  const RETRYABLE_STATUSES = new Set([408, 425, 429]);
  const MAX_RETRYABLE_STATUS = 599;
  const MIN_RETRYABLE_STATUS = 500;

  async function processRecords(records, options) {
    const {
      classify,
      signal,
      onChange = () => {},
      onFatalError = () => {},
      shouldStopOnError = () => false,
      concurrency = DEFAULT_CONCURRENCY,
    } = options;
    if (typeof classify !== "function") {
      throw new TypeError("classify must be a function");
    }

    let nextIndex = 0;
    let fatalError = null;
    const workerCount = Math.min(Math.max(1, concurrency), records.length);

    async function work() {
      while (!signal?.aborted && !fatalError) {
        const record = records[nextIndex];
        nextIndex += 1;
        if (!record) {
          return;
        }

        record.status = "processing";
        record.error = "";
        onChange(record);

        try {
          record.result = await classify(record, signal);
          record.status = "completed";
        } catch (error) {
          if (signal?.aborted || error?.name === "AbortError") {
            record.status = "stopped";
            record.error = "";
          } else {
            record.status = "failed";
            record.error = error instanceof Error ? error.message : String(error);
            if (shouldStopOnError(error)) {
              fatalError = error;
              onFatalError(error);
            }
          }
        }

        onChange(record);
      }
    }

    await Promise.all(Array.from({ length: workerCount }, () => work()));
    return {
      completed: records.filter((record) => record.status === "completed").length,
      failed: records.filter((record) => record.status === "failed").length,
      stopped: records.filter((record) => record.status === "stopped").length,
      pending: records.filter((record) => record.status === "pending").length,
    };
  }

  function buildRequestRecord(record, selectedFieldKeys) {
    return {
      工作表名: record.sheetName,
      实际行号: record.sourceRowNumber ?? record.rowNumber,
      来源字段: (record.sourceFields || [])
        .filter((field) => selectedFieldKeys.has(field.fieldKey))
        .map(({ header, value }) => ({ header, value })),
    };
  }

  async function requestJson(options) {
    const {
      url,
      apiKey,
      body,
      signal,
      fetchImpl = globalThis.fetch,
      timeoutMs = 60000,
      maxAttempts = 4,
      retryBaseDelayMs = 700,
      maxRetryDelayMs = 60000,
      onRetry = () => {},
    } = options;
    if (typeof fetchImpl !== "function") {
      throw new Error("当前环境不支持模型接口请求。");
    }

    let lastError;
    for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
      if (signal?.aborted) {
        throw createAbortError();
      }

      const controller = new AbortController();
      let timedOut = false;
      const timeoutId = setTimeout(() => {
        timedOut = true;
        controller.abort();
      }, timeoutMs);
      const abortRequest = () => controller.abort();
      signal?.addEventListener("abort", abortRequest, { once: true });
      let shouldRetry = false;

      try {
        const response = await fetchImpl(url, {
          method: "POST",
          signal: controller.signal,
          headers: {
            "Content-Type": "application/json",
            Authorization: `Bearer ${apiKey}`,
          },
          body: JSON.stringify(body),
        });
        let payload = null;
        try {
          payload = await response.json();
        } catch (error) {
          if (response.ok) {
            throw error;
          }
        }

        if (!response.ok) {
          const message = payload?.error?.message || payload?.message || `模型接口返回 ${response.status}`;
          const httpError = new Error(message);
          httpError.status = response.status;
          httpError.code = payload?.error?.code;
          httpError.param = payload?.error?.param;
          httpError.retryAfterMs = parseRetryAfter(response.headers?.get?.("Retry-After"));
          throw httpError;
        }
        return payload;
      } catch (error) {
        if (signal?.aborted) {
          throw createAbortError();
        }
        lastError = timedOut ? createTimeoutError() : error;
        shouldRetry = attempt < maxAttempts && isRetryableError(lastError);
        if (!shouldRetry) {
          throw lastError;
        }
      } finally {
        clearTimeout(timeoutId);
        signal?.removeEventListener("abort", abortRequest);
      }

      const suggestedDelay = Number.isFinite(lastError.retryAfterMs)
        ? lastError.retryAfterMs
        : retryBaseDelayMs * attempt;
      const delayMs = Math.min(Math.max(0, suggestedDelay), maxRetryDelayMs);
      onRetry({
        nextAttempt: attempt + 1,
        maxAttempts,
        delayMs,
        status: lastError.status || null,
      });
      await waitBeforeRetry(delayMs, signal);
    }

    throw lastError;
  }

  async function requestJsonWithCompatibilityFallback(options) {
    try {
      return { payload: await requestJson(options), usedJsonFallback: false };
    } catch (error) {
      if (!options.body?.response_format || !isJsonModeUnsupportedError(error)) {
        throw error;
      }
      const body = { ...options.body };
      delete body.response_format;
      return {
        payload: await requestJson({ ...options, body }),
        usedJsonFallback: true,
      };
    }
  }

  function isRetryableError(error) {
    if (error?.name === "TimeoutError" || error instanceof TypeError) {
      return true;
    }
    return RETRYABLE_STATUSES.has(error?.status)
      || (error?.status >= MIN_RETRYABLE_STATUS && error?.status <= MAX_RETRYABLE_STATUS);
  }

  function parseRetryAfter(value, now = Date.now()) {
    if (typeof value !== "string" || !value.trim()) return null;
    const trimmed = value.trim();
    if (/^\d+(?:\.\d+)?$/.test(trimmed)) {
      return Math.max(0, Math.ceil(Number(trimmed) * 1000));
    }
    const retryDate = Date.parse(trimmed);
    return Number.isFinite(retryDate) ? Math.max(0, retryDate - now) : null;
  }

  function isJsonModeUnsupportedError(error) {
    if (error?.status !== 400 && error?.status !== 422) return false;
    const details = [error.message, error.code, error.param].filter(Boolean).join(" ");
    const mentionsJsonMode = /response[_ ]?format|json[_ -]?object|json mode|structured output/i.test(details);
    const rejectsJsonMode = /unsupported|not supported|does not support|not support|invalid|unknown|unrecognized|not allowed|not permitted|不支持|无效|未知/i.test(details);
    return mentionsJsonMode && rejectsJsonMode;
  }

  function waitBeforeRetry(milliseconds, signal) {
    if (signal?.aborted) {
      return Promise.reject(createAbortError());
    }

    return new Promise((resolve, reject) => {
      const timeoutId = setTimeout(() => {
        signal?.removeEventListener("abort", abortWait);
        resolve();
      }, milliseconds);
      const abortWait = () => {
        clearTimeout(timeoutId);
        reject(createAbortError());
      };
      signal?.addEventListener("abort", abortWait, { once: true });
    });
  }

  function createAbortError() {
    return new DOMException("操作已停止", "AbortError");
  }

  function createTimeoutError() {
    return new DOMException("模型请求超时", "TimeoutError");
  }

  return {
    DEFAULT_CONCURRENCY,
    processRecords,
    buildRequestRecord,
    requestJson,
    requestJsonWithCompatibilityFallback,
    parseRetryAfter,
    isJsonModeUnsupportedError,
  };
});
