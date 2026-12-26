import unittest

from fastapi.testclient import TestClient

from main import app


class ApiTests(unittest.TestCase):
    def test_app_serves_local_processing_assets_with_restrictive_policy(self) -> None:
        with TestClient(app) as client:
            page_response = client.get("/")
            worker_response = client.get("/static/processor-worker.js")
            library_response = client.get("/static/vendor/xlsx.full.min.js")
            ai_processing_response = client.get("/static/ai-processing.js")

        self.assertEqual(page_response.status_code, 200)
        page_text = page_response.content.decode("utf-8")
        self.assertIn("原始表格不上传应用服务器", page_text)
        self.assertEqual(worker_response.status_code, 200)
        self.assertEqual(library_response.status_code, 200)
        self.assertEqual(ai_processing_response.status_code, 200)
        self.assertIn("日期范围内命中记录的来源字段", page_text)
        self.assertIn("模型服务商", page_text)
        self.assertIn("模型接口地址", page_text)
        self.assertIn('id="batchSummary"', page_text)
        self.assertIn('id="aiFieldSelection"', page_text)
        self.assertIn('id="aiRequestPreview"', page_text)
        self.assertIn('id="aiTestButton"', page_text)
        self.assertIn("<th>处理结果</th>", page_text)
        self.assertNotIn("<th>处理状态</th>", page_text)
        self.assertNotIn("<th>错误信息</th>", page_text)
        self.assertNotIn('id=\"aiMode\"', page_text)
        self.assertNotIn("不会调用 AI 或第三方处理服务", page_text)
        self.assertIn("connect-src 'self' https: http:", page_response.headers["content-security-policy"])

    def test_server_has_no_workbook_upload_or_result_routes(self) -> None:
        with TestClient(app) as client:
            inspect_response = client.post("/api/inspect")
            filter_response = client.post("/api/filter")
            result_response = client.get("/api/results/test/download")

        self.assertEqual(inspect_response.status_code, 404)
        self.assertEqual(filter_response.status_code, 404)
        self.assertEqual(result_response.status_code, 404)

    def test_health_endpoint_remains_available(self) -> None:
        with TestClient(app) as client:
            response = client.get("/api/health")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json(), {"status": "ok"})


if __name__ == "__main__":
    unittest.main()
