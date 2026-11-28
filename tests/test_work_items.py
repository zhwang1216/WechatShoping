"""经营待办中心：页面路由、权限与空数据接口契约。"""
import unittest

from tests.http_client import TestEnv


class TestWorkItems(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.env = TestEnv()
        cls.admin = cls.env.admin
        cls.member = cls.env.member

    @classmethod
    def tearDownClass(cls):
        cls.env.cleanup()

    def test_api_contract_for_admin_and_member(self):
        for client in (self.admin, self.member):
            with self.subTest(username=client.username):
                status, response = client.get("/api/work-items?t=all")
                self.assertEqual(status, 200)
                data = response["data"]
                self.assertIn("items", data)
                self.assertIn("total", data)
                self.assertIn("item_types", data)
                self.assertIsInstance(data["items"], list)

    def test_page_is_available_to_member(self):
        status, page, _ = self.member.get_page("/work-items")
        self.assertEqual(status, 200)
        self.assertIn("经营待办", page)
        self.assertIn("/api/work-items", page)


if __name__ == "__main__":
    unittest.main()
