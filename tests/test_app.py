import unittest

from app import create_app, db


class FinanceAppTestCase(unittest.TestCase):
    def setUp(self):
        self.app = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "test-key",
                "SQLALCHEMY_DATABASE_URI": "sqlite://",
            }
        )
        self.client = self.app.test_client()

        with self.app.app_context():
            db.create_all()

    def tearDown(self):
        with self.app.app_context():
            db.session.remove()
            db.drop_all()

    def test_registration_saves_date(self):
        response = self.client.post(
            "/reg",
            json={"login": "alice", "password": "secret123"},
        )

        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        self.assertEqual(data["message"], "USER REGISTERED")
        self.assertIn("date", data["user"])

    def test_lk_returns_user_profile_and_operation_count(self):
        self.client.post("/reg", json={"login": "bob", "password": "secret123"})
        self.client.post("/login", json={"login": "bob", "password": "secret123"})
        self.client.post(
            "/add_operation",
            json={
                "user_id": 1,
                "type_operation": "INCOME",
                "sum": "1500.00",
                "date": "2026-05-20",
            },
        )

        response = self.client.get(
            "/lk",
            headers={"Accept": "application/json"},
        )

        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        self.assertEqual(data["login"], "bob")
        self.assertEqual(data["operation_count"], 1)


if __name__ == "__main__":
    unittest.main()
