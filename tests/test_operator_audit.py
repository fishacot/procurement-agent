import unittest

from agent.operator_audit import audit_analysis


class OperatorAuditTests(unittest.TestCase):
    def test_flags_no_participants(self):
        report = audit_analysis({"participants": [], "docs": {}})
        self.assertFalse(report["ok"])
        self.assertTrue(report["issues"])

    def test_ok_minimal(self):
        report = audit_analysis(
            {
                "procedure": "COM12345678901",
                "winner": "ООО Тест",
                "docs": {"subject": "Поставка бумаги офисной для нужд заказчика"},
                "participants": [
                    {
                        "name": "ООО Тест",
                        "bf_ok": True,
                        "rank": 1,
                        "price": 1000,
                        "dumping": "НЕТ",
                        "checks": [],
                    }
                ],
            }
        )
        self.assertTrue(report["ok"])


if __name__ == "__main__":
    unittest.main()
