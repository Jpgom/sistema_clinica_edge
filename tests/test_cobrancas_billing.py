import sqlite3
import sys
import types
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "cobrancas_app"))

import billing_policy
import complementary_report
import delivery_batches


class ComplementaryBillingTests(unittest.TestCase):
    def test_disabled_company_never_becomes_complementary_candidate(self):
        row = {
            "active": 1,
            "bill_complementaries": 0,
            "complementary_paid": 0,
            "complementary_sent_at": None,
            "complementary_value_pending": 0,
            "complementary_amount": 150.0,
            "complementary_amount_manual": 0,
        }
        self.assertFalse(delivery_batches._candidate(row, "COMPLEMENTARY", "COMPLEMENTARY", False))

        row["bill_complementaries"] = 1
        self.assertTrue(delivery_batches._candidate(row, "COMPLEMENTARY", "COMPLEMENTARY", False))

    def test_unpriced_complementary_blocks_send_without_manual_confirmation(self):
        row = {
            "unpriced": 1,
            "complementary_amount_manual": 0,
        }
        self.assertTrue(billing_policy.unpriced_blocks(row))
        row["complementary_amount_manual"] = 1
        self.assertFalse(billing_policy.unpriced_blocks(row))

    def test_complementary_report_excludes_companies_that_pay_at_exam(self):
        conn = sqlite3.connect(":memory:")
        conn.row_factory = sqlite3.Row
        conn.executescript(
            """
            CREATE TABLE units (id INTEGER PRIMARY KEY, name TEXT);
            CREATE TABLE competencies (id INTEGER PRIMARY KEY, unit_id INTEGER, month INTEGER, year INTEGER);
            CREATE TABLE companies (id INTEGER PRIMARY KEY, name TEXT, cnpj TEXT, bill_complementaries INTEGER);
            CREATE TABLE exam_items (
                id INTEGER PRIMARY KEY, competency_id INTEGER, company_id INTEGER,
                employee TEXT, exam_name TEXT, job_title TEXT, exam_date TEXT,
                source_document TEXT, source_company TEXT, source_value REAL, unit_price REAL,
                status TEXT
            );
            INSERT INTO units VALUES (1, 'BELEM');
            INSERT INTO competencies VALUES (7, 1, 9, 2026);
            INSERT INTO companies VALUES (10, 'COBRADA', '12345678000100', 1);
            INSERT INTO companies VALUES (11, 'PAGA NO ATO', '98765432000100', 0);
            INSERT INTO exam_items VALUES
                (1, 7, 10, 'ANA', 'ACUIDADE VISUAL', 'Recepcao', '2026-09-10', '', '', 60, 60, 'OK');
            INSERT INTO exam_items VALUES
                (2, 7, 11, 'BIA', 'ACUIDADE VISUAL', 'Recepcao', '2026-09-10', '', '', 60, 60, 'OK');
            """
        )

        class Api:
            @staticmethod
            def format_document(value):
                return str(value)

            @staticmethod
            def month_label(month, year):
                return f"{month}/{year}"

        report = complementary_report.manifest(Api(), conn, 7, [10, 11])
        self.assertIsNotNone(report)
        self.assertEqual([table["company_id"] for table in report["tables"]], [10])
        self.assertEqual(report["tables"][0]["rows"][0][0], "ANA")

    def test_source_document_is_resolved_to_mother_company(self):
        mother = {"id": 253, "name": "RESPONSAVEL"}
        company, reason = self._app_document_match(
            "complementar-83367326005652.pdf", [], {"83367326005652": mother}
        )
        self.assertEqual(reason, None)
        self.assertEqual(company["id"], 253)

    @staticmethod
    def _app_document_match(filename, companies, sources):
        # Importing app requires cryptography in the production environment.
        # Keep this regression test independent from that optional dependency.
        crypto = types.ModuleType("cryptography")
        fernet = types.ModuleType("cryptography.fernet")

        class Fernet:
            @staticmethod
            def generate_key():
                return b"0" * 32

            def __init__(self, key):
                self.key = key

            def encrypt(self, value):
                return value if isinstance(value, bytes) else str(value).encode()

            def decrypt(self, value):
                return value if isinstance(value, bytes) else str(value).encode()

        fernet.Fernet = Fernet
        crypto.fernet = fernet
        sys.modules.setdefault("cryptography", crypto)
        sys.modules.setdefault("cryptography.fernet", fernet)
        import app

        return app._document_company_from_name(filename, companies, sources)


if __name__ == "__main__":
    unittest.main()
