"""Unit tests for date arithmetic, compliance urgency classification, CNP validation, and contract notes."""

import unittest
from datetime import date, datetime

from engine.dates_and_cnp import (
    add_months,
    compliance_state,
    generate_valid_cnp,
    parse_boolean_cond,
    parse_cnp,
    parse_contract_from_notes,
    parse_date,
    parse_duration_months,
)


class TestDatesAndCnp(unittest.TestCase):
    def test_parse_date_formats_and_excel_serials(self) -> None:
        self.assertEqual(parse_date("2026-11-27"), "2026-11-27")
        self.assertEqual(parse_date("27.11.2026"), "2026-11-27")
        self.assertEqual(parse_date("27/11/2026"), "2026-11-27")
        self.assertEqual(parse_date("2026-03-15T14:22:00"), "2026-03-15")
        self.assertEqual(parse_date(datetime(2026, 5, 1, 9, 30)), "2026-05-01")
        self.assertEqual(parse_date(46000), "2025-12-09")
        self.assertIsNone(parse_date("not-a-date"))
        self.assertIsNone(parse_date(""))

    def test_add_months_clamps_month_end_and_leap_years(self) -> None:
        self.assertEqual(add_months("2025-01-31", 1), "2025-02-28")
        self.assertEqual(add_months("2024-01-31", 1), "2024-02-29")
        self.assertEqual(add_months("2026-06-15", 3), "2026-09-15")
        self.assertEqual(add_months("2026-06-15", 12), "2027-06-15")

    def test_compliance_state_thresholds(self) -> None:
        today = date(2026, 11, 27)
        self.assertEqual(compliance_state("2026-11-26", today=today), "overdue")
        self.assertEqual(compliance_state("2026-12-10", today=today), "due_30")
        self.assertEqual(compliance_state("2027-01-10", today=today), "due_60")
        self.assertEqual(compliance_state("2027-06-01", today=today), "valid")
        self.assertEqual(compliance_state(None, today=today), "missing")

    def test_cnp_checksum_extraction_and_masking(self) -> None:
        ref = date(2026, 11, 27)
        cnp_m = generate_valid_cnp("M", 1990, 5, 12, county=41, seq=123)
        parsed_m = parse_cnp(cnp_m, today=ref)
        self.assertTrue(parsed_m["valid_checksum"])
        self.assertEqual(parsed_m["sex"], "M")
        self.assertEqual(parsed_m["birth_date"], "1990-05-12")
        self.assertEqual(parsed_m["age"], 36)
        self.assertEqual(parsed_m["masked"], f"{cnp_m[:7]}••••••")

        # Excel float-string representation "201020341012X.0" still parses cleanly
        cnp_f = generate_valid_cnp("F", 2001, 2, 3, county=12, seq=55)
        parsed_f = parse_cnp(float_str := f"{cnp_f}.0", today=ref)
        self.assertTrue(parsed_f["valid_checksum"], f"Failed on {float_str}")
        self.assertEqual(parsed_f["sex"], "F")
        self.assertEqual(parsed_f["birth_date"], "2001-02-03")

        # Corrupt checksum rejected
        bad = cnp_m[:-1] + ("0" if cnp_m[-1] != "0" else "1")
        self.assertFalse(parse_cnp(bad)["valid_checksum"])

    def test_boolean_duration_and_contract_parsers(self) -> None:
        self.assertTrue(parse_boolean_cond("Da"))
        self.assertTrue(parse_boolean_cond("Condiționat"))
        self.assertFalse(parse_boolean_cond("Nu"))
        self.assertEqual(parse_duration_months(6), 6)
        self.assertEqual(parse_duration_months("3 luni"), 3)
        self.assertEqual(parse_duration_months("1 an"), 12)

        self.assertEqual(parse_contract_from_notes("CM: 05.11.2026 - 12.12.2026"), ("suspended", "CM: 05.11.2026 - 12.12.2026"))
        self.assertEqual(
            parse_contract_from_notes("Suspendare CIM-CCC în per. 20/07/2024 - 24/04/2026"),
            ("suspended", "CCC: 20/07/2024 - 24/04/2026"),
        )
        self.assertEqual(
            parse_contract_from_notes("Suspendare CIM - CCC 29.04.2025 27.01.2027"),
            ("suspended", "CCC: 29.04.2025 - 27.01.2027"),
        )
        self.assertEqual(parse_contract_from_notes("Contract încheiat 01.10.2026"), ("ended", "Încetare CIM: 01.10.2026"))
        self.assertEqual(parse_contract_from_notes("Încetare CIM 16/06/2025"), ("ended", "Încetare CIM: 16/06/2025"))
        self.assertEqual(
            parse_contract_from_notes("Suspendare CIM CCC in perioada 10.04.2025 31.12.2025 DEMISIE"),
            ("ended", "Demisie: 31.12.2025"),
        )
        self.assertEqual(parse_contract_from_notes("DECEDAT"), ("ended", "Decedat"))
        self.assertEqual(parse_contract_from_notes("PENSIONARE"), ("ended", "Pensionare"))
        self.assertEqual(parse_contract_from_notes("Acordul părților 10.06.2026"), ("ended", "Acordul părților: 10.06.2026"))
        self.assertEqual(parse_contract_from_notes("Concediere 01.05.2026"), ("ended", "Concediere: 01.05.2026"))
        self.assertEqual(parse_contract_from_notes("Expirare CIM 30.09.2026"), ("ended", "Expirare CIM: 30.09.2026"))
        self.assertEqual(parse_contract_from_notes("INAPT TEMPORAR"), ("suspended", "Inapt temporar"))
        self.assertEqual(parse_contract_from_notes("DETAȘARE 24.11.2025 până la data de 23.11.2026"), ("active", "Detașat: 24.11.2025"))
        self.assertEqual(
            parse_contract_from_notes("Suspendare CIM - CCC 05/12/2024 - 07/07/2026 Încetare suspendare CIM 08/07/2026"),
            ("active", "Revenit: 08/07/2026"),
        )
        self.assertEqual(parse_contract_from_notes("Încetare CCC în perioada 13.08.2024 - 30.03.2026"), ("active", "Revenit: 13.08.2024"))
        self.assertEqual(parse_contract_from_notes("Programare confirmata"), ("active", ""))


if __name__ == "__main__":
    unittest.main()
