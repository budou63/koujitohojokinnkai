from __future__ import annotations

import re
import unittest
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MODULE = (ROOT / "mod_PaymentSchedule.bas.txt").read_text(encoding="utf-8-sig")
SHEET = (ROOT / "Sheet3.cls.txt").read_text(encoding="utf-8-sig")
WORKBOOK = (ROOT / "ThisWorkbook.cls.txt").read_text(encoding="utf-8-sig")

OPEN, CLOSED, UNKNOWN = 1, 2, None


def _construction(value: str) -> bool:
    value = value.strip().replace("〔繰越明許分〕", "").replace("（繰越明許分）", "")
    return value == "工事請負費"


def reference_due_date(receipt: date | None, detail: str, carry: str = "") -> date | None:
    if receipt is None or not any(value.strip() not in {"", "-", "－", "未選択"} for value in (detail, carry)):
        return None
    days = 40 if _construction(detail) or _construction(carry) else 30
    return receipt + timedelta(days=days)


def is_unentered_payment_date(value: object) -> bool:
    if value is None:
        return True
    if not isinstance(value, str):
        return False
    normalized = value.replace("\r", "").replace("\n", "").replace("\u3000", " ").replace("\t", " ").strip()
    return normalized == "" or normalized == "ー"


def day_state(day: date, holidays: set[date], closures: set[date], confirmed_years: set[int]):
    if day.weekday() >= 5 or (day.month == 12 and day.day >= 29) or (day.month == 1 and day.day <= 3):
        return CLOSED
    if day in holidays or day in closures:
        return CLOSED
    if day.year not in confirmed_years:
        return UNKNOWN
    return OPEN


def expected_transfer_day(day: date, holidays: set[date], closures: set[date], confirmed_years: set[int]):
    delta = (3 - day.weekday()) % 7  # Thursday, with Monday=0.
    thursday = day + timedelta(days=delta)
    for offset in range(15):
        candidate = thursday - timedelta(days=offset)
        state = day_state(candidate, holidays, closures, confirmed_years)
        if state is UNKNOWN:
            return None
        if state == OPEN:
            return candidate
    return None


def business_days_before(day: date, count: int, holidays: set[date], closures: set[date], confirmed_years: set[int]):
    current = day - timedelta(days=1)
    found = 0
    while found < count:
        state = day_state(current, holidays, closures, confirmed_years)
        if state is UNKNOWN:
            return None
        if state == OPEN:
            found += 1
            if found == count:
                return current
        current -= timedelta(days=1)
    return None


def special_status(day: date, invoice: date, method: str, schedules: dict[str, tuple[date, date, date, date]]):
    fiscal_year = day.year - 1 if day.month <= 3 else day.year
    start = date(fiscal_year, 12, 15)
    end = date(fiscal_year + 1, 1, 17)
    if not start <= day <= end:
        return "ordinary"
    if method not in schedules:
        return "unknown"
    year_end_send, year_end_pay, year_start_send, year_start_pay = schedules[method]
    if day == year_end_pay:
        return "valid" if invoice <= year_end_send else "invalid"
    if day == year_start_pay:
        return "valid" if invoice <= year_start_send else "invalid"
    if year_end_pay < day < year_start_pay:
        return "invalid"
    return "ordinary"


def lookup_special_schedule(rows: list[dict[str, object]], fiscal_year: int, method: str, kind: str):
    matches = [
        row for row in rows
        if row.get("year") == fiscal_year and row.get("method") == method and row.get("kind") == kind
    ]
    if len(matches) != 1:
        return None
    send_date, payment_date = matches[0].get("send"), matches[0].get("pay")
    if not isinstance(send_date, date) or not isinstance(payment_date, date):
        return None
    return send_date, payment_date


def special_rows_status(day: date, invoice: date, method: str, rows: list[dict[str, object]]):
    fiscal_year = day.year - 1 if day.month <= 3 else day.year
    if not date(fiscal_year, 12, 15) <= day <= date(fiscal_year + 1, 1, 17):
        return "ordinary"
    year_end = lookup_special_schedule(rows, fiscal_year, method, "年末最終")
    year_start = lookup_special_schedule(rows, fiscal_year, method, "年始初回")
    if year_end is None or year_start is None:
        return "unknown"
    year_end_send, year_end_pay = year_end
    year_start_send, year_start_pay = year_start
    if year_start_pay <= year_end_pay:
        return "unknown"
    if day == year_end_pay:
        return "valid" if invoice <= year_end_send else "invalid"
    if day == year_start_pay:
        return "valid" if invoice <= year_start_send else "invalid"
    if year_end_pay < day < year_start_pay:
        return "invalid"
    return "ordinary"


def procedure(name: str) -> str:
    match = re.search(
        rf"(?ims)^(?:Public|Private|Friend)?\s*(?:Sub|Function)\s+{re.escape(name)}\b.*?^End\s+(?:Sub|Function)\s*$",
        MODULE,
    )
    if not match:
        raise AssertionError(f"procedure not found: {name}")
    return match.group(0)


class PaymentScheduleContractTests(unittest.TestCase):
    # 1–7: due-date rules and input parsing.
    def test_01_construction_is_40_calendar_days(self):
        self.assertEqual(reference_due_date(date(2026, 2, 1), "工事請負費"), date(2026, 3, 13))

    def test_02_other_category_is_30_calendar_days(self):
        self.assertEqual(reference_due_date(date(2026, 2, 1), "備品購入費"), date(2026, 3, 3))

    def test_03_carryover_construction_is_40_days(self):
        self.assertEqual(reference_due_date(date(2026, 11, 30), "", "工事請負費〔繰越明許分〕"), date(2027, 1, 9))

    def test_04_reiwa_date_parser_is_present(self):
        self.assertIn('Replace(s, "令和", "R")', procedure("TryParseDateText"))
        self.assertIn("DateAdd(\"d\", daysToAdd", procedure("PaymentSchedule_AutoDueDate"))

    def test_05_leap_day_due_calculation_rolls_over(self):
        self.assertEqual(reference_due_date(date(2024, 2, 29), "工事請負費"), date(2024, 4, 9))

    def test_06_invalid_date_input_returns_blank(self):
        self.assertIn("TryReadDate(receiptValue", procedure("PaymentSchedule_AutoDueDate"))
        self.assertIn("PaymentSchedule_AutoDueDate = vbNullString", procedure("PaymentSchedule_AutoDueDate"))
        self.assertIn("If eraYearNo < 1 Then Exit Function", procedure("TryParseDateText"))

    def test_07_missing_category_does_not_calculate(self):
        self.assertIsNone(reference_due_date(date(2026, 2, 1), "", "未選択"))
        self.assertIn("If Not categoryKnown Then", procedure("PaymentSchedule_AutoDueDate"))

    # 8–14: exact, dynamic header handling.
    def test_08_header_dictionary_is_binary_before_insert(self):
        body = procedure("BuildHeaderDictionary")
        self.assertLess(body.index("headers.CompareMode = vbBinaryCompare"), body.index("headers.Add key, col"))

    def test_09_circled_and_ascii_digits_are_not_folded(self):
        self.assertNotIn("vbTextCompare", MODULE)
        self.assertNotIn("日②", procedure("NormalizeHeader"))
        self.assertNotIn("日2", procedure("NormalizeHeader"))

    def test_10_exact_duplicate_headers_report_addresses(self):
        body = procedure("BuildHeaderDictionary")
        self.assertIn("見出し行", body)
        self.assertIn("Address(False, False)", body)
        self.assertIn("headers.Exists(key)", body)

    def test_11_table_header_row_is_three(self):
        self.assertIn("Private Const PS_HEADER_ROW As Long = 3", MODULE)

    def test_12_table_data_starts_at_four(self):
        self.assertIn("Private Const PS_FIRST_DATA_ROW As Long = 4", MODULE)

    def test_13_payment_columns_are_resolved_by_names(self):
        body = procedure("ResolvePaymentColumns")
        for label in ("請求書受付日", "請求書受付日2", "請求書受付日3", "支払期限", "支払期限2", "支払期限3", "支払方法", "支払方法2", "支払方法3", "日", "日2", "日3"):
            self.assertIn(label, body)
        self.assertNotRegex(body, r"paymentCols\([^\n]*\)\s*=\s*\d+")

    def test_14_no_phonetic_alias_in_vba_source(self):
        self.assertNotIn("フン", MODULE)
        self.assertIn('"細々節〔繰越明許分〕"', procedure("ResolvePaymentColumns"))

    # 15–21: calendar and uncertainty rules.
    def test_15_calendar_headers_are_resolved_by_name(self):
        body = procedure("ResolveCalendarColumns")
        for label in ("日付", "曜日", "休み判定（自動）", "休み判定（手動）", "祝日リスト"):
            self.assertIn(label, body)

    def test_16_holiday_list_is_scanned_independently_of_calendar_dates(self):
        body = procedure("LoadCalendarCache")
        self.assertIn("lastHolidayRow = LastUsedRowInColumn(ws, holidayCol)", body)
        self.assertIn("TryReadDate(ws.Cells(rowNo, holidayCol).Value2", body)
        self.assertIn("mHolidayDates.Add key", body)

    def test_17_unconfirmed_weekday_is_unknown(self):
        self.assertIn('If Not mConfirmedHolidayYears.Exists(CStr(Year(targetDate))) Then Exit Function', procedure("CalendarDayState"))
        self.assertIsNone(day_state(date(2027, 4, 12), set(), set(), {2026}))

    def test_18_listed_holiday_is_closed_even_without_year_marker(self):
        self.assertEqual(day_state(date(2026, 5, 4), {date(2026, 5, 4)}, set(), set()), CLOSED)

    def test_19_weekends_are_closed(self):
        self.assertEqual(day_state(date(2026, 11, 14), set(), set(), set()), CLOSED)

    def test_20_year_end_closure_is_closed(self):
        for d in (date(2026, 12, 29), date(2027, 1, 1), date(2027, 1, 3)):
            self.assertEqual(day_state(d, set(), set(), set()), CLOSED)

    def test_21_manual_closure_is_considered(self):
        self.assertEqual(day_state(date(2026, 11, 16), set(), {date(2026, 11, 16)}, {2026}), CLOSED)
        self.assertIn("IsClosedLabel(manualText)", procedure("CalendarDayState"))

    # 22–29: business-day, payment method, and cutoff rules.
    def test_22_confirmed_ordinary_weekday_is_open(self):
        self.assertEqual(day_state(date(2026, 11, 16), set(), set(), {2026}), OPEN)

    def test_23_direct_debit_on_thursday_is_regular(self):
        thursday = date(2026, 11, 12)
        self.assertEqual(expected_transfer_day(thursday, set(), set(), {2026}), thursday)
        self.assertIn("Weekday(candidate, vbMonday)", procedure("TryExpectedTransferDate"))

    def test_24_closed_thursday_moves_to_preceding_business_day(self):
        thursday = date(2026, 12, 24)
        wednesday = date(2026, 12, 23)
        self.assertEqual(expected_transfer_day(wednesday, set(), {thursday}, {2026}), wednesday)

    def test_25_non_schedule_direct_debit_day_is_rejected(self):
        friday = date(2026, 11, 13)
        self.assertNotEqual(expected_transfer_day(friday, set(), set(), {2026}), friday)

    def test_26_bill_payment_uses_business_day_status(self):
        day = date(2026, 11, 16)
        self.assertEqual(day_state(day, set(), set(), {2026}), OPEN)
        self.assertIn('StrComp(methodText, PS_METHOD_BILL, vbBinaryCompare)', procedure("PaymentSchedule_StatusForPaymentCell"))

    def test_27_bill_payment_on_weekend_is_invalid(self):
        self.assertEqual(day_state(date(2026, 11, 14), set(), set(), {2026}), CLOSED)
        self.assertIn("If dayState = PS_DAY_CLOSED Then", procedure("PaymentSchedule_StatusForPaymentCell"))

    def test_28_eight_business_day_cutoff_excludes_closures(self):
        cutoff = business_days_before(date(2026, 12, 24), 8, set(), {date(2026, 12, 23)}, {2026})
        self.assertEqual(cutoff, date(2026, 12, 11))
        self.assertIn("TryBusinessDaysBefore(wsCalendar, paymentDate, 8", procedure("PaymentSchedule_StatusForPaymentCell"))

    def test_29_invoice_after_cutoff_is_invalid(self):
        cutoff = date(2026, 12, 11)
        self.assertGreater(date(2026, 12, 12), cutoff)
        self.assertIn("If invoiceDate > cutoffDate Then", procedure("PaymentSchedule_StatusForPaymentCell"))

    # 30–36: year-end rules, marker handling, events, protection, formatting.
    def test_30_special_year_end_and_year_start_and_gap(self):
        schedule = {"口座振替": (date(2026, 12, 14), date(2026, 12, 24), date(2026, 12, 22), date(2027, 1, 7))}
        self.assertEqual(special_status(date(2026, 12, 24), date(2026, 12, 10), "口座振替", schedule), "valid")
        self.assertEqual(special_status(date(2027, 1, 7), date(2026, 12, 20), "口座振替", schedule), "valid")
        self.assertEqual(special_status(date(2026, 12, 28), date(2026, 12, 10), "口座振替", schedule), "invalid")
        self.assertIn("G:K", procedure("EnsureSpecialScheduleHeaders"))

    def test_31_manual_due_date_is_kept_and_clear_restores_formula(self):
        body = procedure("UpdateAutomaticDueDate")
        self.assertIn("ElseIf Not IsBlankValue(dueCell.Value2) Then", body)
        self.assertIn('dueCell.Formula = "=PaymentSchedule_AutoDueDate("', body)
        self.assertIn("paymentCols(groupNo, 2)", procedure("PaymentSchedule_HandleTableChange"))

    def test_32_no_payment_autofill_and_events_protection_and_rules_are_safe(self):
        self.assertNotRegex(MODULE, r"paymentCols\([^\n]*,\s*4\)\)\.(?:Value|Formula)\s*=")
        handler = procedure("PaymentSchedule_HandleTableChange")
        self.assertIn("eventsBefore = Application.EnableEvents", handler)
        self.assertIn("Application.EnableEvents = eventsBefore", handler)
        self.assertIn("SheetCanBeWrittenByMacro(wsTable)", handler)
        self.assertIn("ws.Parent.ReadOnly", procedure("SheetCanBeWrittenByMacro"))
        self.assertIn("Application.EnableEvents = eventsBefore", procedure("PaymentSchedule_EnsureCalendarCoverage"))
        self.assertIn("target.FormatConditions.Add", MODULE)
        self.assertNotIn("FormatConditions.Delete", MODULE)
        self.assertIn("PaymentSchedule_InvalidateCalendarCache", WORKBOOK)
        self.assertIn("PaymentSchedule_HandleTableChange Me, Target", SHEET)
        self.assertIn("For Each cell In changedRange.Cells", handler)

    def test_33_actual_payment_marker_and_surrounding_whitespace_are_unentered(self):
        for value in (None, "", "   ", "\u3000", "\t", "\r\n", " ー ", "\u3000ー\u3000", "\tー\t"):
            with self.subTest(value=value):
                self.assertTrue(is_unentered_payment_date(value))
        helper = procedure("IsUnenteredPaymentDate")
        status = procedure("PaymentSchedule_StatusForPaymentCell")
        self.assertIn("NormalizeSimpleText(SafeText(value))", helper)
        self.assertIn('Replace(normalized, vbTab, " ")', helper)
        self.assertIn('StrComp(normalized, "ー", vbBinaryCompare)', helper)
        self.assertLess(status.index("If IsUnenteredPaymentDate(paymentCell.Value2) Then"), status.index("TryReadDate(paymentCell.Value2"))
        self.assertNotRegex(helper, r"\.(?:Value|Formula)\s*=")

    def test_34_only_the_confirmed_marker_is_unentered_not_lookalikes(self):
        for value in ("-", "－", "‐", "―", "—", "−", "ｰ", "not a date", "ー文字"):
            with self.subTest(value=value):
                self.assertFalse(is_unentered_payment_date(value))

    def test_35_all_three_payment_groups_share_the_guard_and_keep_date_checks(self):
        columns = procedure("ResolvePaymentColumns")
        for label in ("日", "日2", "日3"):
            self.assertIn(f'"{label}"', columns)
        self.assertIn("paymentCols(groupNo, 4) = col", procedure("PaymentGroupForColumn"))
        status = procedure("PaymentSchedule_StatusForPaymentCell")
        self.assertIn("PaymentGroupForColumn(paymentCols, paymentCell.Column)", status)
        self.assertIn("If paymentDate < invoiceDate Or paymentDate > dueDate Or dueDate < invoiceDate Then", status)
        self.assertIn("If dayState = PS_DAY_CLOSED Then", status)
        self.assertIn("TryExpectedTransferDate(wsCalendar, paymentDate, expectedDate)", status)
        self.assertIn("TryBusinessDaysBefore(wsCalendar, paymentDate, 8", status)
        self.assertIn("Application.Volatile True", status)

    def test_36_warning_rules_keep_existing_scope_and_add_only(self):
        ensure = procedure("PaymentSchedule_EnsureWarningRules")
        self.assertIn("For groupNo = 1 To 3", ensure)
        self.assertIn("Set target = ws.Range(ws.Cells(PS_FIRST_DATA_ROW, col), ws.Cells(lastRow, col))", ensure)
        self.assertIn("CStr(PS_STATUS_INVALID)", ensure)
        self.assertIn("CStr(PS_STATUS_UNKNOWN)", ensure)
        add_rule = procedure("AddStatusRule")
        self.assertIn("existing.Formula1", add_rule)
        self.assertIn("target.FormatConditions.Add", add_rule)
        self.assertIn("fc.StopIfTrue = False", add_rule)
        self.assertNotIn("FormatConditions.Delete", MODULE)

    # 37–42: special-schedule rows, conservative holds, and unchanged boundaries.
    # All dates in these cases are hypothetical test values, not actual notice data.
    def test_37_special_rows_are_keyed_by_year_method_and_kind_and_compare_receipt_to_deadline(self):
        rows = []
        for method in ("口座振替", "納付書払い"):
            rows.extend([
                {"year": 2026, "method": method, "kind": "年末最終", "send": date(2026, 12, 14), "pay": date(2026, 12, 24)},
                {"year": 2026, "method": method, "kind": "年始初回", "send": date(2026, 12, 22), "pay": date(2027, 1, 7)},
            ])
        self.assertEqual(special_rows_status(date(2026, 12, 24), date(2026, 12, 14), "口座振替", rows), "valid")
        self.assertEqual(special_rows_status(date(2026, 12, 24), date(2026, 12, 15), "口座振替", rows), "invalid")
        self.assertEqual(special_rows_status(date(2027, 1, 7), date(2026, 12, 22), "納付書払い", rows), "valid")
        self.assertEqual(special_rows_status(date(2027, 1, 7), date(2026, 12, 23), "納付書払い", rows), "invalid")
        body = procedure("EvaluateSpecialSchedule")
        self.assertIn('FindSpecialSchedule(ws, fiscalYear, methodText, "年末最終"', body)
        self.assertIn('FindSpecialSchedule(ws, fiscalYear, methodText, "年始初回"', body)
        self.assertIn("If invoiceDate <= endSend Then", body)
        self.assertIn("If invoiceDate <= startSend Then", body)

    def test_38_missing_partial_or_invalid_schedule_rows_hold(self):
        end_row = {"year": 2026, "method": "口座振替", "kind": "年末最終", "send": date(2026, 12, 14), "pay": date(2026, 12, 24)}
        start_row = {"year": 2026, "method": "口座振替", "kind": "年始初回", "send": date(2026, 12, 22), "pay": date(2027, 1, 7)}
        day, invoice = date(2026, 12, 24), date(2026, 12, 10)
        self.assertEqual(special_rows_status(day, invoice, "口座振替", [end_row]), "unknown")
        self.assertEqual(special_rows_status(day, invoice, "口座振替", [end_row, {**start_row, "send": None}]), "unknown")
        self.assertEqual(special_rows_status(day, invoice, "口座振替", [end_row, {**start_row, "pay": "not a date"}]), "unknown")
        body = procedure("FindSpecialSchedule")
        self.assertIn("If matchCount = 0 Then", body)
        self.assertIn("If Not rowDatesValid Then", body)
        self.assertIn("空欄/不正", body)

    def test_39_duplicate_matching_rows_hold_even_when_one_has_invalid_dates(self):
        end_row = {"year": 2026, "method": "口座振替", "kind": "年末最終", "send": date(2026, 12, 14), "pay": date(2026, 12, 24)}
        start_row = {"year": 2026, "method": "口座振替", "kind": "年始初回", "send": date(2026, 12, 22), "pay": date(2027, 1, 7)}
        duplicate_bad = {**end_row, "send": "bad date"}
        day, invoice = date(2026, 12, 24), date(2026, 12, 10)
        self.assertEqual(special_rows_status(day, invoice, "口座振替", [end_row, duplicate_bad, start_row]), "unknown")
        self.assertEqual(special_rows_status(day, invoice, "口座振替", [end_row, end_row.copy(), start_row]), "unknown")
        body = procedure("FindSpecialSchedule")
        self.assertLess(body.index("matchCount = matchCount + 1"), body.index("TryReadDate"))
        self.assertIn("If matchCount > 1 Then", body)

    def test_40_schedule_rows_are_separate_for_each_payment_method(self):
        rows = [
            {"year": 2026, "method": "口座振替", "kind": "年末最終", "send": date(2026, 12, 14), "pay": date(2026, 12, 24)},
            {"year": 2026, "method": "口座振替", "kind": "年始初回", "send": date(2026, 12, 22), "pay": date(2027, 1, 7)},
        ]
        self.assertEqual(special_rows_status(date(2026, 12, 24), date(2026, 12, 10), "納付書払い", rows), "unknown")
        self.assertIn("rowMethod, methodText", procedure("FindSpecialSchedule"))
        self.assertIn('Private Const PS_METHOD_TRANSFER As String = "口座振替"', MODULE)
        self.assertIn('Private Const PS_METHOD_BILL As String = "納付書払い"', MODULE)

    def test_41_unlisted_dates_and_reversed_special_dates_follow_current_policy(self):
        rows = [
            {"year": 2026, "method": "口座振替", "kind": "年末最終", "send": date(2026, 12, 14), "pay": date(2026, 12, 24)},
            {"year": 2026, "method": "口座振替", "kind": "年始初回", "send": date(2026, 12, 22), "pay": date(2027, 1, 7)},
        ]
        self.assertEqual(special_rows_status(date(2026, 12, 28), date(2026, 12, 10), "口座振替", rows), "invalid")
        self.assertEqual(special_rows_status(date(2026, 12, 16), date(2026, 12, 10), "口座振替", rows), "ordinary")
        self.assertEqual(special_rows_status(date(2027, 1, 12), date(2026, 12, 10), "口座振替", rows), "ordinary")
        self.assertEqual(special_rows_status(date(2027, 1, 18), date(2026, 12, 10), "口座振替", rows), "ordinary")
        reversed_rows = [rows[0], {**rows[1], "pay": date(2026, 12, 23)}]
        self.assertEqual(special_rows_status(date(2026, 12, 24), date(2026, 12, 10), "口座振替", reversed_rows), "unknown")

    def test_42_special_schedule_does_not_bypass_due_or_calendar_closure_and_skips_regular_cutoff(self):
        status = procedure("PaymentSchedule_StatusForPaymentCell")
        due_check = status.index("If paymentDate < invoiceDate Or paymentDate > dueDate Or dueDate < invoiceDate Then")
        special_check = status.index("specialResult = EvaluateSpecialSchedule")
        calendar_check = status.index("dayState = CalendarDayState(wsCalendar, paymentDate)")
        closed_check = status.index("If dayState = PS_DAY_CLOSED Then")
        special_allow = status.index("If specialResult = PS_SPECIAL_ALLOWED Then")
        transfer_check = status.index("TryExpectedTransferDate(wsCalendar, paymentDate, expectedDate)")
        cutoff_check = status.index("TryBusinessDaysBefore(wsCalendar, paymentDate, 8")
        self.assertLess(due_check, special_check)
        self.assertLess(special_check, calendar_check)
        self.assertLess(calendar_check, closed_check)
        self.assertLess(closed_check, special_allow)
        self.assertLess(special_allow, transfer_check)
        self.assertLess(special_allow, cutoff_check)
        self.assertIn("PS_STATUS_INVALID As Long = 1", MODULE)
        self.assertIn("PS_STATUS_UNKNOWN As Long = 2", MODULE)


if __name__ == "__main__":
    unittest.main(verbosity=2)
