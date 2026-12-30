"""Tests for local AccountExcelStore (compact + legacy A:AA schemas, PA1 updates, formula protection)."""
from pathlib import Path

from openpyxl import Workbook, load_workbook

from src.account_excel_store import AccountExcelStore, create_account_template_xlsx
from src.account_models import AccountProcessStatus, PasswordChangeResult, TempPwdOutcome


def test_compact_template_and_pa1_propagation(tmp_path: Path):
    xlsx = create_account_template_xlsx(tmp_path / "VTVL_TaiKhoan_Mau.xlsx", format_rows=20)
    assert xlsx.exists()

    # Fill 3 units: 2 sharing commune Xa Mau A secretary, 1 in Xa Mau B
    wb = load_workbook(xlsx)
    ws = wb["Mau_Chuan"]
    rows_data = [
        (3, 1, "Xã Mẫu A", "Trung tâm DVTH", "CP-T01X00001.00.U003", "", "kekhai_xamaua_ttdvth", "", "pheduyet_xamaua", "", "MatKhauMau@2026#"),
        (4, 2, "Xã Mẫu A", "Trường THCS Mẫu A", "CP-T01X00001.00.U004", "", "kekhai_xamaua_thcs", "", "pheduyet_xamaua", "", "MatKhauMau@2026#"),
        (5, 3, "Xã Mẫu B", "UBND xã Mẫu B", "CP-T01X00002.00.U001", "", "kekhai_xamaub_ubnd", "", "pheduyet_xamaub", "", "MatKhauMau@2026#"),
    ]
    for r, stt, ward, unit, code, fn, kku, kkp, btu, btp, target in rows_data:
        for c_i, val in enumerate([stt, ward, unit, code, fn, kku, kkp, btu, btp, target], start=1):
            ws.cell(row=r, column=c_i, value=val)
    wb.save(xlsx)
    wb.close()

    store = AccountExcelStore(xlsx, create_backup=True)

    # 1. Temp password targets: 2 unique pheduyet (NOT 3!) + 3 unique kekhai = 5 total
    sheet, targets = store.fetch_temp_pwd_targets(use_secretary=True)
    assert sheet == "Mau_Chuan"
    bt_targets = [t for t in targets if t.account_type == "pheduyet"]
    kk_targets = [t for t in targets if t.account_type == "kekhai"]
    assert len(bt_targets) == 2
    assert len(kk_targets) == 3
    bt_a = next(t for t in bt_targets if t.username == "pheduyet_xamaua")
    assert bt_a.row_indices == [3, 4]

    # 2. Persist temp pwd starting with '=' (formula injection trap!) -> propagates to rows 3 & 4
    store.write_temp_password_outcome(
        TempPwdOutcome(
            username="pheduyet_xamaua",
            account_type="pheduyet",
            row_indices=[3, 4],
            sheet_name=sheet,
            status=AccountProcessStatus.SUCCESS,
            temp_password="=TmpPass+123",
            note="OK",
        )
    )
    assert store.backup_path is not None and store.backup_path.exists()

    # Check data_type == 's' and number_format == '@' in raw workbook
    wb_chk = load_workbook(xlsx, data_only=False)
    ws_chk = wb_chk["Mau_Chuan"]
    for r_i in (3, 4):
        cell = ws_chk.cell(row=r_i, column=9)  # col I = MK bí thư
        assert cell.value == "=TmpPass+123"
        assert cell.data_type == "s"
        assert cell.number_format == "@"
    wb_chk.close()

    # Re-fetching temp targets MUST skip pheduyet_xamaua now (already has temp pwd!)
    _, targets_after = store.fetch_temp_pwd_targets(use_secretary=True)
    assert all(t.username != "pheduyet_xamaua" for t in targets_after)

    # 3. PA1 Password change with reuse suffix '!' -> updates BOTH BT_Bot_Applied_Password AND live MK bí thư on BOTH rows 3 & 4!
    store.write_password_change_result(
        PasswordChangeResult(
            row_index=3,
            row_indices=[3, 4],
            sheet_name=sheet,
            username="pheduyet_xamaua",
            account_type="pheduyet",
            status=AccountProcessStatus.SUCCESS,
            applied_password="MatKhauMau@2026#!",
            error_note="Đổi thành công với hậu tố '!'",
        )
    )
    # Also update row 3 kekhai with '+' prefix password to test kekhai PA1 live update
    store.write_password_change_result(
        PasswordChangeResult(
            row_index=3,
            row_indices=[3],
            sheet_name=sheet,
            username="kekhai_xamaua_ttdvth",
            account_type="kekhai",
            status=AccountProcessStatus.SUCCESS,
            applied_password="+MatKhauMau@2026#&",
            error_note="Đổi thành công với hậu tố '&'",
        )
    )

    _, loaded = store.load_rows()
    by_row = {r.row_index: r for r in loaded}
    for r_i in (3, 4):
        assert by_row[r_i].pheduyet_password == "MatKhauMau@2026#!"
        assert by_row[r_i].bt_bot_applied_password == "MatKhauMau@2026#!"
        assert by_row[r_i].bt_bot_status == "SUCCESS"
        assert by_row[r_i].effective_pheduyet_password == "MatKhauMau@2026#!"

    assert by_row[3].kekhai_password == "+MatKhauMau@2026#&"
    assert by_row[3].bot_applied_password == "+MatKhauMau@2026#&"
    assert by_row[3].effective_kekhai_password == "+MatKhauMau@2026#&"

    _, bt_remaining = store.fetch_password_change_targets("pheduyet")
    assert all(a.username != "pheduyet_xamaua" for a in bt_remaining)
    _, kk_remaining = store.fetch_password_change_targets("kekhai")
    assert all(a.username != "kekhai_xamaua_ttdvth" for a in kk_remaining)


def test_legacy_aa_schema_full_compatibility(tmp_path: Path):
    """Ensure legacy SNV_VTVL Mau_Chuan (A:AA with empty J, L:P and K=TK bí thư) loads & updates cleanly."""
    xlsx = tmp_path / "VTVL_Sheet_Mau_Legacy.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Mau_Chuan"
    headers = {
        1: "STT", 2: "Xã, phường", 3: "Đơn vị", 4: "Mã hồ sơ", 5: "Tên file",
        6: "Tên tk đơn vị", 7: "MK đơn vị", 8: "MK bí thư", 9: "Mật khẩu mới",
        11: "TK bí thư",
        17: "Bot_Status", 18: "Bot_Applied_Password", 19: "Bot_Error_Note", 20: "Bot_Timestamp",
        21: "Web_Status", 22: "Web_Note", 23: "Web_Timestamp",
        24: "BT_Bot_Status", 25: "BT_Bot_Applied_Password", 26: "BT_Bot_Error_Note", 27: "BT_Bot_Timestamp",
    }
    for c, h in headers.items():
        ws.cell(row=2, column=c, value=h)
    ws.cell(row=3, column=2, value="Phường Mẫu C")
    ws.cell(row=3, column=3, value="Trường MN Mẫu C")
    ws.cell(row=3, column=4, value="CP-T01X00001.00.U002")
    ws.cell(row=3, column=6, value="kekhai_xamauc_mn")
    ws.cell(row=3, column=7, value="OldTemp1")
    ws.cell(row=3, column=8, value="OldTempBT")
    ws.cell(row=3, column=9, value="MatKhauMau@2026#")
    ws.cell(row=3, column=11, value="pheduyet_xamauc")
    wb.save(xlsx)
    wb.close()

    store = AccountExcelStore(xlsx, create_backup=False)
    sheet, rows = store.load_rows()
    assert sheet == "Mau_Chuan"
    assert len(rows) == 1
    assert rows[0].pheduyet_username == "pheduyet_xamauc"
    assert rows[0].pheduyet_password == "OldTempBT"
    assert rows[0].kekhai_password == "OldTemp1"

    store.write_password_change_result(
        PasswordChangeResult(
            row_index=3,
            row_indices=[3],
            sheet_name=sheet,
            username="pheduyet_xamauc",
            account_type="pheduyet",
            status=AccountProcessStatus.SUCCESS,
            applied_password="MatKhauMau@2026#!",
            error_note="OK",
        )
    )
    wb_after = load_workbook(xlsx, data_only=False)
    ws_after = wb_after["Mau_Chuan"]
    assert ws_after.cell(row=3, column=8).value == "MatKhauMau@2026#!"
    assert ws_after.cell(row=3, column=25).value == "MatKhauMau@2026#!"
    assert ws_after.cell(row=3, column=24).value == "SUCCESS"
    assert ws_after.cell(row=3, column=9).value == "MatKhauMau@2026#"
    wb_after.close()


def test_row1_header_propagation_and_new_sibling_commune_backfill(tmp_path: Path):
    """Ensure Row-1 header sheets (data starting at row 2) propagate cleanly AND new rows inherit done commune pwd."""
    xlsx = tmp_path / "row1_headers.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "DS"
    ws.append(["STT", "Xã, phường", "Đơn vị", "Mã hồ sơ", "Tên tk đơn vị", "MK đơn vị", "TK bí thư", "MK bí thư", "Mật khẩu mới"])
    ws.append([1, "Xã Mẫu D", "ĐV 1", "CP-T01X00010.00.U001", "kekhai_d_1", "", "pheduyet_d", "", "MatKhauMau@2026#"])
    ws.append([2, "Xã Mẫu D", "ĐV 2", "CP-T01X00010.00.U002", "kekhai_d_2", "", "pheduyet_d", "", "MatKhauMau@2026#"])
    wb.save(xlsx)
    wb.close()

    store = AccountExcelStore(xlsx, create_backup=False)
    store.write_password_change_result(
        PasswordChangeResult(
            row_index=2,
            row_indices=[2],
            sheet_name="DS",
            username="pheduyet_d",
            account_type="pheduyet",
            status=AccountProcessStatus.SUCCESS,
            applied_password="MatKhauMau@2026#!",
            error_note="OK",
        )
    )
    # Row 2 AND Row 3 MUST BOTH be updated (even with Row-1 headers!)
    _, rows = store.load_rows()
    assert rows[0].row_index == 2 and rows[0].pheduyet_password == "MatKhauMau@2026#!"
    assert rows[1].row_index == 3 and rows[1].pheduyet_password == "MatKhauMau@2026#!"

    # Now append a 3rd unit in same commune WITHOUT pheduyet password -> sync_existing_commune_passwords fills it!
    wb2 = load_workbook(xlsx)
    ws2 = wb2["DS"]
    ws2.cell(row=4, column=1, value=3)
    ws2.cell(row=4, column=2, value="Xã Mẫu D")
    ws2.cell(row=4, column=3, value="ĐV 3 mới thêm")
    ws2.cell(row=4, column=4, value="CP-T01X00010.00.U003")
    ws2.cell(row=4, column=5, value="kekhai_d_3")
    ws2.cell(row=4, column=7, value="pheduyet_d")
    ws2.cell(row=4, column=9, value="MatKhauMau@2026#")
    wb2.save(xlsx)
    wb2.close()

    synced = store.sync_existing_commune_passwords()
    assert synced == 1
    _, rows_after = store.load_rows()
    assert rows_after[2].pheduyet_password == "MatKhauMau@2026#!"
    assert rows_after[2].bt_bot_status == "SUCCESS"


def test_template_xlsx_color_fills_distinct_per_mode(tmp_path: Path):
    # 1. Mode 1 & 3 (ACCOUNT_SETUP): B-D sky (#EEF6FF), F/H/J butter-yellow (#FFF8DC), G/I & K-U unfilled white!
    xlsx_m1 = create_account_template_xlsx(
        tmp_path / "VTVL_Mau_DoiMK_ToanTrinh_CD1_3.xlsx", format_rows=20, template_mode="ACCOUNT_SETUP"
    )
    wb1 = load_workbook(xlsx_m1)
    ws1 = wb1["Mau_Chuan"]
    for r in (3, 10, 22):
        for c in (2, 3, 4):
            assert ws1.cell(row=r, column=c).fill.start_color.rgb.endswith("EEF6FF")
        for c in (6, 8, 10):  # F, H, J
            assert ws1.cell(row=r, column=c).fill.start_color.rgb.endswith("FFF8DC")
            assert ws1.cell(row=r, column=c).number_format == "@"
        for c in (7, 9, 11, 15, 19):  # G, I (auto-fetched) & K..U stay unfilled white
            assert ws1.cell(row=r, column=c).fill.fill_type in (None, "none")
    wb1.close()

    # 2. Mode 2 (DATA_ENTRY): B-D sky (#EEF6FF), F/G/H/I mint (#ECFDF5), J & K-U unfilled white!
    xlsx_m2 = create_account_template_xlsx(
        tmp_path / "VTVL_Mau_NhapLieu_CD2.xlsx", format_rows=20, template_mode="DATA_ENTRY"
    )
    wb2 = load_workbook(xlsx_m2)
    ws2 = wb2["Mau_Chuan"]
    for r in (3, 10, 22):
        for c in (2, 3, 4):
            assert ws2.cell(row=r, column=c).fill.start_color.rgb.endswith("EEF6FF")
        for c in (6, 7, 8, 9):  # F, G, H, I
            assert ws2.cell(row=r, column=c).fill.start_color.rgb.endswith("ECFDF5")
            assert ws2.cell(row=r, column=c).number_format == "@"
        for c in (10, 11, 15, 19):  # J (not used in Mode 2) & K..U stay unfilled white
            assert ws2.cell(row=r, column=c).fill.fill_type in (None, "none")
    wb2.close()


