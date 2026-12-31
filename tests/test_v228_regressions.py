"""Regression tests for VTVL Auto Tool v2.2.8 fixes."""
import logging
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from openpyxl import Workbook

from src.admin_web_driver import (
    AdminWebDriver,
    select_kekhai_account,
    unit_name_match_score,
)
from src.account_models import WebAccountStatus, WebUserRow
from src.constants import REQUIRED_EXCEL_SHEETS
from src.models import Credentials, ExcelMetadata, RunConfig, UnitInput
from src.validator import inspect_excel_file
from src.web_driver import VTVLWebDriver


def _make_vtvl_wb(path: Path, col_c_values: list[str]) -> Path:
    wb = Workbook()
    ws0 = wb.active
    ws0.title = REQUIRED_EXCEL_SHEETS[0]
    ws0.cell(1, 1, "H")
    ws0.cell(2, 1, "STT")
    for idx, val in enumerate(col_c_values, start=3):
        ws0.cell(idx, 1, idx - 2)
        ws0.cell(idx, 3, val)
        ws0.cell(idx, 5, "01/10/2025 - 30/09/2026")
    for sh in REQUIRED_EXCEL_SHEETS[1:]:
        ws = wb.create_sheet(title=sh)
        if sh == "10. D2_PhuongAn":
            ws.cell(3, 1, 1)
            ws.cell(3, 2, "VTVL 1")
    wb.save(path)
    wb.close()
    return path


def test_admin_web_v12163_new_headers_and_mttq_matching():
    """Verify /nguoi-dung live v1.2.163 headers ('Họ tên', 'Cơ quan chủ quản') & MTTQ abbreviation matching."""
    drv = AdminWebDriver()
    headers = ["Họ tên", "Tên đăng nhập", "Cơ quan chủ quản", "Vai trò, phạm vi", "Trạng thái"]
    ths = MagicMock()
    ths.count.return_value = len(headers)
    ths.nth.side_effect = lambda i: MagicMock(inner_text=MagicMock(return_value=headers[i]))
    tbl = MagicMock()
    tbl.locator.return_value = ths

    col_map = drv._resolve_user_table_headers(tbl)
    assert col_map == {"full_name": 0, "username": 1, "organization": 2, "status": 4}

    # MTTQ abbreviation matching ('Ủy ban Mặt trận Tổ quốc Việt Nam xã Quảng Oai' vs 'Cơ quan Ủy ban MTTQ xã Quảng Oai')
    assert unit_name_match_score(
        "Ủy ban Mặt trận Tổ quốc Việt Nam xã Quảng Oai",
        "Cơ quan Ủy ban MTTQ xã Quảng Oai",
    ) == 2

    rows = [
        WebUserRow(
            full_name="Ủy ban MTTQ xã Quảng Oai - Xã Quảng Oai",
            username="kekhai_quangoai_mttq",
            organization="Ủy ban MTTQ xã Quảng Oai",
            status_raw="Đang hoạt động",
            status=WebAccountStatus.ACTIVE,
        ),
        WebUserRow(
            full_name="UBND xã Quảng Oai - Xã Quảng Oai",
            username="kekhai_quangoai_ubnd",
            organization="UBND xã Quảng Oai",
            status_raw="Đang hoạt động",
            status=WebAccountStatus.ACTIVE,
        ),
    ]
    st, uname, _ = select_kekhai_account("Ủy ban Mặt trận Tổ quốc Việt Nam xã Quảng Oai", "Xã Quảng Oai", rows)
    assert st == "FOUND"
    assert uname == "kekhai_quangoai_mttq"


def test_validator_allows_mttq_constituent_orgs_but_blocks_mixed_communes(tmp_path: Path):
    """MTTQ workbook with Đoàn TNCS, Hội LHPN, Hội Nông dân, Hội CCB, Công đoàn, Hội NCT passes;
    mixing 2 different communes STILL raises ValueError!
    """
    ok_file = _make_vtvl_wb(
        tmp_path / "3_TAI-LEN_Ha_Noi_MT-T01X09715.00_Uy_ban_Mat_tran_To_quoc_Viet_Nam_xa_Phuc_Tho.xlsx",
        [
            "MTTQ Việt Nam xã Phúc Thọ",
            "Đoàn TNCS Hồ Chí Minh xã Phúc Thọ",
            "Hội LHPN xã Phúc Thọ",
            "Hội Nông dân xã Phúc Thọ",
            "Công đoàn xã Phúc Thọ",
            "Hội Cựu chiến binh xã Phúc Thọ",
            "Hội Chữ thập đỏ xã Phúc Thọ",
            "Hội NCT xã Phúc Thọ",
            "Hội đồng Đội xã Phúc Thọ",
        ],
    )
    meta = inspect_excel_file(ok_file)
    assert "phúc thọ" in meta.unit_name.lower()

    bad_file = _make_vtvl_wb(
        tmp_path / "3_TAI-LEN_Ha_Noi_MT-T01X09715.00_Uy_ban_Mat_tran_To_quoc_Viet_Nam_xa_Phuc_Tho_MIXED.xlsx",
        [
            "MTTQ Việt Nam xã Phúc Thọ",
            "Hội LHPN xã Gia Lâm",
        ],
    )
    with pytest.raises(ValueError, match="trộn lẫn nhiều xã/phường"):
        inspect_excel_file(bad_file)


def test_web_driver_step10_recognizes_already_submitted_branch_even_when_pkg_btn_enabled():
    """On live portal (e.g. Thanh Liệt), 'Đóng gói & giao nộp' stays enabled while checkboxes are disabled
    and the blue banner shows 'Nhánh có 1 gói đã giao nộp, đang chờ cấp trên xử lý' -> MUST return packaged=True!
    """
    drv = VTVLWebDriver(RunConfig(), logging.getLogger("test_v228"))
    unit = UnitInput(
        folder_path="C:/dummy/DON_VI_059",
        folder_name="DON_VI_059",
        unit_code="QH-T01X00643.00",
        secretary_creds=Credentials("pheduyet_xa_mau", "Pass123!"),
        unit_creds=Credentials("kekhai_xa_mau_hdnd", "Pass456!"),
        excel_meta=ExcelMetadata(
            file_path="C:/dummy/DON_VI_059/HDND.xlsx",
            file_name="HDND.xlsx",
            sheet_names=[],
            unit_name="Hội đồng nhân dân phường Thanh Liệt",
            period_text="01/10/2025 - 30/09/2026",
        ),
    )

    drv.ensure_logged_in = MagicMock()
    drv._goto_route = MagicMock()
    drv._find_unit_tr_on_approval_queue = MagicMock(return_value=MagicMock(inner_text=MagicMock(return_value="QH-T01X00643.00")))
    drv._inspect_group_approval_counts = MagicMock(return_value=(12, 12, [], "Phường Thanh Liệt"))
    drv._find_first_visible = MagicMock(return_value=None)  # Not on /tra-lai-phe-duyet
    drv._select_all_approved_checkboxes_in_group = MagicMock(return_value=0)  # All checkboxes disabled

    fake_pkg_btn = MagicMock()
    fake_pkg_btn.count.return_value = 1
    fake_pkg_btn.is_visible.return_value = True
    fake_pkg_btn.is_disabled.return_value = False  # Still visually enabled on live portal!

    fake_card = MagicMock()
    fake_card.locator.return_value = MagicMock(first=fake_pkg_btn)
    fake_card.inner_text.return_value = (
        "Nhóm A · HĐND + UBND xã Trạng thái: Chờ phê duyệt "
        "Nhánh có 1 gói đã giao nộp, đang chờ cấp trên xử lý Hủy giao nộp"
    )
    drv._find_group_card_and_table = MagicMock(return_value=(fake_card, MagicMock()))

    fake_page = MagicMock()
    fake_page.locator.return_value = MagicMock(first=MagicMock(count=MagicMock(return_value=0)))
    drv._page = fake_page

    res = drv.step10_check_and_package(unit)
    assert res["packaged"] is True
    assert "đã được đóng gói" in res["status_package"].lower()
