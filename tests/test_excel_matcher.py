"""Tests for unordered declaration .xlsx auto-matcher & DU_LIEU materializer."""
from pathlib import Path

from openpyxl import Workbook, load_workbook

from src.account_excel_store import create_account_template_xlsx
from src.constants import FILE_UNIT_INFO_DEFAULT
from src.excel_matcher import (
    export_match_report_xlsx,
    materialize_du_lieu,
    reconcile_accounts_with_excels,
)


def _touch_dummy_xlsx(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.save(path)
    wb.close()


def test_reconcile_and_materialize_all_cases(tmp_path: Path):
    acc_xlsx = create_account_template_xlsx(tmp_path / "tai_khoan.xlsx", format_rows=10)
    wb = load_workbook(acc_xlsx)
    ws = wb["Mau_Chuan"]
    # Row 3: MATCHED (uses suffixed Bot_Applied_Password '!' & BT_Bot_Applied_Password '&')
    ws.cell(row=3, column=2, value="Xã Mẫu A")
    ws.cell(row=3, column=3, value="Trung tâm Dịch vụ Tổng hợp")
    ws.cell(row=3, column=4, value="CP-T01X00001.00.U003")
    ws.cell(row=3, column=6, value="kekhai_xamaua_ttdvth")
    ws.cell(row=3, column=7, value="MatKhauMau@2026#!")
    ws.cell(row=3, column=8, value="pheduyet_xamaua")
    ws.cell(row=3, column=9, value="MatKhauMau@2026#&")
    ws.cell(row=3, column=10, value="MatKhauMau@2026#")
    ws.cell(row=3, column=12, value="MatKhauMau@2026#!")
    ws.cell(row=3, column=16, value="MatKhauMau@2026#&")
    # Row 4: MISSING_EXCEL
    ws.cell(row=4, column=2, value="Xã Mẫu A")
    ws.cell(row=4, column=3, value="Trường TH Mẫu A")
    ws.cell(row=4, column=4, value="CP-T01X00001.00.U004")
    ws.cell(row=4, column=6, value="kekhai_xamaua_th")
    ws.cell(row=4, column=7, value="MatKhauMau@2026#")
    ws.cell(row=4, column=8, value="pheduyet_xamaua")
    ws.cell(row=4, column=9, value="MatKhauMau@2026#&")
    # Row 5: DUPLICATE_EXCEL
    ws.cell(row=5, column=2, value="Xã Mẫu A")
    ws.cell(row=5, column=3, value="Trường MN Mẫu A")
    ws.cell(row=5, column=4, value="CP-T01X00001.00.U005")
    ws.cell(row=5, column=6, value="kekhai_xamaua_mn")
    ws.cell(row=5, column=7, value="MatKhauMau@2026#")
    ws.cell(row=5, column=8, value="pheduyet_xamaua")
    ws.cell(row=5, column=9, value="MatKhauMau@2026#&")
    # Row 6: MISSING_DOC_CODE
    ws.cell(row=6, column=2, value="Xã Mẫu A")
    ws.cell(row=6, column=3, value="Đơn vị chưa có mã")
    ws.cell(row=6, column=6, value="kekhai_xamaua_x")
    ws.cell(row=6, column=7, value="MatKhauMau@2026#")
    # Row 7: MISSING_CREDENTIALS (no password)
    ws.cell(row=7, column=2, value="Xã Mẫu A")
    ws.cell(row=7, column=3, value="Đơn vị thiếu MK")
    ws.cell(row=7, column=4, value="CP-T01X00001.00.U007")
    ws.cell(row=7, column=6, value="kekhai_xamaua_y")
    wb.save(acc_xlsx)
    wb.close()

    # Create unordered source folder with subfolders + temp lock + backup + duplicates + extra + no-code
    src_dir = tmp_path / "KHO_EXCEL"
    _touch_dummy_xlsx(src_dir / "nested" / "Mau_CP-T01X00001.00.U003_TTDVTH.xlsx")
    _touch_dummy_xlsx(src_dir / "sub1" / "Mau_CP-T01X00001.00.U005_v1.xlsx")
    _touch_dummy_xlsx(src_dir / "sub2" / "Mau_CP-T01X00001.00.U005_v2.xlsx")
    _touch_dummy_xlsx(src_dir / "Mau_CP-T01X00001.00.U007_ThieuMK.xlsx")
    _touch_dummy_xlsx(src_dir / "Mau_CP-T01X99999.00.U099_Du.xlsx")
    _touch_dummy_xlsx(src_dir / "khong_co_ma_don_vi.xlsx")
    # Ignored junk files (MUST NOT trigger duplicate or extra!)
    _touch_dummy_xlsx(src_dir / "~$Mau_CP-T01X00001.00.U003_TTDVTH.xlsx")
    _touch_dummy_xlsx(src_dir / "tai_khoan_backup_20261230_120000.xlsx")
    _touch_dummy_xlsx(src_dir / "ket_qua.xlsx")

    report = reconcile_accounts_with_excels(acc_xlsx, src_dir, use_secretary=True)
    assert len(report.matched) == 1
    assert report.matched[0].doc_code == "CP-T01X00001.00.U003"
    assert len(report.missing_excel) == 1
    assert len(report.duplicate_excel) == 1
    assert len(report.missing_doc_code) == 1
    assert len(report.missing_credentials) == 1
    assert report.missing_credentials[0].excel_files  # matched file recorded even while waiting for pwd!
    assert len(report.extra_excel) == 1
    assert len(report.no_code_excel) == 1

    # Materialize DU_LIEU (3 lines with secretary)
    du_lieu = tmp_path / "DU_LIEU"
    folders = materialize_du_lieu(report, du_lieu)
    assert len(folders) == 1
    txt = (folders[0] / FILE_UNIT_INFO_DEFAULT).read_text(encoding="utf-8").splitlines()
    assert txt == [
        "pheduyet_xamaua | MatKhauMau@2026#&",
        "kekhai_xamaua_ttdvth | MatKhauMau@2026#!",
        "CP-T01X00001.00.U003",
    ]
    assert len(list(folders[0].glob("*.xlsx"))) == 1

    # Re-running materialize_du_lieu MUST be idempotent (still 1 folder, no duplicate!)
    folders2 = materialize_du_lieu(report, du_lieu)
    assert folders2 == folders
    assert len([p for p in du_lieu.iterdir() if p.is_dir()]) == 1

    # Test 3-tier 4-line materialization with Upper Secretary line (and reject missing upper line)
    import pytest

    du_lieu_3 = tmp_path / "DU_LIEU_3CAP"
    with pytest.raises(ValueError, match="Bí thư Cấp trên"):
        materialize_du_lieu(report, du_lieu_3, hierarchy_levels=3, upper_secretary_line="")

    f3 = materialize_du_lieu(
        report,
        du_lieu_3,
        hierarchy_levels=3,
        upper_secretary_line="pheduyet_tinh_mau | MatKhauTinh@2026",
    )
    txt3 = (f3[0] / FILE_UNIT_INFO_DEFAULT).read_text(encoding="utf-8").splitlines()
    assert txt3 == [
        "pheduyet_tinh_mau | MatKhauTinh@2026",
        "pheduyet_xamaua | MatKhauMau@2026#&",
        "kekhai_xamaua_ttdvth | MatKhauMau@2026#!",
        "CP-T01X00001.00.U003",
    ]

    out_rep = export_match_report_xlsx(report, tmp_path / "doi_soat_ghep_file.xlsx")
    assert out_rep.exists()


def test_run_config_data_entry_input_source_roundtrip():
    from src.models import RunConfig

    cfg_def = RunConfig.from_dict({})
    assert cfg_def.data_entry_input_source == "FOLDER"

    cfg_xl = RunConfig.from_dict({"data_entry_input_source": "excel"})
    assert cfg_xl.data_entry_input_source == "EXCEL"
    assert RunConfig.from_dict(cfg_xl.to_dict()).data_entry_input_source == "EXCEL"

    cfg_bad = RunConfig.from_dict({"data_entry_input_source": "unknown"})
    assert cfg_bad.data_entry_input_source == "FOLDER"
