"""Unit tests for strict pre-flight and Step 1 input/Excel validator."""
from pathlib import Path
import openpyxl
import pytest

from src.constants import REQUIRED_EXCEL_SHEETS
from src.validator import (
    parse_credentials_file,
    parse_merged_info_file,
    parse_unit_code_file,
    periods_match,
    validate_all_folders,
    validate_unit_folder,
)


def create_valid_workbook(
    path: Path,
    unit_name: str = "Trung tâm Dịch vụ Tổng hợp",
    period: str = "01/10/2025–30/09/2026",
    include_optional: bool = True,
    missing_sheet: str | None = None,
) -> None:
    wb = openpyxl.Workbook()
    # remove default sheet
    wb.remove(wb.active)

    if include_optional:
        ws_hd = wb.create_sheet("HUONG_DAN")
        ws_hd["A1"] = "Bộ biểu VTVL v2"
        ws_dm = wb.create_sheet("DM")
        ws_dm.sheet_state = "hidden"
        ws_dm["A1"] = "Có định mức"

    for sname in REQUIRED_EXCEL_SHEETS:
        if sname == missing_sheet:
            continue
        ws = wb.create_sheet(sname)
        ws["A1"] = sname
        ws["A2"] = "Header A"
        if sname == "1. A1_NhiemVu":
            ws["A3"] = "ND.DVTH.KN.a"
            ws["B3"] = "Nhiệm vụ 1"
            ws["C3"] = unit_name
            ws["D3"] = "TT 60/2025"
            ws["E3"] = period
            ws["F3"] = "Tiếp tục thực hiện"
            ws["G3"] = "Nguồn 1"
        elif sname == "10. D2_PhuongAn":
            ws["A3"] = "TAM-DVTH-01"
            ws["B3"] = 2027
            ws["C3"] = 3
        else:
            ws["A3"] = "ROW1"

    wb.save(path)


def create_unit_folder(
    root: Path,
    folder_name: str,
    unit_code: str = "CP-T01X09952.00.U003",
    bi_thu: str = "bt_quangminh | MatKhauBT123",
    nhap_lieu: str = "dv_ttdvth | MatKhauDV123",
    excel_name: str = "HoSo_CP-T01X09952.00.U003.xlsx",
    unit_name: str = "Trung tâm Dịch vụ Tổng hợp",
    period: str = "01/10/2025–30/09/2026",
    include_optional: bool = True,
    missing_sheet: str | None = None,
    txt_name: str | None = "thong_tin.txt",
    bi_thu_cap_tren: str | None = None,
) -> Path:
    d = root / folder_name
    d.mkdir(parents=True, exist_ok=True)
    if txt_name is not None:
        lines = [ln for ln in (bi_thu_cap_tren, bi_thu, nhap_lieu, unit_code) if ln is not None]
        (d / txt_name).write_text("\n".join(lines) + "\n", encoding="utf-8")
    if excel_name is not None:
        create_valid_workbook(
            d / excel_name,
            unit_name=unit_name,
            period=period,
            include_optional=include_optional,
            missing_sheet=missing_sheet,
        )
    return d


def test_valid_folder_matches_sample_format(tmp_path: Path):
    folder = create_unit_folder(tmp_path, "DON_VI_001")
    u = validate_unit_folder(folder, expected_period="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")
    assert u.unit_code == "CP-T01X09952.00.U003"
    assert u.secretary_creds.username == "bt_quangminh"
    assert u.secretary_creds.password == "MatKhauBT123"
    assert u.unit_creds.username == "dv_ttdvth"
    assert u.excel_meta.unit_name == "Trung tâm Dịch vụ Tổng hợp"
    assert periods_match(u.excel_meta.period_text, "Kỳ cập nhật kê khai 01/10/2025 - 30/09/2026")


def test_optional_sheets_not_required(tmp_path: Path):
    folder = create_unit_folder(tmp_path, "DON_VI_002", include_optional=False)
    u = validate_unit_folder(folder)
    assert u.unit_code == "CP-T01X09952.00.U003"


def test_fails_if_missing_required_sheet(tmp_path: Path):
    folder = create_unit_folder(tmp_path, "DON_VI_BAD_SHEET", missing_sheet="DU_BAO_5_NAM")
    with pytest.raises(ValueError, match="DU_BAO_5_NAM"):
        validate_unit_folder(folder)


def test_fails_if_zero_or_multiple_xlsx(tmp_path: Path):
    f0 = create_unit_folder(tmp_path, "DON_VI_ZERO", excel_name=None)
    with pytest.raises(ValueError, match="Không tìm thấy file Excel"):
        validate_unit_folder(f0)

    f2 = create_unit_folder(tmp_path, "DON_VI_TWO")
    create_valid_workbook(f2 / "extra_file.xlsx")
    with pytest.raises(ValueError, match="2 file .xlsx"):
        validate_unit_folder(f2)


def test_fails_if_excel_lock_file_present(tmp_path: Path):
    folder = create_unit_folder(tmp_path, "DON_VI_LOCK")
    (folder / "~$HoSo_CP-T01X09952.00.U003.xlsx").write_bytes(b"lock")
    with pytest.raises(ValueError, match="tệp khóa tạm Excel"):
        validate_unit_folder(folder)


def test_fails_if_filename_code_mismatches_ma_don_vi(tmp_path: Path):
    folder = create_unit_folder(
        tmp_path,
        "DON_VI_MISMATCH",
        unit_code="CP-T01X09952.00.U003",
        excel_name="HoSo_CP-T01X09952.00.U999.xlsx",
    )
    with pytest.raises(ValueError, match="không khớp với mã đơn vị"):
        validate_unit_folder(folder)


def test_fails_if_zero_or_multiple_txt_or_wrong_line_count(tmp_path: Path):
    f0 = create_unit_folder(tmp_path, "DON_VI_NO_TXT", txt_name=None)
    with pytest.raises(ValueError, match="Không tìm thấy file .txt"):
        validate_unit_folder(f0)

    f2 = create_unit_folder(tmp_path, "DON_VI_TWO_TXT")
    (f2 / "extra.txt").write_text("a | b\nc | d\nCODE\n", encoding="utf-8")
    with pytest.raises(ValueError, match="2 file .txt"):
        validate_unit_folder(f2)

    bad_lines = tmp_path / "bad_merged.txt"
    bad_lines.write_text("bt | 123\ndv | 456\n", encoding="utf-8")
    with pytest.raises(ValueError, match="ĐÚNG 3 dòng"):
        parse_merged_info_file(bad_lines)


def test_party_unit_code_with_vietnamese_d_matches(tmp_path: Path):
    folder = create_unit_folder(
        tmp_path,
        "DON_VI_DANG",
        unit_code="Đ-T01X09952.00",
        excel_name="Ha_Noi_Đ-T01X09952.00_Dang_uy.xlsx",
        unit_name="Đảng ủy xã Phú Cát",
    )
    u = validate_unit_folder(folder)
    assert u.unit_code == "Đ-T01X09952.00"


def test_fails_if_credentials_malformed(tmp_path: Path):
    f = tmp_path / "tkmk.txt"
    f.write_text("only_username_no_pipe", encoding="utf-8")
    with pytest.raises(ValueError, match="thiếu dấu"):
        parse_credentials_file(f, "test")

    f2 = tmp_path / "ma.txt"
    f2.write_text("CODE1\nCODE2\n", encoding="utf-8")
    with pytest.raises(ValueError, match="duy nhất 1 dòng"):
        parse_unit_code_file(f2)


def test_fails_if_period_mismatch(tmp_path: Path):
    folder = create_unit_folder(tmp_path, "DON_VI_PERIOD", period="01/01/2024-31/12/2024")
    with pytest.raises(ValueError, match="không khớp với Kỳ đợt"):
        validate_unit_folder(folder, expected_period="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")


def test_validate_all_folders_detects_duplicate_unit_codes(tmp_path: Path):
    create_unit_folder(tmp_path, "DON_VI_001", unit_code="CP-T01X09952.00.U003")
    create_unit_folder(tmp_path, "DON_VI_002", unit_code="CP-T01X09952.00.U003")
    valid, issues = validate_all_folders(str(tmp_path))
    assert len(valid) == 1
    assert len(issues) == 1
    assert "Trùng mã đơn vị" in issues[0].message


def test_unit_names_match_tone_abbrevs_locality_and_ascii_fallback():
    from src.validator import unit_names_match

    # Old vs new Vietnamese tone placement
    assert unit_names_match(
        "Trung tâm Văn hoá, Thông tin và Thể thao",
        "Trung tâm Văn hóa, Thông tin và Thể thao CP-T01X09562.00.U004 V120",
    )
    # School abbreviations
    assert unit_names_match("Trường MN Chu Văn An", "Trường Mầm non Chu Văn An CP-T01X00643.00.U011")
    assert unit_names_match("Trường THCS Cổ Đô 2", "Trường Trung học cơ sở Cổ Đô 2 CP-T01X09634.00.U007")
    assert unit_names_match("Trường TH Đan Phượng", "Trường Tiểu học Đan Phượng CP-T01X09784.00.U001")
    # Sub-unit / ward suffix in Excel vs generic unit name on Web row
    assert unit_names_match("Trạm Y tế phường Tây Mỗ - Ban Giám đốc", "Trạm Y tế CP-T01X00634.00.U008 V120")
    assert unit_names_match(
        "Trung tâm Văn hóa, Thông tin và Thể thao phường Kiến Hưng",
        "Trung tâm Văn hóa, Thông tin và Thể thao CP-T01X09552.00.U004 V120",
    )
    # ASCII filename fallback vs Vietnamese UI
    assert unit_names_match("Trung tam Dich vu Tong hop", "Trung tâm Dịch vụ Tổng hợp CP-T01X09784.00.U006")

    # Negative safety checks: genuinely different units MUST NOT match
    assert not unit_names_match("Trường Tiểu học Đan Phượng", "Trường Tiểu học Phú Cát CP-T01X09952.00.U001")
    assert not unit_names_match("Trạm Y tế phường Tây Mỗ", "Trường Mầm non Sao Khuê CP-T01X10183.00.U003")
    assert not unit_names_match("Trường Mầm non Sao Khuê", "Trường Mầm non Phú Xuyên")
    # Same agency type in two DIFFERENT communes/wards MUST NOT match!
    assert not unit_names_match("Hội đồng nhân dân xã Gia Lâm", "Hội đồng nhân dân xã Bình Minh")
    assert not unit_names_match("Hoi dong nhan dan xa Gia Lam", "Hội đồng nhân dân xã Bình Minh QH-T01X00566.00")
    assert not unit_names_match("Trạm Y tế phường Tây Mỗ", "Trạm Y tế phường Phú Lương")
    # ASCII filename locality vs Unicode Web locality (same commune) MUST match!
    assert unit_names_match("Hoi dong nhan dan xa Gia Lam", "Hội đồng nhân dân xã Gia Lâm QH-T01X00565.00 V120")


def test_excel_col_c_same_unit_variants_and_empty_col_c_fallback(tmp_path: Path):
    # Case 1: Same unit with sub-department suffix in col C -> accepted, picks shortest clean anchor
    f_var = create_unit_folder(
        tmp_path,
        "DON_VI_VAR",
        unit_code="CP-T01X00634.00.U008",
        excel_name="Ha_Noi_CP-T01X00634.00.U008_Tram_Y_te.xlsx",
        unit_name="Trạm Y tế phường Tây Mỗ - Ban Giám đốc",
    )
    xlsx_var = f_var / "Ha_Noi_CP-T01X00634.00.U008_Tram_Y_te.xlsx"
    wb = openpyxl.load_workbook(xlsx_var)
    wb["1. A1_NhiemVu"].append(["NV02", "Nhiệm vụ 2", "Trạm Y tế phường Tây Mỗ", "QĐ 2", "01/10/2025–30/09/2026"])
    wb.save(xlsx_var)
    wb.close()
    u_var = validate_unit_folder(f_var)
    assert u_var.excel_meta.unit_name == "Trạm Y tế phường Tây Mỗ"

    # Case 2: Two genuinely DIFFERENT units in col C -> STILL rejected!
    f_diff = create_unit_folder(
        tmp_path,
        "DON_VI_DIFF",
        unit_code="CP-T01X00634.00.U009",
        excel_name="Ha_Noi_CP-T01X00634.00.U009_Tram_Y_te.xlsx",
        unit_name="Trạm Y tế phường Tây Mỗ",
    )
    xlsx_diff = f_diff / "Ha_Noi_CP-T01X00634.00.U009_Tram_Y_te.xlsx"
    wb2 = openpyxl.load_workbook(xlsx_diff)
    wb2["1. A1_NhiemVu"].append(["NV02", "Nhiệm vụ 2", "Trường Mầm non Sao Khuê", "QĐ 2", "01/10/2025–30/09/2026"])
    wb2.save(xlsx_diff)
    wb2.close()
    with pytest.raises(ValueError, match="nhiều tên đơn vị khác nhau"):
        validate_unit_folder(f_diff)

    # Case 3: Empty col C -> falls back to unit name extracted from filename
    f_empty = create_unit_folder(
        tmp_path,
        "DON_VI_EMPTY_C",
        unit_code="CP-T01X09784.00.U006",
        excel_name="Ha_Noi_CP-T01X09784.00.U006_Trung_tam_Dich_vu_Tong_hop.xlsx",
        unit_name="",
    )
    u_empty = validate_unit_folder(f_empty)
    assert u_empty.excel_meta.unit_name == "Trung tam Dich vu Tong hop"


def test_three_tier_mode_requires_4_lines_and_rejects_3_lines(tmp_path: Path):
    from src.validator import extract_commune_code_prefix
    from src.web_driver import VTVLWebDriver

    folder = create_unit_folder(
        tmp_path,
        "DON_VI_3CAP",
        unit_code="QH-T01X00598.00",
        bi_thu="pheduyet_xa_thuongcat | MatKhauXa123",
        nhap_lieu="kekhai_xa_thuongcat | MatKhauDV123",
        excel_name="Ha_Noi_QH-T01X00598.00_Hoi_dong_nhan_dan_phuong_Thuong_Cat.xlsx",
        unit_name="Hội đồng nhân dân phường Thượng Cát",
    )
    txt_file = folder / "thong_tin.txt"

    # 3-line file MUST pass in 2-tier mode and be REJECTED in 3-tier mode!
    u2 = validate_unit_folder(folder, hierarchy_levels=2)
    assert u2.upper_secretary_creds is None
    assert u2.secretary_creds.username == "pheduyet_xa_thuongcat"
    assert u2.unit_creds.username == "kekhai_xa_thuongcat"
    with pytest.raises(ValueError, match="ĐÚNG 4 dòng"):
        validate_unit_folder(folder, hierarchy_levels=3)

    # Rewrite to 4 lines (Upper BT | MK, Lower BT | MK, Unit | MK, Code)
    txt_file.write_text(
        "pheduyet_tinh_hanoi | MatKhauTinh123\n"
        "pheduyet_xa_thuongcat | MatKhauXa123\n"
        "kekhai_xa_thuongcat | MatKhauDV123\n"
        "QH-T01X00598.00\n",
        encoding="utf-8",
    )
    # 4-line file MUST be REJECTED in 2-tier mode and PASS in 3-tier mode!
    with pytest.raises(ValueError, match="ĐÚNG 3 dòng"):
        validate_unit_folder(folder, hierarchy_levels=2)

    u3 = validate_unit_folder(folder, hierarchy_levels=3)
    assert u3.upper_secretary_creds is not None
    assert u3.upper_secretary_creds.username == "pheduyet_tinh_hanoi"
    assert u3.upper_secretary_creds.password == "MatKhauTinh123"
    assert u3.secretary_creds.username == "pheduyet_xa_thuongcat"
    assert u3.unit_creds.username == "kekhai_xa_thuongcat"
    assert u3.unit_code == "QH-T01X00598.00"

    # Commune code prefix extraction + Upper Secretary row matcher unit tests
    assert extract_commune_code_prefix("CP-T01X09568.00.U009") == "T01X09568"
    assert extract_commune_code_prefix("QH-T01X00598.00") == "T01X00598"
    assert extract_commune_code_prefix("Đ-T01X00562.00") == "T01X00562"

    drv = object.__new__(VTVLWebDriver)
    assert drv._upper_row_matches_commune("Gói phường Thượng Cát · Nhóm UBND/HĐND · V4", u3)
    assert drv._upper_row_matches_commune("Gói T01X00598 · Nhóm A · 12 hồ sơ", u3)
    assert not drv._upper_row_matches_commune("Gói phường Thượng Cát · Nhóm Đảng/MTTQ · V2", u3)
    assert not drv._upper_row_matches_commune("Gói xã Gia Lâm · Nhóm UBND/HĐND · V4", u3)

    # Disambiguate when two commune packages exist without 'Nhóm' label
    raw_pair = [
        ("Thành phố Hà Nội - Ủy ban nhân dân phường Thượng Cát · GOI-AAA · 10 hồ sơ", "loc_ubnd"),
        ("Thành phố Hà Nội - Đảng ủy phường Thượng Cát · GOI-BBB · 2 hồ sơ", "loc_dang"),
    ]
    narrowed = drv._narrow_upper_matches_by_group(raw_pair, u3)
    assert len(narrowed) == 1 and narrowed[0][1] == "loc_ubnd"


def test_hdnd_subboards_and_generic_template_col_c(tmp_path: Path):
    # Case 1: HĐND main agency + internal sub-boards without ward suffix -> accepted, keeps main Vietnamese name
    f_sub = create_unit_folder(
        tmp_path,
        "DON_VI_HDND_SUB",
        unit_code="QH-T01X00598.00",
        excel_name="3_TAI-LEN_Ha_Noi_QH-T01X00598.00_Hoi_dong_nhan_dan_phuong_Thuong_Cat.xlsx",
        unit_name="Hội đồng nhân dân phường Thượng Cát",
    )
    x_sub = f_sub / "3_TAI-LEN_Ha_Noi_QH-T01X00598.00_Hoi_dong_nhan_dan_phuong_Thuong_Cat.xlsx"
    wb = openpyxl.load_workbook(x_sub)
    wb["1. A1_NhiemVu"].append(["NV02", "NV 2", "Ban Kinh tế - Ngân sách", "QĐ 2", "01/10/2025–30/09/2026"])
    wb["1. A1_NhiemVu"].append(["NV03", "NV 3", "Ban Văn hóa - Xã hội", "QĐ 3", "01/10/2025–30/09/2026"])
    wb["1. A1_NhiemVu"].append(["NV04", "NV 4", "Ban Văn hóa - Xã hội HĐND phường Thượng Cát", "QĐ 4", "01/10/2025–30/09/2026"])
    wb["1. A1_NhiemVu"].append(["NV05", "NV 5", "Thường trực HĐND phường Thượng Cát", "QĐ 5", "01/10/2025–30/09/2026"])
    wb.save(x_sub)
    wb.close()
    u_sub = validate_unit_folder(f_sub)
    assert u_sub.excel_meta.unit_name == "Hội đồng nhân dân phường Thượng Cát"

    # Case 2: Generic city-wide template names only -> falls back to exact locality name from filename!
    f_gen = create_unit_folder(
        tmp_path,
        "DON_VI_HDND_GEN",
        unit_code="QH-T01X00565.00",
        excel_name="3_TAI-LEN_Ha_Noi_QH-T01X00565.00_Hoi_dong_nhan_dan_xa_Gia_Lam.xlsx",
        unit_name="HĐND cấp xã (các xã, phường TP Hà Nội)",
    )
    x_gen = f_gen / "3_TAI-LEN_Ha_Noi_QH-T01X00565.00_Hoi_dong_nhan_dan_xa_Gia_Lam.xlsx"
    wb2 = openpyxl.load_workbook(x_gen)
    wb2["1. A1_NhiemVu"].append(["NV02", "NV 2", "Thường trực HĐND cấp xã", "QĐ 2", "01/10/2025–30/09/2026"])
    wb2["1. A1_NhiemVu"].append(["NV03", "NV 3", "Ban Kinh tế - Ngân sách HĐND cấp xã", "QĐ 3", "01/10/2025–30/09/2026"])
    wb2["1. A1_NhiemVu"].append(["NV04", "NV 4", "Văn phòng HĐND-UBND xã", "QĐ 4", "01/10/2025–30/09/2026"])
    wb2.save(x_gen)
    wb2.close()
    u_gen = validate_unit_folder(f_gen)
    assert u_gen.excel_meta.unit_name == "Hoi dong nhan dan xa Gia Lam"

    # Case 3: Negative safety — genuinely mixing two different communes MUST still be rejected!
    f_mix = create_unit_folder(
        tmp_path,
        "DON_VI_HDND_MIX",
        unit_code="QH-T01X00566.00",
        excel_name="3_TAI-LEN_Ha_Noi_QH-T01X00566.00_Hoi_dong_nhan_dan_xa_Gia_Lam.xlsx",
        unit_name="Hội đồng nhân dân xã Gia Lâm",
    )
    x_mix = f_mix / "3_TAI-LEN_Ha_Noi_QH-T01X00566.00_Hoi_dong_nhan_dan_xa_Gia_Lam.xlsx"
    wb3 = openpyxl.load_workbook(x_mix)
    wb3["1. A1_NhiemVu"].append(["NV02", "NV 2", "Hội đồng nhân dân xã Bình Minh", "QĐ 2", "01/10/2025–30/09/2026"])
    wb3.save(x_mix)
    wb3.close()
    with pytest.raises(ValueError, match="nhiều tên đơn vị khác nhau"):
        validate_unit_folder(f_mix)


def test_exact_unit_code_parent_vs_child_and_web_desktop_matching():
    """Regression test: parent code 'QH-T01X00562.00' MUST NOT match child 'QH-T01X00562.00.U001',
    and unit_names_match MUST match noisy Web table rows and full Desktop Dashboard texts!
    """
    from src.validator import contains_exact_unit_code, unit_names_match

    # Exact unit code boundary checks
    assert not contains_exact_unit_code("Ban Kinh tế - Ngân sách QH-T01X00562.00.U001 - Chưa tạo", "QH-T01X00562.00")
    assert not contains_exact_unit_code("Ban Văn hóa - Xã hội QH-T01X00562.00.U002 - Chưa tạo", "QH-T01X00562.00")
    assert not contains_exact_unit_code("Phòng Kinh tế CP-T01X00562.00.M002 - Chưa tạo", "CP-T01X00562.00")
    assert contains_exact_unit_code("Hội đồng nhân dân xã Thuận An QH-T01X00562.00 V146 Đã phê duyệt Xem hồ sơ", "QH-T01X00562.00")
    assert contains_exact_unit_code("Đảng ủy xã Thuận An Đ-T01X00562.00 V182 Đã phê duyệt", "Đ-T01X00562.00")
    assert not contains_exact_unit_code("Ban Xây dựng Đảng Đ-T01X00562.00.U002 Chưa tạo", "Đ-T01X00562.00")
    assert contains_exact_unit_code("GN-2025-02-QH-T01X00562.00-V146", "QH-T01X00562.00")

    # Noisy Web table row with code + version + status + action button
    web_row = "Hội đồng nhân dân xã Thuận An QH-T01X00562.00 V146 Đã phê duyệt Xem hồ sơ"
    assert unit_names_match("HĐND xã Thuận An", web_row)
    assert unit_names_match("Hoi dong nhan dan xa Thuan An", web_row)
    assert not unit_names_match("HĐND xã Gia Lâm", web_row)

    # Full noisy Desktop App Dashboard text
    desktop_text = (
        "Trang làm việc Chào đồng chí Hội đồng nhân dân xã Thuận An "
        "Hội đồng nhân dân xã Thuận An · Kỳ cập nhật dữ liệu đã kê khai 01/10/2025 - 30/9/2026 "
        "Nhiệm vụ 27 Hồ sơ của tôi Hội đồng nhân dân xã Thuận An Đã gửi cấp trên"
    )
    assert unit_names_match("HĐND xã Thuận An", desktop_text)
    assert unit_names_match("Hoi dong nhan dan xa Thuan An", desktop_text)
    assert not unit_names_match("HĐND xã Gia Lâm", desktop_text)

    # Real 13-checkbox labels from 'Trả gói con xuống cấp dưới' modal (contains middle dot '·' & 'GOI-...')
    modal_labels = [
        "Thành phố Hà Nội - Trường Tiểu học Dương Đức Hiền · GOI-20261120-396EF471 V6 · 1 hồ sơ",
        "Thành phố Hà Nội - Hội đồng nhân dân xã Thuận An · GOI-20261119-5A652707 V4 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Mầm non Thuận An · GOI-20261120-615F8DA4 V6 · 1 hồ sơ",
        "Thành phố Hà Nội - Ủy ban nhân dân xã Thuận An · GOI-20261119-7F70C866 V4 · 1 hồ sơ",
        "Thành phố Hà Nội - Trạm Y tế · GOI-20261119-900CC341 V3 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Mầm non Ánh Dương · GOI-20261120-90FFB081 V3 · 1 hồ sơ",
        "Thành phố Hà Nội - Trung tâm Dịch vụ Tổng hợp · GOI-20261119-B86FF956 V2 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Trung học cơ sở Cao Bá Quát · GOI-20261119-D351E46F V3 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Tiểu học Cao Bá Quát · GOI-20261119-D8E342A7 V4 · 1 hồ sơ",
        "Thành phố Hà Nội - Ban Quản lý Dự án đầu tư - Hạ tầng · GOI-20261119-DAD2EDD0 V2 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Tiểu học Thuận An · GOI-20261119-EF0B5619 V4 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Trung học cơ sở Thuận An · GOI-20261119-F0A93C00 V3 · 1 hồ sơ",
        "Thành phố Hà Nội - Trường Mầm non Ánh Sao · GOI-20261120-F556BB69 V7 · 1 hồ sơ",
    ]
    hdnd_hits = [lbl for lbl in modal_labels if unit_names_match("HĐND xã Thuận An", lbl)]
    assert hdnd_hits == ["Thành phố Hà Nội - Hội đồng nhân dân xã Thuận An · GOI-20261119-5A652707 V4 · 1 hồ sơ"]
    hdnd_ascii_hits = [lbl for lbl in modal_labels if unit_names_match("Hoi dong nhan dan xa Thuan An", lbl)]
    assert hdnd_ascii_hits == ["Thành phố Hà Nội - Hội đồng nhân dân xã Thuận An · GOI-20261119-5A652707 V4 · 1 hồ sơ"]
    tyt_hits = [lbl for lbl in modal_labels if unit_names_match("Trạm Y tế xã Thuận An", lbl)]
    assert tyt_hits == ["Thành phố Hà Nội - Trạm Y tế · GOI-20261119-900CC341 V3 · 1 hồ sơ"]



