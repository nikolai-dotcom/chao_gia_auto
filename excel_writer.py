# -*- coding: utf-8 -*-
import datetime
import io
import json
import os
import subprocess
import tempfile
from typing import List, Optional
import openpyxl


def _is_formula(val) -> bool:
    return isinstance(val, str) and val.startswith("=")


def _parse_date(date_str: Optional[str]):
    if not date_str:
        return None
    s = str(date_str).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return s


def fill_quotation_workbook(
    template_bytes: bytes,
    general_info: dict,
    suppliers: List[dict],
    items: List[dict],
    estimate_companies: List[str],
    vat_rate: float = 8.0,
) -> bytes:
    """
    Điền dữ liệu vào đúng 3 sheet ("Sheet1", "Bảng kê sản phẩm", "Biên bản đánh giá")
    của file mẫu Excel, bảo toàn toàn bộ công thức liên kết trên các sheet còn lại.
    """
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes), data_only=False)

    # ==========================================
    # 1. SHEET1
    # ==========================================
    ws1 = wb["Sheet1"]
    winner = suppliers[0] if suppliers else {}

    for r in range(1, ws1.max_row + 1):
        a_val = str(ws1.cell(r, 1).value or "").strip()
        if a_val.startswith("Số HĐ"):
            if general_info.get("so_hd") and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = general_info["so_hd"]
            if general_info.get("so_thu_moi_goc") and not _is_formula(ws1.cell(r, 4).value):
                ws1.cell(r, 4).value = general_info["so_thu_moi_goc"]
            if winner.get("ten_cong_ty") and not _is_formula(ws1.cell(r, 6).value):
                ws1.cell(r, 6).value = winner["ten_cong_ty"]
            if general_info.get("cndt") and not _is_formula(ws1.cell(r, 8).value):
                ws1.cell(r, 8).value = general_info["cndt"]
        elif a_val == "Tên đơn hàng":
            if general_info.get("ten_don_hang") and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = general_info["ten_don_hang"]
        elif a_val == "Số hiệu đơn hàng":
            if general_info.get("so_hieu_don_hang") and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = general_info["so_hieu_don_hang"]
        elif a_val == "Số đăng ký":
            if general_info.get("so_dang_ky") and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = general_info["so_dang_ky"]
        elif a_val == "Ngày Thư mời":
            d = _parse_date(general_info.get("ngay_thu_moi"))
            if d and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = d
                if isinstance(d, datetime.date):
                    ws1.cell(r, 2).number_format = "dd/mm/yyyy"
        elif a_val == "Giá trúng thầu bằng chữ":
            if winner.get("gia_bang_chu") and not _is_formula(ws1.cell(r, 2).value):
                ws1.cell(r, 2).value = winner["gia_bang_chu"]

    for r in range(1, ws1.max_row + 1):
        key = str(ws1.cell(r, 1).value or "").strip()
        if key.startswith("Công_Ty_"):
            try:
                idx = int(key.split("_")[-1]) - 1
            except ValueError:
                continue
            if idx < len(suppliers):
                s = suppliers[idx]
                ws1.cell(r, 2).value = s.get("ten_cong_ty")
                addr_parts = [p for p in [s.get("dia_chi"), f"ĐT: {s['dien_thoai']}" if s.get("dien_thoai") else None] if p]
                ws1.cell(r, 3).value = "\n".join(addr_parts) if addr_parts else None
                ws1.cell(r, 4).value = s.get("thu_moi_so")
                ws1.cell(r, 5).value = int(s.get("tong_sau_thue") or 0)
                if s.get("hieu_luc_bao_gia"):
                    ws1.cell(r, 6).value = s["hieu_luc_bao_gia"]
                sub_d = _parse_date(s.get("ngay_bao_gia"))
                if sub_d:
                    ws1.cell(r, 8).value = sub_d
                    if isinstance(sub_d, datetime.date):
                        ws1.cell(r, 8).number_format = "dd/mm/yyyy"
                if s.get("nguoi_ban_giao"):
                    ws1.cell(r, 9).value = s["nguoi_ban_giao"]
                if s.get("cccd"):
                    c_cell = ws1.cell(r, 10)
                    c_cell.value = str(s["cccd"])
                    c_cell.number_format = "@"
                if s.get("ngay_cap_cccd"):
                    ws1.cell(r, 11).value = s["ngay_cap_cccd"]

    # ==========================================
    # 2. BIÊN BẢN ĐÁNH GIÁ
    # ==========================================
    ws_bb = wb["Biên bản đánh giá"]

    data_start = None
    vat8_row = None
    vat10_row = None
    for r in range(1, ws_bb.max_row + 1):
        a_val = str(ws_bb.cell(r, 1).value or "").strip()
        b_val = str(ws_bb.cell(r, 2).value or "").strip()
        if a_val == "1" and b_val == "2" and str(ws_bb.cell(r, 3).value or "").strip() == "3":
            data_start = r + 1
        if "Thuế VAT (08%)" in a_val or "Thuế VAT (8%)" in a_val:
            vat8_row = r
        if "Thuế VAT (10%)" in a_val:
            vat10_row = r

    if data_start is None:
        data_start = 36

    header_row = data_start - 2
    if len(estimate_companies) >= 2:
        ws_bb.cell(header_row, 15).value = estimate_companies[0]
        ws_bb.cell(header_row, 16).value = estimate_companies[1]

    for idx, it in enumerate(items):
        r = data_start + idx
        ws_bb.cell(r, 1).value = it["tt"]
        ws_bb.cell(r, 2).value = it["name"]
        ws_bb.cell(r, 3).value = it["spec"]
        ws_bb.cell(r, 4).value = it.get("origin") or ""
        ws_bb.cell(r, 5).value = it["unit"]
        ws_bb.cell(r, 6).value = it["qty"]
        ws_bb.cell(r, 7).value = it["dt"]
        for s_idx in range(min(5, len(suppliers))):
            ws_bb.cell(r, 8 + s_idx).value = it.get(f"p{s_idx + 1}", 0)
        if not _is_formula(ws_bb.cell(r, 13).value):
            ws_bb.cell(r, 13).value = f"=H{r}"
        ws_bb.cell(r, 15).value = it.get("p_est1", 0)
        ws_bb.cell(r, 16).value = it.get("p_est2", 0)

    clear_end = (vat8_row - 2) if vat8_row else 117
    for r in range(data_start + len(items), clear_end + 1):
        for c in [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 15, 16]:
            ws_bb.cell(r, c).value = None

    def _item_vat(it: dict) -> float:
        v = it.get("vat_percent")
        return float(v) if v is not None else float(vat_rate)

    rows_8 = [data_start + i for i, it in enumerate(items) if abs(_item_vat(it) - 8.0) < 0.01]
    rows_10 = [data_start + i for i, it in enumerate(items) if abs(_item_vat(it) - 10.0) < 0.01]
    rows_other = [(data_start + i, _item_vat(it)) for i, it in enumerate(items) if abs(_item_vat(it) - 8.0) >= 0.01 and abs(_item_vat(it) - 10.0) >= 0.01 and _item_vat(it) > 0]
    all_rows = [data_start + i for i in range(len(items))]

    def _vat_formula(row_list, col_let: str, rate_pct: float, is_all: bool) -> str:
        r_str = int(rate_pct) if rate_pct == int(rate_pct) else rate_pct
        if is_all:
            return f"=SUMPRODUCT($F${data_start}:$F${clear_end},{col_let}{data_start}:{col_let}{clear_end})*{r_str}%"
        terms = "+".join(f"$F${r}*{col_let}{r}" for r in row_list)
        return f"=({terms})*{r_str}%"

    vat_cols = [(7, "G"), (8, "H"), (9, "I"), (10, "J"), (11, "K"), (12, "L"), (15, "O"), (16, "P")]

    if vat8_row:
        if rows_8:
            ws_bb.cell(vat8_row, 1).value = "Thuế VAT (8%)"
            is_all_8 = len(rows_8) == len(all_rows) and not rows_other
            for col_idx, col_let in vat_cols:
                ws_bb.cell(vat8_row, col_idx).value = _vat_formula(rows_8, col_let, 8, is_all_8)
            ws_bb.cell(vat8_row, 13).value = f"=H{vat8_row}"
        elif rows_other and not rows_10:
            # All or remaining non-8/10 rate (e.g. 5%)
            only_rate = rows_other[0][1]
            r_str = int(only_rate) if only_rate == int(only_rate) else only_rate
            ws_bb.cell(vat8_row, 1).value = f"Thuế VAT ({r_str}%)"
            for col_idx, col_let in vat_cols:
                ws_bb.cell(vat8_row, col_idx).value = _vat_formula([r for r, _ in rows_other], col_let, only_rate, len(rows_other) == len(all_rows))
            ws_bb.cell(vat8_row, 13).value = f"=H{vat8_row}"
        else:
            for col_idx in [7, 8, 9, 10, 11, 12, 13, 15, 16]:
                ws_bb.cell(vat8_row, col_idx).value = None

    if vat10_row:
        if rows_10:
            ws_bb.cell(vat10_row, 1).value = "Thuế VAT (10%)"
            is_all_10 = len(rows_10) == len(all_rows)
            for col_idx, col_let in vat_cols:
                ws_bb.cell(vat10_row, col_idx).value = _vat_formula(rows_10, col_let, 10, is_all_10)
            ws_bb.cell(vat10_row, 13).value = f"=H{vat10_row}"
        else:
            for col_idx in [7, 8, 9, 10, 11, 12, 13, 15, 16]:
                ws_bb.cell(vat10_row, col_idx).value = None

    # ==========================================
    # 3. BẢNG KÊ SẢN PHẨM
    # ==========================================
    ws_bk = wb["Bảng kê sản phẩm"]
    bk_header_row = None
    for r in range(1, ws_bk.max_row + 1):
        if str(ws_bk.cell(r, 1).value or "").strip() == "TT" and "Tên hàng" in str(ws_bk.cell(r, 2).value or ""):
            bk_header_row = r
            break

    if bk_header_row:
        bk_start = bk_header_row + 1
        for idx, it in enumerate(items):
            r = bk_start + idx
            if not _is_formula(ws_bk.cell(r, 1).value):
                ws_bk.cell(r, 1).value = it["tt"]
            if not _is_formula(ws_bk.cell(r, 2).value):
                ws_bk.cell(r, 2).value = it["name"]
            if not _is_formula(ws_bk.cell(r, 3).value):
                ws_bk.cell(r, 3).value = it["spec"]
            if not _is_formula(ws_bk.cell(r, 4).value):
                ws_bk.cell(r, 4).value = it["unit"]
            if not _is_formula(ws_bk.cell(r, 5).value):
                ws_bk.cell(r, 5).value = it["qty"]
        for r in range(bk_start + len(items), ws_bk.max_row + 1):
            for c in range(1, 6):
                if not _is_formula(ws_bk.cell(r, c).value):
                    ws_bk.cell(r, c).value = None

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def list_open_excel_workbooks() -> List[str]:
    """Liệt kê tên các file Excel đang mở trên màn hình Windows."""
    ps = r'''
    try {
        $xl = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
        foreach ($wb in $xl.Workbooks) {
            Write-Output $wb.Name
        }
    } catch { }
    '''
    res = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    return [line.strip() for line in res.stdout.splitlines() if line.strip()]


def write_to_open_excel(
    workbook_name: str,
    general_info: dict,
    suppliers: List[dict],
    items: List[dict],
    estimate_companies: List[str],
    vat_rate: float = 8.0,
) -> str:
    """Ghi trực tiếp dữ liệu vào 3 sheet của workbook Excel đang mở trên màn hình qua COM."""
    payload = {
        "workbook_name": workbook_name,
        "general_info": general_info,
        "suppliers": suppliers,
        "items": items,
        "estimate_companies": estimate_companies,
        "vat_rate": vat_rate,
    }
    with tempfile.NamedTemporaryFile("w", suffix=".json", encoding="utf-8", delete=False) as tf:
        json.dump(payload, tf, ensure_ascii=False)
        json_path = tf.name

    ps_script = r'''
param([string]$JsonPath)
$data = Get-Content -Raw -Path $JsonPath -Encoding UTF8 | ConvertFrom-Json
$xl = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $xl.Workbooks) {
    if ($w.Name -eq $data.workbook_name) { $wb = $w; break }
}
if ($null -eq $wb) { throw "Không tìm thấy workbook đang mở: $($data.workbook_name)" }

$prevUpdating = $xl.ScreenUpdating
$xl.ScreenUpdating = $false
try {
    # 1. Sheet1
    $ws1 = $wb.Worksheets.Item("Sheet1")
    $winner = if ($data.suppliers.Count -gt 0) { $data.suppliers[0] } else { $null }
    $maxR = $ws1.UsedRange.Rows.Count + $ws1.UsedRange.Row - 1
    for ($r = 1; $r -le $maxR; $r++) {
        $aVal = "$($ws1.Cells.Item($r, 1).Value2)".Trim()
        if ($aVal.StartsWith("Số HĐ")) {
            if ($data.general_info.so_hd -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $data.general_info.so_hd }
            if ($data.general_info.so_thu_moi_goc -and -not $ws1.Cells.Item($r, 4).HasFormula) { $ws1.Cells.Item($r, 4).Value2 = $data.general_info.so_thu_moi_goc }
            if ($winner -and $winner.ten_cong_ty -and -not $ws1.Cells.Item($r, 6).HasFormula) { $ws1.Cells.Item($r, 6).Value2 = $winner.ten_cong_ty }
            if ($data.general_info.cndt -and -not $ws1.Cells.Item($r, 8).HasFormula) { $ws1.Cells.Item($r, 8).Value2 = $data.general_info.cndt }
        } elseif ($aVal -eq "Tên đơn hàng") {
            if ($data.general_info.ten_don_hang -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $data.general_info.ten_don_hang }
        } elseif ($aVal -eq "Số hiệu đơn hàng") {
            if ($data.general_info.so_hieu_don_hang -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $data.general_info.so_hieu_don_hang }
        } elseif ($aVal -eq "Số đăng ký") {
            if ($data.general_info.so_dang_ky -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $data.general_info.so_dang_ky }
        } elseif ($aVal -eq "Ngày Thư mời") {
            if ($data.general_info.ngay_thu_moi -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $data.general_info.ngay_thu_moi }
        } elseif ($aVal -eq "Giá trúng thầu bằng chữ") {
            if ($winner -and $winner.gia_bang_chu -and -not $ws1.Cells.Item($r, 2).HasFormula) { $ws1.Cells.Item($r, 2).Value2 = $winner.gia_bang_chu }
        } elseif ($aVal.StartsWith("Công_Ty_")) {
            $idx = [int]($aVal.Split("_")[-1]) - 1
            if ($idx -ge 0 -and $idx -lt $data.suppliers.Count) {
                $s = $data.suppliers[$idx]
                $ws1.Cells.Item($r, 2).Value2 = $s.ten_cong_ty
                $addr = @()
                if ($s.dia_chi) { $addr += $s.dia_chi }
                if ($s.dien_thoai) { $addr += "ĐT: $($s.dien_thoai)" }
                if ($addr.Count -gt 0) { $ws1.Cells.Item($r, 3).Value2 = ($addr -join "`n") }
                $ws1.Cells.Item($r, 4).Value2 = $s.thu_moi_so
                $ws1.Cells.Item($r, 5).Value2 = [double]$s.tong_sau_thue
                if ($s.hieu_luc_bao_gia) { $ws1.Cells.Item($r, 6).Value2 = $s.hieu_luc_bao_gia }
                if ($s.ngay_bao_gia) { $ws1.Cells.Item($r, 8).Value2 = $s.ngay_bao_gia }
                if ($s.nguoi_ban_giao) { $ws1.Cells.Item($r, 9).Value2 = $s.nguoi_ban_giao }
                if ($s.cccd) {
                    $ws1.Cells.Item($r, 10).NumberFormat = "@"
                    $ws1.Cells.Item($r, 10).Value2 = "$($s.cccd)"
                }
                if ($s.ngay_cap_cccd) { $ws1.Cells.Item($r, 11).Value2 = $s.ngay_cap_cccd }
            }
        }
    }

    # 2. Biên bản đánh giá
    $wsBB = $wb.Worksheets.Item("Biên bản đánh giá")
    $maxBB = $wsBB.UsedRange.Rows.Count + $wsBB.UsedRange.Row - 1
    $dataStart = 36
    $vat8Row = $null
    $vat10Row = $null
    for ($r = 1; $r -le $maxBB; $r++) {
        $a = "$($wsBB.Cells.Item($r, 1).Value2)".Trim()
        $b = "$($wsBB.Cells.Item($r, 2).Value2)".Trim()
        $c = "$($wsBB.Cells.Item($r, 3).Value2)".Trim()
        if ($a -eq "1" -and $b -eq "2" -and $c -eq "3") { $dataStart = $r + 1 }
        if ($a -like "*Thuế VAT (08%)*" -or $a -like "*Thuế VAT (8%)*") { $vat8Row = $r }
        if ($a -like "*Thuế VAT (10%)*") { $vat10Row = $r }
    }
    if ($data.estimate_companies.Count -ge 2) {
        $wsBB.Cells.Item($dataStart - 2, 15).Value2 = $data.estimate_companies[0]
        $wsBB.Cells.Item($dataStart - 2, 16).Value2 = $data.estimate_companies[1]
    }
    for ($i = 0; $i -lt $data.items.Count; $i++) {
        $it = $data.items[$i]
        $r = $dataStart + $i
        $wsBB.Cells.Item($r, 1).Value2 = $it.tt
        $wsBB.Cells.Item($r, 2).Value2 = $it.name
        $wsBB.Cells.Item($r, 3).Value2 = $it.spec
        $wsBB.Cells.Item($r, 4).Value2 = $it.origin
        $wsBB.Cells.Item($r, 5).Value2 = $it.unit
        $wsBB.Cells.Item($r, 6).Value2 = $it.qty
        $wsBB.Cells.Item($r, 7).Value2 = $it.dt
        for ($si = 1; $si -le 5; $si++) {
            $pVal = $it."p$si"
            if ($null -ne $pVal) { $wsBB.Cells.Item($r, 7 + $si).Value2 = $pVal }
        }
        if (-not $wsBB.Cells.Item($r, 13).HasFormula) { $wsBB.Cells.Item($r, 13).Formula = "=H$r" }
        $wsBB.Cells.Item($r, 15).Value2 = $it.p_est1
        $wsBB.Cells.Item($r, 16).Value2 = $it.p_est2
    }
    $clearEnd = if ($vat8Row) { $vat8Row - 2 } else { 117 }
    for ($r = $dataStart + $data.items.Count; $r -le $clearEnd; $r++) {
        foreach ($c in @(1,2,3,4,5,6,7,8,9,10,11,12,15,16)) {
            $wsBB.Cells.Item($r, $c).Value2 = $null
        }
    }
    $vRate = [double]$data.vat_rate
    $rows8 = @()
    $rows10 = @()
    for ($i = 0; $i -lt $data.items.Count; $i++) {
        $iv = if ($null -ne $data.items[$i].vat_percent) { [double]$data.items[$i].vat_percent } else { $vRate }
        $rowNum = $dataStart + $i
        if ([Math]::Abs($iv - 8) -lt 0.01) { $rows8 += $rowNum }
        elseif ([Math]::Abs($iv - 10) -lt 0.01) { $rows10 += $rowNum }
    }
    $cols = @(@(7,"G"),@(8,"H"),@(9,"I"),@(10,"J"),@(11,"K"),@(12,"L"),@(15,"O"),@(16,"P"))
    if ($vat8Row) {
        if ($rows8.Count -gt 0) {
            $wsBB.Cells.Item($vat8Row, 1).Value2 = "Thuế VAT (8%)"
            $isAll8 = ($rows8.Count -eq $data.items.Count)
            foreach ($pair in $cols) {
                $colLet = $pair[1]
                if ($isAll8) {
                    $wsBB.Cells.Item($vat8Row, $pair[0]).Formula = "=SUMPRODUCT(`$F`$$dataStart`:`$F`$$clearEnd,$colLet$dataStart`:$colLet$clearEnd)*8%"
                } else {
                    $terms = ($rows8 | ForEach-Object { "`$F`$$_`*$colLet$_" }) -join "+"
                    $wsBB.Cells.Item($vat8Row, $pair[0]).Formula = "=($terms)*8%"
                }
            }
            $wsBB.Cells.Item($vat8Row, 13).Formula = "=H$vat8Row"
        } else {
            foreach ($c in @(7,8,9,10,11,12,13,15,16)) { $wsBB.Cells.Item($vat8Row, $c).Value2 = $null }
        }
    }
    if ($vat10Row) {
        if ($rows10.Count -gt 0) {
            $wsBB.Cells.Item($vat10Row, 1).Value2 = "Thuế VAT (10%)"
            $isAll10 = ($rows10.Count -eq $data.items.Count)
            foreach ($pair in $cols) {
                $colLet = $pair[1]
                if ($isAll10) {
                    $wsBB.Cells.Item($vat10Row, $pair[0]).Formula = "=SUMPRODUCT(`$F`$$dataStart`:`$F`$$clearEnd,$colLet$dataStart`:$colLet$clearEnd)*10%"
                } else {
                    $terms = ($rows10 | ForEach-Object { "`$F`$$_`*$colLet$_" }) -join "+"
                    $wsBB.Cells.Item($vat10Row, $pair[0]).Formula = "=($terms)*10%"
                }
            }
            $wsBB.Cells.Item($vat10Row, 13).Formula = "=H$vat10Row"
        } else {
            foreach ($c in @(7,8,9,10,11,12,13,15,16)) { $wsBB.Cells.Item($vat10Row, $c).Value2 = $null }
        }
    }
    Write-Output "OK"
} finally {
    $xl.ScreenUpdating = $prevUpdating
}
'''
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", encoding="utf-8", delete=False) as pf:
        pf.write(ps_script)
        ps_path = pf.name

    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path, "-JsonPath", json_path],
            capture_output=True,
            text=True,
        )
        if res.returncode != 0:
            raise RuntimeError(res.stderr or res.stdout)
        return "Đã cập nhật trực tiếp vào file Excel đang mở!"
    finally:
        for p in (json_path, ps_path):
            try:
                os.remove(p)
            except OSError:
                pass
