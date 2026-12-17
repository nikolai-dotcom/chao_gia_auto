# -*- coding: utf-8 -*-
import io
import re
from typing import List, Optional, Tuple
import openpyxl
from pydantic import BaseModel, Field
from google import genai
from google.genai import types


# ==========================================
# Pydantic Schema for Gemini Structured Output
# ==========================================
class ItemQuote(BaseModel):
    tt: int = Field(description="Số thứ tự mặt hàng khớp với danh mục dự toán (1, 2, ...)")
    ten_vat_tu: str = Field(description="Tên vật tư/model trên báo giá")
    xuat_xu: Optional[str] = Field(default=None, description="Hãng sản xuất / Xuất xứ, ví dụ: Sinuo/Trung Quốc")
    don_gia_chua_vat: int = Field(description="Đơn giá chưa thuế VAT (số nguyên VNĐ)")
    vat_percent: Optional[float] = Field(default=None, description="Thuế suất VAT (%) riêng của mặt hàng này nếu có (ví dụ: 8, 10 hoặc 0)")


class SupplierQuote(BaseModel):
    ten_cong_ty: str = Field(description="Tên đầy đủ của nhà cung cấp")
    dia_chi: Optional[str] = Field(default=None, description="Địa chỉ đầy đủ của nhà cung cấp")
    dien_thoai: Optional[str] = Field(default=None, description="Số điện thoại liên hệ")
    thu_moi_so: Optional[str] = Field(default=None, description="Số thư mời chào giá, ví dụ: 495A-26/TCH-VCNM")
    ngay_bao_gia: Optional[str] = Field(default=None, description="Ngày ghi trên bản chào giá (định dạng dd/mm/yyyy)")
    hieu_luc_bao_gia: Optional[str] = Field(default=None, description="Thời gian hiệu lực bản chào giá, ví dụ: 60 ngày kể từ ngày 16/10/2026")
    tong_truoc_thue: int = Field(description="Cộng tiền hàng hóa chưa VAT (VNĐ)")
    vat_percent: Optional[float] = Field(default=None, description="Thuế suất VAT (%) chung nếu toàn bộ đơn hàng dùng 1 mức thuế (8, 10, 0...); để None nếu tách nhiều mức thuế")
    tien_vat_8: Optional[int] = Field(default=None, description="Tiền thuế VAT 8% nếu bản chào giá tách riêng")
    tien_vat_10: Optional[int] = Field(default=None, description="Tiền thuế VAT 10% nếu bản chào giá tách riêng")
    tien_vat: int = Field(description="Tổng tiền thuế VAT (VNĐ)")
    tong_sau_thue: int = Field(description="Tổng cộng tiền thanh toán sau thuế VAT (VNĐ)")
    gia_bang_chu: Optional[str] = Field(default=None, description="Tổng giá trị chào bằng chữ")
    nguoi_ban_giao: Optional[str] = Field(default=None, description="Họ tên người được giới thiệu trên Giấy giới thiệu / CCCD của công ty này (nếu xác định được)")
    cccd: Optional[str] = Field(default=None, description="Số CCCD 12 chữ số (giữ nguyên số 0 ở đầu)")
    ngay_cap_cccd: Optional[str] = Field(default=None, description="Ngày cấp CCCD (dd/mm/yyyy)")
    don_gia_chi_tiet: List[ItemQuote] = Field(default_factory=list, description="Danh sách đơn giá chi tiết từng mặt hàng")


class GeneralOrderInfo(BaseModel):
    ten_don_hang: Optional[str] = Field(default=None, description="Tên đơn hàng, ví dụ: Vật tư các loại")
    so_hieu_don_hang: Optional[str] = Field(default=None, description="Số hiệu đơn hàng, ví dụ: 01ATĐ/26 + 01EMC/26")
    so_thu_moi_goc: Optional[str] = Field(default=None, description="Số đầu thư mời gốc, ví dụ: 495 (từ 495A-26, 495B-26...)")
    ngay_thu_moi: Optional[str] = Field(default=None, description="Ngày phát hành thư mời chào giá (dd/mm/yyyy)")
    nguoi_de_nghi: Optional[str] = Field(default=None, description="Họ tên người đề nghị mua hàng / CNĐT")


class ExtractionResult(BaseModel):
    general_info: GeneralOrderInfo
    suppliers: List[SupplierQuote]
    unmatched_cccds: List[str] = Field(
        default_factory=list,
        description="Danh sách CCCD (Họ tên - Số CCCD - Ngày cấp) có trong ảnh nhưng không có Giấy giới thiệu để ghép công ty",
    )
    notes: List[str] = Field(default_factory=list, description="Các lưu ý hoặc bất thường phát hiện được")


# ==========================================
# Estimate Excel Parser
# ==========================================
def parse_estimate_excel(file_bytes: bytes) -> dict:
    """Đọc file Dự toán (.xlsx) để lấy danh mục vật tư, đơn giá dự toán, 2 NCC dự toán và VAT%."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    target_ws = None
    header_row = None

    for name in wb.sheetnames:
        ws = wb[name]
        for r in range(1, min(ws.max_row + 1, 40)):
            c1 = str(ws.cell(r, 1).value or "").strip()
            c2 = str(ws.cell(r, 2).value or "").strip().lower()
            if c1 == "TT" and ("tên vật tư" in c2 or "tên hàng" in c2):
                target_ws = ws
                header_row = r
                break
        if target_ws is not None:
            break

    if target_ws is None:
        raise ValueError("Không tìm thấy bảng danh mục vật tư (cột TT / Tên vật tư) trong file Dự toán.")

    ten_don_hang = None
    so_dang_ky = None
    for r in range(1, header_row):
        for c in range(1, 5):
            val = str(target_ws.cell(r, c).value or "").strip()
            if "Tên đơn hàng:" in val:
                ten_don_hang = val.split("Tên đơn hàng:", 1)[1].strip()
            elif "Số đăng ký:" in val:
                so_dang_ky = val.split("Số đăng ký:", 1)[1].strip()

    # Extract 2 estimate supplier names from cols 6, 7 (or 13, 14)
    def clean_est_name(raw: str) -> str:
        raw = str(raw or "").strip()
        raw = re.sub(r"^Đơn giá dự toán\s*", "", raw, flags=re.IGNORECASE).strip()
        return raw

    est_c1 = clean_est_name(target_ws.cell(header_row, 6).value) or str(target_ws.cell(header_row, 13).value or "").strip()
    est_c2 = clean_est_name(target_ws.cell(header_row, 7).value) or str(target_ws.cell(header_row, 14).value or "").strip()

    items = []
    vat_rate = 8.0
    for r in range(header_row + 1, target_ws.max_row + 1):
        c1 = target_ws.cell(r, 1).value
        c2 = target_ws.cell(r, 2).value
        if isinstance(c2, str) and "thuế vat" in c2.lower():
            m = re.search(r"(\d+(?:\.\d+)?)\s*%", c2)
            if m:
                vat_rate = float(m.group(1))
            continue
        if isinstance(c1, (int, float)) and c2:
            items.append({
                "tt": int(c1),
                "name": str(c2).strip(),
                "spec": str(target_ws.cell(r, 3).value or "").strip(),
                "unit": str(target_ws.cell(r, 4).value or "").strip(),
                "qty": float(target_ws.cell(r, 5).value or 1),
                "p_est1": int(round(float(target_ws.cell(r, 6).value or 0))),
                "p_est2": int(round(float(target_ws.cell(r, 7).value or 0))),
                "dt": int(round(float(target_ws.cell(r, 8).value or 0))),
            })

    return {
        "ten_don_hang": ten_don_hang,
        "so_dang_ky": so_dang_ky,
        "estimate_companies": [est_c1, est_c2],
        "vat_rate": vat_rate,
        "items": items,
    }


# ==========================================
# Gemini Vision Extractor
# ==========================================
def list_available_models(api_key: str) -> List[str]:
    """Lấy danh sách model Gemini hỗ trợ generateContent từ API Key."""
    if not api_key:
        return ["gemini-3.5-flash-lite"]
    try:
        client = genai.Client(api_key=api_key)
        models = []
        for m in client.models.list():
            name = getattr(m, "name", "") or ""
            if name.startswith("models/"):
                name = name[len("models/"):]
            actions = getattr(m, "supported_actions", None) or []
            if "gemini" in name.lower() and (not actions or "generateContent" in actions):
                models.append(name)
        if models:
            models.sort(key=lambda x: (0 if "3.5-flash-lite" in x else 1 if "flash" in x else 2, x))
            return models
    except Exception:
        pass
    return ["gemini-3.5-flash-lite"]


def extract_quotations_with_gemini(
    api_key: str,
    model_name: str,
    files: List[Tuple[str, bytes, str]],
    estimate_info: dict,
) -> ExtractionResult:
    """Gửi toàn bộ ảnh scan/PDF sang Gemini để bóc tách có cấu trúc."""
    client = genai.Client(api_key=api_key)

    items_desc = "\n".join(
        f"- TT {it['tt']}: {it['name']} (ĐVT: {it['unit']}, SL: {int(it['qty'])})"
        for it in estimate_info["items"]
    )

    prompt = f"""Bạn là chuyên gia bóc tách hồ sơ chào giá vật tư.
Hãy đọc toàn bộ các hình ảnh/tài liệu đính kèm (gồm Giấy đề nghị mua hàng, Bản chào giá của các nhà cung cấp, Phụ lục bảng kê chi tiết giá chào, Giấy giới thiệu, CCCD).

Danh mục vật tư chuẩn theo Dự toán (cần map đúng TT 1..{len(estimate_info['items'])}):
{items_desc}

Yêu cầu bóc tách chính xác:
1. Thông tin chung đơn hàng: tên đơn hàng, số hiệu đơn hàng, số đầu thư mời gốc (ví dụ các thư mời là 495A-26, 495B-26... thì số gốc là "495"), ngày thư mời (dd/mm/yyyy), người đề nghị.
2. Thông tin từng Nhà cung cấp (NCC):
   - Tên đầy đủ công ty, địa chỉ, số điện thoại (nếu có trên header hoặc danh thiếp đính kèm).
   - Số thư mời chào giá (vd: 495A-26/TCH-VCNM), ngày ghi trên bản chào giá (dd/mm/yyyy), hiệu lực bản chào giá.
   - Tổng tiền hàng trước thuế, thuế suất VAT (%), tiền thuế VAT (nếu có tách riêng VAT 8% và VAT 10% thì ghi vào `tien_vat_8`, `tien_vat_10`), tổng tiền sau thuế, giá bằng chữ.
   - Đơn giá chưa VAT của từng mặt hàng, gán đúng `tt` theo danh mục Dự toán ở trên; nếu bảng kê có cột VAT riêng cho từng mặt hàng (8%, 10%, 0%...) hoặc có các nhóm hàng chịu thuế suất khác nhau, điền `vat_percent` cho từng mặt hàng đó.
   - Ghép `nguoi_ban_giao`, `cccd` (12 số, giữ nguyên số 0 đầu), `ngay_cap_cccd` nếu có Giấy giới thiệu xác định rõ thuộc công ty nào.
   - Nếu có CCCD không kèm Giấy giới thiệu nên không rõ của công ty nào, liệt kê vào `unmatched_cccds` và KHÔNG tự đoán gán bừa vào công ty.
3. Không bỏ sót chữ số, đọc kỹ các số viết tay (như ngày tháng viết tay trên bản chào giá)."""

    contents = [prompt]
    for _fname, fbytes, mime in files:
        contents.append(types.Part.from_bytes(data=fbytes, mime_type=mime))

    response = client.models.generate_content(
        model=model_name,
        contents=contents,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=ExtractionResult,
            temperature=0.0,
        ),
    )

    result = ExtractionResult.model_validate_json(response.text)
    # Sort suppliers by tong_sau_thue ascending
    result.suppliers.sort(key=lambda s: s.tong_sau_thue)
    return result
