# -*- coding: utf-8 -*-
import datetime
import mimetypes
import os
import re
from pathlib import Path
import pandas as pd
import streamlit as st
from dotenv import load_dotenv, set_key

from extractor import parse_estimate_excel, extract_quotations_with_gemini, list_available_models
from excel_writer import fill_quotation_workbook, list_open_excel_workbooks, write_to_open_excel
from gdrive_sync import upload_bundle_to_drive

BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"
DEFAULT_TEMPLATE = BASE_DIR / "templates" / "mau_ho_so_chao_gia.xlsx"
IS_WINDOWS = os.name == "nt"

load_dotenv(ENV_PATH)


def get_config(key: str, default: str = "") -> str:
    """Ưu tiên đọc từ st.secrets (Streamlit Cloud), sau đó mới tới biến môi trường / .env."""
    try:
        if key in st.secrets:
            return str(st.secrets[key])
    except Exception:
        pass
    return os.getenv(key, default)


def _safe_folder_name(raw: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", raw).strip()
    return cleaned or f"Ho_so_chao_gia_{datetime.date.today().strftime('%Y%m%d')}"


st.set_page_config(page_title="Tự động lập Hồ sơ Chào giá", page_icon="📄", layout="wide")
st.title("📄 Tự động lập Hồ sơ Chào giá (Scan → Excel & Drive)")
st.caption("Tải lên file Dự toán + ảnh scan báo giá, AI tự bóc tách và xuất Excel hoàn chỉnh, đồng thời lưu toàn bộ hồ sơ vào thư mục con trên Google Drive.")

# ==========================================
# Sidebar: Cấu hình API Key, Drive & File mẫu
# ==========================================
with st.sidebar:
    st.header("⚙️ Cấu hình")
    saved_key = get_config("GEMINI_API_KEY", "")
    api_key = st.text_input("Gemini API Key", value=saved_key, type="password")
    if IS_WINDOWS and st.button("💾 Lưu API Key vào .env") and api_key:
        if not ENV_PATH.exists():
            ENV_PATH.write_text("", encoding="utf-8")
        set_key(str(ENV_PATH), "GEMINI_API_KEY", api_key)
        st.success("Đã lưu API Key!")

    @st.cache_data(ttl=300)
    def _get_models(key: str):
        return list_available_models(key)

    model_options = _get_models(api_key)
    model_name = st.selectbox("Model Gemini", model_options, index=0)

    st.divider()
    with st.expander("☁️ Cấu hình Google Drive", expanded=False):
        gd_folder_id = st.text_input("ID Thư mục Drive tổng", value=get_config("GDRIVE_PARENT_FOLDER_ID", ""))
        gd_client_id = st.text_input("OAuth Client ID", value=get_config("GDRIVE_CLIENT_ID", ""), type="password")
        gd_client_secret = st.text_input("OAuth Client Secret", value=get_config("GDRIVE_CLIENT_SECRET", ""), type="password")
        gd_refresh_token = st.text_input("OAuth Refresh Token", value=get_config("GDRIVE_REFRESH_TOKEN", ""), type="password")
        if IS_WINDOWS and st.button("💾 Lưu cấu hình Drive vào .env"):
            if not ENV_PATH.exists():
                ENV_PATH.write_text("", encoding="utf-8")
            if gd_folder_id:
                set_key(str(ENV_PATH), "GDRIVE_PARENT_FOLDER_ID", gd_folder_id.strip())
            if gd_client_id:
                set_key(str(ENV_PATH), "GDRIVE_CLIENT_ID", gd_client_id.strip())
            if gd_client_secret:
                set_key(str(ENV_PATH), "GDRIVE_CLIENT_SECRET", gd_client_secret.strip())
            if gd_refresh_token:
                set_key(str(ENV_PATH), "GDRIVE_REFRESH_TOKEN", gd_refresh_token.strip())
            st.success("Đã lưu cấu hình Google Drive!")

    st.divider()
    template_upload = st.file_uploader("File Mẫu Hồ sơ (tùy chọn, mặc định dùng mẫu sẵn)", type=["xlsx"])
    if template_upload is not None:
        template_bytes = template_upload.getvalue()
        st.info(f"Đang dùng mẫu: {template_upload.name}")
    elif DEFAULT_TEMPLATE.exists():
        template_bytes = DEFAULT_TEMPLATE.read_bytes()
        st.info(f"Đang dùng mẫu mặc định: {DEFAULT_TEMPLATE.name}")
    else:
        template_bytes = None
        st.error("Chưa có file mẫu!")

# ==========================================
# Bước 1: Nạp Dự toán & Ảnh scan
# ==========================================
st.subheader("1️⃣ Nạp dữ liệu đầu vào")
col1, col2 = st.columns(2)

with col1:
    est_file = st.file_uploader("File Dự toán (.xlsx)", type=["xlsx"])
with col2:
    scan_files = st.file_uploader(
        "Ảnh scan / PDF báo giá, GGT, CCCD (chọn nhiều file)",
        type=["jpg", "jpeg", "png", "webp", "pdf"],
        accept_multiple_files=True,
    )
    folder_path = st.text_input("Hoặc dán đường dẫn thư mục chứa ảnh scan trên máy (tùy chọn):") if IS_WINDOWS else ""

if st.button("🚀 Quét & Bóc tách dữ liệu", type="primary", disabled=not (api_key and est_file)):
    with st.spinner("Đang đọc file Dự toán và gửi ảnh sang Gemini AI..."):
        try:
            est_bytes = est_file.getvalue()
            est_info = parse_estimate_excel(est_bytes)

            files_payload = []
            if scan_files:
                for f in scan_files:
                    mime = f.type or mimetypes.guess_type(f.name)[0] or "image/jpeg"
                    files_payload.append((f.name, f.getvalue(), mime))
            clean_folder = folder_path.strip().strip('"').strip("'")
            if clean_folder and os.path.isdir(clean_folder):
                for p in sorted(Path(clean_folder).iterdir()):
                    if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp", ".pdf"}:
                        mime = mimetypes.guess_type(p.name)[0] or "image/jpeg"
                        files_payload.append((p.name, p.read_bytes(), mime))

            if not files_payload:
                st.error("Vui lòng tải lên ảnh scan hoặc nhập đường dẫn thư mục chứa ảnh.")
            else:
                res = extract_quotations_with_gemini(api_key, model_name, files_payload, est_info)
                st.session_state["est_info"] = est_info
                st.session_state["est_file_raw"] = (est_file.name, est_bytes)
                st.session_state["files_payload"] = files_payload
                st.session_state["extraction"] = res
                st.session_state.pop("drive_result", None)
                st.success(f"Đã bóc tách thành công {len(res.suppliers)} nhà cung cấp và {len(est_info['items'])} mặt hàng!")
        except Exception as exc:
            st.error(f"Có lỗi xảy ra khi xử lý: {exc}")

# ==========================================
# Bước 2: Kiểm tra & Chỉnh sửa bảng đối chiếu
# ==========================================
if "extraction" in st.session_state and "est_info" in st.session_state:
    est_info = st.session_state["est_info"]
    res = st.session_state["extraction"]

    st.subheader("2️⃣ Kiểm tra & Xác nhận dữ liệu")

    c_a, c_b, c_c, c_d = st.columns(4)
    ten_dh = c_a.text_input("Tên đơn hàng", value=res.general_info.ten_don_hang or est_info.get("ten_don_hang") or "")
    so_hieu = c_b.text_input("Số hiệu đơn hàng", value=res.general_info.so_hieu_don_hang or est_info.get("so_dang_ky") or "")
    so_tm_goc = c_c.text_input("Số thư mời gốc", value=res.general_info.so_thu_moi_goc or "")
    ngay_tm = c_d.text_input("Ngày thư mời", value=res.general_info.ngay_thu_moi or "")

    c_e, c_f, c_g = st.columns(3)
    so_hd = c_e.text_input("Số HĐ (nếu có)", value="")
    cndt = c_f.text_input("CNĐT / Người đề nghị (tùy chọn)", value=res.general_info.nguoi_de_nghi or "")
    default_vat = float(
        (res.suppliers[0].vat_percent if res.suppliers and res.suppliers[0].vat_percent is not None else None)
        or est_info.get("vat_rate", 8.0)
    )
    vat_rate = c_g.number_input("Thuế VAT mặc định (%)", value=default_vat, step=1.0, help="Mức mặc định nếu mặt hàng không có thuế suất riêng; có thể chỉnh riêng từng mặt hàng ở bảng dưới.")

    if res.unmatched_cccds:
        st.warning("CCCD chưa xác định được công ty (không kèm Giấy giới thiệu): " + " | ".join(res.unmatched_cccds))
    if res.notes:
        st.info("Lưu ý từ AI: " + " | ".join(res.notes))

    # Bảng NCC (có thể sửa trực tiếp)
    st.markdown("**Bảng tổng hợp Nhà cung cấp (xếp theo giá sau thuế tăng dần — có thể sửa trực tiếp trong bảng)**")
    sup_rows = []
    for idx, s in enumerate(res.suppliers, start=1):
        calc_sum = sum(q.don_gia_chua_vat * est_info["items"][q.tt - 1]["qty"] for q in s.don_gia_chi_tiet if 1 <= q.tt <= len(est_info["items"]))
        diff_flag = "OK" if abs(calc_sum - s.tong_truoc_thue) < 10 else f"Lệch {s.tong_truoc_thue - calc_sum:,.0f}"
        sup_rows.append({
            "Hạng": idx,
            "ten_cong_ty": s.ten_cong_ty,
            "thu_moi_so": s.thu_moi_so or "",
            "ngay_bao_gia": s.ngay_bao_gia or "",
            "tong_truoc_thue": s.tong_truoc_thue,
            "tien_vat": s.tien_vat,
            "tong_sau_thue": s.tong_sau_thue,
            "Kiem_tra": diff_flag,
            "hieu_luc_bao_gia": s.hieu_luc_bao_gia or "",
            "nguoi_ban_giao": s.nguoi_ban_giao or "",
            "cccd": s.cccd or "",
            "ngay_cap_cccd": s.ngay_cap_cccd or "",
            "dia_chi": s.dia_chi or "",
            "dien_thoai": s.dien_thoai or "",
            "gia_bang_chu": s.gia_bang_chu or "",
        })
    edited_sup_df = st.data_editor(pd.DataFrame(sup_rows), use_container_width=True, num_rows="fixed")

    # Bảng đơn giá chi tiết
    st.markdown("**Bảng đối chiếu đơn giá chi tiết (VNĐ chưa VAT — có thể chỉnh `VAT (%)` riêng cho từng mặt hàng)**")
    item_rows = []
    for it in est_info["items"]:
        detected_vat = None
        row = {
            "tt": it["tt"],
            "name": it["name"],
            "spec": it["spec"],
            "origin": "",
            "unit": it["unit"],
            "qty": it["qty"],
            "vat_percent": vat_rate,
            "dt": it["dt"],
            "p_est1": it["p_est1"],
            "p_est2": it["p_est2"],
        }
        for s_idx, s in enumerate(res.suppliers[:5]):
            match = next((q for q in s.don_gia_chi_tiet if q.tt == it["tt"]), None)
            row[f"p{s_idx + 1}"] = match.don_gia_chua_vat if match else 0
            if match and match.xuat_xu and not row["origin"]:
                row["origin"] = match.xuat_xu
            if match and match.vat_percent is not None and detected_vat is None:
                detected_vat = float(match.vat_percent)
        if detected_vat is not None:
            row["vat_percent"] = detected_vat
        item_rows.append(row)
    edited_items_df = st.data_editor(
        pd.DataFrame(item_rows),
        use_container_width=True,
        num_rows="fixed",
        column_config={
            "vat_percent": st.column_config.NumberColumn(
                "VAT (%)",
                min_value=0.0,
                max_value=100.0,
                step=1.0,
                help="Nhập 8, 10 hoặc 0 tùy từng mặt hàng; file Excel sẽ tự tách dòng VAT 8% và VAT 10%.",
            )
        },
    )

    # ==========================================
    # Bước 3: Xuất Excel & Lưu Google Drive
    # ==========================================
    st.subheader("3️⃣ Xuất file Excel & Lưu lên Google Drive")
    gen_info_dict = {
        "ten_don_hang": ten_dh,
        "so_hieu_don_hang": so_hieu,
        "so_dang_ky": est_info.get("so_dang_ky") or so_hieu,
        "so_thu_moi_goc": so_tm_goc,
        "ngay_thu_moi": ngay_tm,
        "so_hd": so_hd,
        "cndt": cndt,
    }
    suppliers_list = edited_sup_df.sort_values("tong_sau_thue").to_dict(orient="records")
    items_list = edited_items_df.to_dict(orient="records")

    xlsx_bytes = None
    out_filename = _safe_folder_name(f"Ho_so_chao_gia_{so_hieu or 'moi'}") + ".xlsx"
    if template_bytes:
        xlsx_bytes = fill_quotation_workbook(
            template_bytes=template_bytes,
            general_info=gen_info_dict,
            suppliers=suppliers_list,
            items=items_list,
            estimate_companies=est_info["estimate_companies"],
            vat_rate=vat_rate,
        )

    out_col1, out_col2 = st.columns(2)
    with out_col1:
        if xlsx_bytes:
            st.download_button(
                label="⬇️ Tải file Excel Hồ sơ Chào giá (.xlsx)",
                data=xlsx_bytes,
                file_name=out_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

    with out_col2:
        default_folder_name = _safe_folder_name(f"{so_hieu or ten_dh}_{datetime.date.today().strftime('%Y%m%d')}")
        drive_folder_name = st.text_input("Tên folder con sẽ tạo trên Google Drive", value=default_folder_name)
        drive_ready = bool(gd_folder_id and gd_client_id and gd_client_secret and gd_refresh_token and xlsx_bytes)
        if st.button("☁️ Tạo folder & Lưu toàn bộ lên Google Drive", disabled=not drive_ready):
            with st.spinner("Đang tạo thư mục con và tải toàn bộ tài liệu lên Google Drive..."):
                try:
                    bundle_files = []
                    if "est_file_raw" in st.session_state:
                        est_name, est_raw = st.session_state["est_file_raw"]
                        bundle_files.append((est_name, est_raw, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                    for fname, fbytes, mime in st.session_state.get("files_payload", []):
                        bundle_files.append((fname, fbytes, mime))
                    bundle_files.append((out_filename, xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))

                    drive_res = upload_bundle_to_drive(
                        client_id=gd_client_id.strip(),
                        client_secret=gd_client_secret.strip(),
                        refresh_token=gd_refresh_token.strip(),
                        parent_folder_id=gd_folder_id.strip(),
                        bundle_folder_name=drive_folder_name.strip() or default_folder_name,
                        files_to_upload=bundle_files,
                    )
                    st.session_state["drive_result"] = drive_res
                except Exception as exc:
                    st.error(f"Lỗi khi lưu lên Google Drive: {exc}")

        if not drive_ready:
            st.caption("Nhập đủ thông tin Google Drive ở mục **⚙️ Cấu hình → ☁️ Cấu hình Google Drive** (hoặc `st.secrets`) để bật nút lưu Drive.")

        if "drive_result" in st.session_state:
            dr = st.session_state["drive_result"]
            st.success(f"Đã lưu {len(dr['uploaded_files'])} file lên Google Drive!")
            st.markdown(f"🔗 **Link folder Google Drive:** [{dr['folder_url']}]({dr['folder_url']})")

    if IS_WINDOWS:
        st.divider()
        open_wbs = list_open_excel_workbooks()
        if open_wbs:
            selected_wb = st.selectbox("Ghi trực tiếp vào file Excel đang mở trên máy (Windows)", open_wbs)
            if st.button("✍️ Ghi trực tiếp vào file Excel đang mở"):
                try:
                    msg = write_to_open_excel(
                        workbook_name=selected_wb,
                        general_info=gen_info_dict,
                        suppliers=suppliers_list,
                        items=items_list,
                        estimate_companies=est_info["estimate_companies"],
                        vat_rate=vat_rate,
                    )
                    st.success(msg)
                except Exception as exc:
                    st.error(f"Lỗi khi ghi vào Excel đang mở: {exc}")
