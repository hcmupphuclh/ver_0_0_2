# app_fanout_stable.py
# 🧩 JSON Grid Mapper (Ultra-Min) — thêm: multi Excel input & xuất mỗi file tương ứng
import io, re, json, time, math, uuid, os
from typing import Any, Dict, List, Optional, Tuple
from pathlib import Path

import jmespath
import pandas as pd
import requests
import streamlit as st
from html import unescape

# ========== Cấu hình trang ==========
st.set_page_config(page_title="JSON Grid Mapper (Ultra-Min)", page_icon="🧩", layout="wide")
st.title("🧩 JSON Grid Mapper (Ultra-Min) — Manual Context + Data Type + Config + Size")

# ---------- Helpers ----------
def normalize_url(u: str, base: str = "") -> str:
    u = (str(u) if u is not None else "").strip()
    if not u: return ""
    if u.startswith("//"): return "https:" + u
    if base and u.startswith("/"): return base.rstrip("/") + u
    return u

def extract_handle(full_url: str) -> str:
    try:
        from urllib.parse import urlparse
        p = urlparse(full_url)
        if "/products/" in p.path:
            return p.path.split("/products/", 1)[1].split("/", 1)[0]
    except Exception:
        pass
    return ""

def fetch_product_json(full_url: str, timeout=12.0, retries=2, sleep_sec=0.2):
    handle = extract_handle(full_url)
    if not handle: return None
    try:
        from urllib.parse import urlparse
        p = urlparse(full_url)
        origin = f"{p.scheme}://{p.netloc}"
    except Exception:
        origin = ""
    if not origin: return None

    sess = requests.Session()
    sess.headers.update({"User-Agent": "Mozilla/5.0 (JSON-Grid-Mapper-Ultra-Min)"})
    for url in (f"{origin}/products/{handle}.json", f"{origin}/products/{handle}.js"):
        for _ in range(max(1, retries)):
            try:
                r = sess.get(url, timeout=timeout)
                if r.ok:
                    j = r.json()
                    if isinstance(j, dict):
                        if isinstance(j.get("product"), dict):
                            return j["product"]
                        return j
            except Exception:
                pass
            time.sleep(sleep_sec)
    return None

def jmes(expr: str, data: Any, default: Any = "") -> Any:
    if not expr: return default
    try:
        val = jmespath.search(expr, data)
        return default if val is None else val
    except Exception:
        return default

def as_list(x: Any) -> List[Any]:
    if x is None: return []
    if isinstance(x, list): return x
    return [x]

def strip_html(s: str) -> str:
    if not s: return ""
    text = re.sub(r"<[^>]*>", " ", str(s))
    text = unescape(text)
    return re.sub(r"\s+", " ", text).strip()

def to_cell_str_safe(val) -> str:
    import json as _json
    if val is None: return ""
    if isinstance(val, list):
        return ", ".join([to_cell_str_safe(x) for x in val])
    if isinstance(val, dict):
        try:
            return _json.dumps(val, ensure_ascii=False, separators=(",", ":"))
        except Exception:
            return str(val)
    return str(val)

def to_number(val) -> Optional[float]:
    if val is None or (isinstance(val, float) and math.isnan(val)): return None
    if isinstance(val, (int, float)): return float(val)
    s = re.sub(r"[^\d\.\-]", "", str(val).strip())
    if s in ("", "-", "."): return None
    try: return float(s)
    except Exception: return None

def normalize_size(val):
    if val is None: return "", "text"
    s = str(val).strip()
    if s.isdigit():
        try: return int(s), "num"
        except Exception: return s.upper(), "text"
    return s.upper(), "text"

def save_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
    buf.seek(0)
    return buf.read()

def enriched_name(input_filename: str, out_dir: str) -> str:
    stem = Path(input_filename).stem
    return str(Path(out_dir) / f"{stem}_enriched.xlsx")

# ---------- Sidebar ----------
with st.sidebar:
    st.header("⚙️ Fetch")
    base_url = st.text_input("Base URL (khi Url là /products/...)", value="https://bitis.com.vn")
    throttle_ms = st.number_input("Delay giữa các JSON request (ms)", 0, 2000, 150, 50)

    st.markdown("---")
    st.header("🧩 JSON Paths")
    variants_path = st.text_input("JMESPath mảng variants (để sinh dòng biến thể)", value="variants")
    available_expr = st.text_input("JMESPath 'available' (lọc soldout nếu bật)", value="available")
    skip_soldout = st.checkbox("Bỏ biến thể hết hàng (available==false)", value=True)

    st.markdown("---")
    st.header("🖼️ Ảnh (tuỳ chọn)")
    enable_images = st.checkbox("Sinh dòng ẢNH (Url + Link ảnh)", value=False)
    images_path = st.text_input("JMESPath mảng images", value="images", disabled=not enable_images)
    image_url_expr = st.text_input("JMESPath trong item ảnh: URL", value="src || url", disabled=not enable_images)
    dedup_images = st.checkbox("Bỏ ảnh trùng trong cùng URL", value=True, disabled=not enable_images)

# ---------- 1) Upload TEMPLATE (dùng để cấu hình Grid) ----------
st.subheader("1) Upload TEMPLATE (CSV/XLSX)")
upl = st.file_uploader("Chọn file template (dùng để hiện Grid mapping)", type=["csv", "xlsx"])

df_template = None
if upl is not None:
    df_template = pd.read_csv(upl) if upl.name.lower().endswith(".csv") else pd.read_excel(upl)
    tmpl_cols = list(df_template.columns)
    st.success(f"Đã nạp template: {len(df_template)} dòng, {len(tmpl_cols)} cột.")

    # ---------- 2) Chọn cột khóa chính ----------
    st.subheader("2) Chọn cột khóa chính")
    key_col = st.selectbox("Cột khóa chính (Url)", options=tmpl_cols, index=0)

    # ---------- 3) JSON mẫu (tùy chọn) ----------
    st.subheader("3) (Tuỳ chọn) Dán JSON mẫu để tự test JMESPath")
    sample_json = st.text_area("JSON mẫu", height=140, placeholder='{"title":"...", "variants":[...], "images":[...]}')

    # ---------- 4) Grid mapping ----------
    st.subheader("4) Grid mapping: Column → (context_root, mapping_type, value, data_type)")
    st.caption("Context root = JMESPath trên JSON sản phẩm; đặc biệt: **__variant__** dùng biến thể hiện tại; để trống dùng toàn bộ JSON.")

    default_rows = []
    for c in tmpl_cols:
        default_rows.append({
            "column": c,
            "context_root": "",
            "mapping_type": "Ignore" if c == key_col else "JMESPath",
            "value": "",
            "data_type": "Auto"
        })
    cfg_df = pd.DataFrame(default_rows)

    c_imp, c_exp = st.columns(2)
    with c_imp:
        cfg_in = st.file_uploader("Nhập config (.json)", type=["json"], key="cfg_in_ultra_min")
        if cfg_in is not None:
            try:
                cfg_json = json.load(cfg_in)
                recs = []
                for c in tmpl_cols:
                    rec = next((r for r in cfg_json if r.get("column") == c), None)
                    if rec is None:
                        recs.append({"column": c, "context_root":"", "mapping_type":"Ignore" if c==key_col else "JMESPath",
                                     "value":"", "data_type":"Auto"})
                    else:
                        recs.append({
                            "column": c,
                            "context_root": rec.get("context_root",""),
                            "mapping_type": rec.get("mapping_type","Ignore"),
                            "value": rec.get("value",""),
                            "data_type": rec.get("data_type","Auto"),
                        })
                cfg_df = pd.DataFrame(recs)
                st.success("Đã nạp config mapping.")
            except Exception as e:
                st.error(f"Config không hợp lệ: {e}")

    edited_cfg = st.data_editor(
        cfg_df,
        column_config={
            "column": st.column_config.TextColumn("Cột (template)", disabled=True),
            "context_root": st.column_config.TextColumn("Context root (JMESPath / __variant__ / blank)"),
            "mapping_type": st.column_config.SelectboxColumn("Kiểu", options=["JMESPath","Literal","Ignore"]),
            "value": st.column_config.TextColumn("JMESPath expr / Literal text"),
            "data_type": st.column_config.SelectboxColumn("Data type", options=["Auto","Text","Integer","Decimal","Price","Size"]),
        },
        hide_index=True,
        use_container_width=True,
        height=480
    )

    with c_exp:
        if st.button("⬇️ Export config (.json)", use_container_width=True, key="btn_export_cfg"):
            st.download_button(
                "Tải config",
                data=json.dumps(edited_cfg.to_dict(orient="records"), ensure_ascii=False, indent=2),
                file_name="json_grid_ultra_min_config.json",
                mime="application/json",
                key=f"dl_cfg_{uuid.uuid4()}",
                use_container_width=True
            )

    # Chọn cột nhận link ảnh (trước khi Run)
    image_sink_cols_template = []
    if enable_images:
        st.subheader("Chọn cột nhận link ảnh")
        image_sink_cols_template = st.multiselect(
            "Cột sẽ ghi link ảnh (1 hoặc nhiều cột — thường chỉ 1)",
            options=tmpl_cols,
            default=[c for c in tmpl_cols if "link" in c.lower() and ("hình" in c.lower() or "image" in c.lower())] or [],
            key="image_sink_cols"
        )

    # ---------- 4.5) NHẬP NHIỀU FILE DỮ LIỆU ----------
    st.subheader("4.5) 📂 Dữ liệu đầu vào (có thể chọn nhiều file Excel)")
    output_dir = st.text_input("Thư mục xuất (sẽ tự tạo nếu chưa có)", value="exports")
    uploaded_inputs = st.file_uploader(
        "Chọn 1 hoặc nhiều file dữ liệu (.xlsx/.xls) — schema nên giống template",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="multi_inputs"
    )

    # ---------- 5) Run ----------
    st.subheader("5) Chạy")
    if st.button("▶️ Bắt đầu", type="primary", use_container_width=True, key="run_btn"):
        # Hàm core xử lý cho 1 DataFrame (ứng với 1 file input)
        def run_for_dataframe(df_current: pd.DataFrame, filename: str):
            cols = list(df_current.columns)

            if key_col not in cols:
                st.warning(f"File `{filename}` không có cột khóa `{key_col}` — bỏ qua.")
                return None, None

            # Map config theo cột của file hiện tại (dựa trên config từ template)
            cfg_by_col = {r["column"]: r.to_dict() for _, r in edited_cfg.iterrows()}
            col_map = {}
            for c in cols:
                base = cfg_by_col.get(c)
                if base is None:
                    col_map[c] = {
                        "column": c,
                        "context_root": "",
                        "mapping_type": "Ignore" if c == key_col else "JMESPath",
                        "value": "",
                        "data_type": "Auto"
                    }
                else:
                    col_map[c] = base

            # Ảnh: cột nhận ảnh = giao giữa config template và cột hiện thời
            image_sink_cols = []
            if enable_images and image_sink_cols_template:
                image_sink_cols = [c for c in image_sink_cols_template if c in cols]

            out_rows: List[pd.Series] = []

            for _, row in df_current.iterrows():
                url_raw = str(row.get(key_col) or "").strip()
                if not url_raw:
                    continue
                full_url = normalize_url(url_raw, base_url)
                prod = fetch_product_json(full_url)
                if throttle_ms: time.sleep(throttle_ms/1000.0)
                if not prod:
                    continue

                # variants
                try:
                    variants = as_list(jmespath.search(variants_path, prod))
                except Exception:
                    variants = []

                if skip_soldout and available_expr:
                    kept = []
                    for v in variants:
                        try:
                            av = jmespath.search(available_expr, v)
                            if isinstance(av, bool) and not av:
                                continue
                        except Exception:
                            pass
                        kept.append(v)
                    variants = kept

                # Fanout nếu có __fanout__:PATH trong grid
                fanout_spec = None
                for _, _r in edited_cfg.iterrows():
                    _cr = str(_r.get("context_root") or "").strip()
                    if _cr.startswith("__fanout__:"):
                        fanout_spec = _cr.split(":", 1)[1].strip()
                        if fanout_spec:
                            break

                items = variants
                if fanout_spec:
                    try:
                        items = as_list(jmes(fanout_spec, prod, []))
                    except Exception:
                        items = []
                    if skip_soldout and available_expr and fanout_spec.strip() == (variants_path or "").strip():
                        _kept = []
                        for v in items:
                            try:
                                av = jmespath.search(available_expr, v)
                                if isinstance(av, bool) and not av:
                                    continue
                            except Exception:
                                pass
                            _kept.append(v)
                        items = _kept

                def build_row(ctx_variant: Optional[dict]) -> pd.Series:
                    out = row.copy()
                    out[key_col] = url_raw
                    for c in cols:
                        if c == key_col:
                            continue
                        cfg = col_map.get(c, {})
                        mtype = cfg.get("mapping_type","Ignore")
                        valdef = cfg.get("value","")
                        ctx_root = (cfg.get("context_root","") or "").strip()

                        if mtype == "Ignore":
                            continue

                        # alias __fanout__:anything -> __fanout__
                        if ctx_root.startswith("__fanout__:"):
                            ctx_root = "__fanout__"

                        # Xác định context
                        if ctx_root in ("__fanout__", "__variant__") and ctx_variant is not None:
                            ctx = ctx_variant
                        elif ctx_root == "":
                            ctx = prod
                        else:
                            ctx = jmes(ctx_root, prod, {})
                            if ctx in (None, ""):
                                ctx = {}

                        # Lấy giá trị
                        if mtype == "Literal":
                            val = valdef
                        else:
                            val = jmes(valdef, ctx, "")

                        out[c] = to_cell_str_safe(val)
                    return out

                if items:
                    for it in items:
                        out_rows.append(build_row(it))
                else:
                    out_rows.append(build_row(None))

                # Ảnh: mỗi ảnh 1 dòng Url + link ảnh
                if enable_images and image_sink_cols:
                    try:
                        imgs = as_list(jmespath.search(images_path, prod))
                    except Exception:
                        imgs = []
                    seen = set()
                    for it in imgs:
                        url_img = str(jmes(image_url_expr, it, "") or "").strip()
                        if url_img.startswith("//"):
                            url_img = "https:" + url_img
                        if not url_img:
                            continue
                        if dedup_images and url_img in seen:
                            continue
                        seen.add(url_img)

                        img_row = pd.Series({c:"" for c in cols}, dtype=object)
                        img_row[key_col] = url_raw
                        for ic in image_sink_cols:
                            img_row[ic] = url_img
                        out_rows.append(img_row)

            if not out_rows:
                return None, None

            df_out = pd.DataFrame(out_rows, columns=cols)

            # Ép kiểu theo Data Type
            data_type_map: Dict[str, str] = {c: (col_map.get(c, {}).get("data_type", "Auto") or "Auto") for c in cols}
            for c in cols:
                if c == key_col: continue
                dtype = data_type_map.get(c, "Auto")
                if dtype == "Integer":
                    df_out[c] = df_out[c].apply(to_number).apply(lambda x: int(x) if isinstance(x,(int,float)) and not math.isnan(x) else x)
                elif dtype in ("Decimal", "Price"):
                    df_out[c] = df_out[c].apply(to_number)
                elif dtype == "Text":
                    df_out[c] = df_out[c].map(lambda x: "" if x is None else str(x))
                elif dtype == "Size":
                    df_out[c] = df_out[c].map(lambda x: normalize_size(x)[0])
                else:
                    pass

            # Ghi Excel vào bytes
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df_out.to_excel(writer, index=False, sheet_name="Sheet1")
                ws = writer.sheets["Sheet1"]

                col_index = {name: idx+1 for idx, name in enumerate(df_out.columns)}
                for c, dtype in data_type_map.items():
                    if c not in col_index: continue
                    col_idx = col_index[c]

                    if dtype == "Integer":
                        nf = "0"
                        for r in range(2, ws.max_row + 1):
                            cell = ws.cell(r, col_idx)
                            if cell.value in (None, ""): continue
                            try:
                                cell.value = int(float(cell.value))
                                cell.number_format = nf
                            except Exception:
                                pass
                    elif dtype == "Decimal":
                        nf = "0.00"
                        for r in range(2, ws.max_row + 1):
                            cell = ws.cell(r, col_idx)
                            if cell.value in (None, ""): continue
                            try:
                                cell.value = float(cell.value)
                                cell.number_format = nf
                            except Exception:
                                pass
                    elif dtype == "Price":
                        nf = "#,##0"
                        for r in range(2, ws.max_row + 1):
                            cell = ws.cell(r, col_idx)
                            if cell.value in (None, ""): continue
                            try:
                                cell.value = float(cell.value)
                                cell.number_format = nf
                            except Exception:
                                pass
                    elif dtype == "Size":
                        for r in range(2, ws.max_row + 1):
                            cell = ws.cell(r, col_idx)
                            val = cell.value
                            if val in (None, ""): continue
                            s = str(val).strip()
                            if s.isdigit():
                                try: cell.value = int(s)
                                except Exception: pass
                                cell.number_format = "0"
                            else:
                                try: cell.value = s.upper()
                                except Exception: pass
                                cell.number_format = "@"
                    else:
                        pass

            buf.seek(0)
            return df_out, buf

        # ----- Chuẩn bị thư mục xuất -----
        Path(output_dir).mkdir(parents=True, exist_ok=True)

        # Nếu người dùng không chọn nhiều file input => fallback xử lý ngay template
        files_to_process = uploaded_inputs if uploaded_inputs else [upl]
        labels = ["(template)" if not uploaded_inputs else f.name for f in files_to_process]

        st.markdown("### 🚀 Kết quả xử lý")
        for up, label in zip(files_to_process, labels):
            with st.expander(f"📄 {label}", expanded=True):
                try:
                    # Đọc DataFrame của file hiện tại
                    df_current = pd.read_excel(up) if up.name.lower().endswith((".xlsx",".xls")) else pd.read_csv(up)

                    df_out, buf = run_for_dataframe(df_current, up.name)
                    if df_out is None or buf is None:
                        st.warning(f"Không có dữ liệu sau khi mapping cho `{label}`.")
                        continue

                    # Lưu file ra thư mục exports/<stem>_enriched.xlsx
                    out_path = enriched_name(up.name, output_dir)
                    with open(out_path, "wb") as f:
                        f.write(buf.getvalue())

                    st.success(f"Đã tạo: {out_path}")
                    st.dataframe(df_out.head(200), use_container_width=True)
                    st.download_button(
                        f"⬇️ Tải {Path(out_path).name}",
                        data=buf.getvalue(),
                        file_name=Path(out_path).name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"dl_{uuid.uuid4()}",
                    )
                except Exception as e:
                    st.error(f"Lỗi khi xử lý `{label}`: {e}")
