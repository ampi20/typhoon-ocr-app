import os, io, re, html, json, time, base64, tempfile
import fitz
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from pypdf import PdfReader
from docx import Document
from typhoon_ocr import ocr_document

# ส่วนที่ 1: ไลบรารี + ฟังก์ชันกรองคำบรรยายภาพ/จัดหน้า A4 + ไฟล์ส่งออก (Word, Excel, HTML, Text)
def parse_content(raw_text):
    # ลบแท็กภาพและข้อความบรรยายภาพทุกรูปแบบที่ AI สร้างขึ้น
    raw_text = re.sub(r'!\[.*?\]\(.*?\)', '', raw_text, flags=re.DOTALL)
    raw_text = re.sub(r'<figure.*?>.*?</figure>|<img[^>]*>', '', raw_text, flags=re.DOTALL | re.IGNORECASE)
    raw_text = re.sub(r'\[(?:Image|Photo|Figure|Illustration|Logo|Signature|รูปภาพ|ภาพประกอบ|ภาพ|โลโก้|ลายเซ็น).*?\]', '', raw_text, flags=re.IGNORECASE)
    raw_text = re.sub(r'\((?:Image|Photo|Figure|รูปภาพ|ภาพประกอบ).*?\)', '', raw_text, flags=re.IGNORECASE)

    blocks = []
    for part in re.split(r'(<table.*?>.*?</table>)', raw_text, flags=re.DOTALL | re.IGNORECASE):
        part = part.strip()
        if not part: continue
        if part.lower().startswith("<table"):
            rows = [[td.get_text(" ", strip=True) for td in tr.find_all(["td", "th"])] for tr in BeautifulSoup(part, "html.parser").find_all("tr")]
            rows = [r for r in rows if r]
            if rows: blocks.append({"type": "table", "data": rows})
        else:
            txt = html.unescape(re.sub(r'<[^>]+>', '', re.sub(r'</(p|div|h[1-6]|li)>|<br\s*/?>', '\n', part, flags=re.IGNORECASE)))
            md_rows, lines = [], []
            for l in [x.strip() for x in txt.split("\n") if x.strip()]:
                if re.match(r'^(?:Image|Figure|Caption|คำอธิบายภาพ|ภาพแสดง|รูปภาพแสดง|ภาพประกอบ)\s*[:：]', l, flags=re.IGNORECASE):
                    continue
                if l.startswith("|") and l.endswith("|"):
                    if not all(set(c.strip()) <= set("-:") for c in l.strip("|").split("|")):
                        md_rows.append([c.strip() for c in l.strip("|").split("|")])
                else:
                    if md_rows: blocks.append({"type": "table", "data": md_rows}); md_rows = []
                    lines.append(l)
            if md_rows: blocks.append({"type": "table", "data": md_rows})
            if lines: blocks.append({"type": "text", "data": "\n".join(lines)})
    return blocks

def render_rich_html(results, page_imgs=None):
    out = ["""<style>.ocr-tbl{width:100%;border-collapse:collapse;margin:12px 0;font-size:14px}.ocr-tbl td{border:1px solid #888;padding:6px 10px;vertical-align:top}.ocr-tbl tr:first-child{background:rgba(128,128,128,.15);font-weight:700}</style>"""]
    for p, raw in results.items():
        if len(results) > 1: out.append(f"<h4>📄 หน้าที่ {p}</h4>")
        for b in parse_content(raw):
            if b["type"] == "text":
                out.extend(f"<p style='margin:4px 0'>{html.escape(l)}</p>" for l in b["data"].split("\n"))
            else:
                mc = max(len(r) for r in b["data"])
                out.append("<table class='ocr-tbl'>" + "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in r + [""] * (mc - len(r))) + "</tr>" for r in b["data"]) + "</table>")
        if page_imgs and p in page_imgs:
            out.extend(page_imgs[p])
        if len(results) > 1: out.append("<hr style='margin:16px 0;border-color:#555'>")
    return "".join(out)

def render_a4_html(results, for_download=False, page_imgs=None):
    css = """<style>
    .a4-wrap{background:#e5e7eb;padding:16px;border-radius:8px}
    .a4-page{background:#fff;color:#000;width:100%;max-width:794px;min-height:1123px;padding:42px 48px;margin:0 auto 24px auto;box-shadow:0 4px 12px rgba(0,0,0,.25);font-family:'Sarabun',sans-serif;font-size:13.5px;line-height:1.45;box-sizing:border-box}
    .a4-title{text-align:center;font-weight:700;font-size:15px;margin:0 0 8px 0;line-height:1.4}
    .a4-indent{text-indent:48px;margin:0 0 12px 0;text-align:justify}
    .a4-p{margin:0 0 6px 0}
    .a4-page table{width:100%;border-collapse:collapse;margin:8px 0;font-size:12.5px;table-layout:auto;word-wrap:break-word}
    .a4-page th{border:1px solid #222;padding:6px 8px;text-align:center;vertical-align:middle;font-weight:700;background:#f8fafc}
    .a4-page td{border:1px solid #222;padding:5px 8px;vertical-align:top}
    .a4-subhead{font-weight:700;background:#f9fafb}
    @media print{.a4-wrap{background:none;padding:0}.a4-page{box-shadow:none;margin:0;page-break-after:always}}
    </style>"""

    pages_out = []
    for p, raw in results.items():
        clean_raw = re.sub(r'^```html\s*|\s*```$', '', raw.strip(), flags=re.IGNORECASE)
        blocks = parse_content(clean_raw)
        html_parts = []

        for b in blocks:
            if b["type"] == "text":
                for idx, line in enumerate(b["data"].split("\n")):
                    line = line.strip()
                    if not line: continue
                    if line.startswith("#"):
                        title_txt = re.sub(r'^#+\s*', '', line)
                        html_parts.append(f'<div class="a4-title">{html.escape(title_txt)}</div>')
                    elif idx == 0 and len(line) > 40:
                        html_parts.append(f'<p class="a4-indent">{html.escape(line)}</p>')
                    else:
                        html_parts.append(f'<p class="a4-p">{html.escape(line)}</p>')
            else:
                rows = b["data"]
                if not rows: continue
                max_cols = max(len(r) for r in rows)
                tbl_html = ["<table>"]
                for r_idx, r in enumerate(rows):
                    non_empty = [c for c in r if c.strip()]
                    if r_idx == 0:
                        cells = "".join(f"<th>{html.escape(c)}</th>" for c in r + [""] * (max_cols - len(r)))
                        tbl_html.append(f"<tr>{cells}</tr>")
                    elif len(non_empty) == 1 and max_cols > 1 and not non_empty[0].isdigit():
                        indent_style = "padding-left:28px;" if r[0] == "" and len(r) > 1 else ""
                        tbl_html.append(f"<tr><td colspan='{max_cols}' class='a4-subhead' style='{indent_style}'>{html.escape(non_empty[0])}</td></tr>")
                    else:
                        padded = r + [""] * (max_cols - len(r))
                        row_cells = []
                        for c_idx, val in enumerate(padded):
                            is_num_col = (c_idx == 0 and len(val) <= 5) or (c_idx == max_cols - 1 and re.match(r'^[\d,\.\-\s\u0E50-\u0E59]+$', val))
                            align = "text-align:center;" if is_num_col else ""
                            row_cells.append(f"<td style='{align}'>{html.escape(val)}</td>")
                        tbl_html.append(f"<tr>{''.join(row_cells)}</tr>")
                tbl_html.append("</table>")
                html_parts.append("".join(tbl_html))

        if page_imgs and p in page_imgs:
            html_parts.extend(page_imgs[p])
        pages_out.append(f'<div class="a4-page">{"".join(html_parts)}</div>')

    body_html = f'{css}<div class="a4-wrap">{"".join(pages_out)}</div>'
    if for_download:
        return f'<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><title>Typhoon OCR Layout</title><link href="https://googleapis.com" rel="stylesheet"></head><body style="margin:0;background:#e5e7eb">{body_html}</body></html>'
    return body_html

def create_docx(results):
    doc = Document()
    for p, raw in results.items():
        if len(results) > 1: doc.add_heading(f"หน้าที่ {p}", level=2)
        for b in parse_content(raw):
            if b["type"] == "text":
                for l in b["data"].split("\n"): doc.add_paragraph(l)
            else:
                rows = b["data"]
                tbl = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
                tbl.style = "Table Grid"
                for ri, r in enumerate(rows):
                    for ci, val in enumerate(r): tbl.cell(ri, ci).text = val
                doc.add_paragraph("")
        if len(results) > 1: doc.add_page_break()
    buf = io.BytesIO(); doc.save(buf); return buf.getvalue()

def create_excel(results):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        has_sheet = False
        for p, raw in results.items():
            rows = []
            for b in parse_content(raw):
                rows.extend([[l] for l in b["data"].split("\n")] if b["type"] == "text" else b["data"] + [[]])
            if rows:
                mc = max(len(r) for r in rows)
                pd.DataFrame([r + [""] * (mc - len(r)) for r in rows]).to_excel(writer, sheet_name=f"Page_{p}", index=False, header=False)
                has_sheet = True
        if not has_sheet:
            pd.DataFrame([["(ไม่พบข้อความในหน้าที่เลือก)"]]).to_excel(writer, sheet_name="Page_1", index=False, header=False)
    return buf.getvalue()

def to_clean_text(raw):
    return "\n".join(b["data"] if b["type"] == "text" else "\n".join("\t".join(r) for r in b["data"]) for b in parse_content(raw))

# ส่วนที่ 2: ฟังก์ชันอ่านภาพ/ดึงรูปจาก PDF + ป๊อปอัปเต็มจอ + ระบบ OCR อัตโนมัติ + ส่วนเลือกหน้า
def parse_page_range(text, max_p):
    res = set()
    for part in text.split(","):
        part = part.strip()
        if "-" in part:
            try:
                a, b = map(int, part.split("-", 1))
                res.update(p for p in range(min(a, b), max(a, b) + 1) if 1 <= p <= max_p)
            except ValueError: pass
        elif part.isdigit() and 1 <= int(part) <= max_p: res.add(int(part))
    return res

@st.cache_data(show_spinner=False)
def get_pdf_img(pdf_bytes, page_num):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    return doc.load_page(page_num - 1).get_pixmap(dpi=150).tobytes("png")

def extract_page_images_b64(pdf_bytes, page_num):
    imgs = []
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc.load_page(page_num - 1)
    for img_info in page.get_images(full=True):
        xref = img_info[0]
        base_img = doc.extract_image(xref)
        if base_img["width"] >= 40 and base_img["height"] >= 40:
            b64 = base64.b64encode(base_img["image"]).decode("utf-8")
            ext = base_img["ext"]
            imgs.append(f'<div style="text-align:center;margin:10px 0;"><img src="data:image/{ext};base64,{b64}" style="max-width:85%;height:auto;border-radius:4px;"></div>')
    return imgs

@st.dialog("🔍 ดูภาพขนาดเต็มหน้าจอ", width="large")
def show_fullscreen_img(img_bytes, title_text):
    st.caption(title_text)
    fz = st.slider("ปรับขนาดขยาย (%)", min_value=50, max_value=300, value=100, step=25, key="fs_img_z")
    b64_full = base64.b64encode(img_bytes).decode()
    st.markdown(f'<div style="height:78vh;overflow:auto;border:1px solid #444;border-radius:8px;padding:8px;text-align:center;"><img src="data:image/png;base64,{b64_full}" style="width:{fz}%;max-width:none;height:auto;"></div>', unsafe_allow_html=True)

@st.dialog("📄 ดูผลลัพธ์เอกสารเต็มหน้าจอ", width="large")
def show_fullscreen_doc(html_content, title_text):
    st.caption(title_text)
    fz = st.slider("ปรับขนาดขยาย (%)", min_value=50, max_value=300, value=100, step=25, key="fs_doc_z")
    st.markdown(f'<div style="height:78vh;overflow:auto;border:1px solid #444;border-radius:8px;padding:12px;"><div style="zoom:{fz}%;">{html_content}</div></div>', unsafe_allow_html=True)

def safe_ocr(file_path, api_key, task_type="structure", page_num=1):
    os.environ["TYPHOON_OCR_API_KEY"] = api_key
    img_tmp_path = None
    api_task = "structure" if task_type == "layout" else task_type
    if file_path.lower().endswith(".pdf"):
        doc = fitz.open(file_path)
        pix = doc.load_page(page_num - 1).get_pixmap(dpi=160)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as img_tmp:
            img_tmp.write(pix.tobytes("png"))
            img_tmp_path = img_tmp.name
        target_path = img_tmp_path
    else:
        target_path = file_path

    try:
        for attempt in range(3):
            try:
                return ocr_document(pdf_or_image_path=target_path, task_type=api_task, page_num=1)
            except Exception as e:
                err_msg = str(e).lower()
                if "unterminated" in err_msg or "json" in err_msg or "escape" in err_msg or "expecting value" in err_msg or "429" in err_msg or "timeout" in err_msg:
                    if attempt == 0:
                        time.sleep(3); continue
                    elif attempt == 1:
                        time.sleep(3); api_task = "default"; continue
                raise e
    finally:
        if img_tmp_path and os.path.exists(img_tmp_path):
            os.remove(img_tmp_path)

st.set_page_config(page_title="Typhoon OCR", page_icon="🌪️", layout="wide")
st.title("🌪️ แอปแปลงภาพและ PDF ด้วย Typhoon OCR")

with st.sidebar:
    try: def_key = st.secrets.get("TYPHOON_OCR_API_KEY", "")
    except Exception: def_key = ""
    api_key = st.text_input("ใส่ Typhoon API Key", value=def_key, type="password")
    task_type = st.selectbox(
        "โหมดการอ่าน",
        ["layout", "structure", "default"],
        format_func=lambda x: {
            "layout": "🎨 จัดรูปแบบเหมือนต้นฉบับ (กระดาษ A4)",
            "structure": "📊 เน้นโครงสร้างและตาราง",
            "default": "📝 ข้อความทั่วไป"
        }[x]
    )

up_file = st.file_uploader("เลือกไฟล์ภาพหรือ PDF", type=["png", "jpg", "jpeg", "pdf"])

if up_file:
    f_bytes = up_file.getvalue()
    b_name, f_ext = os.path.splitext(up_file.name)
    is_pdf = f_ext.lower() == ".pdf"

    if st.session_state.get("cur_file") != up_file.name:
        st.session_state.update({"cur_file": up_file.name, "p_view": 1, "sel_set": {1}, "zoom": 100, "zoom_r": 100})
    st.session_state.setdefault("zoom", 100)
    st.session_state.setdefault("zoom_r", 100)

    top_l, top_r = st.columns(2)
    with top_l:
        st.subheader("📄 เอกสารต้นฉบับ")
        if not is_pdf:
            pages = [1]
        else:
            total = len(PdfReader(io.BytesIO(f_bytes)).pages)
            all_p = list(range(1, total + 1))
            b1, b2, b3 = st.columns((1.2, 1, 1.5))
            if b1.button(f"✅ ทั้งหมด ({total})", use_container_width=True): st.session_state["sel_set"] = set(all_p); st.rerun()
            if b2.button("🗑️ ล้าง", use_container_width=True): st.session_state["sel_set"] = set(); st.rerun()
            rng = b3.text_input("ช่วงหน้า", placeholder="เช่น 1-5, 10", label_visibility="collapsed")
            if rng and st.session_state.get("last_rng") != rng:
                st.session_state["last_rng"] = rng
                parsed = parse_page_range(rng, total)
                if parsed: st.session_state["sel_set"] = parsed; st.rerun()

            grid_box = st.container(height=180, border=True) if total > 21 else st.container()
            with grid_box:
                for start in range(0, total, 7):
                    row_cols = st.columns(7)
                    for idx, p_num in enumerate(all_p[start : start + 7]):
                        is_sel = p_num in st.session_state["sel_set"]
                        if row_cols[idx].button(str(p_num), key=f"pb_{p_num}", type="primary" if is_sel else "secondary", use_container_width=True):
                            st.session_state["sel_set"].remove(p_num) if is_sel else st.session_state["sel_set"].add(p_num); st.rerun()

            pages = sorted(st.session_state["sel_set"])
            if pages: st.caption(f"📌 เลือกไว้ {len(pages)} หน้า: {', '.join(map(str, pages[:15]))}{' ...' if len(pages) > 15 else ''}")

# ส่วนที่ 3: ปุ่มแปลงข้อความ + ดาวน์โหลด + แสดงภาพและผลลัพธ์ความสูงเท่ากัน (695px) + ปุ่มซูม 2 ฝั่ง
    with top_r:
        st.subheader("📝 ผลลัพธ์ข้อความ")
        if is_pdf and not pages:
            st.warning("⚠️ กรุณาเลือกเลขหน้าอย่างน้อย 1 หน้าทางด้านซ้าย")
        elif st.button(f"🚀 เริ่มแปลงข้อความ ({len(pages)} หน้า)" if is_pdf else "🚀 เริ่มแปลงข้อความ", type="primary", use_container_width=True):
            if not api_key: st.error("กรุณาใส่ API Key ก่อนครับ")
            else:
                with tempfile.NamedTemporaryFile(delete=False, suffix=f_ext) as tmp:
                    tmp.write(f_bytes); tmp_path = tmp.name
                try:
                    raw_res, clean_list = {}, []
                    bar, status = st.progress(0), st.empty()
                    for i, p in enumerate(pages):
                        status.text(f"⏳ กำลังอ่านหน้าที่ {p} ({i + 1}/{len(pages)})...")
                        raw = safe_ocr(tmp_path, api_key.strip(), task_type=task_type, page_num=p)
                        raw_res[p] = raw
                        clean_list.append(f"--- หน้าที่ {p} ---\n{to_clean_text(raw)}" if is_pdf else to_clean_text(raw))
                        bar.progress((i + 1) / len(pages))
                        if i < len(pages) - 1: time.sleep(3.5)
                    status.success("✅ แปลงข้อความเสร็จสมบูรณ์!")
                    st.session_state.update({"raw_res": raw_res, "clean_txt": "\n\n".join(clean_list), "name": b_name, "mode": task_type})
                except Exception as e: st.error(f"Error: {e}")
                finally:
                    if os.path.exists(tmp_path): os.remove(tmp_path)

        if "raw_res" in st.session_state:
            c1, c2, c3, c4 = st.columns(4)
            c1.download_button("📘 Word (.docx)", create_docx(st.session_state["raw_res"]), f"{st.session_state['name']}.docx", use_container_width=True)
            c2.download_button("📗 Excel (.xlsx)", create_excel(st.session_state["raw_res"]), f"{st.session_state['name']}.xlsx", use_container_width=True)
            c3.download_button("🌐 หน้า A4 (.html)", render_a4_html(st.session_state["raw_res"], True), f"{st.session_state['name']}.html", mime="text/html", use_container_width=True)
            c4.download_button("📄 Text (.txt)", st.session_state["clean_txt"], f"{st.session_state['name']}.txt", use_container_width=True)

    st.divider()
    view_l, view_r = st.columns(2)
    with view_l:
        if is_pdf and total > 1:
            n1, n2, n3, z1, z2, z3, fs_col = st.columns((0.8, 2.0, 0.8, 0.7, 0.9, 0.7, 0.7))
            n1.button("⬅️", key="prev_p", help="หน้าก่อนหน้า", use_container_width=True, disabled=(st.session_state["p_view"] <= 1), on_click=lambda: st.session_state.update({"p_view": st.session_state["p_view"] - 1}))
            n2.selectbox("ดูหน้า", all_p, key="p_view", format_func=lambda x: f"หน้า {x}/{total}", label_visibility="collapsed")
            n3.button("➡️", key="next_p", help="หน้าถัดไป", use_container_width=True, disabled=(st.session_state["p_view"] >= total), on_click=lambda: st.session_state.update({"p_view": st.session_state["p_view"] + 1}))
        else:
            _, z1, z2, z3, fs_col = st.columns((3.0, 0.7, 0.9, 0.7, 0.7))

        if z1.button("➖", key="z_out", help="ย่อภาพ", use_container_width=True, disabled=(st.session_state["zoom"] <= 50)): st.session_state["zoom"] -= 25; st.rerun()
        if z2.button(f"{st.session_state['zoom']}%", key="z_reset", help="รีเซ็ตขนาด 100%", use_container_width=True): st.session_state["zoom"] = 100; st.rerun()
        if z3.button("➕", key="z_in", help="ขยายภาพ", use_container_width=True, disabled=(st.session_state["zoom"] >= 300)): st.session_state["zoom"] += 25; st.rerun()

        try:
            img_b = f_bytes if not is_pdf else get_pdf_img(f_bytes, st.session_state["p_view"])
            if fs_col.button("⛶", key="fs_btn", help="ขยายเต็มหน้าจอ", use_container_width=True):
                show_fullscreen_img(img_b, f"📄 {up_file.name} — หน้าที่ {st.session_state['p_view']}/{total}" if is_pdf else f"🖼️ {up_file.name}")
            b64 = base64.b64encode(img_b).decode()
            st.markdown(f'<div style="height:695px;overflow:auto;border:1px solid #444;border-radius:8px;padding:8px;"><img src="data:image/png;base64,{b64}" style="width:{st.session_state["zoom"]}%;max-width:none;height:auto;"></div>', unsafe_allow_html=True)
        except Exception as e:
            st.error(f"ไม่สามารถแสดงตัวอย่างภาพได้: {e}")

    with view_r:
        if "raw_res" in st.session_state:
            _, zr1, zr2, zr3, fs_r = st.columns((3.0, 0.7, 0.9, 0.7, 0.7))
            if zr1.button("➖", key="zr_out", help="ย่อขนาดผลลัพธ์", use_container_width=True, disabled=(st.session_state["zoom_r"] <= 50)): st.session_state["zoom_r"] -= 25; st.rerun()
            if zr2.button(f"{st.session_state['zoom_r']}%", key="zr_reset", help="รีเซ็ตขนาด 100%", use_container_width=True): st.session_state["zoom_r"] = 100; st.rerun()
            if zr3.button("➕", key="zr_in", help="ขยายขนาดผลลัพธ์", use_container_width=True, disabled=(st.session_state["zoom_r"] >= 300)): st.session_state["zoom_r"] += 25; st.rerun()

            html_view = render_a4_html(st.session_state["raw_res"], False) if st.session_state.get("mode") == "layout" else render_rich_html(st.session_state["raw_res"])
            if fs_r.button("⛶", key="fs_r_btn", help="ขยายผลลัพธ์เต็มหน้าจอ", use_container_width=True):
                show_fullscreen_doc(html_view, f"📝 ผลลัพธ์: {st.session_state['name']}")

            zr_pct = st.session_state["zoom_r"]
            font_px = int(14 * (zr_pct / 100))

            t1, t2, t3 = st.tabs(["👁️ ตัวอย่างเอกสาร / กระดาษ A4", "📋 ข้อความล้วน (คัดลอก)", "💻 โค้ดดิบ / HTML ต้นฉบับ"])
            with t1:
                st.markdown(f'<div style="height:645px;overflow:auto;border:1px solid #444;border-radius:8px;padding:8px;"><div style="zoom:{zr_pct}%;">{html_view}</div></div>', unsafe_allow_html=True)
            with t2:
                st.markdown(f"<style>textarea[aria-label='ข้อความล้วน']{{font-size:{font_px}px !important;line-height:1.5 !important;}}</style>", unsafe_allow_html=True)
                st.text_area("ข้อความล้วน", st.session_state["clean_txt"], height=645, label_visibility="collapsed")
            with t3:
                st.markdown(f"<style>textarea[aria-label='โค้ดดิบ HTML']{{font-size:{font_px}px !important;line-height:1.5 !important;}}</style>", unsafe_allow_html=True)
                raw_combined = "\n\n".join(f"--- หน้าที่ {p} ---\n{txt}" if is_pdf else txt for p, txt in st.session_state["raw_res"].items())
                st.text_area("โค้ดดิบ HTML", raw_combined, height=645, label_visibility="collapsed")
        else:
            st.markdown('<div style="height:695px;border:1px solid #444;border-radius:8px;padding:16px;color:#aaa;">👈 เลือกหน้าที่ต้องการทางด้านซ้าย แล้วกดปุ่ม <b>เริ่มแปลงข้อความ</b> ด้านบนเพื่อดูผลลัพธ์ตรงนี้</div>', unsafe_allow_html=True)
