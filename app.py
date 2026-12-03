import os, io, re, html, time, base64, tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
import fitz
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from pypdf import PdfReader
from docx import Document
from typhoon_ocr import ocr_document
from docx.shared import Pt

def parse_content(raw_text):
    if not raw_text: return []
    raw_text = re.sub(r'^```[a-zA-Z]*\s*|\s*```$', '', raw_text.strip())
    raw_text = re.sub(r'!\[[^\]]*\]\([^\)]*\)|<figure.*?>.*?</figure>|<img[^>]*>', '', raw_text, flags=re.DOTALL | re.IGNORECASE)
    raw_text = re.sub(r'\[(?:Image|Photo|Figure|Illustration|Logo|Signature|รูปภาพ|ภาพประกอบ|ภาพ|โลโก้|ลายเซ็น)[^\]]*\]', '', raw_text, flags=re.IGNORECASE)
    blocks = []
    for part in re.split(r'(<table.*?>.*?</table>)', raw_text, flags=re.DOTALL | re.IGNORECASE):
        part = part.strip()
        if not part: continue
        if part.lower().startswith("<table"):
            rows = [[td.get_text(" ", strip=True) for td in tr.find_all(["td", "th"])] for tr in BeautifulSoup(part, "html.parser").find_all("tr")]
            if any(rows): blocks.append({"type": "table", "data": [r for r in rows if r]})
        else:
            txt = html.unescape(re.sub(r'<[^>]+>', '', re.sub(r'</(p|div|h[1-6]|li)>|<br\s*/?>', '\n', part, flags=re.IGNORECASE)))
            md_rows, lines = [], []
            for l in [x.strip() for x in txt.split("\n") if x.strip()]:
                if re.match(r'^(?:Image|Figure|Caption|คำอธิบายภาพ|ภาพแสดง|รูปภาพแสดง|ภาพประกอบ)\s*[:：]', l, flags=re.IGNORECASE): continue
                if l.startswith("|") and l.endswith("|"):
                    if not all(set(c.strip()) <= set("-:") for c in l.strip("|").split("|")):
                        md_rows.append([c.strip() for c in l.strip("|").split("|")])
                else:
                    if md_rows: blocks.append({"type": "table", "data": md_rows}); md_rows = []
                    lines.append(l)
            if md_rows: blocks.append({"type": "table", "data": md_rows})
            if lines: blocks.append({"type": "text", "data": "\n".join(lines)})
    return blocks

def render_html(results, is_a4=True, for_download=False):
    if not is_a4:
        out = ["<style>.ocr-tbl{width:100%;border-collapse:collapse;margin:12px 0;font-size:14px;color:#eee}.ocr-tbl td{border:1px solid #888;padding:6px 10px;vertical-align:top}.ocr-tbl tr:first-child{background:rgba(128,128,128,.25);font-weight:700}</style><div style='color:#eee;font-family:sans-serif;'>"]
        for p, raw in results.items():
            if len(results) > 1: out.append(f"<h4>📄 หน้าที่ {p}</h4>")
            for b in parse_content(raw):
                if b["type"] == "text": out.extend(f"<p style='margin:4px 0'>{html.escape(l)}</p>" for l in b["data"].split("\n"))
                else:
                    mc = max(len(r) for r in b["data"])
                    out.append("<table class='ocr-tbl'>" + "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in r + [""]*(mc-len(r))) + "</tr>" for r in b["data"]) + "</table>")
        out.append("</div>")
        return "".join(out)

    css = "<style>.a4-wrap{background:#e5e7eb;padding:16px;border-radius:8px}.a4-page{background:#fff;color:#000;width:100%;max-width:794px;min-height:1123px;padding:42px 48px;margin:0 auto 24px;box-shadow:0 4px 12px rgba(0,0,0,.25);font-family:'Sarabun',sans-serif;font-size:13.5px;line-height:1.45;box-sizing:border-box}.a4-title{text-align:center;font-weight:700;font-size:15px;margin-bottom:8px}.a4-indent{text-indent:48px;margin:0 0 12px;text-align:justify}.a4-p{margin:0 0 6px}.a4-page table{width:100%;border-collapse:collapse;margin:8px 0;font-size:12.5px;word-wrap:break-word}.a4-page th,.a4-page td{border:1px solid #222;padding:5px 8px;vertical-align:top}.a4-page th{text-align:center;font-weight:700;background:#f8fafc}.a4-sub{font-weight:700;background:#f9fafb}@media print{.a4-wrap{background:none;padding:0}.a4-page{box-shadow:none;margin:0;page-break-after:always}}</style>"
    pages_out = []
    for p, raw in results.items():
        parts = []
        for b in parse_content(raw):
            if b["type"] == "text":
                for i, l in enumerate(b["data"].split("\n")):
                    if l.startswith("#"): parts.append(f'<div class="a4-title">{html.escape(re.sub(r"^#+\s*", "", l))}</div>')
                    elif i == 0 and len(l) > 40: parts.append(f'<p class="a4-indent">{html.escape(l)}</p>')
                    else: parts.append(f'<p class="a4-p">{html.escape(l)}</p>')
            else:
                rows = b["data"]
                mc = max(len(r) for r in rows)
                tbl = ["<table>"]
                for ri, r in enumerate(rows):
                    ne = [c for c in r if c.strip()]
                    if ri == 0: tbl.append("<tr>" + "".join(f"<th>{html.escape(c)}</th>" for c in r + [""]*(mc-len(r))) + "</tr>")
                    elif len(ne) == 1 and mc > 1 and not ne[0].isdigit():
                        tbl.append(f"<tr><td colspan='{mc}' class='a4-sub' style='{'padding-left:28px;' if r[0]=='' else ''}'>{html.escape(ne[0])}</td></tr>")
                    else:
                        cells = [f"<td style='{'text-align:center;' if (ci==0 and len(v)<=5) or (ci==mc-1 and re.match(r'^[\d,\.\-\s\u0E50-\u0E59]+$', v)) else ''}'>{html.escape(v)}</td>" for ci, v in enumerate(r + [""]*(mc-len(r)))]
                        tbl.append(f"<tr>{''.join(cells)}</tr>")
                parts.append("".join(tbl) + "</table>")
        pages_out.append(f'<div class="a4-page">{"".join(parts)}</div>')
    body = f'{css}<div class="a4-wrap">{"".join(pages_out)}</div>'
    return f'<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><link href="https://googleapis.com" rel="stylesheet"></head><body style="margin:0;background:#e5e7eb">{body}</body></html>' if for_download else body

def export_files(results):
    doc, xl_buf = Document(), io.BytesIO()
    style = doc.styles['Normal']
    style.font.name = 'TH SarabunPSK'
    style.font.size = Pt(16)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(2)
    style.paragraph_format.line_spacing = 1.15

    with pd.ExcelWriter(xl_buf, engine="openpyxl") as writer:
        has_sheet = False
        for p, raw in results.items():
            if len(results) > 1: doc.add_heading(f"หน้าที่ {p}", level=2)
            xl_rows = []
            for b in parse_content(raw):
                if b["type"] == "text":
                    joined = smart_join_lines(b["data"])
                    for l in joined.split("\n"): doc.add_paragraph(l); xl_rows.append([l])
                else:
                    rows = b["data"]
                    tbl = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows)); tbl.style = "Table Grid"
                    for ri, r in enumerate(rows):
                        for ci, v in enumerate(r): tbl.cell(ri, ci).text = v
                    doc.add_paragraph(""); xl_rows.extend(rows + [[]])
            if len(results) > 1: doc.add_page_break()
            if xl_rows:
                mc = max(len(r) for r in xl_rows)
                pd.DataFrame([r + [""]*(mc-len(r)) for r in xl_rows]).to_excel(writer, sheet_name=f"Page_{p}", index=False, header=False)
                has_sheet = True
        if not has_sheet: pd.DataFrame([["(ไม่พบข้อความ)"]]).to_excel(writer, sheet_name="Page_1", index=False, header=False)
    doc_buf = io.BytesIO(); doc.save(doc_buf)
    return doc_buf.getvalue(), xl_buf.getvalue()

def smart_join_lines(text_block):
    lines = [l.strip() for l in text_block.split("\n") if l.strip()]
    if not lines: return ""
    merged = [lines[0]]
    for line in lines[1:]:
        # ขึ้นบรรทัดใหม่เฉพาะบรรทัดที่เป็นหัวข้อ, เลขข้อ, หรือขึ้นต้นด้วยคำเฉพาะของหนังสือราชการ
        if re.match(r'^(?:#|\d+[\.\)]|[\-\•\*]|ส่วนงาน|ที่\s|วันที่|เรื่อง|เรียน|อ้างถึง|สิ่งที่ส่งมาด้วย|หมายเหตุ|ลงชื่อ|หน้า\s*\d)', line):
            merged.append(line)
        else:
            merged[-1] += " " + line
    return "\n".join(merged)

def to_clean_text(raw):
    out = []
    for b in parse_content(raw):
        if b["type"] == "text":
            out.append(smart_join_lines(b["data"]))
        else:
            out.append("\n".join("\t".join(r) for r in b["data"]))
    return "\n".join(out)

def parse_page_range(text, max_p):
    res = set()
    for part in text.split(","):
        part = part.strip()
        if "-" in part:
            try: a, b = map(int, part.split("-", 1)); res.update(p for p in range(min(a, b), max(a, b)+1) if 1 <= p <= max_p)
            except ValueError: pass
        elif part.isdigit() and 1 <= int(part) <= max_p: res.add(int(part))
    return res

@st.cache_data(show_spinner=False)
def get_pdf_img(pdf_bytes, page_num, dpi=150):
    return fitz.open(stream=pdf_bytes, filetype="pdf").load_page(page_num - 1).get_pixmap(dpi=dpi).tobytes("png")

@st.dialog("🔍 ดูขนาดเต็มหน้าจอ", width="large")
def show_fullscreen(content_html, title):
    st.caption(title)
    fz = st.slider("ปรับขนาดขยาย (%)", 50, 300, 100, 25, key="fs_zoom_slider")
    st.components.v1.html(f'<div style="zoom:{fz}%;">{content_html}</div>', height=650, scrolling=True)

def ocr_single_page(f_bytes, is_pdf, f_ext, api_key, task_type, page_num):
    os.environ["TYPHOON_OCR_API_KEY"] = api_key
    api_task = "structure" if task_type == "layout" else task_type
    img_bytes = get_pdf_img(f_bytes, page_num, dpi=150) if is_pdf else f_bytes
    suffix = ".png" if is_pdf else f_ext
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(img_bytes); tmp_path = tmp.name
    try:
        for attempt in range(3):
            try:
                return page_num, ocr_document(pdf_or_image_path=tmp_path, task_type=api_task, page_num=1)
            except Exception as e:
                if any(k in str(e).lower() for k in ["unterminated", "json", "escape", "expecting value", "429", "timeout"]):
                    time.sleep(2)
                    if attempt == 1: api_task = "default"
                    continue
                raise e
    finally:
        if os.path.exists(tmp_path): os.remove(tmp_path)

st.set_page_config(page_title="Typhoon OCR", page_icon="🌪️", layout="wide")
st.title("🌪️ แอปแปลงภาพและ PDF ด้วย Typhoon OCR")

with st.sidebar:
    try: def_key = st.secrets.get("TYPHOON_OCR_API_KEY", "")
    except Exception: def_key = ""
    api_key = st.text_input("ใส่ Typhoon API Key", value=def_key, type="password")
    task_type = st.selectbox("โหมดการอ่าน", ["layout", "structure", "default"], format_func=lambda x: {"layout": "🎨 จัดรูปแบบเหมือนต้นฉบับ (A4)", "structure": "📊 เน้นโครงสร้างและตาราง", "default": "📝 ข้อความทั่วไป"}[x])

up_file = st.file_uploader("เลือกไฟล์ภาพหรือ PDF", type=["png", "jpg", "jpeg", "pdf"])
if up_file:
    f_bytes, (b_name, f_ext) = up_file.getvalue(), os.path.splitext(up_file.name)
    is_pdf = f_ext.lower() == ".pdf"
    if st.session_state.get("cur_file") != up_file.name:
        st.session_state.update({"cur_file": up_file.name, "p_view": 1, "sel_set": {1}, "zoom": 100, "zoom_r": 100})
    for k in ("zoom", "zoom_r"): st.session_state.setdefault(k, 100)

    top_l, top_r = st.columns(2)
    with top_l:
        st.subheader("📄 เอกสารต้นฉบับ")
        if not is_pdf: pages = [1]
        else:
            total = len(PdfReader(io.BytesIO(f_bytes)).pages)
            all_p = list(range(1, total + 1))
            b1, b2, b3 = st.columns((1.2, 1, 1.5))
            if b1.button(f"✅ ทั้งหมด ({total})", key="sel_all_btn", use_container_width=True): st.session_state["sel_set"] = set(all_p); st.rerun()
            if b2.button("🗑️ ล้าง", key="clr_all_btn", use_container_width=True): st.session_state["sel_set"] = set(); st.rerun()
            rng = b3.text_input("ช่วงหน้า", placeholder="เช่น 1-5, 10", label_visibility="collapsed")
            if rng and st.session_state.get("last_rng") != rng:
                st.session_state["last_rng"] = rng
                if parsed := parse_page_range(rng, total): st.session_state["sel_set"] = parsed; st.rerun()
            with (st.container(height=180, border=True) if total > 21 else st.container()):
                for s in range(0, total, 7):
                    cols = st.columns(7)
                    for idx, p_num in enumerate(all_p[s:s+7]):
                        is_sel = p_num in st.session_state["sel_set"]
                        if cols[idx].button(str(p_num), key=f"pb_{p_num}", type="primary" if is_sel else "secondary", use_container_width=True):
                            st.session_state["sel_set"].remove(p_num) if is_sel else st.session_state["sel_set"].add(p_num); st.rerun()
            pages = sorted(st.session_state["sel_set"])
            if pages: st.caption(f"📌 เลือกไว้ {len(pages)} หน้า: {', '.join(map(str, pages[:15]))}{' ...' if len(pages)>15 else ''}")

    with top_r:
        st.subheader("📝 ผลลัพธ์ข้อความ")
        if is_pdf and not pages: st.warning("⚠️ กรุณาเลือกเลขหน้าอย่างน้อย 1 หน้าทางด้านซ้าย")
        elif st.button(f"🚀 เริ่มแปลงข้อความ ({len(pages)} หน้า)" if is_pdf else "🚀 เริ่มแปลงข้อความ", key="start_ocr_btn", type="primary", use_container_width=True):
            if not api_key: st.error("กรุณาใส่ API Key ก่อนครับ")
            else:
                try:
                    raw_res, bar, status = {}, st.progress(0), st.empty()
                    status.text(f"⏳ กำลังประมวลผล {len(pages)} หน้า...")
                    with ThreadPoolExecutor(max_workers=1) as executor:
                        futures = {executor.submit(ocr_single_page, f_bytes, is_pdf, f_ext, api_key.strip(), task_type, p): p for p in pages}
                        for done_idx, fut in enumerate(as_completed(futures), 1):
                            p_num, raw = fut.result()
                            raw_res[p_num] = raw
                            bar.progress(done_idx / len(pages))
                            status.text(f"⏳ เสร็จแล้ว {done_idx}/{len(pages)} หน้า...")
                    ordered_res = {p: raw_res[p] for p in sorted(raw_res)}
                    clean_txt = "\n\n".join(f"--- หน้าที่ {p} ---\n{to_clean_text(r)}" if is_pdf else to_clean_text(r) for p, r in ordered_res.items())
                    docx_b, xlsx_b = export_files(ordered_res)
                    status.success("✅ แปลงข้อความเสร็จสมบูรณ์!")
                    st.session_state.update({"raw_res": ordered_res, "clean_txt": clean_txt, "docx_b": docx_b, "xlsx_b": xlsx_b, "name": b_name, "mode": task_type})
                    st.rerun()
                except Exception as e: st.error(f"Error: {e}")

        if "raw_res" in st.session_state:
            c1, c2, c3, c4 = st.columns(4)
            c1.download_button("📘 Word", st.session_state["docx_b"], f"{st.session_state['name']}.docx", key="dl_docx", use_container_width=True)
            c2.download_button("📗 Excel", st.session_state["xlsx_b"], f"{st.session_state['name']}.xlsx", key="dl_xlsx", use_container_width=True)
            c3.download_button("🌐 หน้า A4", render_html(st.session_state["raw_res"], True, True), f"{st.session_state['name']}.html", mime="text/html", key="dl_html", use_container_width=True)
            c4.download_button("📄 Text", st.session_state["clean_txt"], f"{st.session_state['name']}.txt", key="dl_txt", use_container_width=True)

    st.divider()
    view_l, view_r = st.columns(2)
    with view_l:
        if is_pdf and total > 1:
            n1, n2, n3, z1, z2, z3, fs_l = st.columns((0.8, 2.0, 0.8, 0.7, 0.9, 0.7, 0.7))
            n1.button("⬅️", key="prev_p", use_container_width=True, disabled=(st.session_state["p_view"]<=1), on_click=lambda: st.session_state.update({"p_view": st.session_state["p_view"]-1}))
            n2.selectbox("ดูหน้า", all_p, key="p_view", format_func=lambda x: f"หน้า {x}/{total}", label_visibility="collapsed")
            n3.button("➡️", key="next_p", use_container_width=True, disabled=(st.session_state["p_view"]>=total), on_click=lambda: st.session_state.update({"p_view": st.session_state["p_view"]+1}))
        else:
            _, z1, z2, z3, fs_l = st.columns((3.0, 0.7, 0.9, 0.7, 0.7))
        if z1.button("➖", key="z_out", use_container_width=True, disabled=(st.session_state["zoom"]<=50)): st.session_state["zoom"] -= 25; st.rerun()
        if z2.button(f"{st.session_state['zoom']}%", key="z_rst", use_container_width=True): st.session_state["zoom"] = 100; st.rerun()
        if z3.button("➕", key="z_in", use_container_width=True, disabled=(st.session_state["zoom"]>=300)): st.session_state["zoom"] += 25; st.rerun()

        img_b = f_bytes if not is_pdf else get_pdf_img(f_bytes, st.session_state["p_view"])
        img_tag = f'<img src="data:image/png;base64,{base64.b64encode(img_b).decode()}" style="width:{st.session_state["zoom"]}%;max-width:none;height:auto;">'
        if fs_l.button("⛶", key="fs_l", use_container_width=True): show_fullscreen(f'<img src="data:image/png;base64,{base64.b64encode(img_b).decode()}" style="width:100%;">', up_file.name)
        st.markdown(f'<div style="height:695px;overflow:auto;border:1px solid #444;border-radius:8px;padding:8px;">{img_tag}</div>', unsafe_allow_html=True)

    with view_r:
        if "raw_res" in st.session_state:
            _, zr1, zr2, zr3, fs_r = st.columns((3.0, 0.7, 0.9, 0.7, 0.7))
            if zr1.button("➖", key="zr_out", use_container_width=True, disabled=(st.session_state["zoom_r"]<=50)): st.session_state["zoom_r"] -= 25; st.rerun()
            if zr2.button(f"{st.session_state['zoom_r']}%", key="zr_rst", use_container_width=True): st.session_state["zoom_r"] = 100; st.rerun()
            if zr3.button("➕", key="zr_in", use_container_width=True, disabled=(st.session_state["zoom_r"]>=300)): st.session_state["zoom_r"] += 25; st.rerun()

            html_view = render_html(st.session_state["raw_res"], st.session_state.get("mode") == "layout")
            if fs_r.button("⛶", key="fs_r", use_container_width=True): show_fullscreen(html_view, st.session_state["name"])
            zr_pct, f_px = st.session_state["zoom_r"], int(14 * (st.session_state["zoom_r"] / 100))
            tab_a4, tab_txt, tab_raw = st.tabs(["👁️ ตัวอย่างเอกสาร / A4", "📋 ข้อความล้วน", "💻 โค้ดดิบ HTML"])
            with tab_a4:
                st.components.v1.html(f'<div style="zoom:{zr_pct}%;">{html_view}</div>', height=645, scrolling=True)
            with tab_txt:
                st.markdown(f"<style>textarea[aria-label='txt']{{font-size:{f_px}px!important}}</style>", unsafe_allow_html=True)
                st.text_area("txt", st.session_state["clean_txt"], height=645, label_visibility="collapsed")
            with tab_raw:
                st.markdown(f"<style>textarea[aria-label='raw']{{font-size:{f_px}px!important}}</style>", unsafe_allow_html=True)
                st.text_area("raw", "\n\n".join(f"--- หน้าที่ {p} ---\n{t}" if is_pdf else t for p, t in st.session_state["raw_res"].items()), height=645, label_visibility="collapsed")
        else:
            st.markdown('<div style="height:695px;border:1px solid #444;border-radius:8px;padding:16px;color:#aaa;">👈 เลือกหน้าที่ต้องการทางด้านซ้าย แล้วกดปุ่ม <b>เริ่มแปลงข้อความ</b> ด้านบนเพื่อดูผลลัพธ์ตรงนี้</div>', unsafe_allow_html=True)
