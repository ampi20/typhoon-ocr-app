import os, io, re, html, json, time, base64, tempfile
import fitz, requests
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from pypdf import PdfReader
from docx import Document
from typhoon_ocr import ocr_document

def parse_content(raw_text):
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
                if l.startswith("|") and l.endswith("|"):
                    if not all(set(c.strip()) <= set("-:") for c in l.strip("|").split("|")):
                        md_rows.append([c.strip() for c in l.strip("|").split("|")])
                else:
                    if md_rows: blocks.append({"type": "table", "data": md_rows}); md_rows = []
                    lines.append(l)
            if md_rows: blocks.append({"type": "table", "data": md_rows})
            if lines: blocks.append({"type": "text", "data": "\n".join(lines)})
    return blocks

def render_rich_html(results):
    out = ["""<style>.ocr-tbl{width:100%;border-collapse:collapse;margin:12px 0;font-size:14px}.ocr-tbl td{border:1px solid #888;padding:6px 10px;vertical-align:top}.ocr-tbl tr:first-child{background:rgba(128,128,128,.15);font-weight:700}</style>"""]
    for p, raw in results.items():
        if len(results) > 1: out.append(f"<h4>📄 หน้าที่ {p}</h4>")
        for b in parse_content(raw):
            if b["type"] == "text":
                out.extend(f"<p style='margin:4px 0'>{html.escape(l)}</p>" for l in b["data"].split("\n"))
            else:
                mc = max(len(r) for r in b["data"])
                out.append("<table class='ocr-tbl'>" + "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in r + [""] * (mc - len(r))) + "</tr>" for r in b["data"]) + "</table>")
        if len(results) > 1: out.append("<hr style='margin:16px 0;border-color:#555'>")
    return "".join(out)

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
        for p, raw in results.items():
            rows = []
            for b in parse_content(raw):
                rows.extend([[l] for l in b["data"].split("\n")] if b["type"] == "text" else b["data"] + [[]])
            if rows:
                mc = max(len(r) for r in rows)
                pd.DataFrame([r + [""] * (mc - len(r)) for r in rows]).to_excel(writer, sheet_name=f"Page_{p}", index=False, header=False)
    return buf.getvalue()

def to_clean_text(raw):
    return "\n".join(b["data"] if b["type"] == "text" else "\n".join("\t".join(r) for r in b["data"]) for b in parse_content(raw))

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

def safe_ocr(file_path, api_key, task_type="structure", page_num=1):
    try:
        return ocr_document(pdf_or_image_path=file_path, task_type=task_type, page_num=page_num)
    except Exception as e:
        if "escape" not in str(e).lower(): raise e
        if file_path.lower().endswith(".pdf"):
            doc = fitz.open(file_path)
            img_bytes = doc.load_page(page_num - 1).get_pixmap(dpi=200).tobytes("png")
        else:
            with open(file_path, "rb") as f: img_bytes = f.read()
        resp = requests.post(
            "https://opentyphoon.ai",
            headers={"Authorization": f"Bearer {api_key}"},
            files={"file": ("page.png", img_bytes, "image/png")},
            data={"model": "typhoon-ocr", "task_type": task_type, "max_tokens": "16384", "temperature": "0.1"}
        )
        fixed_json = re.sub(r'\\(?!["\\/bfnrtu])', r'\\\\', resp.text)
        data = json.loads(fixed_json)
        content = data["choices"][0]["message"]["content"]
        try:
            inner = json.loads(re.sub(r'\\(?!["\\/bfnrtu])', r'\\\\', content))
            return inner.get("natural_text", content)
        except Exception: return content

st.set_page_config(page_title="Typhoon OCR", page_icon="🌪️", layout="wide")
st.title("🌪️ แอปแปลงภาพและ PDF ด้วย Typhoon OCR")

with st.sidebar:
    try: def_key = st.secrets.get("TYPHOON_OCR_API_KEY", "")
    except Exception: def_key = ""
    api_key = st.text_input("ใส่ Typhoon API Key", value=def_key, type="password")
    task_type = st.selectbox("โหมดการอ่าน", ["structure", "default"], format_func=lambda x: "เน้นโครงสร้างและตาราง (แนะนำ)" if x == "structure" else "ทั่วไป")

up_file = st.file_uploader("เลือกไฟล์ภาพหรือ PDF", type=["png", "jpg", "jpeg", "pdf"])

if up_file:
    f_bytes = up_file.getvalue()
    b_name, f_ext = os.path.splitext(up_file.name)
    is_pdf = f_ext.lower() == ".pdf"

    if st.session_state.get("cur_file") != up_file.name:
        st.session_state.update({"cur_file": up_file.name, "p_view": 1, "sel_set": {1}})

    top_l, top_r = st.columns(2)
    with top_l:
        st.subheader("📄 เอกสารต้นฉบับ")
        if not is_pdf:
            pages = list((1,))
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

    with top_r:
        st.subheader("📝 ผลลัพธ์ข้อความ")
        if is_pdf and not pages:
            st.warning("⚠️ กรุณาเลือกเลขหน้าอย่างน้อย 1 หน้าทางด้านซ้าย")
        elif st.button(f"🚀 เริ่มแปลงข้อความ ({len(pages)} หน้า)" if is_pdf else "🚀 เริ่มแปลงข้อความ", type="primary", use_container_width=True):
            if not api_key: st.error("กรุณาใส่ API Key ก่อนครับ")
            else:
                os.environ["TYPHOON_OCR_API_KEY"] = api_key.strip()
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
                    st.session_state.update({"raw_res": raw_res, "clean_txt": "\n\n".join(clean_list), "name": b_name})
                except Exception as e: st.error(f"Error: {e}")
                finally:
                    if os.path.exists(tmp_path): os.remove(tmp_path)
        if "raw_res" in st.session_state:
            c1, c2, c3 = st.columns(3)
            c1.download_button("📘 Word (มีตาราง)", create_docx(st.session_state["raw_res"]), f"{st.session_state['name']}.docx", use_container_width=True)
            c2.download_button("📗 Excel (แยกช่อง)", create_excel(st.session_state["raw_res"]), f"{st.session_state['name']}.xlsx", use_container_width=True)
            c3.download_button("📄 Text (.txt)", st.session_state["clean_txt"], f"{st.session_state['name']}.txt", use_container_width=True)

            st.divider()
            view_l, view_r = st.columns(2)
            with view_l:
                if is_pdf and total > 1:
                    n1, n2, n3 = st.columns((1, 2, 1))
                    if n1.button("⬅️ ก่อนหน้า", use_container_width=True, disabled=(st.session_state["p_view"] <= 1)): st.session_state["p_view"] -= 1; st.rerun()
                    st.session_state["p_view"] = n2.selectbox("ดูหน้า", all_p, index=st.session_state["p_view"] - 1, format_func=lambda x: f"กำลังดู: หน้าที่ {x} / {total}", label_visibility="collapsed")
                    if n3.button("ถัดไป ➡️", use_container_width=True, disabled=(st.session_state["p_view"] >= total)): st.session_state["p_view"] += 1; st.rerun()

                try:
                    img_b = f_bytes if not is_pdf else get_pdf_img(f_bytes, st.session_state["p_view"])
                    b64 = base64.b64encode(img_b).decode()
                    st.markdown(f'<div style="height:650px;overflow-y:auto;border:1px solid #444;border-radius:8px;padding:8px;"><img src="data:image/png;base64,{b64}" style="width:100%;height:auto;"></div>', unsafe_allow_html=True)
                except Exception as e:
                    st.error(f"ไม่สามารถแสดงตัวอย่าง PDF ได้: {e}")

            with view_r:
                if "raw_res" in st.session_state:
                    t1, t2 = st.tabs(["👁️ ตัวอย่างตารางและเอกสาร", "📋 ข้อความล้วน (คัดลอก)"])
                    with t1:
                        st.markdown(f'<div style="height:650px;overflow-y:auto;border:1px solid #444;border-radius:8px;padding:12px;">{render_rich_html(st.session_state["raw_res"])}</div>', unsafe_allow_html=True)
                    with t2:
                        st.text_area("ข้อความ", st.session_state["clean_txt"], height=650, label_visibility="collapsed")
                else:
                    st.markdown('<div style="height:650px;border:1px solid #444;border-radius:8px;padding:16px;color:#aaa;">👈 เลือกหน้าที่ต้องการทางด้านซ้าย แล้วกดปุ่ม <b>เริ่มแปลงข้อความ</b> ด้านบนเพื่อดูผลลัพธ์ตรงนี้</div>', unsafe_allow_html=True)
    st.divider()
    view_l, view_r = st.columns(2)
    with view_l:
        if is_pdf and total > 1:
            n1, n2, n3 = st.columns((1, 2, 1))
            if n1.button("⬅️ ก่อนหน้า", use_container_width=True, disabled=(st.session_state["p_view"] <= 1)):
                st.session_state["p_view"] -= 1
                st.rerun()
            st.session_state["p_view"] = n2.selectbox("ดูหน้า", all_p, index=st.session_state["p_view"] - 1, format_func=lambda x: f"กำลังดู: หน้าที่ {x} / {total}", label_visibility="collapsed")
            if n3.button("ถัดไป ➡️", use_container_width=True, disabled=(st.session_state["p_view"] >= total)):
                st.session_state["p_view"] += 1
                st.rerun()

        try:
            img_b = f_bytes if not is_pdf else get_pdf_img(f_bytes, st.session_state["p_view"])
            b64 = base64.b64encode(img_b).decode()
            st.markdown(f'<div style="height:650px;overflow-y:auto;border:1px solid #444;border-radius:8px;padding:8px;"><img src="data:image/png;base64,{b64}" style="width:100%;height:auto;"></div>', unsafe_allow_html=True)
        except Exception as e:
            st.error(f"ไม่สามารถแสดงตัวอย่าง PDF ได้: {e}")

    with view_r:
        if "raw_res" in st.session_state:
            t1, t2 = st.tabs(["👁️ ตัวอย่างตารางและเอกสาร", "📋 ข้อความล้วน (คัดลอก)"])
            with t1:
                st.markdown(f'<div style="height:650px;overflow-y:auto;border:1px solid #444;border-radius:8px;padding:12px;">{render_rich_html(st.session_state["raw_res"])}</div>', unsafe_allow_html=True)
            with t2:
                st.text_area("ข้อความ", st.session_state["clean_txt"], height=650, label_visibility="collapsed")
        else:
            st.markdown('<div style="height:650px;border:1px solid #444;border-radius:8px;padding:16px;color:#aaa;">👈 เลือกหน้าที่ต้องการทางด้านซ้าย แล้วกดปุ่ม <b>เริ่มแปลงข้อความ</b> ด้านบนเพื่อดูผลลัพธ์ตรงนี้</div>', unsafe_allow_html=True)
