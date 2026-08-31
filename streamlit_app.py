import io

import re

from dataclasses import dataclass, asdict


import pandas as pd

import pdfplumber

import streamlit as st


st.set_page_config(page_title="สแกนใบเสร็จ แยก VAT", page_icon="🧾", layout="wide")


# ---------------------------------------------------------------- utilities

NUM = r"[-+]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?"



def to_float(s: str):

    """'1,234.56' -> 1234.56 ; รองรับวงเล็บติดลบ (123.00)"""

    if s is None:

        return None

    s = str(s).strip()

    neg = s.startswith("(") and s.endswith(")")

    s = re.sub(r"[^\d.\-]", "", s)

    if s in ("", "-", "."):

        return None

    try:

        v = float(s)

    except ValueError:

        return None

    return -v if neg else v



def last_number(line: str):

    """ดึงตัวเลขตัวสุดท้ายในบรรทัด (ปกติคือคอลัมน์จำนวนเงิน)"""

    found = re.findall(NUM, line)

    return to_float(found[-1]) if found else None



# ---------------------------------------------------------------- ตัวจับคีย์เวิร์ด

PATTERNS = {

    "subtotal": [

        r"มูลค่าสินค้า", r"รวมเป็นเงิน", r"ราคารวม", r"ยอดรวมก่อนภาษี",

        r"sub\s*total", r"amount\s+before\s+vat", r"taxable\s+amount",

    ],

    "discount": [r"ส่วนลด", r"discount"],

    "vat": [

        r"ภาษีมูลค่าเพิ่ม", r"ภาษีมูลค่า", r"vat\s*7", r"\bvat\b", r"v\.a\.t",

    ],

    "wht": [r"หัก\s*ณ\s*ที่จ่าย", r"withholding", r"\bwht\b"],

    "total": [

        r"จำนวนเงินรวมทั้งสิ้น", r"ยอดชำระ", r"รวมทั้งสิ้น", r"ยอดสุทธิ",

        r"grand\s*total", r"total\s+amount", r"net\s+(?:amount|total)",

    ],

    "invoice_no": [

        r"เลขที่(?:ใบกำกับ|เอกสาร)?", r"invoice\s*(?:no|#)", r"doc(?:ument)?\s*no",

    ],

    "tax_id": [r"เลขประจำตัวผู้เสียภาษี", r"tax\s*id"],

    "date": [r"วันที่", r"\bdate\b"],

}



def find_amount(text_lines, keys):

    """คืน (ค่า, บรรทัดต้นทาง) ของคีย์เวิร์ดที่เจอ - เอาตัวที่อยู่ล่างสุดของเอกสาร"""

    hit = (None, None)

    for line in text_lines:

        low = line.lower()

        if any(re.search(p, low) for p in PATTERNS[keys]):

            v = last_number(line)

            if v is not None:

                hit = (v, line.strip())

    return hit



def find_text(text_lines, keys, regex):

    for line in text_lines:

        low = line.lower()

        if any(re.search(p, low) for p in PATTERNS[keys]):

            m = re.search(regex, line)

            if m:

                return m.group(0)

    return None



# ---------------------------------------------------------------- โครงข้อมูล

@dataclass

class Doc:

    file: str

    invoice_no: str = None

    doc_date: str = None

    tax_id: str = None

    subtotal: float = None      # ฐานภาษี (ก่อน VAT)

    vat: float = None

    wht: float = None           # ภาษีหัก ณ ที่จ่าย

    total: float = None         # ยอดรวมทั้งสิ้น (รวม VAT)

    vat_rate: float = None

    status: str = ""



# ---------------------------------------------------------------- ตรรกะคำนวณ

def reconcile(d: Doc, rate: float = 0.07, tol: float = 1.0) -> Doc:

    """เติมค่าที่ขาด + ตรวจว่า ฐาน + VAT = ยอดรวม หรือไม่"""

    r2 = lambda x: None if x is None else round(x, 2)


    if d.subtotal and d.vat and not d.total:

        d.total = d.subtotal + d.vat

    elif d.total and d.vat and not d.subtotal:

        d.subtotal = d.total - d.vat

    elif d.total and d.subtotal and not d.vat:

        d.vat = d.total - d.subtotal

    elif d.total and not d.vat and not d.subtotal:

        # ถอด VAT จากยอดรวม (ราคารวมภาษีแล้ว)

        d.subtotal = d.total / (1 + rate)

        d.vat = d.total - d.subtotal

        d.status = "ถอด VAT จากยอดรวม"

    elif d.subtotal and not d.vat and not d.total:

        d.vat = d.subtotal * rate

        d.total = d.subtotal + d.vat

        d.status = "คำนวณ VAT จากฐานภาษี"


    d.subtotal, d.vat, d.total = r2(d.subtotal), r2(d.vat), r2(d.total)


    if d.subtotal:

        d.vat_rate = round((d.vat or 0) / d.subtotal * 100, 2)


    if None not in (d.subtotal, d.vat, d.total):

        diff = abs(d.subtotal + d.vat - d.total)

        if diff > tol:

            d.status = f"⚠️ ยอดไม่ตรง (ต่าง {diff:,.2f})"

        elif not d.status:

            d.status = "✅ ตรวจสอบผ่าน"

    else:

        d.status = d.status or "⚠️ ข้อมูลไม่ครบ"

    return d



# ---------------------------------------------------------------- อ่าน PDF

def extract_text(file_bytes: bytes, use_ocr: bool = False) -> tuple[str, list]:

    text_parts, tables = [], []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:

        for page in pdf.pages:

            t = page.extract_text() or ""

            text_parts.append(t)

            for tb in page.extract_tables() or []:

                tables.append(tb)

    text = "\n".join(text_parts)


    if use_ocr and len(text.strip()) < 30:      # น่าจะเป็น PDF สแกน

        text = ocr_pdf(file_bytes)

    return text, tables



def ocr_pdf(file_bytes: bytes) -> str:

    import pytesseract

    from pdf2image import convert_from_bytes

    pages = convert_from_bytes(file_bytes, dpi=300)

    return "\n".join(pytesseract.image_to_string(p, lang="tha+eng") for p in pages)



def parse_doc(name: str, text: str, rate: float) -> Doc:

    lines = [l for l in text.splitlines() if l.strip()]

    d = Doc(file=name)


    d.subtotal, _ = find_amount(lines, "subtotal")

    d.vat, _ = find_amount(lines, "vat")

    d.wht, _ = find_amount(lines, "wht")

    d.total, _ = find_amount(lines, "total")


    d.invoice_no = find_text(lines, "invoice_no", r"[A-Z]{0,4}[-/]?\d{2,}[-/\d]*")

    d.tax_id = find_text(lines, "tax_id", r"\d[\d\s-]{11,17}\d")

    d.doc_date = find_text(

        lines, "date", r"\d{1,2}[/\-\s][\wก-๙.]{1,10}[/\-\s]\d{2,4}"

    )

    return reconcile(d, rate)



def extract_line_items(tables) -> pd.DataFrame:

    """ดึงรายการค่าใช้จ่ายจากตารางในเอกสาร"""

    rows = []

    for tb in tables:

        for r in tb:

            cells = [(c or "").strip() for c in r]

            nums = [to_float(c) for c in cells if to_float(c) is not None]

            desc = max((c for c in cells if not re.fullmatch(r"[\d,.\s]*", c)),

                       key=len, default="")

            if desc and nums:

                rows.append({"รายการ": desc, "จำนวนเงิน": nums[-1]})

    return pd.DataFrame(rows)



# ---------------------------------------------------------------- UI

st.title("🧾 สแกนเอกสาร PDF → แยกค่าใช้จ่ายและ VAT")


with st.sidebar:

    st.header("ตั้งค่า")

    rate = st.number_input("อัตรา VAT (%)", 0.0, 30.0, 7.0, 0.5) / 100

    use_ocr = st.checkbox("เปิด OCR สำหรับไฟล์สแกน", value=False)

    show_raw = st.checkbox("แสดงข้อความดิบที่อ่านได้", value=False)


files = st.file_uploader("อัปโหลดใบกำกับภาษี / ใบเสร็จ (PDF)",

                         type="pdf", accept_multiple_files=True)


if files:

    docs, all_items = [], []

    prog = st.progress(0.0)


    for i, f in enumerate(files, 1):

        raw = f.read()

        try:

            text, tables = extract_text(raw, use_ocr)

            docs.append(parse_doc(f.name, text, rate))

            it = extract_line_items(tables)

            if not it.empty:

                it.insert(0, "ไฟล์", f.name)

                all_items.append(it)

            if show_raw:

                with st.expander(f"ข้อความดิบ – {f.name}"):

                    st.text(text[:5000])

        except Exception as e:

            docs.append(Doc(file=f.name, status=f"❌ อ่านไม่สำเร็จ: {e}"))

        prog.progress(i / len(files))


    df = pd.DataFrame([asdict(d) for d in docs]).rename(columns={

        "file": "ไฟล์", "invoice_no": "เลขที่เอกสาร", "doc_date": "วันที่",

        "tax_id": "เลขผู้เสียภาษี", "subtotal": "ฐานภาษี (ก่อน VAT)",

        "vat": "VAT", "wht": "หัก ณ ที่จ่าย", "total": "ยอดรวมทั้งสิ้น",

        "vat_rate": "อัตรา VAT %", "status": "สถานะ",

    })


    c1, c2, c3 = st.columns(3)

    c1.metric("ฐานภาษีรวม", f"{df['ฐานภาษี (ก่อน VAT)'].sum():,.2f} ฿")

    c2.metric("VAT รวม", f"{df['VAT'].sum():,.2f} ฿")

    c3.metric("ยอดรวมทั้งสิ้น", f"{df['ยอดรวมทั้งสิ้น'].sum():,.2f} ฿")


    st.subheader("สรุปรายเอกสาร")

    edited = st.data_editor(df, use_container_width=True, num_rows="dynamic")


    if all_items:

        st.subheader("รายการค่าใช้จ่ายย่อย")

        st.dataframe(pd.concat(all_items, ignore_index=True),

                     use_container_width=True)


    buf = io.BytesIO()

    with pd.ExcelWriter(buf, engine="openpyxl") as w:

        edited.to_excel(w, sheet_name="สรุป", index=False)

        if all_items:

            pd.concat(all_items, ignore_index=True).to_excel(

                w, sheet_name="รายการย่อย", index=False)

    st.download_button("⬇️ ดาวน์โหลด Excel", buf.getvalue(),

                       "expense_vat.xlsx",

                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.download_button("⬇️ ดาวน์โหลด CSV",

                       edited.to_csv(index=False).encode("utf-8-sig"),

                       "expense_vat.csv", "text/csv")

else:

    st.info("อัปโหลดไฟล์ PDF เพื่อเริ่มสแกน — รองรับหลายไฟล์พร้อมกัน")