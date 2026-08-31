import io
import json
import time
from datetime import datetime
from typing import Optional

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from google.genai.errors import APIError
from pydantic import BaseModel, Field

# ============================================================ 1. Schema
class AccountingItem(BaseModel):
    doc_type: str = Field(description="ประเภทเอกสาร (ใบกำกับภาษี, ใบเสร็จรับเงิน, ใบแจ้งหนี้, ใบส่งของ, หรือ อื่นๆ)")
    date: str = Field(description="วันที่เอกสาร (รูปแบบ DD/MM/YYYY หรือตามที่ปรากฏ)")
    no: str = Field(description="เลขที่เอกสาร / เลขที่ใบกำกับภาษี")
    vendor_name: str = Field(description="ชื่อผู้ขาย/ผู้ออกเอกสารเท่านั้น (ห้ามใช้ชื่อผู้ซื้อ)")
    vendor_tax_id: str = Field(description="เลขประจำตัวผู้เสียภาษีผู้ขาย 13 หลัก")
    branch: str = Field(description="สาขาผู้ขาย (เช่น สำนักงานใหญ่ หรือ 00000)")
    expense_category: str = Field(description="หมวดค่าใช้จ่ายทางบัญชี เช่น ค่าน้ำมัน, ค่าเดินทาง, วัสดุสิ้นเปลือง, ค่าบริการ, ค่าสาธารณูปโภค, ซื้อสินค้า")
    description: str = Field(description="สรุปคำอธิบายรายการ/ชื่อสินค้า/ค่าบริการ เพื่อใช้ลงบัญชี")
    amount: Optional[float] = Field(default=None, description="มูลค่าสินค้า/บริการก่อนภาษี (ตัวเลขล้วน) หากไม่ปรากฏบนเอกสารให้ใส่ null")
    vat: Optional[float] = Field(default=None, description="ภาษีมูลค่าเพิ่ม VAT (ตัวเลขล้วน) หากไม่ปรากฏให้ใส่ null")
    total: Optional[float] = Field(default=None, description="จำนวนเงินรวมทั้งสิ้น (ตัวเลขล้วน) หากไม่ปรากฏให้ใส่ null")
    wht: Optional[float] = Field(default=None, description="ภาษีหัก ณ ที่จ่าย ถ้ามี ไม่มีให้ใส่ null")
    vat_type: str = Field(description="ประเภทภาษี: 'แยก VAT', 'รวม VAT', 'ไม่มี VAT' หรือ 'ไม่ระบุ'")
    remark: Optional[str] = Field(default="", description="หมายเหตุ/ข้อความลายมือ/เลข PU ที่เขียนเพิ่มบนเอกสาร")

class AccountingDocumentList(BaseModel):
    documents: list[AccountingItem]

# ============================================================ 2. หน้าเว็บ
st.set_page_config(page_title="Tax Invoice Extractor", page_icon="🧾", layout="wide")
st.title("🧾 สแกนเอกสาร PDF → ค่าใช้จ่าย & แยก VAT")
st.caption("อ่านใบกำกับภาษี/ใบเสร็จด้วย Gemini แล้วแยกฐานภาษี VAT และยอดรวม พร้อมตรวจยอด")

st.session_state.setdefault("df", None)

# ✅ เปลี่ยนเป็นโมเดลที่ใช้งานได้ในปัจจุบัน
MODEL_CHAIN = ["gemini-2.5-pro", "gemini-2.5-flash", "gemini-3.6-flash"]

with st.sidebar:
    st.header("🔑 ตั้งค่า")
    api_key = st.text_input("Gemini API Key", type="password", value=st.secrets.get("GEMINI_API_KEY", ""))
    st.caption("ขอคีย์ได้ที่ [aistudio.google.com](https://aistudio.google.com)")
    st.divider()
    vat_rate = st.number_input("อัตรา VAT (%)", 0.0, 30.0, 7.0, 0.5) / 100
    auto_fill = st.checkbox("เติมตัวเลขที่ขาดอัตโนมัติ", value=True, help="เช่น มีแต่ยอดรวม จะถอด VAT ย้อนกลับให้")
    tolerance = st.number_input("ค่าคลาดเคลื่อนที่ยอมรับ (บาท)", 0.0, 50.0, 1.0, 0.5)

# ============================================================ 3. Helper
def r2(x):
    return None if x is None else round(float(x), 2)

def to_excel(df_data: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_data.to_excel(writer, index=False, sheet_name='Tax_Report')
    return output.getvalue()

def reconcile(d: dict, rate: float, tol: float, auto: bool) -> dict:
    a, v, t = d.get("amount"), d.get("vat"), d.get("total")
    note = ""

    if auto:
        if a is not None and v is not None and t is None:
            t, note = a + v, "คำนวณยอดรวม"
        elif t is not None and v is not None and a is None:
            a, note = t - v, "คำนวณฐานภาษี"
        elif t is not None and a is not None and v is None:
            v, note = t - a, "คำนวณ VAT"
        elif t is not None and a is None and v is None:
            if d.get("vat_type") == "ไม่มี VAT":
                a, v, note = t, 0.0, "เอกสารไม่มี VAT"
            else:
                a = t / (1 + rate)
                v, note = t - a, "ถอด VAT จากยอดรวม"
        elif a is not None and t is None and v is None:
            v = a * rate
            t, note = a + v, "คำนวณ VAT จากฐานภาษี"

    d["amount"], d["vat"], d["total"] = r2(a), r2(v), r2(t)
    d["vat_rate"] = round(v / a * 100, 2) if a else None

    if None not in (d["amount"], d["vat"], d["total"]):
        diff = abs(d["amount"] + d["vat"] - d["total"])
        d["status"] = f"⚠️ ยอดไม่ตรง (ต่าง {diff:,.2f})" if diff > tol else (f"✅ {note}" if note else "✅ ผ่าน")
    else:
        d["status"] = "⚠️ ข้อมูลไม่ครบ"
    return d

def is_retryable(e: Exception) -> bool:
    code = getattr(e, "code", None) or getattr(e, "status_code", None)
    if code in (429, 500, 502, 503, 504):
        return True
    return any(s in str(e) for s in ("429", "503", "500", "UNAVAILABLE", "RESOURCE_EXHAUSTED", "overloaded"))

def generate_smart(client, contents, config, log):
    last_err = None
    for model in MODEL_CHAIN:
        for attempt in range(3):
            try:
                log.write(f"🧠 กำลังใช้ {model} …")
                return client.models.generate_content(model=model, contents=contents, config=config)
            except (APIError, Exception) as e:
                last_err = e
                if is_retryable(e) and attempt < 2:
                    wait = 2 ** attempt * 2
                    log.write(f"⏳ {model} คิวแน่น รออีก {wait}s (ครั้งที่ {attempt+1}/3)")
                    time.sleep(wait)
                else:
                    break
        log.write(f"↪️ สลับจาก {model} ไปโมเดลถัดไป")
    raise last_err

def parse_response(response) -> list[dict]:
    if getattr(response, "parsed", None) and response.parsed.documents:
        return [i.model_dump() for i in response.parsed.documents]
    try:
        raw = json.loads(response.text)
        return raw.get("documents", raw if isinstance(raw, list) else [])
    except Exception:
        return []

PROMPT = """คุณเป็นนักบัญชีผู้เชี่ยวชาญด้านภาษีมูลค่าเพิ่มของไทย
ตรวจอ่านเอกสารบัญชีใน PDF นี้อย่างละเอียดทุกหน้า แล้วสกัดข้อมูลตาม schema

ข้อบังคับเรื่องตัวเลข (สำคัญที่สุด):
1. amount / vat / total ให้ดึงเฉพาะตัวเลขที่ "ปรากฏจริง" บนเอกสาร ห้ามคำนวณเองหรือเดา
2. ถ้าช่องไหนไม่ปรากฏบนเอกสาร ให้ใส่ null (ห้ามใส่ 0 แทนการไม่มีข้อมูล)
3. ตัด comma ออก แปลงเป็น float เช่น 1,500.50 -> 1500.50
4. amount = มูลค่าก่อนภาษี, vat = ภาษีมูลค่าเพิ่ม, total = จำนวนเงินรวมทั้งสิ้น
5. ถ้าเอกสารระบุ "ราคารวมภาษีมูลค่าเพิ่มแล้ว" ให้ vat_type = "รวม VAT"
   ถ้าแสดง VAT แยกบรรทัด ให้ = "แยก VAT"; ถ้าเป็นบิลเงินสด/ผู้ขายไม่จด VAT ให้ = "ไม่มี VAT"
6. ถ้ามีภาษีหัก ณ ที่จ่าย ให้ใส่ใน wht

ข้อบังคับอื่น:
7. vendor_name = ผู้ออกเอกสาร/ผู้ขาย เท่านั้น (ดูหัวกระดาษ/ตราประทับ) ห้ามใช้ชื่อผู้ซื้อ
8. expense_category ให้จัดหมวดค่าใช้จ่ายตามเนื้อรายการ
9. ถ้า PDF มีหลายใบ ให้แยกเป็นรายการใน list ให้ครบทุกใบ
10. ข้อความลายมือ/เลข PU ที่เขียนเพิ่ม ให้ใส่ใน remark
"""

COLS = {
    "source_file": "ไฟล์", "doc_type": "ประเภท", "date": "วันที่", "no": "เลขที่เอกสาร",
    "vendor_name": "ผู้ขาย", "vendor_tax_id": "เลขผู้เสียภาษี", "branch": "สาขา",
    "expense_category": "หมวดค่าใช้จ่าย", "description": "รายละเอียด",
    "amount": "ฐานภาษี (ก่อน VAT)", "vat": "VAT", "wht": "หัก ณ ที่จ่าย",
    "total": "รวมทั้งสิ้น", "vat_rate": "อัตรา %", "vat_type": "ชนิดภาษี",
    "status": "สถานะ", "remark": "หมายเหตุ",
}

# ============================================================ 4. ประมวลผล
if not api_key:
    st.warning("👈 กรุณาใส่ Gemini API Key ที่แถบด้านซ้ายก่อนครับ")
    st.stop()

client = genai.Client(api_key=api_key)
files = st.file_uploader("เลือกไฟล์ PDF (เลือกได้หลายไฟล์)", type=["pdf"], accept_multiple_files=True)

if files and st.button("🚀 เริ่มสกัดข้อมูล", type="primary"):
    rows, prog, log = [], st.progress(0.0), st.empty()
    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=AccountingDocumentList,
        temperature=0.0,
    )

    for i, f in enumerate(files, 1):
        api_file = None
        log.write(f"📄 กำลังอ่าน **{f.name}** ({i}/{len(files)})")
        try:
            # ✅ แก้การส่งไฟล์ BytesIO ให้ส่งผ่าน bytes โดยตรง
            file_bytes = f.getvalue()
            api_file = client.files.upload(
                file=io.BytesIO(file_bytes),
                config=types.UploadFileConfig(mime_type="application/pdf"),
            )
            resp = generate_smart(client, [api_file, PROMPT], config, log)
            docs = parse_response(resp)

            if not docs:
                st.warning(f"⚠️ ไม่พบข้อมูลใน {f.name}")
            for d in docs:
                d["source_file"] = f.name
                rows.append(reconcile(d, vat_rate, tolerance, auto_fill))

        except Exception as e:
            st.error(f"❌ {f.name}: {e}")
        finally:
            if api_file:
                try:
                    client.files.delete(name=api_file.name)
                except Exception:
                    pass
            prog.progress(i / len(files))

    log.empty()
    if rows:
        df = pd.DataFrame(rows).reindex(columns=list(COLS)).rename(columns=COLS)
        st.session_state.df = df
        st.success(f"✅ เสร็จสิ้น! สกัดได้ {len(df)} รายการ จาก {len(files)} ไฟล์")

# ============================================================ 5. แสดงผล
df = st.session_state.df
if df is not None and not df.empty:
    base = df["ฐานภาษี (ก่อน VAT)"].sum()
    vat_sum = df["VAT"].sum()
    total = df["รวมทั้งสิ้น"].sum()
    
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("ฐานภาษีรวม", f"{base:,.2f} ฿")
    c2.metric("VAT รวม (ภาษีซื้อ)", f"{vat_sum:,.2f} ฿")
    c3.metric("ยอดรวมทั้งสิ้น", f"{total:,.2f} ฿")
    c4.metric("ต้องตรวจสอบ", f"{df['สถานะ'].str.startswith('⚠️').sum()} รายการ")

    st.subheader("📋 รายการเอกสาร (แก้ไขตัวเลขได้ก่อนดาวน์โหลด)")
    edited = st.data_editor(df, use_container_width=True, num_rows="dynamic", key="editor")

    # 📥 ปุ่มดาวน์โหลด Excel (.xlsx)
    excel_data = to_excel(edited)
    st.download_button(
        label="📥 ดาวน์โหลดไฟล์ Excel (.xlsx)",
        data=excel_data,
        file_name=f"Tax_Accounting_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )