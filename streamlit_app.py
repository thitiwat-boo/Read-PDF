import io
import time
from datetime import datetime
from typing import Optional

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from google.genai.errors import APIError
from pydantic import BaseModel, Field

# --- 1. Schema กำหนดโครงสร้างข้อมูล ---
class AccountingItem(BaseModel):
    doc_type: str = Field(description="ประเภทเอกสาร (ใบกำกับภาษี, ใบเสร็จรับเงิน, ใบแจ้งหนี้, ใบส่งของ, หรือ อื่นๆ)")
    date: str = Field(description="วันที่เอกสาร (รูปแบบ DD/MM/YYYY หรือตามที่ปรากฏ)")
    no: str = Field(description="เลขที่เอกสาร / เลขที่ใบกำกับภาษี")
    vendor_name: str = Field(description="ชื่อผู้ขาย/ผู้ออกเอกสารเท่านั้น (ห้ามใช้ชื่อผู้ซื้อ)")
    vendor_tax_id: str = Field(description="เลขประจำตัวผู้เสียภาษีผู้ขาย 13 หลัก")
    branch: str = Field(description="สาขาผู้ขาย (เช่น สำนักงานใหญ่ หรือ 00000)")
    description: str = Field(description="สรุปคำอธิบายรายการ/ชื่อสินค้า/ค่าบริการ เพื่อใช้ลงบัญชี")
    amount: Optional[float] = Field(default=0.0, description="จำนวนเงินมูลค่าสินค้า/บริการก่อนภาษี (ตัวเลขล้วน เช่น 1000.00)")
    vat: Optional[float] = Field(default=0.0, description="จำนวนเงินภาษีมูลค่าเพิ่ม VAT (ตัวเลขล้วน เช่น 70.00)")
    total: Optional[float] = Field(default=0.0, description="จำนวนเงินรวมทั้งสิ้น (ตัวเลขล้วน เช่น 1070.00)")
    remark: Optional[str] = Field(default="", description="หมายเหตุ/ข้อความลายมือ/เลข PU ที่เขียนเพิ่มบนเอกสาร")

class AccountingDocumentList(BaseModel):
    documents: list[AccountingItem]


# --- 2. ตั้งค่าหน้าเว็บ ---
st.set_page_config(page_title="Tax Invoice Extractor", page_icon="🧾", layout="wide")
st.title("🧾 PDF Invoice & Receipt Extractor (Accuracy Focus)")
st.markdown("ระบบอ่านใบกำกับภาษีและเอกสารบัญชี เน้นความแม่นยำสูง")

if "extracted_df" not in st.session_state:
    st.session_state.extracted_df = None

# --- 3. Sidebar ---
with st.sidebar:
    st.header("🔑 เปิดใช้งานระบบ (API Key)")
    api_key = st.text_input("ใส่ Gemini API Key ของคุณ", type="password")
    st.info("ขอ API Key ได้ที่: [aistudio.google.com](https://aistudio.google.com)")

def to_excel(df_data: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_data.to_excel(writer, index=False, sheet_name='Tax_Accounting_Report')
    return output.getvalue()

# ฟังก์ชันยิง API พร้อมระบบ Retry เมื่อเจอ 503
def generate_with_retry(client, model_name, contents, config, max_retries=3):
    for attempt in range(max_retries):
        try:
            return client.models.generate_content(
                model=model_name,
                contents=contents,
                config=config
            )
        except APIError as e:
            if e.code == 503 and attempt < max_retries - 1:
                wait_time = (attempt + 1) * 3
                st.info(f"⏳ โมเดล {model_name} คิวแน่น (503) กำลังลองใหม่อีกครั้งใน {wait_time} วินาที... (ครั้งที่ {attempt + 1}/{max_retries})")
                time.sleep(wait_time)
            else:
                raise e
        except Exception as e:
            raise e


# --- 4. ส่วนประมวลผล ---
if api_key:
    client = genai.Client(api_key=api_key)
    uploaded_file = st.file_uploader("เลือกไฟล์ PDF เอกสารบัญชี", type=["pdf"])

    if uploaded_file is not None:
        if st.button("🚀 เริ่มสกัดข้อมูลบัญชี (เน้นความแม่นยำ)", type="primary"):
            uploaded_api_file = None
            with st.spinner("🧠 กำลังวิเคราะห์ข้อมูลเอกสาร (อาจใช้เวลาสักครู่ตามขนาดไฟล์)..."):
                try:
                    uploaded_api_file = client.files.upload(
                        file=io.BytesIO(uploaded_file.read()),
                        config=types.UploadFileConfig(mime_type='application/pdf')
                    )

                    prompt = """คุณเป็นนักบัญชีผู้เชี่ยวชาญ ทำการตรวจอ่านเอกสารบัญชีจาก PDF นี้อย่างรายละเอียดทุกหน้า
                    
                    ข้อบังคับเน้นความถูกต้องของตัวเลข:
                    1. 'amount', 'vat', 'total' ดึงเฉพาะตัวเลขที่ปรากฏจริงบนหน้าเอกสารเท่านั้น ห้ามคิดคำนวณเองหรือเดาขึ้นมาเด็ดขาด
                    2. ตัดเครื่องหมาย comma (,) ออก และแปลงตัวเลขเป็น float (เช่น 1,500.50 ให้ใส่ 1500.50)
                    3. 'vendor_name' ต้องเป็นชื่อผู้ออกใบกำกับภาษี/ผู้ขาย เท่านั้น (ดูจากหัวกระดาษหรือตราประทับ)
                    4. หากเอกสารมีหลายหน้าหรือหลายใบใน PDF เดียว ให้สกัดแยกออกเป็น List ให้ครบทุกใบ
                    """

                    config = types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=AccountingDocumentList,
                        temperature=0.0,
                    )

                    # 1. ลอง gemini-2.5-pro พร้อม Retry
                    try:
                        response = generate_with_retry(
                            client, 'gemini-2.5-pro', [uploaded_api_file, prompt], config
                        )
                    except Exception as e:
                        # 2. ถ้า Pro ไม่ไหวจริงๆ ให้สลับมา gemini-3.5-flash พร้อม Retry
                        st.warning("⚠️ โมเดล Pro คิวแน่นเกินไป กำลังสลับไปใช้ gemini-3.5-flash ประมวลผลสำรอง...")
                        response = generate_with_retry(
                            client, 'gemini-3.5-flash', [uploaded_api_file, prompt], config
                        )

                    parsed_data: AccountingDocumentList = response.parsed
                    
                    if parsed_data and parsed_data.documents:
                        docs_list = [item.model_dump() for item in parsed_data.documents]
                        df = pd.DataFrame(docs_list)
                        
                        expected_cols = ["doc_type", "date", "no", "vendor_name", "vendor_tax_id", "branch", "description", "amount", "vat", "total", "remark"]
                        df = df.reindex(columns=[c for c in expected_cols if c in df.columns])
                        
                        st.session_state.extracted_df = df
                        st.success(f"✅ วิเคราะห์เสร็จสิ้น! พบทั้งหมด {len(df)} รายการ")
                    else:
                        st.warning("⚠️ ไม่พบข้อมูลเอกสารในไฟล์ที่อัปโหลด")

                except Exception as e:
                    st.error(f"❌ เกิดข้อผิดพลาดในการประมวลผล: {str(e)}")
                
                finally:
                    if uploaded_api_file:
                        try:
                            client.files.delete(name=uploaded_api_file.name)
                        except Exception:
                            pass

    if st.session_state.extracted_df is not None:
        st.dataframe(st.session_state.extracted_df, use_container_width=True)
        
        excel_data = to_excel(st.session_state.extracted_df)
        st.download_button(
            label="📥 ดาวน์โหลดไฟล์ Excel (.xlsx)",
            data=excel_data,
            file_name=f"Accounting_Tax_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary"
        )
else:
    st.warning("👈 กรุณาใส่ API Key ที่แถบด้านซ้ายก่อนครับ")