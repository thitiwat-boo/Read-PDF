import io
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
    date: str = Field(description="วันที่เอกสาร")
    no: str = Field(description="เลขที่เอกสาร")
    vendor_name: str = Field(description="ชื่อผู้ขาย/ผู้ออกเอกสารเท่านั้น")
    vendor_tax_id: str = Field(description="เลขประจำตัวผู้เสียภาษีผู้ขาย")
    branch: str = Field(description="สาขาผู้ขาย")
    description: str = Field(description="สรุปคำอธิบายรายการ/ชื่อสินค้า/ค่าบริการ")
    amount: Optional[float] = Field(default=0.0, description="จำนวนเงินก่อนภาษี (ตัวเลขเท่านั้น หากไม่มีใส่ 0)")
    vat: Optional[float] = Field(default=0.0, description="ภาษีมูลค่าเพิ่ม (ตัวเลขเท่านั้น หากไม่มีใส่ 0)")
    total: Optional[float] = Field(default=0.0, description="จำนวนเงินรวมทั้งสิ้น (ตัวเลขเท่านั้น)")
    remark: Optional[str] = Field(default="", description="หมายเหตุ/ลายมือ/ข้อความเขียนเพิ่มเติม")

class AccountingDocumentList(BaseModel):
    documents: list[AccountingItem]


# --- 2. ตั้งค่า Streamlit ---
st.set_page_config(page_title="Tax Invoice & Receipt Extractor", page_icon="🧾", layout="wide")
st.title("🧾 PDF Invoice & Receipt Extractor (for Accounting)")
st.markdown("ระบบอ่านใบกำกับภาษี/ใบเสร็จ/ใบแจ้งหนี้ สกัดข้อมูลหัวบิลและคำอธิบายรายการส่งออก Excel")

if "extracted_df" not in st.session_state:
    st.session_state.extracted_df = None

# --- 3. Sidebar ---
with st.sidebar:
    st.header("🔑 เปิดใช้งานระบบ (API Key)")
    api_key = st.text_input("ใส่ Gemini API Key ของคุณ", type="password")
    st.info("หากยังไม่มี API Key ให้ไปขอได้ที่: [aistudio.google.com](https://aistudio.google.com)")

def to_excel(df_data: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_data.to_excel(writer, index=False, sheet_name='Tax_Accounting_Report')
    return output.getvalue()


# --- 4. ส่วนประมวลผลหลัก ---
if api_key:
    client = genai.Client(api_key=api_key)
    uploaded_file = st.file_uploader("เลือกไฟล์ PDF เอกสารบัญชี (รองรับไฟล์หลายหน้า)", type=["pdf"])

    if uploaded_file is not None:
        if st.button("🚀 เริ่มสกัดข้อมูลบัญชี", type="primary"):
            with st.spinner("🧠 กำลังวิเคราะห์ข้อมูลเอกสาร..."):
                try:
                    pdf_bytes = uploaded_file.read()

                    prompt = """สกัดข้อมูลเอกสารบัญชี (ใบกำกับภาษี/ใบแจ้งหนี้/ใบเสร็จ) ทุกใบใน PDF นี้

                    ข้อบังคับสำคัญ:
                    1. doc_type ให้ระบุประเภทเอกสารตามจริง เช่น ใบกำกับภาษี, ใบเสร็จรับเงิน, ใบแจ้งหนี้
                    2. vendor_name ให้ใช้ชื่อ "ผู้ขาย/ผู้ออกเอกสาร" เท่านั้น ห้ามเอาชื่อผู้ซื้อมาใส่
                    3. description ให้รวมคำอธิบายรายการสินค้า/บริการ หรือเนื้อหาสำคัญที่มีผลต่อการลงบัญชี
                    4. remark ให้เก็บข้อความ ลายมือ หรือเลข PU/อ้างอิง ที่เขียนเพิ่มบนเอกสาร
                    5. ห้ามเดาตัวเลขขึ้นมาเอง ดึงเฉพาะตัวเลขที่ปรากฏจริงบน PDF และแปลงเป็น float ตัวเลขล้วน
                    """

                    config = types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=AccountingDocumentList,
                        temperature=0.1,
                    )

                    # สลับไปใช้ gemini-1.5-flash อัตโนมัติหากโมเดลหลักติด error 503
                    try:
                        response = client.models.generate_content(
                            model='gemini-2.5-flash',
                            contents=[
                                types.Part.from_bytes(data=pdf_bytes, mime_type='application/pdf'),
                                prompt
                            ],
                            config=config
                        )
                    except APIError as e:
                        if e.code == 503:
                            st.warning("⚠️ โมเดล 2.5-flash มีผู้ใช้งานแน่นหนา กำลังสลับไปใช้ 1.5-flash สำรอง...")
                            response = client.models.generate_content(
                                model='gemini-1.5-flash',
                                contents=[
                                    types.Part.from_bytes(data=pdf_bytes, mime_type='application/pdf'),
                                    prompt
                                ],
                                config=config
                            )
                        else:
                            raise e

                    # ดึงข้อมูลผ่าน response.parsed Direct Object ป้องกันปัญหา string parsing
                    parsed_data: AccountingDocumentList = response.parsed
                    
                    if parsed_data and parsed_data.documents:
                        # แปลง Pydantic Objects เป็น List of Dicts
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