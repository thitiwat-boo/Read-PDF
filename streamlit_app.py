import streamlit as st
from google import genai
from google.genai import types
import json
import pandas as pd
import io
from datetime import datetime

# --- ตั้งค่าหน้าเว็บ ---
st.set_page_config(page_title="Tax Invoice & Receipt Extractor", page_icon="🧾", layout="wide")
st.title("🧾 PDF Invoice & Receipt Extractor (for Accounting)")
st.markdown("ระบบอ่านใบกำกับภาษี/ใบเสร็จ/ใบแจ้งหนี้ สกัดข้อมูลหัวบิลและคำอธิบายรายการส่งออก Excel")

# --- แถบข้าง (Sidebar) ---
with st.sidebar:
    st.header("🔑 เปิดใช้งานระบบ (API Key)")
    api_key = st.text_input("ใส่ Gemini API Key ของคุณ", type="password")
    st.info("หากยังไม่มี API Key ให้ไปขอได้ที่: [aistudio.google.com](https://aistudio.google.com)")

# --- ส่วนประมวลผล ---
if api_key:
    # สร้าง Client จาก SDK ใหม่
    client = genai.Client(api_key=api_key)
    
    uploaded_file = st.file_uploader("เลือกไฟล์ PDF เอกสารบัญชี (รองรับไฟล์หลายหน้า)", type=["pdf"])

    if uploaded_file is not None:
        if st.button("🚀 เริ่มสกัดข้อมูลบัญชี"):
            with st.spinner("🧠 กำลังวิเคราะห์ข้อมูลและอ่านคำอธิบายรายการ..."):
                try:
                    pdf_bytes = uploaded_file.read()
                    
                    # กำหนด Prompt ดึงข้อมูลหัวบิล + รายละเอียดคำอธิบายสินค้า/บริการ
                    prompt = """สกัดข้อมูลเอกสารบัญชี (ใบกำกับภาษี/ใบแจ้งหนี้/ใบเสร็จ) ทุกใบใน PDF นี้ ออกมาเป็น JSON List
                    โครงสร้าง JSON ที่ต้องการ:
                    [
                     {
                        "doc_type": "ประเภทเอกสาร (เลือกเฉพาะ: ใบกำกับภาษี, ใบเสร็จรับเงิน, ใบแจ้งหนี้, ใบส่งของ, หรือ อื่นๆ)",
                        "date": "วันที่เอกสาร",
                        "no": "เลขที่เอกสาร",
                        "vendor_name": "ชื่อผู้ขาย/ร้านค้า",
                        "vendor_tax_id": "เลขประจำตัวผู้เสียภาษีผู้ขาย",
                        "branch": "สาขาผู้ขาย",
                        "description": "สรุปคำอธิบายรายการ/ชื่อสินค้า/ค่าบริการ เพื่อใช้บันทึกบัญชี",
                        "amount": "จำนวนเงินก่อนภาษี (ตัวเลข)",
                        "vat": "ภาษีมูลค่าเพิ่ม (ตัวเลข)",
                        "total": "จำนวนเงินรวมทั้งสิ้น (ตัวเลข)",
                        "remark": "ข้อความ/ลายมือ/หมายเลขดินสอที่เขียนเพิ่มเติมบนหัวกระดาษ (ถ้ามี)"
                          }
                        ]

                        ข้อบังคับสำคัญ:
                        1. 'doc_type' ให้ระบุประเภทเอกสารตามความจริง เช่น ใบกำกับภาษี, ใบเสร็จรับเงิน, ใบแจ้งหนี้
                        2. 'vendor_name' ให้ใช้ชื่อ "ผู้ขาย/ผู้ออกเอกสาร" เท่านั้น ห้ามเอาชื่อผู้ซื้อมาใส่
                        3. 'description' ให้รวมคำอธิบายรายการสินค้า/บริการ หรือเนื้อหาสำคัญที่มีผลต่อการลงบัญชี
                        4. 'remark' ให้เก็บข้อความ ลายมือ หรือเลข PU/อ้างอิง ที่เขียนเพิ่มบนเอกสาร
                        5. ห้ามคำนวณหรือเดาตัวเลขขึ้นมาเองเด็ดขาด ดึงเฉพาะตัวเลขที่ปรากฏจริงบน PDF
                        """
                    
                    # เรียกใช้ gemini-2.5-flash ในการสกัดข้อมูล
                    response = client.models.generate_content(
                        model='gemini-2.5-flash',
                        contents=[
                            types.Part.from_bytes(
                                data=pdf_bytes,
                                mime_type='application/pdf',
                            ),
                            prompt
                        ],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json"
                        )
                    )
                    
                    # แปลงข้อความ JSON เป็น List/DataFrame
                    data_list = json.loads(response.text.strip())
                    if isinstance(data_list, dict): 
                        data_list = [data_list]
                    
                    df = pd.DataFrame(data_list)
                    
                    # จัดเรียงคอลัมน์ให้ดูง่ายสำหรับการทำบัญชี
                    expected_cols = ["doc_type","date", "no", "vendor_name", "vendor_tax_id", "branch", "description", "amount", "vat", "total", "remark"]
                    df = df.reindex(columns=[c for c in expected_cols if c in df.columns])
                    
                    st.success(f"✅ วิเคราะห์เสร็จสิ้น! พบทั้งหมด {len(df)} รายการ")
                    st.dataframe(df, use_container_width=True) # แสดงตารางบนหน้าเว็บ
                    
                    # ฟังก์ชันสร้างไฟล์ Excel
                    def to_excel(df_data):
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            df_data.to_excel(writer, index=False, sheet_name='Tax_Accounting_Report')
                        return output.getvalue()
                    
                    excel_data = to_excel(df)
                    
                    # ปุ่มดาวน์โหลด .xlsx
                    st.download_button(
                        label="📥 ดาวน์โหลดไฟล์ Excel (.xlsx)",
                        data=excel_data,
                        file_name=f"Accounting_Tax_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    
                except Exception as e:
                    st.error(f"❌ เกิดข้อผิดพลาด: {str(e)}")
else:
    st.warning("👈 กรุณาใส่ API Key ที่แถบด้านซ้ายก่อนครับ")