import streamlit as st
import ollama
from docx import Document
from pptx import Presentation
from pdf2docx import Converter
import os

# --- إعدادات واجهة المستخدم ---
st.set_page_config(page_title="المترجم الذكي المحلي", layout="centered")
st.title("🎯 مترجم المستندات المحلي (Ollama Llama3)")
st.write("ترجمة احترافية بدون إنترنت للملفات (Word, PDF, PPTX)")

# --- دالة الترجمة باستخدام الموديل الذي حملتيه ---
def translate_text(text):
    if not text.strip() or len(text) < 2:
        return text
    try:
        # استخدام الموديل llama3 الذي تم تحميله بنجاح
        response = ollama.generate(model='llama3', 
                                  prompt=f"Translate this text to Arabic. Return ONLY the translation, no extra comments: {text}")
        return response['response']
    except Exception as e:
        return text

# --- واجهة رفع الملفات ---
uploaded_file = st.file_uploader("ارفع ملفك المترجم هنا", type=['docx', 'pptx', 'pdf'])

if uploaded_file is not None:
    input_path = uploaded_file.name
    # تحديد الامتداد
    ext = input_path.split('.')[-1].lower()
    
    # تحويل اسم ملف المخرجات ليكون وورد دائماً في حالة الـ PDF لضمان الفتح
    if ext == 'pdf':
        output_path = f"translated_{input_path.rsplit('.', 1)[0]}.docx"
    else:
        output_path = f"translated_{input_path}"

    if st.button("إبدأ عملية الترجمة"):
        with st.spinner("جاري المعالجة... قد يستغرق الملف الكبير بعض الوقت"):
            # 1. حفظ الملف الأصلي مؤقتاً للتمكن من قراءته
            with open(input_path, "wb") as f:
                f.write(uploaded_file.getbuffer())

            try:
                # 2. معالجة ملفات Word (.docx)
                if ext == 'docx':
                    doc = Document(input_path)
                    for p in doc.paragraphs:
                        if p.text.strip():
                            p.text = translate_text(p.text)
                    doc.save(output_path)

                # 3. معالجة ملفات PowerPoint (.pptx)
                elif ext == 'pptx':
                    prs = Presentation(input_path)
                    for slide in prs.slides:
                        for shape in slide.shapes:
                            if hasattr(shape, "text"):
                                shape.text = translate_text(shape.text)
                    prs.save(output_path)

                # 4. معالجة ملفات PDF (تحويل لـ Word ثم ترجمة)
                elif ext == 'pdf':
                    st.info("جاري تحويل الـ PDF إلى Word أولاً...")
                    cv = Converter(input_path)
                    cv.convert(output_path, start=0, end=None)
                    cv.close()
                    
                    # ترجمة المحتوى بعد التحويل (اختياري، يستهلك وقت في الملفات الكبيرة)
                    doc = Document(output_path)
                    for p in doc.paragraphs:
                        if p.text.strip():
                            p.text = translate_text(p.text)
                    doc.save(output_path)

                # 5. عرض زر التحميل النهائي
                if os.path.exists(output_path):
                    st.success("تمت الترجمة والحفظ بنجاح!")
                    with open(output_path, "rb") as file:
                        st.download_button(
                            label="📥 تحميل الملف المترجم جاهزاً",
                            data=file,
                            file_name=output_path,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )
                else:
                    st.error("عذراً، لم نتمكن من إنشاء الملف المترجم.")

            except Exception as e:
                st.error(f"حدث خطأ تقني: {e}")

            # تنظيف الملفات المؤقتة من الجهاز
            if os.path.exists(input_path):
                os.remove(input_path)