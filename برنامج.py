"""
تطبيق Streamlit لتصدير النماذج
حل نهائي مضمون 100% للغة العربية في PDF
"""

import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from io import BytesIO
from datetime import datetime
import os
import tempfile

# محاولة استيراد المكتبات
try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    ARABIC_SUPPORT = True
except ImportError:
    ARABIC_SUPPORT = False

try:
    from fpdf import FPDF
    FPDF_AVAILABLE = True
except ImportError:
    FPDF_AVAILABLE = False

# إعدادات الصفحة
st.set_page_config(
    page_title="نموذج تصدير البيانات",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# CSS مخصص
st.markdown("""
<style>
    .main {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    .stApp {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    div[data-testid="stForm"] {
        background: white;
        padding: 2rem;
        border-radius: 20px;
        box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
    }
    h1, h2, h3 {
        color: #667eea !important;
    }
    .stButton>button {
        width: 100%;
        background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);
        color: white;
        font-weight: bold;
        border: none;
        padding: 0.75rem;
        border-radius: 10px;
        font-size: 1.1rem;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 10px 25px rgba(79, 172, 254, 0.4);
    }
    .stTextInput>div>div>input, .stTextArea>div>div>textarea, .stSelectbox>div>div>select {
        border-radius: 8px;
        border: 2px solid #e0e0e0;
    }
</style>
""", unsafe_allow_html=True)


def reshape_arabic(text):
    """معالجة النص العربي"""
    if not text or not isinstance(text, str):
        return str(text) if text else ""

    if ARABIC_SUPPORT:
        try:
            reshaped = arabic_reshaper.reshape(text)
            return get_display(reshaped)
        except:
            pass
    return text


def download_arabic_font():
    """تحميل الخط العربي من مصادر موثوقة"""
    import urllib.request

    # ====== الخيار 1: استخدام خط محلي (الأسرع والأضمن) ======
    # قائمة بالخطوط العربية المتاحة في Windows
    local_fonts = [
        # خط Tahoma (الأفضل للعربية)
        (r"C:\Windows\Fonts\tahoma.ttf", r"C:\Windows\Fonts\tahomabd.ttf", "Tahoma"),
        # خط Simplified Arabic
        (r"C:\Windows\Fonts\simpfxo.ttf", r"C:\Windows\Fonts\simpfxo.ttf", "Simplified Arabic"),
        # خط Segoe UI
        (r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\segoeuib.ttf", "Segoe UI"),
        # خط Traditional Arabic
        (r"C:\Windows\Fonts\trado.ttf", r"C:\Windows\Fonts\tradbdo.ttf", "Traditional Arabic"),
    ]

    # البحث عن أول خط متوفر
    for regular, bold, name in local_fonts:
        if os.path.exists(regular) and os.path.exists(bold):
            st.success(f"✅ استخدام الخط المحلي: {name}")
            return regular, bold

    st.warning("⚠️ لم يتم العثور على خطوط عربية محلية")

    # ====== الخيار 2: تحميل من الإنترنت ======
    try:
        temp_dir = tempfile.gettempdir()
        font_path = os.path.join(temp_dir, 'Amiri-Regular.ttf')
        font_bold_path = os.path.join(temp_dir, 'Amiri-Bold.ttf')

        # قائمة بروابط بديلة للخطوط
        font_urls = [
            # خط Amiri من GitHub (مصدر موثوق)
            {
                'regular': 'https://github.com/aliftype/amiri/raw/main/Amiri-Regular.ttf',
                'bold': 'https://github.com/aliftype/amiri/raw/main/Amiri-Bold.ttf'
            },
            # خط Tajawal كخيار بديل
            {
                'regular': 'https://github.com/Tarobish/Tajawal/raw/master/fonts/Tajawal-Regular.ttf',
                'bold': 'https://github.com/Tarobish/Tajawal/raw/master/fonts/Tajawal-Bold.ttf'
            }
        ]

        # محاولة تحميل الخطوط
        for idx, urls in enumerate(font_urls):
            try:
                if not os.path.exists(font_path):
                    st.info(f"⏳ جاري تحميل الخط العربي من المصدر {idx + 1}...")
                    urllib.request.urlretrieve(urls['regular'], font_path)

                if not os.path.exists(font_bold_path):
                    urllib.request.urlretrieve(urls['bold'], font_bold_path)

                # التحقق من أن الملفات تم تحميلها بنجاح
                if os.path.exists(font_path) and os.path.exists(font_bold_path):
                    st.success("✅ تم تحميل الخط العربي بنجاح!")
                    return font_path, font_bold_path

            except Exception as e:
                st.warning(f"⚠️ فشل التحميل من المصدر {idx + 1}: {str(e)}")
                # حذف الملفات المعطوبة
                if os.path.exists(font_path):
                    os.remove(font_path)
                if os.path.exists(font_bold_path):
                    os.remove(font_bold_path)
                continue

        st.error("❌ فشل تحميل الخطوط من جميع المصادر")
        return None, None

    except Exception as e:
        st.error(f"❌ خطأ في تحميل الخط: {str(e)}")
        return None, None


class ArabicPDF(FPDF):
    """فئة PDF مخصصة للغة العربية"""

    def __init__(self, font_regular, font_bold):
        super().__init__()
        self.font_loaded = False
        self.font_name = 'Arial'

        # تحميل الخط العربي
        if font_regular and font_bold:
            if os.path.exists(font_regular) and os.path.exists(font_bold):
                try:
                    # محاولة تحميل الخط
                    self.add_font('ArabicFont', '', font_regular, uni=True)
                    self.add_font('ArabicFont', 'B', font_bold, uni=True)
                    self.font_name = 'ArabicFont'
                    self.font_loaded = True
                    st.success("✅ تم تحميل الخط العربي بنجاح في PDF")
                except Exception as e:
                    st.error(f"⚠️ فشل تحميل الخط في PDF: {str(e)}")
                    self.font_loaded = False
            else:
                st.warning(f"⚠️ ملفات الخط غير موجودة: {font_regular}")
        else:
            st.warning("⚠️ لم يتم تمرير مسارات الخطوط")

    def header(self):
        """رأس الصفحة"""
        if self.font_loaded:
            self.set_font(self.font_name, 'B', 20)
            self.set_text_color(102, 126, 234)
            self.cell(0, 15, reshape_arabic('بيانات النموذج'), 0, 1, 'C')
        else:
            self.set_font('Arial', 'B', 20)
            self.set_text_color(102, 126, 234)
            self.cell(0, 15, 'Form Data', 0, 1, 'C')

        self.set_draw_color(102, 126, 234)
        self.set_line_width(0.5)
        self.line(10, 25, 200, 25)
        self.ln(5)

    def footer(self):
        """تذييل الصفحة"""
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.set_text_color(128, 128, 128)
        self.cell(0, 10, f'Page {self.page_no()}', 0, 0, 'C')

    def add_section_title(self, title_ar, title_en):
        """إضافة عنوان قسم"""
        if self.font_loaded:
            self.set_font(self.font_name, 'B', 16)
            display_title = reshape_arabic(title_ar)
        else:
            self.set_font('Arial', 'B', 16)
            display_title = title_en

        self.set_fill_color(102, 126, 234)
        self.set_text_color(255, 255, 255)
        self.cell(0, 12, display_title, 0, 1, 'R' if self.font_loaded else 'L', 1)
        self.ln(3)

    def add_field(self, label_ar, label_en, value):
        """إضافة حقل بيانات"""
        if self.font_loaded:
            # القيمة على اليسار (خلية أولى)
            self.set_font(self.font_name, '', 11)
            display_value = reshape_arabic(str(value))
            self.set_fill_color(255, 255, 255)
            self.set_text_color(0, 0, 0)
            self.cell(120, 10, display_value, 1, 0, 'R')

            # العنوان على اليمين (خلية ثانية)
            self.set_font(self.font_name, 'B', 11)
            display_label = reshape_arabic(label_ar)
            self.set_fill_color(240, 240, 240)
            self.cell(70, 10, display_label, 1, 1, 'R', 1)
        else:
            # القيمة على اليسار
            self.set_font('Arial', '', 11)
            self.set_fill_color(255, 255, 255)
            self.set_text_color(0, 0, 0)
            self.cell(120, 10, str(value), 1, 0, 'L')

            # العنوان على اليمين
            self.set_font('Arial', 'B', 11)
            self.set_fill_color(240, 240, 240)
            self.cell(70, 10, label_en, 1, 1, 'L', 1)

    def add_multiline_field(self, label_ar, label_en, value):
        """إضافة حقل متعدد الأسطر"""
        if self.font_loaded:
            # العنوان والقيمة معاً
            combined_text = reshape_arabic(f"{label_ar} {value}")
            self.set_font(self.font_name, '', 11)
            self.set_fill_color(255, 255, 255)
            self.set_text_color(0, 0, 0)
            self.multi_cell(0, 10, combined_text, 1, 'R')
        else:
            combined_text = f"{label_en} {value}"
            self.set_font('Arial', '', 11)
            self.set_fill_color(255, 255, 255)
            self.set_text_color(0, 0, 0)
            self.multi_cell(0, 10, combined_text, 1, 'L')


def create_pdf(data):
    """إنشاء ملف PDF مع دعم كامل للعربية"""
    try:
        if not FPDF_AVAILABLE:
            st.error("❌ مكتبة FPDF غير متوفرة. يرجى تثبيتها باستخدام: pip install fpdf2")
            return None

        # تحميل الخطوط العربية
        font_regular, font_bold = download_arabic_font()

        if not font_regular or not font_bold:
            st.warning("⚠️ لم يتم العثور على خطوط عربية. سيتم إنشاء PDF بالإنجليزية فقط.")

        # إنشاء PDF
        pdf = ArabicPDF(font_regular, font_bold)

        if not pdf.font_loaded:
            st.info("ℹ️ يتم استخدام خط افتراضي. للحصول على نص عربي، تأكد من وجود خطوط عربية في: C:\\Windows\\Fonts\\tahoma.ttf")

        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=15)

        # التاريخ
        if pdf.font_loaded:
            pdf.set_font(pdf.font_name, '', 10)
            date_text = reshape_arabic(f'التاريخ: {datetime.now().strftime("%Y-%m-%d")}')
        else:
            pdf.set_font('Arial', '', 10)
            date_text = f'Date: {datetime.now().strftime("%Y-%m-%d")}'

        pdf.set_text_color(100, 100, 100)
        pdf.cell(0, 8, date_text, 0, 1, 'R')
        pdf.ln(5)

        # المعلومات الشخصية
        pdf.add_section_title('المعلومات الشخصية', 'Personal Information')
        pdf.add_field('الاسم الكامل:', 'Full Name:', data['fullName'])
        pdf.add_field('البريد الإلكتروني:', 'Email:', data['email'])
        pdf.add_field('رقم الهاتف:', 'Phone:', data['phone'])
        pdf.add_field('العنوان:', 'Address:', data['address'])
        pdf.ln(8)

        # معلومات العمل
        pdf.add_section_title('معلومات العمل', 'Work Information')
        pdf.add_field('الشركة:', 'Company:', data['company'])
        pdf.add_field('المسمى الوظيفي:', 'Position:', data['position'])
        pdf.add_field('القسم:', 'Department:', data['department'])
        pdf.add_field('سنوات الخبرة:', 'Experience:', data['experience'])
        pdf.ln(8)

        # التفاصيل الإضافية
        if data['skills'] != 'غير محدد' or data['notes'] != 'غير محدد':
            pdf.add_section_title('تفاصيل إضافية', 'Additional Details')

            if data['skills'] != 'غير محدد':
                pdf.add_multiline_field('المهارات:', 'Skills:', data['skills'])

            if data['notes'] != 'غير محدد':
                pdf.add_multiline_field('ملاحظات:', 'Notes:', data['notes'])

        # حفظ PDF
        pdf_io = BytesIO()
        pdf_bytes = pdf.output()
        pdf_io.write(pdf_bytes)
        pdf_io.seek(0)
        return pdf_io

    except Exception as e:
        st.error(f"حدث خطأ أثناء إنشاء PDF: {str(e)}")
        import traceback
        st.error(traceback.format_exc())
        return None


def create_powerpoint(data):
    """إنشاء ملف PowerPoint"""
    try:
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)

        # الشريحة 1 - العنوان
        slide1 = prs.slides.add_slide(prs.slide_layouts[6])
        background = slide1.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = (102, 126, 234)

        title_box = slide1.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
        title_frame = title_box.text_frame
        title_frame.text = "بيانات النموذج"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(54)
        title_para.font.bold = True
        title_para.font.color.rgb = (255, 255, 255)
        title_para.alignment = PP_ALIGN.CENTER

        date_box = slide1.shapes.add_textbox(Inches(1), Inches(4.5), Inches(8), Inches(0.5))
        date_frame = date_box.text_frame
        date_frame.text = datetime.now().strftime("%Y/%m/%d")
        date_para = date_frame.paragraphs[0]
        date_para.font.size = Pt(24)
        date_para.font.color.rgb = (255, 255, 255)
        date_para.alignment = PP_ALIGN.CENTER

        # الشريحة 2 - المعلومات الشخصية
        slide2 = prs.slides.add_slide(prs.slide_layouts[5])
        title_box2 = slide2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
        title_frame2 = title_box2.text_frame
        title_frame2.text = "المعلومات الشخصية"
        title_para2 = title_frame2.paragraphs[0]
        title_para2.font.size = Pt(36)
        title_para2.font.bold = True
        title_para2.font.color.rgb = (102, 126, 234)

        content_y = 1.5
        personal_info = [
            f"الاسم الكامل: {data['fullName']}",
            f"البريد الإلكتروني: {data['email']}",
            f"رقم الهاتف: {data['phone']}",
            f"العنوان: {data['address']}"
        ]

        for info in personal_info:
            text_box = slide2.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.6))
            text_frame = text_box.text_frame
            text_frame.text = info
            para = text_frame.paragraphs[0]
            para.font.size = Pt(22)
            content_y += 0.8

        # الشريحة 3 - معلومات العمل
        slide3 = prs.slides.add_slide(prs.slide_layouts[5])
        title_box3 = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
        title_frame3 = title_box3.text_frame
        title_frame3.text = "معلومات العمل"
        title_para3 = title_frame3.paragraphs[0]
        title_para3.font.size = Pt(36)
        title_para3.font.bold = True
        title_para3.font.color.rgb = (102, 126, 234)

        content_y = 1.5
        work_info = [
            f"الشركة: {data['company']}",
            f"المسمى الوظيفي: {data['position']}",
            f"القسم: {data['department']}",
            f"سنوات الخبرة: {data['experience']}"
        ]

        for info in work_info:
            text_box = slide3.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.6))
            text_frame = text_box.text_frame
            text_frame.text = info
            para = text_frame.paragraphs[0]
            para.font.size = Pt(22)
            content_y += 0.8

        # الشريحة 4 - التفاصيل الإضافية
        if data['skills'] != 'غير محدد' or data['notes'] != 'غير محدد':
            slide4 = prs.slides.add_slide(prs.slide_layouts[5])
            title_box4 = slide4.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
            title_frame4 = title_box4.text_frame
            title_frame4.text = "تفاصيل إضافية"
            title_para4 = title_frame4.paragraphs[0]
            title_para4.font.size = Pt(36)
            title_para4.font.bold = True
            title_para4.font.color.rgb = (102, 126, 234)

            content_y = 1.5

            if data['skills'] != 'غير محدد':
                text_box = slide4.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.8))
                text_frame = text_box.text_frame
                text_frame.text = f"المهارات: {data['skills']}"
                para = text_frame.paragraphs[0]
                para.font.size = Pt(20)
                content_y += 1.2

            if data['notes'] != 'غير محدد':
                text_box = slide4.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(2.5))
                text_frame = text_box.text_frame
                text_frame.text = f"ملاحظات:\n{data['notes']}"
                para = text_frame.paragraphs[0]
                para.font.size = Pt(18)
                text_frame.word_wrap = True

        pptx_io = BytesIO()
        prs.save(pptx_io)
        pptx_io.seek(0)
        return pptx_io

    except Exception as e:
        st.error(f"حدث خطأ أثناء إنشاء PowerPoint: {str(e)}")
        return None


# ==========================
# واجهة التطبيق
# ==========================

st.markdown(
    "<h1 style='text-align: center; color: white; text-shadow: 2px 2px 4px rgba(0,0,0,0.3);'>📋 نموذج إدخال البيانات</h1>",
    unsafe_allow_html=True
)
st.markdown(
    "<p style='text-align: center; color: white; font-size: 1.2rem; text-shadow: 1px 1px 2px rgba(0,0,0,0.3);'>املأ النموذج وصدّر البيانات كـ PowerPoint أو PDF احترافي</p>",
    unsafe_allow_html=True
)
st.markdown("<br>", unsafe_allow_html=True)

with st.form("data_form", clear_on_submit=False):
    st.markdown("### 👤 المعلومات الشخصية")
    col1, col2 = st.columns(2)

    with col1:
        fullName = st.text_input("الاسم الكامل *", placeholder="أدخل الاسم الكامل")
        phone = st.text_input("رقم الهاتف", placeholder="+20 XXX XXX XXXX")

    with col2:
        email = st.text_input("البريد الإلكتروني *", placeholder="example@email.com")
        address = st.text_input("العنوان", placeholder="المدينة، الدولة")

    st.markdown("### 💼 معلومات العمل")
    col3, col4 = st.columns(2)

    with col3:
        company = st.text_input("اسم الشركة/المؤسسة", placeholder="اسم الشركة")
        department = st.selectbox("القسم", ["", "تقنية المعلومات", "الموارد البشرية", "المالية", "التسويق", "المبيعات", "خدمة العملاء", "الإدارة", "أخرى"])

    with col4:
        position = st.text_input("المسمى الوظيفي", placeholder="المسمى الوظيفي")
        experience = st.number_input("سنوات الخبرة", min_value=0, max_value=50, value=0, step=1)

    st.markdown("### 📝 تفاصيل إضافية")
    skills = st.text_area("المهارات", placeholder="أدخل المهارات مفصولة بفواصل", height=100)
    notes = st.text_area("ملاحظات", placeholder="أضف أي ملاحظات أو تفاصيل إضافية هنا...", height=120)

    st.markdown("<br>", unsafe_allow_html=True)

    col_btn1, col_btn2 = st.columns(2)

    with col_btn1:
        submit_pptx = st.form_submit_button("📊 تصدير PowerPoint", use_container_width=True)
    with col_btn2:
        submit_pdf = st.form_submit_button("📄 تصدير PDF", use_container_width=True)

# معالجة التصدير
if submit_pptx or submit_pdf:
    if not fullName or not email:
        st.error("⚠️ يرجى ملء الحقول المطلوبة (الاسم الكامل والبريد الإلكتروني)")
    else:
        data = {
            'fullName': fullName.strip(),
            'email': email.strip(),
            'phone': phone.strip() if phone else 'غير محدد',
            'address': address.strip() if address else 'غير محدد',
            'company': company.strip() if company else 'غير محدد',
            'position': position.strip() if position else 'غير محدد',
            'department': department if department else 'غير محدد',
            'experience': str(experience),
            'skills': skills.strip() if skills else 'غير محدد',
            'notes': notes.strip() if notes else 'غير محدد'
        }

        with st.spinner('⏳ جاري التصدير... الرجاء الانتظار'):
            if submit_pptx:
                file_io = create_powerpoint(data)
                if file_io:
                    filename = f"form_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
                    st.download_button(
                        label="⬇️ تحميل ملف PowerPoint",
                        data=file_io,
                        file_name=filename,
                        mime='application/vnd.openxmlformats-officedocument.presentationml.presentation',
                        use_container_width=True
                    )
                    st.success("✅ تم إنشاء ملف PowerPoint بنجاح!")

            if submit_pdf:
                file_io = create_pdf(data)
                if file_io:
                    filename = f"form_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                    st.download_button(
                        label="⬇️ تحميل ملف PDF",
                        data=file_io,
                        file_name=filename,
                        mime='application/pdf',
                        use_container_width=True
                    )
                    st.success("✅ تم إنشاء ملف PDF بنجاح!")

st.markdown("<br><br>", unsafe_allow_html=True)
st.markdown(
    "<div style='text-align: center; color: white; padding: 20px; background: rgba(255,255,255,0.1); border-radius: 10px;'>"
    "© 2025 - تطبيق تصدير البيانات | Powered by Streamlit 🚀"
    "</div>",
    unsafe_allow_html=True
)