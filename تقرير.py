# -*- coding: utf-8 -*-
"""
تقرير الرموز المُحدَّثة:
- الشاشة تبدأ فارغة (بدون نتائج وإحصائيات)
- زر "تنفيذ الاستعلام" بالأزرق أعلى الشاشة
- عند الضغط عليه: يتم تحميل الإحصائيات (القسم 3) والنتائج (القسم 4)
- إضافة زر Excel بجانب PDF لتصدير نفس النتائج
"""

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.scrollview import ScrollView
from kivy.uix.popup import Popup
from kivy.uix.screenmanager import ScreenManager, Screen
from kivy.uix.textinput import TextInput
from kivy.core.window import Window
from kivy.core.text import LabelBase
from kivy.metrics import dp
from kivy.graphics import Color, Rectangle, Line
from kivy.clock import Clock
import sqlite3
import os
import datetime

# ===================== PDF & Excel =====================
try:
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.colors import Color as RLColor
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    REPORTLAB_AVAILABLE = True
except Exception as _e:
    print("⚠️ reportlab غير متوفر:", _e)
    REPORTLAB_AVAILABLE = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except Exception as _e:
    print("⚠️ openpyxl غير متوفر:", _e)
    OPENPYXL_AVAILABLE = False

# ===================== التعريب =====================
import arabic_reshaper
from bidi.algorithm import get_display

# المسار الصحيح
ARABIC_FONT_REGULAR = "/storage/emulated/0/Mhli/hs_system/Fonts/Amiri-1.001/Amiri-Regular.ttf"
ARABIC_FONT_BOLD = "/storage/emulated/0/Mhli/hs_system/Fonts/Amiri-1.001/Amiri-Bold.ttf"

# احتياطي: ابحث في مسارات أخرى
if not os.path.exists(ARABIC_FONT_REGULAR):
    alternatives = [
        "/storage/emulated/0/Mhli/hs_system/Fonts/Amiri-Regular.ttf",
        "Amiri-Regular.ttf",  # في نفس مجلد التطبيق
        os.path.join(os.path.dirname(__file__), "Amiri-Regular.ttf"),
    ]
    for alt in alternatives:
        if os.path.exists(alt):
            ARABIC_FONT_REGULAR = alt
            ARABIC_FONT_BOLD = alt.replace("Regular", "Bold")
            break

# فحص نهائي مع طباعة تشخيصية
print("🔍 فحص الخط:")
print("   Regular موجود؟", os.path.exists(ARABIC_FONT_REGULAR))
print("   Bold موجود؟", os.path.exists(ARABIC_FONT_BOLD))

if os.path.exists(ARABIC_FONT_REGULAR):
    LabelBase.register(
        name='ArabicFont',
        fn_regular=ARABIC_FONT_REGULAR,
        fn_bold=ARABIC_FONT_BOLD if os.path.exists(ARABIC_FONT_BOLD) else ARABIC_FONT_REGULAR
    )
    FONT = "ArabicFont"
    print("✅ تم تحميل الخط:", ARABIC_FONT_REGULAR)
else:
    FONT = None
    print("⚠️ لم يتم العثور على الخط العربي")


def ar(text):
    if text is None:
        return ""
    text = str(text)
    try:
        return get_display(arabic_reshaper.reshape(text))
    except Exception:
        return text

# ===================== الألوان =====================
COLOR_BG_APP        = (0.06, 0.07, 0.10, 1)
COLOR_BG_SURFACE    = (0.09, 0.10, 0.14, 1)
COLOR_BG_ELEVATED   = (0.12, 0.13, 0.18, 1)
COLOR_BG_POPUP      = (0.09, 0.10, 0.14, 1)
COLOR_BORDER        = (0.30, 0.28, 0.22, 1)
COLOR_BORDER_SOFT   = (0.20, 0.19, 0.16, 1)
COLOR_GOLD          = (0.83, 0.69, 0.36, 1)
COLOR_TEXT          = (0.90, 0.89, 0.86, 1)
COLOR_TEXT_DIM      = (0.62, 0.60, 0.56, 1)
COLOR_PRIMARY       = (0.42, 0.36, 0.22, 1)
COLOR_PRIMARY_DARK  = (0.14, 0.13, 0.12, 1)
COLOR_SUCCESS       = (0.30, 0.42, 0.28, 1)
COLOR_WARNING       = (0.58, 0.42, 0.20, 1)
COLOR_BLUE_BTN      = (0.20, 0.45, 0.75, 1)
COLOR_EXCEL_BTN     = (0.15, 0.55, 0.25, 1) # لون أخضر لزر الإكسل

COLOR_CELL_EMPTY    = (0.10, 0.11, 0.14, 1)
COLOR_CELL_FILLED   = (0.14, 0.16, 0.21, 1)
COLOR_CELL_CHANGED  = (0.42, 0.32, 0.12, 1)
COLOR_CELL_HEADER   = (0.15, 0.17, 0.22, 1)

COLOR_V_HEADERS = [
    (0.25, 0.20, 0.10, 1),
    (0.20, 0.22, 0.30, 1),
    (0.25, 0.20, 0.30, 1),
    (0.20, 0.25, 0.20, 1),
]
COLOR_CURRENT_HEADER = (0.15, 0.32, 0.20, 1)
# ===================== مولّد ألوان النسخ =====================
def get_version_colors(index):
        """
        يُرجع (لون الرأس، لون خلفية الخلايا العادية، لون الخلية الفارغة)
        لكل نسخة بناءً على ترتيبها، بحيث يختلف كل لون عن السابق.
        """
        # لوحة ألوان متتابعة (10 ألوان) - كل نسخة تأخذ لوناً مختلفاً
        PALETTE = [
            # (رأس، خلية عادية، خلية فارغة)
            ((0.20, 0.35, 0.55, 1), (0.13, 0.18, 0.26, 1), (0.10, 0.13, 0.18, 1)),  # أزرق
            ((0.50, 0.30, 0.15, 1), (0.22, 0.16, 0.10, 1), (0.15, 0.11, 0.08, 1)),  # برتقالي
            ((0.25, 0.45, 0.25, 1), (0.14, 0.20, 0.14, 1), (0.10, 0.14, 0.10, 1)),  # أخضر
            ((0.45, 0.20, 0.40, 1), (0.20, 0.12, 0.18, 1), (0.14, 0.09, 0.13, 1)),  # بنفسجي
            ((0.45, 0.35, 0.15, 1), (0.22, 0.18, 0.10, 1), (0.15, 0.12, 0.08, 1)),  # ذهبي
            ((0.20, 0.40, 0.45, 1), (0.12, 0.20, 0.22, 1), (0.09, 0.14, 0.15, 1)),  # تركوازي
            ((0.50, 0.25, 0.25, 1), (0.22, 0.14, 0.14, 1), (0.15, 0.10, 0.10, 1)),  # أحمر
            ((0.30, 0.30, 0.50, 1), (0.16, 0.16, 0.24, 1), (0.11, 0.11, 0.17, 1)),  # بنفسجي فاتح
            ((0.35, 0.40, 0.20, 1), (0.17, 0.20, 0.12, 1), (0.12, 0.14, 0.09, 1)),  # زيتوني
            ((0.40, 0.25, 0.45, 1), (0.18, 0.13, 0.22, 1), (0.13, 0.09, 0.15, 1)),  # أرجواني
        ]
        return PALETTE[index % len(PALETTE)]
# ===================== أدوات الواجهة =====================
def make_label(text, **kwargs):
    kwargs.setdefault('color', COLOR_TEXT)
    lbl = Label(text=ar(text), **kwargs)
    if FONT:
        lbl.font_name = FONT
    return lbl

def make_button(text, **kwargs):
    kwargs.setdefault('color', (1, 1, 1, 1))
    kwargs.setdefault('font_size', dp(14))
    kwargs.setdefault('background_normal', '')
    kwargs.setdefault('background_down', '')
    btn = Button(text=ar(text), **kwargs)
    if FONT:
        btn.font_name = FONT
    return btn

def make_input(hint="", **kwargs):
    kwargs.setdefault('background_color', (1, 1, 1, 1))
    kwargs.setdefault('foreground_color', (0, 0, 0, 1))
    kwargs.setdefault('hint_text_color', (0.5, 0.5, 0.5, 1))
    kwargs.setdefault('font_size', dp(13))
    kwargs.setdefault('padding', [dp(6), dp(6), dp(6), dp(6)])
    ti = TextInput(hint_text=ar(hint), **kwargs)
    if FONT:
        ti.font_name = FONT
    return ti

def add_dark_bg(widget, color=COLOR_BG_SURFACE):
    with widget.canvas.before:
        Color(*color)
        bg = Rectangle(pos=widget.pos, size=widget.size)
    def upd(inst, val):
        bg.pos = inst.pos
        bg.size = inst.size
    widget.bind(pos=upd, size=upd)

def add_bordered_bg(widget, bg_color=COLOR_BG_SURFACE, border_color=COLOR_BORDER):
    with widget.canvas.before:
        Color(*bg_color)
        bg = Rectangle(pos=widget.pos, size=widget.size)
        Color(*border_color)
        ln = Line(rectangle=(widget.x, widget.y, widget.width, widget.height), width=1.2)
    def upd(inst, val):
        bg.pos = inst.pos
        bg.size = inst.size
        ln.rectangle = (inst.x, inst.y, inst.width, inst.height)
    widget.bind(pos=upd, size=upd)

def add_classic_frame(widget, bg_color=COLOR_BG_SURFACE,
                      outer_color=COLOR_BORDER, inner_color=COLOR_BORDER_SOFT):
    with widget.canvas.before:
        Color(*bg_color)
        bg = Rectangle(pos=widget.pos, size=widget.size)
        Color(*outer_color)
        outer = Line(rectangle=(widget.x, widget.y, widget.width, widget.height), width=1.4)
        Color(*inner_color)
        inner = Line(rectangle=(widget.x + dp(3), widget.y + dp(3),
                                widget.width - dp(6), widget.height - dp(6)), width=0.8)
    def upd(inst, val):
        bg.pos = inst.pos
        bg.size = inst.size
        outer.rectangle = (inst.x, inst.y, inst.width, inst.height)
        inner.rectangle = (inst.x + dp(3), inst.y + dp(3),
                           inst.width - dp(6), inst.height - dp(6))
    widget.bind(pos=upd, size=upd)

def add_hairline(widget, color=COLOR_BORDER_SOFT, thickness=1, position="top"):
    with widget.canvas.after:
        Color(*color)
        line = Rectangle(pos=widget.pos, size=(widget.width, dp(thickness)))
    def upd(inst, val):
        y = inst.top - dp(thickness) if position == "top" else inst.y
        line.pos = (inst.x, y)
        line.size = (inst.width, dp(thickness))
    widget.bind(pos=upd, size=upd)

def show_popup_msg(title, msg, size=(0.88, 0.32)):
    content = BoxLayout(orientation='vertical', padding=dp(18), spacing=dp(12))
    add_dark_bg(content, COLOR_BG_POPUP)
    lbl = make_label(msg, color=COLOR_TEXT, font_size=dp(14),
                     halign='center', valign='middle')
    lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))
    content.add_widget(lbl)
    popup = Popup(title=ar(title),
                  title_font=FONT if FONT else "Roboto",
                  title_color=COLOR_GOLD, title_size=dp(16),
                  content=content, size_hint=size,
                  background_color=COLOR_BG_POPUP,
                  background='', separator_color=COLOR_GOLD)
    popup.open()
    return popup

# ===================== قاعدة البيانات =====================
DB_NAME = "/storage/emulated/0/Mhli/hs_system/hs_database.db"
GRAIN_FEE_COL = "رسوم مؤسسة الحبوب 1%"

BASE_FIELDS = ["hs_code", "item_name", "fee_category"]

SUB_FIELDS = [
    "modified_category",
    "sales",
    "tax_mechanism",
    "circular_no",
    "notes",
    "apply_date",
    "exempt_goods",
    GRAIN_FEE_COL,
]

SUB_FIELD_LABELS = {
    "modified_category": "المعدلة",
    "sales": "المبيعات",
    "tax_mechanism": "الآلية",
    "circular_no": "التعميم",
    "notes": "ملاحظات",
    "apply_date": "التاريخ",
    "exempt_goods": "مستثناة",
    GRAIN_FEE_COL: "حبوب1%",
}

def get_conn():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn

def _norm(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.lower() in ("", "null", "none", "—", "-"):
        return ""
    return s

# ===================== الاستعلامات =====================
def get_updated_codes_list():
        conn = get_conn()
        c = conn.cursor()
    
        # جلب جميع الرموز من الجدولين
        c.execute("SELECT DISTINCT hs_code FROM hs_items")
        codes_main = set(r[0] for r in c.fetchall())
        try:
            c.execute("SELECT DISTINCT hs_code FROM hs_items_history")
            codes_hist = set(r[0] for r in c.fetchall())
        except Exception:
            codes_hist = set()
    
        all_codes = sorted(codes_main | codes_hist)
        results = []
    
        # دالة مساعدة للقراءة الآمنة
        def safe_get(row, key, default="—"):
            if row is None:
                return default
            try:
                if key in row.keys():
                    val = row[key]
                    if val is not None and str(val).strip() != "":
                        return val
            except Exception:
                pass
            return default
    
        for hs_code in all_codes:
            # جلب النسخ من التاريخ
            try:
                c.execute("""
                    SELECT * FROM hs_items_history
                    WHERE hs_code = ?
                    ORDER BY version ASC, changed_at ASC, id ASC
                """, (hs_code,))
                history_rows = c.fetchall()
            except Exception:
                history_rows = []
    
            # جلب الصف الحالي
            c.execute("SELECT * FROM hs_items WHERE hs_code=?", (hs_code,))
            current_row = c.fetchone()
    
            # ✅ جلب item_name و fee_category من جدول hs_catalog
            c.execute("""
                SELECT item_name, fee_category FROM hs_catalog
                WHERE hs_code = ?
            """, (hs_code,))
            catalog_row = c.fetchone()
    
            item_name = safe_get(catalog_row, "item_name", "—")
            fee_category = safe_get(catalog_row, "fee_category", "—")
    
            # التحقق من وجود بيانات فرعية
            has_sub = False
            for h in history_rows:
                for f in SUB_FIELDS:
                    try:
                        if f in h.keys() and _norm(h[f]):
                            has_sub = True
                            break
                    except Exception:
                        continue
                if has_sub:
                    break
            if not has_sub and current_row:
                for f in SUB_FIELDS:
                    try:
                        if f in current_row.keys() and _norm(current_row[f]):
                            has_sub = True
                            break
                    except Exception:
                        continue
            if not has_sub:
                continue
    
            n_versions = len(history_rows) + (1 if current_row else 0)
    
            results.append({
                "hs_code": hs_code,
                "item_name": item_name,
                "fee_category": fee_category,
                "versions_count": n_versions,
            })
    
        conn.close()
        return results

def get_code_versions_full(hs_code):
        conn = get_conn()
        c = conn.cursor()
    
        try:
            c.execute("""
                SELECT * FROM hs_items_history
                WHERE hs_code = ?
                ORDER BY version ASC, changed_at ASC, id ASC
            """, (hs_code,))
            history_rows = c.fetchall()
        except Exception:
            history_rows = []
    
        c.execute("SELECT * FROM hs_items WHERE hs_code=?", (hs_code,))
        current_row = c.fetchone()
    
        # دالة مساعدة للقراءة الآمنة
        def safe_get(row, key, default="—"):
            if row is None:
                return default
            try:
                if key in row.keys():
                    return row[key] if row[key] is not None else default
            except Exception:
                pass
            return default
    
        versions = []
    
        for h in history_rows:
            fields = {}
            for f in SUB_FIELDS:
                try:
                    fields[f] = _norm(h[f]) if f in h.keys() else ""
                except Exception:
                    fields[f] = ""
            versions.append({
                "version": safe_get(h, "version", "?"),
                "is_current": False,
                # ✅ جدول history يحتوي على changed_at و created_at فقط
                "changed_at": safe_get(h, "changed_at", safe_get(h, "created_at", "—")),
                "fields": fields,
            })
    
        if current_row:
            fields = {}
            for f in SUB_FIELDS:
                try:
                    fields[f] = _norm(current_row[f]) if f in current_row.keys() else ""
                except Exception:
                    fields[f] = ""
            versions.append({
                "version": safe_get(current_row, "version", "?"),
                "is_current": True,
                # ✅ جدول hs_items يحتوي على updated_at و created_at
                "changed_at": safe_get(current_row, "updated_at", safe_get(current_row, "created_at", "—")),
                "fields": fields,
            })
    
        # تحديد الحقول المتغيرة
        for i, v in enumerate(versions):
            changed = set()
            if i > 0:
                prev = versions[i - 1]
                for f in SUB_FIELDS:
                    if v["fields"].get(f) != prev["fields"].get(f):
                        changed.add(f)
            v["changed_fields"] = changed
    
        conn.close()
        return versions

def get_summary():
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM hs_items")
    current = c.fetchone()[0] or 0
    conn.close()
    lst = get_updated_codes_list()
    return {"current": current, "updated_codes": len(lst)}

# ===================== PDF =====================
REPORTS_DIR = "/storage/emulated/0/Mhli/Reports"
os.makedirs(REPORTS_DIR, exist_ok=True)

def _register_pdf_arabic_font():
    if not REPORTLAB_AVAILABLE:
        return None
    try:
        if not os.path.exists(ARABIC_FONT_REGULAR):
            return None
        pdfmetrics.registerFont(TTFont("ArabicPDF", ARABIC_FONT_REGULAR))
        if os.path.exists(ARABIC_FONT_BOLD):
            try:
                pdfmetrics.registerFont(TTFont("ArabicPDF-Bold", ARABIC_FONT_BOLD))
            except Exception:
                pass
        return "ArabicPDF"
    except Exception as e:
        print("❌ فشل تسجيل الخط في PDF:", e)
        return None

def _draw_text_ar(c, x, y, text, font_name, size, color=None, align="right"):
    if color is not None:
        c.setFillColor(color)
    s = ar(text)
    c.setFont(font_name, size)
    if align == "right":
        c.drawRightString(x, y, s)
    elif align == "center":
        c.drawCentredString(x, y, s)
    else:
        c.drawString(x, y, s)

def export_to_pdf(rows_data, filename=None, on_done=None):
    if not REPORTLAB_AVAILABLE:
        show_popup_msg("تنبيه", "مكتبة reportlab غير مثبتة.\n\nثبّتها من Pydroid:\nPip → reportlab → Install")
        return None

    font_name = _register_pdf_arabic_font()
    if not font_name:
        show_popup_msg("تنبيه", "لا يمكن العثور على خط عربي للـ PDF")
        return None

    if not filename:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(REPORTS_DIR, "تقرير_التحديثات_" + ts + ".pdf")

    try:
        page_size = landscape(A4)
        page_w, page_h = page_size
        c = rl_canvas.Canvas(filename, pagesize=page_size)
        c.setTitle("تقرير الرموز المُحدَّثة")

        margin = 25
        usable_w = page_w - 2 * margin

        BLACK = RLColor(0, 0, 0)
        GRAY_DARK = RLColor(0.25, 0.25, 0.25)
        GRAY_LIGHT = RLColor(0.90, 0.90, 0.90)
        GRAY_HEADER = RLColor(0.82, 0.82, 0.82)
        GRAY_CURRENT = RLColor(0.88, 0.94, 0.88)  # أخضر مميز للحالية
        GRAY_EMPTY = RLColor(0.97, 0.97, 0.97)
        WHITE = RLColor(1, 1, 1)

        # 🎨 ألوان موحدة لكل نسخة حسب رقمها الفعلي
        VERSION_PDF_COLORS = [
            RLColor(0.73, 0.87, 0.98),  # 1: أزرق فاتح
            RLColor(1.00, 0.88, 0.70),  # 2: برتقالي فاتح
            RLColor(0.88, 0.75, 0.91),  # 3: بنفسجي فاتح
            RLColor(1.00, 0.98, 0.77),  # 4: أصفر فاتح
            RLColor(0.70, 0.87, 0.86),  # 5: تركوازي فاتح
            RLColor(1.00, 0.80, 0.82),  # 6: أحمر فاتح
            RLColor(0.82, 0.77, 0.91),  # 7: أرجواني فاتح
            RLColor(0.86, 0.93, 0.78),  # 8: زيتوني فاتح
            RLColor(0.97, 0.73, 0.82),  # 9: وردي فاتح
            RLColor(0.81, 0.85, 0.86),  # 10: رمادي فاتح
        ]

        def get_version_color(v, v_idx):
            """يرجع لون النسخة بناءً على رقمها الفعلي"""
            if v["is_current"]:
                return GRAY_CURRENT
            try:
                ver_num = int(str(v["version"]).strip())
            except Exception:
                ver_num = v_idx + 1
            return VERSION_PDF_COLORS[(ver_num - 1) % len(VERSION_PDF_COLORS)]

        card_base_h = 46
        header_h = 22
        col_head_h = 20
        row_h = 22
        gap = 10

        cur_y = page_h - margin
        page_num = 1

        c.setFillColor(WHITE)
        c.rect(0, 0, page_w, page_h, fill=1, stroke=0)

        _draw_text_ar(c, page_w - margin, cur_y - 14, "تقرير الرموز المُحدَّثة", font_name, 15, BLACK, align="right")
        cur_y -= 22
        _draw_text_ar(c, page_w - margin, cur_y - 8,
                      "التاريخ: " + datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
                      + "     |     عدد الرموز: " + str(len(rows_data)),
                      font_name, 9, GRAY_DARK, align="right")
        cur_y -= 16
        c.setStrokeColor(BLACK)
        c.setLineWidth(1.0)
        c.line(margin, cur_y, page_w - margin, cur_y)
        cur_y -= 10

        def draw_page_footer():
            c.setFillColor(BLACK)
            c.setFont(font_name, 8)
            c.drawCentredString(page_w / 2, margin / 2, "صفحة " + str(page_num))

        def new_page():
            nonlocal cur_y, page_num
            draw_page_footer()
            c.showPage()
            page_num += 1
            c.setFillColor(WHITE)
            c.rect(0, 0, page_w, page_h, fill=1, stroke=0)
            _draw_text_ar(c, page_w - margin, page_h - margin - 10,
                          "تقرير الرموز المُحدَّثة (تكملة)", font_name, 12, BLACK, align="right")
            c.setStrokeColor(BLACK)
            c.setLineWidth(0.8)
            c.line(margin, page_h - margin - 20, page_w - margin, page_h - margin - 20)
            cur_y = page_h - margin - 28

        for card in rows_data:
            versions = card.get("versions", [])
            n_versions = len(versions)
            if n_versions == 0:
                continue

            card_height = card_base_h + header_h + col_head_h + row_h + gap
            if cur_y - card_height < margin + 20:
                new_page()

            base_y = cur_y
            c.setFillColor(GRAY_LIGHT)
            c.setStrokeColor(BLACK)
            c.setLineWidth(1.0)
            c.rect(margin, base_y - card_base_h, usable_w, card_base_h, fill=1, stroke=1)

            _draw_text_ar(c, page_w - margin - 12, base_y - 14,
                          "الرمز: " + str(card.get("hs_code", "")), font_name, 12, BLACK, align="right")

            info_line = ("الصنف: " + str(card.get("item_name", "—"))
                         + "     |     فئة الرسم: " + str(card.get("fee_category", "—"))
                         + "     |     عدد النسخ: " + str(n_versions))
            _draw_text_ar(c, page_w - margin - 12, base_y - 32,
                          info_line, font_name, 9, GRAY_DARK, align="right")

            cur_y = base_y - card_base_h - 2

            max_per_page = 5
            v_global = 0

            while v_global < n_versions:
                batch = versions[v_global:v_global + max_per_page]
                n_in_batch = len(batch)
                col_w = usable_w / (n_in_batch * len(SUB_FIELDS))

                # ---------- رأس النسخة (بلون موحد لكل نسخة) ----------
                x_cursor = page_w - margin
                for j, v in enumerate(batch):
                    ver_index = v_global + j
                    ver_color = get_version_color(v, ver_index)
                    ver_w = col_w * len(SUB_FIELDS)

                    c.setFillColor(ver_color)
                    c.setStrokeColor(BLACK)
                    c.setLineWidth(0.6)
                    c.rect(x_cursor - ver_w, cur_y - header_h, ver_w, header_h, fill=1, stroke=1)
                    txt = "النسخة الحالية (" + str(v["version"]) + ")" if v["is_current"] else "نسخة " + str(v["version"])
                    _draw_text_ar(c, x_cursor - ver_w / 2, cur_y - header_h + 6,
                                  txt, font_name, 9, BLACK, align="center")
                    x_cursor -= ver_w

                cur_y -= header_h

                # ---------- رؤوس الحقول الفرعية (بلون النسخة أيضاً) ----------
                x_cursor = page_w - margin
                for j, v in enumerate(batch):
                    ver_index = v_global + j
                    ver_color = get_version_color(v, ver_index)

                    for f in SUB_FIELDS:
                        c.setFillColor(ver_color)
                        c.setStrokeColor(BLACK)
                        c.setLineWidth(0.4)
                        c.rect(x_cursor - col_w, cur_y - col_head_h, col_w, col_head_h, fill=1, stroke=1)
                        _draw_text_ar(c, x_cursor - col_w / 2, cur_y - col_head_h + 5,
                                      SUB_FIELD_LABELS.get(f, f), font_name, 7, BLACK, align="center")
                        x_cursor -= col_w

                cur_y -= col_head_h

                # ---------- خلايا البيانات (بلون النسخة) ----------
                x_cursor = page_w - margin
                for j, v in enumerate(batch):
                    ver_index = v_global + j
                    ver_color = get_version_color(v, ver_index)

                    for f in SUB_FIELDS:
                        val = v["fields"].get(f, "")

                        # كل الخلايا بلون النسخة (موحدة)
                        c.setFillColor(ver_color)
                        c.setStrokeColor(BLACK)
                        c.setLineWidth(0.4)
                        c.rect(x_cursor - col_w, cur_y - row_h, col_w, row_h, fill=1, stroke=1)

                        display = val if val else "—"
                        if len(display) > 12:
                            display = display[:12] + "…"
                        _draw_text_ar(c, x_cursor - col_w / 2, cur_y - row_h + 6,
                                      display, font_name, 7, BLACK, align="center")
                        x_cursor -= col_w

                cur_y -= row_h
                v_global += n_in_batch

                if v_global < n_versions:
                    new_page()

            cur_y -= gap

        draw_page_footer()
        c.save()
        print("✅ تم إنشاء PDF:", filename)

        if on_done:
            on_done(filename)
        return filename

    except Exception as e:
        import traceback
        traceback.print_exc()
        show_popup_msg("خطأ", "فشل إنشاء PDF:\n" + str(e))
        return None

# ===================== Excel =====================
def export_to_excel(rows_data, filename=None, on_done=None):
    """تصدير البيانات إلى ملف Excel بهيكل جدولي احترافي (صف لكل نسخة)"""
    if not OPENPYXL_AVAILABLE:
        show_popup_msg("تنبيه", "مكتبة openpyxl غير مثبتة.\n\nثبّتها من Pydroid:\nPip → openpyxl → Install")
        return None

    if not filename:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = os.path.join(REPORTS_DIR, "تقرير_التحديثات_" + ts + ".xlsx")

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        wb = Workbook()
        ws = wb.active
        ws.title = "تقرير التحديثات"
        ws.sheet_view.rightToLeft = True

        # ===================== الأنماط =====================
        # ألوان ثابتة
        COLOR_TITLE_BG      = "1B5E20"  # أخضر غامق للعنوان الرئيسي
        COLOR_HEADER_BG     = "2E7D32"  # أخضر متوسط لرؤوس الأعمدة
        COLOR_BASE_BG       = "E8F5E9"  # أخضر فاتح جداً للبيانات الأساسية
        COLOR_CURRENT_BG    = "A5D6A7"  # أخضر مميز للنسخة الحالية
        COLOR_EMPTY_BG      = "F5F5F5"  # رمادي فاتح للخلايا الفارغة
        COLOR_WHITE_BG      = "FFFFFF"  # أبيض

        # 🎨 ألوان موحدة لكل نسخة (حسب رقم النسخة الفعلي)
        # النسخة 1 → أزرق، النسخة 2 → برتقالي، النسخة 3 → بنفسجي، ...
        VERSION_ROW_COLORS = [
            "BBDEFB",  # أزرق فاتح      → النسخة 1
            "FFE0B2",  # برتقالي فاتح   → النسخة 2
            "E1BEE7",  # بنفسجي فاتح    → النسخة 3
            "FFF9C4",  # أصفر فاتح      → النسخة 4
            "B2DFDB",  # تركوازي فاتح   → النسخة 5
            "FFCDD2",  # أحمر فاتح      → النسخة 6
            "D1C4E9",  # أرجواني فاتح   → النسخة 7
            "DCEDC8",  # زيتوني فاتح    → النسخة 8
            "F8BBD0",  # وردي فاتح      → النسخة 9
            "CFD8DC",  # رمادي فاتح     → النسخة 10
        ]

        # خطوط
        font_title    = Font(name='Arial', size=14, bold=True, color="FFFFFF")
        font_info     = Font(name='Arial', size=10, color="333333", italic=True)
        font_header   = Font(name='Arial', size=11, bold=True, color="FFFFFF")
        font_base     = Font(name='Arial', size=10, bold=True, color="000000")
        font_cell     = Font(name='Arial', size=10, color="000000")
        font_cell_b   = Font(name='Arial', size=10, bold=True, color="000000")
        font_empty    = Font(name='Arial', size=10, color="888888", italic=True)
        font_current  = Font(name='Arial', size=10, bold=True, color="1B5E20")

        # تعبئات ثابتة
        fill_title    = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        fill_header   = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
        fill_base     = PatternFill(start_color=COLOR_BASE_BG, end_color=COLOR_BASE_BG, fill_type="solid")
        fill_current  = PatternFill(start_color=COLOR_CURRENT_BG, end_color=COLOR_CURRENT_BG, fill_type="solid")
        fill_empty    = PatternFill(start_color=COLOR_EMPTY_BG, end_color=COLOR_EMPTY_BG, fill_type="solid")
        fill_white    = PatternFill(start_color=COLOR_WHITE_BG, end_color=COLOR_WHITE_BG, fill_type="solid")

        # محاذاة
        align_center  = Alignment(horizontal='center', vertical='center', wrap_text=True)
        align_right   = Alignment(horizontal='right', vertical='center', wrap_text=True)
        align_left    = Alignment(horizontal='left', vertical='center', wrap_text=True)

        # إطار
        thin_side = Side(style='thin', color="999999")
        border    = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # ===================== رؤوس الأعمدة =====================
        BASE_COLS = ["م", "الرمز", "الوصف", "عدد النسخ"]
        VERSION_COLS = ["النسخة"] + [SUB_FIELD_LABELS.get(f, f) for f in SUB_FIELDS] + ["تاريخ التغيير"]

        ALL_COLS = BASE_COLS + VERSION_COLS
        TOTAL_COLS = len(ALL_COLS)  # 4 + 1 + 8 + 1 = 14 عمود

        # ===================== العنوان الرئيسي =====================
        # الصف 1: العنوان
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
        title_cell = ws.cell(row=1, column=1, value="📊 تقرير الرموز المُحدَّثة")
        title_cell.font = font_title
        title_cell.fill = fill_title
        title_cell.alignment = align_center
        title_cell.border = border
        ws.row_dimensions[1].height = 32

        # الصف 2: معلومات التقرير
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=TOTAL_COLS)
        info_text = (f"التاريخ: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
                     f"     |     عدد الرموز: {len(rows_data)}")
        info_cell = ws.cell(row=2, column=1, value=info_text)
        info_cell.font = font_info
        info_cell.alignment = align_center
        info_cell.border = border
        ws.row_dimensions[2].height = 22

        # الصف 3: فاصل
        ws.row_dimensions[3].height = 6

        # ===================== رؤوس الأعمدة (الصف 4) =====================
        HEADER_ROW = 4
        for col_idx, col_name in enumerate(ALL_COLS, start=1):
            cell = ws.cell(row=HEADER_ROW, column=col_idx, value=col_name)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border
        ws.row_dimensions[HEADER_ROW].height = 30

        # ===================== كتابة البيانات =====================
        current_row = HEADER_ROW + 1
        serial = 0

        for card in rows_data:
            versions = card.get("versions", [])
            n_versions = len(versions)
            if n_versions == 0:
                continue

            serial += 1
            hs_code = card.get("hs_code", "")
            item_name = card.get("item_name", "—")
            fee_category = card.get("fee_category", "—")

            start_row = current_row
            end_row = current_row + n_versions - 1

            # كتابة بيانات كل نسخة في صف منفصل
            for v_idx, v in enumerate(versions):
                row_num = current_row + v_idx

                # ---------- الأعمدة الأساسية (مدمجة عمودياً) ----------
                if v_idx == 0:
                    # م
                    c = ws.cell(row=row_num, column=1, value=serial)
                    c.font = font_base
                    c.fill = fill_base
                    c.alignment = align_center
                    c.border = border

                    # الرمز
                    c = ws.cell(row=row_num, column=2, value=hs_code)
                    c.font = font_base
                    c.fill = fill_base
                    c.alignment = align_center
                    c.border = border

                    # الوصف
                    c = ws.cell(row=row_num, column=3, value=item_name)
                    c.font = font_cell
                    c.fill = fill_base
                    c.alignment = align_right
                    c.border = border

                    # عدد النسخ
                    c = ws.cell(row=row_num, column=4, value=n_versions)
                    c.font = font_base
                    c.fill = fill_base
                    c.alignment = align_center
                    c.border = border

                # ---------- أعمدة النسخة (لون موحد من "النسخة" حتى "التاريخ") ----------
                col_offset = 4  # بعد الأعمدة الأساسية

                # 🎨 اختيار اللون الموحد لهذه النسخة بناءً على رقم النسخة الفعلي
                if v["is_current"]:
                    # 🟢 النسخة الحالية: لون أخضر مميز
                    version_fill = fill_current
                    version_font = font_current
                else:
                    # ✅ استخراج رقم النسخة الفعلي من v["version"]
                    try:
                        ver_num = int(str(v["version"]).strip())
                    except Exception:
                        ver_num = v_idx + 1

                    # استخدام رقم النسخة لاختيار اللون
                    # (ver_num - 1) لأن القائمة تبدأ من 0 والنسخ تبدأ من 1
                    color_hex = VERSION_ROW_COLORS[(ver_num - 1) % len(VERSION_ROW_COLORS)]
                    version_fill = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
                    version_font = font_cell

                # ---- 1) خلية "النسخة" → بنفس لون النسخة ----
                ver_label = f"الحالية ({v['version']})" if v["is_current"] else f"نسخة {v['version']}"
                c = ws.cell(row=row_num, column=col_offset + 1, value=ver_label)
                c.font = version_font
                c.fill = version_fill
                c.alignment = align_center
                c.border = border

                # ---- 2) الحقول الفرعية → بنفس لون النسخة ----
                for f_idx, f in enumerate(SUB_FIELDS):
                    val = v["fields"].get(f, "")
                    changed = f in v.get("changed_fields", set())
                    col_idx = col_offset + 2 + f_idx

                    display = val if val else "—"
                    c = ws.cell(row=row_num, column=col_idx, value=display)
                    c.alignment = align_center
                    c.border = border
                    c.fill = version_fill
                    c.font = font_cell_b if changed else font_cell

                # ---- 3) خلية "تاريخ التغيير" → بنفس لون النسخة ----
                col_idx = col_offset + 2 + len(SUB_FIELDS)
                when = str(v["changed_at"])[:16]
                c = ws.cell(row=row_num, column=col_idx, value=when)
                c.font = font_info
                c.fill = version_fill
                c.alignment = align_center
                c.border = border

            # ---------- دمج الأعمدة الأساسية إذا كان هناك أكثر من نسخة ----------
            if n_versions > 1:
                for col_idx in range(1, 5):  # الأعمدة 1 إلى 4
                    ws.merge_cells(start_row=start_row, start_column=col_idx,
                                   end_row=end_row, end_column=col_idx)
                    merged_cell = ws.cell(row=start_row, column=col_idx)
                    merged_cell.alignment = align_center if col_idx != 3 else align_right

            current_row = end_row + 1

        # ===================== ضبط عرض الأعمدة =====================
        ws.column_dimensions['A'].width = 6    # م
        ws.column_dimensions['B'].width = 12   # الرمز
        ws.column_dimensions['C'].width = 45   # الوصف
        ws.column_dimensions['D'].width = 10   # عدد النسخ

        for i in range(len(VERSION_COLS)):
            col_letter = get_column_letter(5 + i)
            if i == 0:  # عمود النسخة
                ws.column_dimensions[col_letter].width = 14
            elif i == len(VERSION_COLS) - 1:  # عمود تاريخ التغيير
                ws.column_dimensions[col_letter].width = 18
            else:  # أعمدة الحقول الفرعية
                ws.column_dimensions[col_letter].width = 16

        # ===================== تجميد الرأس =====================
        ws.freeze_panes = f"A{HEADER_ROW + 1}"

        # ===================== إضافة التصفية (Filter) =====================
        ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(TOTAL_COLS)}{HEADER_ROW}"

        # ===================== حفظ الملف =====================
        wb.save(filename)
        print("✅ تم إنشاء Excel:", filename)

        if on_done:
            on_done(filename)
        return filename

    except Exception as e:
        import traceback
        traceback.print_exc()
        show_popup_msg("خطأ", "فشل إنشاء Excel:\n" + str(e))
        return None

# ===================== نافذة تفاصيل الرمز =====================
class CodeDetailsPopup:

    @staticmethod
    def open(hs_code, item_name, fee_category):
        try:
            versions = get_code_versions_full(hs_code)
        except Exception as e:
            show_popup_msg("خطأ", "فشل جلب البيانات:\n" + str(e))
            return

        if not versions:
            show_popup_msg("تنبيه", "لا توجد نسخ لهذا الرمز")
            return

        content = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(8))
        add_dark_bg(content, COLOR_BG_POPUP)

        base_card = BoxLayout(orientation='vertical', size_hint_y=None, height=dp(64), padding=dp(6), spacing=dp(2))
        add_bordered_bg(base_card, COLOR_BG_ELEVATED, COLOR_GOLD)

        l1 = make_label("🔖  " + str(hs_code), size_hint_y=None, height=dp(22),
                        halign='center', valign='middle', color=COLOR_GOLD, font_size=dp(15), bold=True)
        l1.bind(size=lambda s, v: setattr(s, 'text_size', v))
        base_card.add_widget(l1)

        l2 = make_label("📦  " + str(item_name) + "     │     💰 فئة الرسم:  " + str(fee_category) + "     │     📚 " + str(len(versions)) + " نسخة",
                        size_hint_y=None, height=dp(26), halign='center', valign='middle',
                        color=COLOR_TEXT, font_size=dp(12))
        l2.bind(size=lambda s, v: setattr(s, 'text_size', v))
        base_card.add_widget(l2)

        content.add_widget(base_card)

        note = make_label("🟨 الخلايا الذهبية = تغيّرت عن النسخة السابقة   |   🟩 الرأس الأخضر = الحالية   |   مرّر أفقياً",
                          size_hint_y=None, height=dp(24), halign='center', valign='middle',
                          color=COLOR_WARNING, font_size=dp(10))
        note.bind(size=lambda s, v: setattr(s, 'text_size', v))
        content.add_widget(note)

        h_scroll = ScrollView(do_scroll_x=True, do_scroll_y=True, bar_width=dp(3))
        content.add_widget(h_scroll)

        row_height = dp(30)
        header_h = dp(30)

        matrix = BoxLayout(orientation='horizontal', size_hint=(None, None), spacing=dp(2), padding=dp(2))
        matrix.bind(minimum_width=matrix.setter('width'))
        matrix.height = header_h * 2 + row_height
        for i, v in enumerate(versions):
            # ✅ لون خاص بكل نسخة
            head_color, cell_color, empty_color = get_version_colors(i)
            
            group = BoxLayout(orientation='vertical', size_hint_x=None, spacing=0)
            group.width = dp(58) * len(SUB_FIELDS)
        
            # ---------- رأس النسخة ----------
            head_box = BoxLayout(size_hint_y=None, height=header_h)
            if v["is_current"]:
                # النسخة الحالية: لون أخضر مميز
                add_dark_bg(head_box, COLOR_CURRENT_HEADER)
            else:
                # كل نسخة بلونها الخاص
                add_dark_bg(head_box, head_color)
            
            label_txt = "🟢 الحالية (" + str(v["version"]) + ")" if v["is_current"] else "📌 نسخة " + str(v["version"])
            hl = make_label(label_txt, halign='center', valign='middle',
                            color=(0.95, 0.95, 0.9, 1),
                            font_size=dp(11), bold=True)
            hl.bind(size=lambda s, val: setattr(s, 'text_size', val))
            head_box.add_widget(hl)
            group.add_widget(head_box)
        
            # ---------- رأس الأعمدة ----------
            col_head = BoxLayout(size_hint_y=None, height=header_h, spacing=0)
            add_dark_bg(col_head, COLOR_BG_ELEVATED)
            for f in SUB_FIELDS:
                cell = BoxLayout(size_hint_x=None, width=dp(58))
                # استخدام لون النسخة لرأس الأعمدة أيضاً (بدرجة أغمق قليلاً)
                darker = (head_color[0]*0.7, head_color[1]*0.7, head_color[2]*0.7, 1) if not v["is_current"] \
                         else (0.10, 0.22, 0.14, 1)
                add_dark_bg(cell, darker)
                ll = make_label(SUB_FIELD_LABELS.get(f, f), halign='center', valign='middle',
                                color=COLOR_GOLD, font_size=dp(9), bold=True)
                ll.bind(size=lambda s, val: setattr(s, 'text_size', val))
                cell.add_widget(ll)
                col_head.add_widget(cell)
            group.add_widget(col_head)
        
            # ---------- صف البيانات ----------
            row = BoxLayout(size_hint_y=None, height=row_height, spacing=0)
            for f in SUB_FIELDS:
                val = v["fields"].get(f, "")
                changed = f in v.get("changed_fields", set())
                
                if changed:
                    # الخلايا المتغيرة: لون ذهبي (ثابت للفت الانتباه)
                    bg = COLOR_CELL_CHANGED
                elif val:
                    # ✅ خلية بها قيمة: لون النسخة الخاص
                    bg = cell_color
                else:
                    # ✅ خلية فارغة: لون النسخة الأغمق
                    bg = empty_color
        
                cell = BoxLayout(size_hint_x=None, width=dp(58), padding=dp(1))
                add_dark_bg(cell, bg)
        
                display = val if val else "—"
                if len(display) > 10:
                    display = display[:10] + "…"
        
                color = COLOR_GOLD if changed else (COLOR_TEXT if val else COLOR_TEXT_DIM)
                lbl = make_label(display, halign='center', valign='middle',
                                 color=color, font_size=dp(9), bold=changed)
                lbl.bind(size=lambda s, val: setattr(s, 'text_size', val))
                cell.add_widget(lbl)
                row.add_widget(cell)
            group.add_widget(row)
        
            matrix.add_widget(group)
        

            h_scroll.add_widget(matrix)

        dates_box = BoxLayout(orientation='vertical', size_hint_y=None, height=dp(26), padding=dp(4))
        add_dark_bg(dates_box, COLOR_BG_ELEVATED)

        date_parts = []
        for v in versions:
            name = "الحالية(" + str(v["version"]) + ")" if v["is_current"] else "ن" + str(v["version"])
            when = str(v["changed_at"])[:16]
            date_parts.append(name + ": " + when)

        d_txt = "  ⏰  " + "   │   ".join(date_parts)
        d = make_label(d_txt, halign='center', valign='middle', color=COLOR_TEXT_DIM, font_size=dp(9))
        d.bind(size=lambda s, val: setattr(s, 'text_size', val))
        dates_box.add_widget(d)
        content.add_widget(dates_box)

        btn = make_button("✕ إغلاق", size_hint_y=None, height=dp(44), background_color=(0.4, 0.4, 0.45, 1))
        content.add_widget(btn)

        popup = Popup(title=ar("تحديثات الرمز " + str(hs_code)),
                      title_font=FONT if FONT else "Roboto",
                      title_color=COLOR_GOLD, title_size=dp(14),
                      content=content, size_hint=(0.98, 0.95),
                      background_color=COLOR_BG_POPUP,
                      background='', separator_color=COLOR_GOLD)
        btn.bind(on_press=popup.dismiss)
        popup.open()

# ===================== الشاشة الرئيسية =====================
class ReportScreen(Screen):

    def __init__(self, **kw):
        super().__init__(**kw)
        self.all_rows = []
        self.is_loaded = False

        root = BoxLayout(orientation='vertical',
                         padding=[dp(4), dp(4), dp(4), dp(6)],
                         spacing=dp(4))
        add_dark_bg(root, COLOR_BG_APP)

        # ═══════════════════════════════════════════
        # القسم 1: العنوان
        # ═══════════════════════════════════════════
        header = BoxLayout(size_hint_y=None, height=dp(46), padding=dp(6))
        add_classic_frame(header, COLOR_BG_SURFACE)
        t = make_label("📊  الرموز التي جرى تحديثها",
                       halign='center', valign='middle',
                       color=COLOR_GOLD, font_size=dp(15), bold=True)
        t.bind(size=lambda s, v: setattr(s, 'text_size', v))
        header.add_widget(t)
        root.add_widget(header)

        # ═══════════════════════════════════════════
        # القسم 2: شريط الأدوات (بحث + تنفيذ + تحديث + PDF + Excel)
        # ═══════════════════════════════════════════
        top_row = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(3))
        
        # تم تصغير حقل البحث وزر التنفيذ لإتاحة المساحة
        self.search_input = make_input(hint="ابحث...", multiline=False, size_hint_x=0.28)
        self.search_input.bind(text=self._on_filter_change)
        
        # زر تنفيذ الاستعلام (أزرق) - حجم أصغر
        btn_execute = make_button("⚡ تنفيذ", size_hint_x=0.22,
                                  background_color=COLOR_BLUE_BTN,
                                  font_size=dp(12))
        btn_execute.bind(on_press=self.execute_query)
        
        # زر التحديث
        btn_refresh = make_button("🔄", size_hint_x=0.10,
                                  background_color=COLOR_PRIMARY,
                                  font_size=dp(13))
        btn_refresh.bind(on_press=lambda x: self.execute_query())
        
        # زر PDF
        btn_pdf = make_button("📄 PDF", size_hint_x=0.20,
                              background_color=COLOR_SUCCESS,
                              font_size=dp(12))
        btn_pdf.bind(on_press=self.export_pdf)

        # زر Excel (جديد)
        btn_excel = make_button("📊 Excel", size_hint_x=0.20,
                                background_color=COLOR_EXCEL_BTN,
                                font_size=dp(12))
        btn_excel.bind(on_press=self.export_excel)
        
        top_row.add_widget(self.search_input)
        top_row.add_widget(btn_execute)
        top_row.add_widget(btn_refresh)
        top_row.add_widget(btn_pdf)
        top_row.add_widget(btn_excel)
        root.add_widget(top_row)

        # ملاحظة توضيحية
        note = BoxLayout(size_hint_y=None, height=dp(28), padding=dp(4))
        add_bordered_bg(note, (0.18, 0.16, 0.10, 1), COLOR_BORDER)
        nl = make_label(
            "👆 اضغط 'تنفيذ' لتحميل البيانات   |   📄 PDF أو 📊 Excel للتصدير",
            halign='center', valign='middle',
            color=COLOR_GOLD, font_size=dp(10))
        nl.bind(size=lambda s, v: setattr(s, 'text_size', v))
        note.add_widget(nl)
        root.add_widget(note)

        # ═══════════════════════════════════════════
        # القسم 3: الإحصائيات
        # ═══════════════════════════════════════════
        stats = BoxLayout(size_hint_y=None, height=dp(52), spacing=dp(4))
        self.card_updated = self._stat_card("رموز محدّثة", "0", COLOR_SUCCESS)
        self.card_total   = self._stat_card("إجمالي الرموز", "0", COLOR_GOLD)
        stats.add_widget(self.card_updated)
        stats.add_widget(self.card_total)
        root.add_widget(stats)

        # ═══════════════════════════════════════════
        # القسم 4: جدول النتائج
        # ═══════════════════════════════════════════
        head = BoxLayout(size_hint_y=None, height=dp(30),
                         padding=[dp(8), dp(2)], spacing=dp(4))
        add_dark_bg(head, COLOR_BG_ELEVATED)
        add_hairline(head, COLOR_GOLD, 1, "bottom")
        for txt, sx in [("الرمز", 0.28), ("الصنف", 0.45),
                        ("الفئة", 0.13), ("النسخ", 0.14)]:
            l = make_label(txt, size_hint_x=sx, halign='center',
                           valign='middle', color=COLOR_GOLD,
                           font_size=dp(12), bold=True)
            l.bind(size=lambda s, v: setattr(s, 'text_size', v))
            head.add_widget(l)
        root.add_widget(head)

        scroll_frame = BoxLayout(orientation='vertical',
                                 size_hint_y=1, padding=dp(1))
        add_classic_frame(scroll_frame, COLOR_BG_SURFACE)

        self.list_content = BoxLayout(orientation='vertical',
                                      size_hint_y=None,
                                      spacing=dp(1), padding=dp(2))
        self.list_content.bind(minimum_height=self.list_content.setter('height'))

        self.scroll = ScrollView(bar_width=dp(3),
                                 scroll_type=['bars', 'content'])
        self.scroll.add_widget(self.list_content)
        scroll_frame.add_widget(self.scroll)
        root.add_widget(scroll_frame)

        # زر إغلاق التطبيق
        btn_close = make_button("✕  إغلاق",
                                size_hint_y=None, height=dp(44),
                                background_color=(0.42, 0.42, 0.48, 1))
        btn_close.bind(on_press=self.close_app)
        root.add_widget(btn_close)

        self.add_widget(root)

    def _stat_card(self, title, value, color):
        box = BoxLayout(orientation='vertical', padding=dp(4), spacing=dp(1))
        add_bordered_bg(box, COLOR_BG_ELEVATED, COLOR_BORDER)
        t = make_label(title, halign='center', valign='middle',
                       color=COLOR_TEXT_DIM, font_size=dp(10))
        t.bind(size=lambda s, v: setattr(s, 'text_size', v))
        v_lbl = make_label(value, halign='center', valign='middle',
                           color=color, font_size=dp(16), bold=True)
        v_lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))
        box.add_widget(t)
        box.add_widget(v_lbl)
        box.value_label = v_lbl
        return box

    def execute_query(self, *args):
        """تنفيذ الاستعلام: تحميل الإحصائيات والنتائج"""
        self.list_content.clear_widgets()
        self.list_content.add_widget(make_label(
            "⏳ جاري تحميل البيانات...",
            size_hint_y=None, height=dp(60),
            color=COLOR_GOLD, font_size=dp(14),
            halign='center', valign='middle'))
        
        Clock.schedule_once(lambda dt: self._do_load_data(), 0.1)

    def _do_load_data(self):
        try:
            s = get_summary()
            self.card_updated.value_label.text = ar(str(s["updated_codes"]))
            self.card_total.value_label.text = ar(str(s["current"]))
            self.all_rows = get_updated_codes_list()
            self.is_loaded = True
            self._apply_filter()
        except Exception as e:
            print("❌ load_data:", e)
            show_popup_msg("خطأ", "فشل تحميل التقرير:\n" + str(e))
            self.list_content.clear_widgets()
            self.list_content.add_widget(make_label(
                "❌ فشل التحميل",
                size_hint_y=None, height=dp(60),
                color=COLOR_TEXT_DIM, font_size=dp(14),
                halign='center', valign='middle'))

    def _on_filter_change(self, *a):
        if not self.is_loaded:
            return
        Clock.schedule_once(lambda dt: self._apply_filter(), 0.2)

    def _apply_filter(self):
        q = self.search_input.text.strip().lower()
        rows = self.all_rows
        if q:
            rows = [r for r in rows
                    if q in str(r.get("hs_code", "")).lower()
                    or q in str(r.get("item_name", "")).lower()]
        self._render(rows)

    def _render(self, rows):
        self.list_content.clear_widgets()

        if not rows:
            self.list_content.add_widget(make_label(
                "لا توجد نتائج. اضغط 'تنفيذ' للبحث.",
                size_hint_y=None, height=dp(100),
                color=COLOR_TEXT_DIM, font_size=dp(14),
                halign='center', valign='middle'))
            return

        total = len(rows)
        def add_batch(start):
            end = min(start + 30, total)
            for i in range(start, end):
                self._add_row(rows[i], i)
            if end < total:
                Clock.schedule_once(lambda dt: add_batch(end), 0)
        add_batch(0)

    def _add_row(self, item, idx):
        line = Button(
            background_color=(0, 0, 0, 0),
            background_normal='',
            background_down='',
            size_hint_y=None, height=dp(42))

        inner = BoxLayout(
            orientation='horizontal',
            size_hint=(None, None),
            spacing=dp(4),
            padding=[dp(8), dp(2)])
        add_dark_bg(inner,
                    (0.09, 0.10, 0.13, 1) if idx % 2 == 0 else (0.11, 0.12, 0.15, 1))
        add_hairline(inner, COLOR_BORDER_SOFT, 1, "bottom")

        def sync(inst, val):
            inner.size = inst.size
            inner.pos = inst.pos
        line.bind(size=sync, pos=sync)

        code_lbl = make_label(item["hs_code"], size_hint_x=0.28,
                              halign='center', valign='middle',
                              color=COLOR_GOLD, font_size=dp(13), bold=True)
        code_lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))

        name = item["item_name"]
        if len(name) > 30:
            name = name[:30] + "…"
        name_lbl = make_label(name, size_hint_x=0.45,
                              halign='right', valign='middle',
                              color=COLOR_TEXT, font_size=dp(12))
        name_lbl.bind(size=lambda s, v: setattr(s, 'text_size', (v[0] - dp(4), v[1])))

        fee = item["fee_category"]
        if len(fee) > 8:
            fee = fee[:8] + "…"
        fee_lbl = make_label(fee, size_hint_x=0.13,
                             halign='center', valign='middle',
                             color=COLOR_TEXT_DIM, font_size=dp(11))
        fee_lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))

        cnt_lbl = make_label(str(item["versions_count"]),
                             size_hint_x=0.14,
                             halign='center', valign='middle',
                             color=COLOR_SUCCESS, font_size=dp(12), bold=True)
        cnt_lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))

        inner.add_widget(code_lbl)
        inner.add_widget(name_lbl)
        inner.add_widget(fee_lbl)
        inner.add_widget(cnt_lbl)

        inner.disabled = True
        line.add_widget(inner)

        def on_click(instance, c=item["hs_code"],
                     n=item["item_name"], f=item["fee_category"]):
            print("🖱️ تم الضغط على:", c)
            try:
                CodeDetailsPopup.open(c, n, f)
            except Exception as e:
                import traceback
                traceback.print_exc()
                show_popup_msg("خطأ", "فشل عرض التفاصيل:\n" + str(e))

        line.bind(on_press=on_click)
        self.list_content.add_widget(line)

    def _get_filtered_data(self):
        """إرجاع البيانات المفلترة الحالية جاهزة للتصدير"""
        if not self.all_rows:
            return None
        q = self.search_input.text.strip().lower()
        filtered = self.all_rows
        if q:
            filtered = [r for r in filtered
                        if q in str(r.get("hs_code", "")).lower()
                        or q in str(r.get("item_name", "")).lower()]
        if not filtered:
            return None
        
        cards = []
        for item in filtered:
            try:
                versions = get_code_versions_full(item["hs_code"])
            except Exception:
                versions = []
            cards.append({
                "hs_code": item["hs_code"],
                "item_name": item["item_name"],
                "fee_category": item["fee_category"],
                "versions": versions,
            })
        return cards

    def export_pdf(self, *a):
        cards = self._get_filtered_data()
        if cards is None:
            show_popup_msg("تنبيه", "لا توجد بيانات للتصدير. اضغط 'تنفيذ' أولاً.")
            return

        progress = BoxLayout(orientation='vertical', padding=dp(20), spacing=dp(10))
        add_dark_bg(progress, COLOR_BG_POPUP)
        lbl = make_label("⏳ جاري إنشاء تقرير PDF...", color=COLOR_GOLD, font_size=dp(14),
                         halign='center', valign='middle')
        lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))
        progress.add_widget(lbl)
        p_popup = Popup(title=ar("تصدير PDF"),
                        title_font=FONT if FONT else "Roboto",
                        title_color=COLOR_GOLD, title_size=dp(14),
                        content=progress, size_hint=(0.7, 0.25),
                        background_color=COLOR_BG_POPUP,
                        background='', separator_color=COLOR_GOLD,
                        auto_dismiss=False)
        p_popup.open()

        def on_done(filename):
            p_popup.dismiss()
            show_popup_msg("تم بنجاح",
                           "✅ تم إنشاء تقرير PDF:\n" + filename +
                           "\n\nعدد الرموز: " + str(len(cards)))

        Clock.schedule_once(lambda dt: export_to_pdf(cards, on_done=on_done), 0.3)

    def export_excel(self, *a):
        cards = self._get_filtered_data()
        if cards is None:
            show_popup_msg("تنبيه", "لا توجد بيانات للتصدير. اضغط 'تنفيذ' أولاً.")
            return

        progress = BoxLayout(orientation='vertical', padding=dp(20), spacing=dp(10))
        add_dark_bg(progress, COLOR_BG_POPUP)
        lbl = make_label("⏳ جاري إنشاء تقرير Excel...", color=COLOR_GOLD, font_size=dp(14),
                         halign='center', valign='middle')
        lbl.bind(size=lambda s, v: setattr(s, 'text_size', v))
        progress.add_widget(lbl)
        p_popup = Popup(title=ar("تصدير Excel"),
                        title_font=FONT if FONT else "Roboto",
                        title_color=COLOR_GOLD, title_size=dp(14),
                        content=progress, size_hint=(0.7, 0.25),
                        background_color=COLOR_BG_POPUP,
                        background='', separator_color=COLOR_GOLD,
                        auto_dismiss=False)
        p_popup.open()

        def on_done(filename):
            p_popup.dismiss()
            show_popup_msg("تم بنجاح",
                           "✅ تم إنشاء تقرير Excel:\n" + filename +
                           "\n\nعدد الرموز: " + str(len(cards)))

        Clock.schedule_once(lambda dt: export_to_excel(cards, on_done=on_done), 0.3)

    def close_app(self, *a):
        App.get_running_app().stop()

# ===================== التطبيق =====================
class ReportApp(App):
    def build(self):
        Window.clearcolor = COLOR_BG_APP
        Window.softinput_mode = "below_target"
        sm = ScreenManager()
        sm.add_widget(ReportScreen(name="report"))
        return sm

def s_lbl_bind(instance, value):
    instance.text_size = value

if __name__ == "__main__":
    ReportApp().run()