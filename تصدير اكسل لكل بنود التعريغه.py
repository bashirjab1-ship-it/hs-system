# -*- coding: utf-8 -*-
"""
تصدير شامل من قاعدة البيانات إلى Excel:
- يجمع بين hs_catalog و hs_items في صف واحد لكل رمز.
- يحتوي على كل الأعمدة الخاصة بكل رمز.
"""

import os
import sqlite3

# ===================== الإعدادات =====================
DB_PATH    = "/storage/emulated/0/Mhli/hs_system/hs_database.db"
EXCEL_PATH = "/storage/emulated/0/Mhli/hs_full_export.xlsx"
SHEET_NAME = "البيانات الكاملة"
# ====================================================


def export_full_to_excel():
    if not os.path.exists(DB_PATH):
        print(f"❌ قاعدة البيانات غير موجودة:\n   {DB_PATH}")
        return

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("❌ ثبّت openpyxl:  pip install openpyxl")
        return

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    c = conn.cursor()

    # ─── التحقق من الجداول ───
    for tbl in ("hs_catalog", "hs_items"):
        c.execute("""
            SELECT name FROM sqlite_master
            WHERE type='table' AND name=?
        """, (tbl,))
        if not c.fetchone():
            print(f"❌ جدول {tbl} غير موجود")
            conn.close()
            return

    # ─── استعلام موحّد ───
    # نبدأ من hs_catalog (الأساس) ثم نربطه بـ hs_items إن وُجد
    print("📖 قراءة البيانات من الجداول...")

    c.execute("""
        SELECT
            cat.hs_code               AS hs_code,
            cat.item_name             AS item_name,
            cat.fee_category          AS fee_category,
            cat.created_at            AS cat_created_at,

            it.modified_category      AS modified_category,
            it.sales                  AS sales,
            it.tax_mechanism          AS tax_mechanism,
            it.circular_no            AS circular_no,
            it.notes                  AS notes,
            it.apply_date             AS apply_date,
            it.exempt_goods           AS exempt_goods,
            it."رسوم مؤسسة الحبوب 1%" AS grain_fee,
            it.version                AS version,
            it.created_at             AS it_created_at,
            it.updated_at             AS updated_at
        FROM hs_catalog cat
        LEFT JOIN hs_items it ON it.hs_code = cat.hs_code
        ORDER BY cat.hs_code
    """)

    rows = c.fetchall()
    print(f"   ✅ {len(rows)} سجل (من hs_catalog مع بيانات hs_items إن وُجدت)")

    # ─── السجلات الموجودة في hs_items فقط (بدون كتالوج) ───
    c.execute("""
        SELECT
            it.hs_code,
            NULL                       AS item_name,
            NULL                       AS fee_category,
            NULL                       AS cat_created_at,
            it.modified_category,
            it.sales,
            it.tax_mechanism,
            it.circular_no,
            it.notes,
            it.apply_date,
            it.exempt_goods,
            it."رسوم مؤسسة الحبوب 1%" AS grain_fee,
            it.version,
            it.created_at,
            it.updated_at
        FROM hs_items it
        LEFT JOIN hs_catalog cat ON cat.hs_code = it.hs_code
        WHERE cat.hs_code IS NULL
        ORDER BY it.hs_code
    """)

    orphan_rows = c.fetchall()
    if orphan_rows:
        print(f"   ⚠️ {len(orphan_rows)} سجل في hs_items بدون كتالوج")
        rows = list(rows) + list(orphan_rows)

    conn.close()

    if not rows:
        print("⚠️ لا توجد بيانات للتصدير")
        return

    # ─── إنشاء ملف Excel ───
    print("📝 إنشاء ملف Excel...")
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    # ─── رأس الجدول ───
    headers = [
        "رمز النظام المنسق",
        "الوصف",
        "فئة الرسم",
        "تاريخ إنشاء الكتالوج",
        "الفئة المعدلة",
        "المبيعات",
        "نوع الآلية لبقية الضريبة",
        "رقم التعميم",
        "ملاحظات",
        "تاريخ تعديل الإجراء",
        "السلع المستثناة",
        "رسوم مؤسسة الحبوب 1%",
        "النسخة",
        "تاريخ إنشاء السجل",
        "آخر تحديث",
    ]
    ws.append(headers)

    # ─── تنسيقات ───
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_align = Alignment(horizontal="center", vertical="center",
                             wrap_text=True)

    cell_font = Font(name="Arial", size=10)
    cell_align = Alignment(horizontal="right", vertical="center",
                           wrap_text=True)

    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    alt_fill = PatternFill("solid", fgColor="F2F2F2")

    # تنسيق الرأس
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border

    # ─── الصفوف ───
    for i, row in enumerate(rows, start=2):
        values = [
            row["hs_code"] or "",
            row["item_name"] or "",
            row["fee_category"] or "",
            row["cat_created_at"] or "",
            row["modified_category"] or "",
            row["sales"] or "",
            row["tax_mechanism"] or "",
            row["circular_no"] or "",
            row["notes"] or "",
            row["apply_date"] or "",
            row["exempt_goods"] or "",
            row["grain_fee"] or "",
            row["version"] if row["version"] is not None else "",
            row["it_created_at"] or "",
            row["updated_at"] or "",
        ]
        ws.append(values)

        # تنسيق الصف
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=i, column=col_idx)
            cell.font = cell_font
            cell.alignment = cell_align
            cell.border = border
            if i % 2 == 0:
                cell.fill = alt_fill

    # ─── عرض الأعمدة ───
    widths = [18, 50, 20, 20, 22, 15, 25, 20, 35, 20, 35, 18, 10, 20, 20]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    # ─── تجميد + فلتر ───
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"
    ws.row_dimensions[1].height = 32

    # ─── الحفظ ───
    try:
        os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)
        wb.save(EXCEL_PATH)
        print("─" * 60)
        print(f"✅ تم التصدير بنجاح:")
        print(f"   📁 {EXCEL_PATH}")
        print(f"   📊 عدد السجلات : {len(rows)}")
        print(f"   📋 عدد الأعمدة : {len(headers)}")
        print("─" * 60)
        print("📑 الأعمدة المُصدَّرة:")
        for i, h in enumerate(headers, 1):
            print(f"   {i:>2}. {h}")
    except Exception as e:
        print(f"❌ فشل الحفظ: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    export_full_to_excel()