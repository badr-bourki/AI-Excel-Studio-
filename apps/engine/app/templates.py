"""Real administrative templates for a Moroccan district / annex office.

Templates ship with structure and formulas only -- no invented employee or
citizen data. Rows are blank and ready to fill. Every template belongs to
one category: administration, hr, accounting, education, inventory, sales,
personal_finance, projects, attendance or reports.
"""
from .schemas import ChartSpec, ColumnSpec, SheetSpec, WorkbookPlan

BLANK_ROWS = 15

CATEGORIES = [
    "admin_shared", "annexe", "arrondissement", "prefecture", "pachalik",
    "certificates", "hr", "accounting", "education", "inventory",
    "sales", "personal_finance", "projects", "attendance", "reports",
    "health", "real_estate",
]


def _blank(columns: list[ColumnSpec]) -> list[list[None]]:
    return [[None] * len(columns) for _ in range(BLANK_ROWS)]


def _plan(title: str, language: str, sheet_name: str,
          cols: list[ColumnSpec], **sheet_kwargs) -> WorkbookPlan:
    return WorkbookPlan(
        title=title, language=language,
        sheets=[SheetSpec(name=sheet_name, columns=cols, rows=_blank(cols),
                          rtl=(language == "ar"), **sheet_kwargs)],
    )


# ---------------------------------------------------------------- existing

def employees_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الرقم الترتيبي", width=13, kind="number"),
        ColumnSpec(header="الاسم الكامل", width=28),
        ColumnSpec(header="رقم البطاقة الوطنية", width=20),
        ColumnSpec(header="المصلحة / القسم", width=22),
        ColumnSpec(header="المنصب / المهمة", width=22),
        ColumnSpec(header="رقم الهاتف", width=17),
        ColumnSpec(header="تاريخ الالتحاق", width=16, kind="date"),
        ColumnSpec(header="الأجر الشهري (درهم)", width=19, kind="currency"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan("سجل الموظفين", language, "الموظفون", cols,
                 totals_columns=[7])


def attendance_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الرقم الترتيبي", width=13, kind="number"),
        ColumnSpec(header="الاسم الكامل", width=28),
        ColumnSpec(header="المصلحة", width=20),
        ColumnSpec(header="أيام العمل", width=13, kind="number"),
        ColumnSpec(header="أيام الحضور", width=13, kind="number"),
        ColumnSpec(header="أيام الغياب", width=13, kind="number"),
        ColumnSpec(header="نسبة الحضور", width=14, kind="percent"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "الحضور الشهري للموظفين", language, "الحضور", cols,
        totals_columns=[3, 4, 5],
        computed_columns={
            "5": '=IF(OR(D{row}="",E{row}=""),"",D{row}-E{row})',
            "6": '=IF(OR(D{row}="",D{row}=0,E{row}=""),"",E{row}/D{row})',
        },
    )


def correspondence_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم المراسلة", width=16),
        ColumnSpec(header="تاريخ التوصل", width=15, kind="date"),
        ColumnSpec(header="الجهة المرسلة", width=26),
        ColumnSpec(header="الموضوع", width=36),
        ColumnSpec(header="نوع المراسلة", width=17,
                   options=["واردة", "صادرة", "داخلية"]),
        ColumnSpec(header="المصلحة المعنية", width=20),
        ColumnSpec(header="الحالة", width=17,
                   options=["قيد المعالجة", "تم الرد", "محفوظة", "في الانتظار"]),
        ColumnSpec(header="تاريخ الرد", width=15, kind="date"),
        ColumnSpec(header="مدة المعالجة (يوم)", width=17, kind="number"),
        ColumnSpec(header="مرجع الوصل", width=16),
        ColumnSpec(header="أجل الرد", width=14, kind="date"),
        ColumnSpec(header="الأيام المتبقية", width=14, kind="number"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "تتبع المراسلات والملفات الإدارية", language, "المراسلات", cols,
        computed_columns={
            "8": '=IF(OR(B{row}="",H{row}=""),"",H{row}-B{row})',
            "11": '=IF(J{row}="","",J{row}-TODAY())',
        },
    )


def inventory_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رمز المادة", width=15),
        ColumnSpec(header="اسم المادة", width=30),
        ColumnSpec(header="الصنف", width=18),
        ColumnSpec(header="الكمية", width=12, kind="number"),
        ColumnSpec(header="ثمن الوحدة (درهم)", width=19, kind="currency"),
        ColumnSpec(header="القيمة الإجمالية (درهم)", width=21, kind="currency"),
        ColumnSpec(header="مكان التخزين", width=19),
        ColumnSpec(header="الحالة", width=15,
                   options=["متوفرة", "قليلة", "نافدة", "في الصيانة"]),
    ]
    return _plan(
        "جرد المواد والمخزون", language, "الجرد", cols,
        totals_columns=[3, 5],
        computed_columns={"5": '=IF(OR(D{row}="",E{row}=""),"",D{row}*E{row})'},
    )


# ------------------------------------------------- Moroccan administration

def complaints_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم الشكاية", width=15),
        ColumnSpec(header="تاريخ التوصل", width=15, kind="date"),
        ColumnSpec(header="اسم المشتكي", width=26),
        ColumnSpec(header="رقم الهاتف", width=17),
        ColumnSpec(header="موضوع الشكاية", width=36),
        ColumnSpec(header="الحي / العنوان", width=24),
        ColumnSpec(header="المصلحة المعنية", width=20),
        ColumnSpec(header="الحالة", width=17,
                   options=["جديدة", "قيد المعالجة", "تم الرد", "محفوظة"]),
        ColumnSpec(header="تاريخ الرد", width=15, kind="date"),
        ColumnSpec(header="مدة المعالجة (يوم)", width=17, kind="number"),
        ColumnSpec(header="القناة", width=15,
                   options=["Chikaya", "ورقية", "حضورية", "هاتفية"]),
        ColumnSpec(header="رقم Chikaya", width=16),
        ColumnSpec(header="أجل الرد (60 يومًا)", width=17, kind="date"),
        ColumnSpec(header="الأيام المتبقية", width=14, kind="number"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "تتبع الشكايات", language, "الشكايات", cols,
        computed_columns={
            "9": '=IF(OR(B{row}="",I{row}=""),"",I{row}-B{row})',
            "13": '=IF(M{row}="","",M{row}-TODAY())',
        },
    )


def licenses_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم الطلب", width=15),
        ColumnSpec(header="تاريخ الإيداع", width=15, kind="date"),
        ColumnSpec(header="اسم الطالب", width=26),
        ColumnSpec(header="نوع الرخصة", width=18,
                   options=["بناء", "سكن", "تجارية", "إصلاح", "أخرى"]),
        ColumnSpec(header="العنوان / العقار", width=28),
        ColumnSpec(header="الحالة", width=19,
                   options=["قيد الدراسة", "مقبولة", "مرفوضة",
                            "في انتظار وثائق"]),
        ColumnSpec(header="تاريخ القرار", width=15, kind="date"),
        ColumnSpec(header="مدة المعالجة (يوم)", width=17, kind="number"),
        ColumnSpec(header="مرجع Rokhas", width=16),
        ColumnSpec(header="الجهة المسلمة", width=22),
        ColumnSpec(header="الأجل القانوني (يوم)", width=16, kind="number"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "تتبع طلبات الرخص", language, "الرخص", cols,
        computed_columns={
            "7": '=IF(OR(B{row}="",G{row}=""),"",G{row}-B{row})',
        },
    )


def meetings_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="تاريخ الاجتماع", width=16, kind="date"),
        ColumnSpec(header="موضوع الاجتماع", width=34),
        ColumnSpec(header="رئيس الاجتماع", width=22),
        ColumnSpec(header="الحاضرون", width=30),
        ColumnSpec(header="القرارات المتخذة", width=36),
        ColumnSpec(header="المسؤول عن التنفيذ", width=22),
        ColumnSpec(header="أجل التنفيذ", width=15, kind="date"),
        ColumnSpec(header="الحالة", width=16,
                   options=["منجز", "قيد التنفيذ", "مؤجل"]),
        ColumnSpec(header="الهيئة / نوع الاجتماع", width=22,
                   options=["دورة مجلس", "لجنة", "اجتماع تنسيق", "أخرى"]),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan("الاجتماعات والمحاضر", language, "الاجتماعات", cols)


def assets_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم الجرد", width=15),
        ColumnSpec(header="اسم العتاد", width=30),
        ColumnSpec(header="الصنف", width=18,
                   options=["مكتبي", "معلوماتي", "أثاث", "مركبة", "أخرى"]),
        ColumnSpec(header="المصلحة المستفيدة", width=22),
        ColumnSpec(header="المسؤول عنه", width=22),
        ColumnSpec(header="تاريخ الاقتناء", width=16, kind="date"),
        ColumnSpec(header="القيمة (درهم)", width=17, kind="currency"),
        ColumnSpec(header="الحالة", width=19,
                   options=["صالح", "في الصيانة", "خارج الخدمة",
                            "محذوف من الجرد"]),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan("العتاد والممتلكات", language, "العتاد", cols,
                 totals_columns=[6])


def monthly_stats_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الشهر", width=16),
        ColumnSpec(header="المراسلات الواردة", width=18, kind="number"),
        ColumnSpec(header="المراسلات الصادرة", width=18, kind="number"),
        ColumnSpec(header="الشكايات المتوصل بها", width=20, kind="number"),
        ColumnSpec(header="الرخص المسلمة", width=16, kind="number"),
        ColumnSpec(header="شهادات الحالة المدنية", width=22, kind="number"),
        ColumnSpec(header="المجموع", width=14, kind="number"),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "الإحصائيات الشهرية", language, "الإحصائيات", cols,
        totals_columns=[1, 2, 3, 4, 5, 6],
        computed_columns={
            "6": '=IF(COUNT(B{row}:F{row})=0,"",SUM(B{row}:F{row}))',
        },
    )


# ------------------------------------------------------- other categories

def invoice_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الوصف", width=36),
        ColumnSpec(header="الكمية", width=12, kind="number"),
        ColumnSpec(header="ثمن الوحدة (درهم)", width=19, kind="currency"),
        ColumnSpec(header="نسبة الضريبة", width=14, kind="percent"),
        ColumnSpec(header="المبلغ دون ضريبة (درهم)", width=22, kind="currency"),
        ColumnSpec(header="مبلغ الضريبة (درهم)", width=20, kind="currency"),
        ColumnSpec(header="المجموع مع الضريبة (درهم)", width=24, kind="currency"),
    ]
    return _plan(
        "فاتورة", language, "الفاتورة", cols,
        totals_columns=[4, 5, 6],
        computed_columns={
            "4": '=IF(OR(B{row}="",C{row}=""),"",ROUND(B{row}*C{row},2))',
            "5": '=IF(OR(E{row}="",D{row}=""),"",ROUND(E{row}*D{row},2))',
            "6": '=IF(E{row}="","",E{row}+IF(F{row}="",0,F{row}))',
        },
    )


def student_grades_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الرقم الترتيبي", width=13, kind="number"),
        ColumnSpec(header="الاسم الكامل", width=28),
        ColumnSpec(header="القسم", width=14),
        ColumnSpec(header="الفرض الأول", width=14, kind="number"),
        ColumnSpec(header="الفرض الثاني", width=14, kind="number"),
        ColumnSpec(header="الأنشطة المندمجة", width=17, kind="number"),
        ColumnSpec(header="المعدل", width=12, kind="number"),
        ColumnSpec(header="التقدير", width=16),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "نقط التلاميذ", language, "النقط", cols,
        computed_columns={
            "6": '=IF(COUNT(D{row}:F{row})=0,"",ROUND(AVERAGE(D{row}:F{row}),2))',
            "7": '=IF(G{row}="","",IF(G{row}>=16,"ممتاز",'
                 'IF(G{row}>=14,"جيد جدًا",IF(G{row}>=12,"جيد",'
                 'IF(G{row}>=10,"مقبول","يحتاج إلى دعم")))))',
        },
    )


def sales_orders_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم الطلب", width=14),
        ColumnSpec(header="التاريخ", width=14, kind="date"),
        ColumnSpec(header="الزبون", width=26),
        ColumnSpec(header="المنتج / الخدمة", width=28),
        ColumnSpec(header="الكمية", width=12, kind="number"),
        ColumnSpec(header="ثمن الوحدة (درهم)", width=19, kind="currency"),
        ColumnSpec(header="المجموع (درهم)", width=17, kind="currency"),
        ColumnSpec(header="الحالة", width=16,
                   options=["جديد", "قيد التحضير", "تم التسليم", "ملغى"]),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan(
        "طلبات البيع", language, "الطلبات", cols,
        totals_columns=[4, 6],
        computed_columns={
            "6": '=IF(OR(E{row}="",F{row}=""),"",ROUND(E{row}*F{row},2))',
        },
    )


def personal_budget_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="التاريخ", width=14, kind="date"),
        ColumnSpec(header="النوع", width=12, options=["دخل", "مصروف"]),
        ColumnSpec(header="الصنف", width=18,
                   options=["أجر", "سكن", "غذاء", "نقل", "صحة", "تعليم",
                            "ترفيه", "أخرى"]),
        ColumnSpec(header="الوصف", width=32),
        ColumnSpec(header="المبلغ (درهم)", width=17, kind="currency"),
        ColumnSpec(header="طريقة الأداء", width=16,
                   options=["نقدًا", "تحويل بنكي", "بطاقة بنكية"]),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan("الميزانية الشخصية", language, "الميزانية", cols,
                 totals_columns=[4])


def project_tasks_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="المهمة", width=36),
        ColumnSpec(header="المسؤول", width=22),
        ColumnSpec(header="الأولوية", width=13,
                   options=["عالية", "متوسطة", "منخفضة"]),
        ColumnSpec(header="تاريخ البداية", width=15, kind="date"),
        ColumnSpec(header="أجل الإنجاز", width=15, kind="date"),
        ColumnSpec(header="نسبة التقدم", width=14, kind="percent"),
        ColumnSpec(header="الحالة", width=16,
                   options=["لم تبدأ", "قيد الإنجاز", "منجزة", "متوقفة"]),
        ColumnSpec(header="ملاحظات", width=24),
    ]
    return _plan("مهام المشروع", language, "المهام", cols)


def summary_report_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="المؤشر", width=34),
        ColumnSpec(header="القيمة", width=16, kind="number"),
        ColumnSpec(header="الفترة", width=18),
        ColumnSpec(header="التغير", width=13, kind="percent"),
        ColumnSpec(header="ملاحظات", width=26),
    ]
    plan = _plan("تقرير ملخص", language, "الملخص", cols)
    # Indicator names are structure, not data: values stay blank to fill in.
    indicators = ["المراسلات الواردة", "المراسلات الصادرة",
                  "الشكايات المعالجة", "الرخص المسلمة",
                  "شهادات الحالة المدنية"]
    plan.sheets[0].rows = [[name, None, None, None, None]
                           for name in indicators] + _blank(cols)[:10]
    plan.chart = ChartSpec(sheet_index=0, type="bar", category_column=0,
                           value_column=1, title="المؤشرات")
    return plan



# ------------------------------------------------------------- v0.3 extra

def payroll_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الرقم الترتيبي", width=13, kind="number"),
        ColumnSpec(header="الاسم الكامل", width=28),
        ColumnSpec(header="المنصب", width=20),
        ColumnSpec(header="الأجر الأساسي (درهم)", width=20, kind="currency"),
        ColumnSpec(header="التعويضات (درهم)", width=18, kind="currency"),
        ColumnSpec(header="الاقتطاعات (درهم)", width=18, kind="currency"),
        ColumnSpec(header="الأجر الصافي (درهم)", width=19, kind="currency"),
        ColumnSpec(header="ملاحظات", width=22),
    ]
    return _plan("كشف الرواتب الشهرية", language, "الرواتب", cols,
                 totals_columns=[3, 4, 5, 6],
                 computed_columns={"6": '=IF(D{row}="","",ROUND(D{row}+E{row}-F{row},2))'})


def leaves_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="الاسم الكامل", width=28),
        ColumnSpec(header="المصلحة", width=20),
        ColumnSpec(header="نوع الإجازة", width=18,
                   options=["سنوية", "مرضية", "استثنائية", "أمومة"]),
        ColumnSpec(header="تاريخ البداية", width=16, kind="date"),
        ColumnSpec(header="تاريخ النهاية", width=16, kind="date"),
        ColumnSpec(header="عدد الأيام", width=13, kind="number"),
        ColumnSpec(header="الحالة", width=16,
                   options=["قيد المعالجة", "موافق عليها", "مرفوضة"]),
        ColumnSpec(header="ملاحظات", width=22),
    ]
    return _plan("تتبع الإجازات", language, "الإجازات", cols,
                 computed_columns={"5": '=IF(OR(D{row}="",E{row}=""),"",E{row}-D{row}+1)'})


def contracts_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم العقد", width=16),
        ColumnSpec(header="المتعاقد", width=28),
        ColumnSpec(header="موضوع العقد", width=32),
        ColumnSpec(header="تاريخ البداية", width=16, kind="date"),
        ColumnSpec(header="تاريخ النهاية", width=16, kind="date"),
        ColumnSpec(header="الأيام المتبقية", width=15, kind="number"),
        ColumnSpec(header="قيمة العقد (درهم)", width=19, kind="currency"),
        ColumnSpec(header="الحالة", width=16,
                   options=["سارٍ", "منتهٍ", "قيد التجديد", "ملغى"]),
        ColumnSpec(header="ملاحظات", width=22),
    ]
    return _plan("تتبع العقود", language, "العقود", cols,
                 totals_columns=[6],
                 computed_columns={"5": '=IF(E{row}="","",E{row}-TODAY())'})


def procurement_plan(language: str = "ar") -> WorkbookPlan:
    cols = [
        ColumnSpec(header="رقم الطلب", width=16),
        ColumnSpec(header="الحاجة / المادة", width=30),
        ColumnSpec(header="المصلحة الطالبة", width=20),
        ColumnSpec(header="الكمية", width=12, kind="number"),
        ColumnSpec(header="ثمن الوحدة (درهم)", width=19, kind="currency"),
        ColumnSpec(header="المبلغ الإجمالي (درهم)", width=21, kind="currency"),
        ColumnSpec(header="المورّد", width=24),
        ColumnSpec(header="تاريخ الطلب", width=15, kind="date"),
        ColumnSpec(header="الحالة", width=16,
                   options=["قيد المعالجة", "تم الطلب", "تم التسليم", "ملغى"]),
        ColumnSpec(header="ملاحظات", width=22),
    ]
    return _plan("تتبع المشتريات", language, "المشتريات", cols,
                 totals_columns=[5],
                 computed_columns={"5": '=IF(OR(D{row}="",E{row}=""),"",ROUND(D{row}*E{row},2))'})


TEMPLATES = {
    "employees": {
        "category": "hr",
        "name_ar": "سجل الموظفين",
        "description_ar": "لائحة الموظفين بالمصلحة والمنصب والهاتف والأجر، مع مجموع الأجور.",
        "builder": employees_plan,
    },
    "attendance": {
        "category": "attendance",
        "name_ar": "الحضور الشهري",
        "description_ar": "أيام العمل والحضور، والغياب ونسبة الحضور تُحسب تلقائيًا.",
        "builder": attendance_plan,
    },
    "correspondence": {
        "category": "admin_shared",
        "name_ar": "تتبع المراسلات والملفات",
        "description_ar": "المراسلات الواردة والصادرة، الحالة وتاريخ الرد ومدة المعالجة.",
        "builder": correspondence_plan,
    },
    "complaints": {
        "category": "admin_shared",
        "name_ar": "تتبع الشكايات",
        "description_ar": "شكايات المواطنين: الموضوع والمصلحة المعنية والحالة ومدة المعالجة.",
        "builder": complaints_plan,
    },
    "licenses": {
        "category": "arrondissement",
        "name_ar": "تتبع طلبات الرخص",
        "description_ar": "طلبات الرخص بأنواعها وحالتها وتاريخ القرار ومدة المعالجة.",
        "builder": licenses_plan,
    },
    "meetings": {
        "category": "admin_shared",
        "name_ar": "الاجتماعات والمحاضر",
        "description_ar": "الاجتماعات والحاضرون والقرارات والمسؤول عن التنفيذ وأجله.",
        "builder": meetings_plan,
    },
    "assets": {
        "category": "inventory",
        "name_ar": "العتاد والممتلكات",
        "description_ar": "جرد العتاد برقمه والمصلحة المستفيدة والمسؤول عنه وحالته وقيمته.",
        "builder": assets_plan,
    },
    "monthly_stats": {
        "category": "reports",
        "name_ar": "الإحصائيات الشهرية",
        "description_ar": "أعداد المراسلات والشكايات والرخص والشهادات كل شهر، مع المجموع.",
        "builder": monthly_stats_plan,
    },
    "inventory": {
        "category": "inventory",
        "name_ar": "الجرد والمخزون",
        "description_ar": "المواد والكميات والأثمنة، والقيمة الإجمالية تُحسب تلقائيًا.",
        "builder": inventory_plan,
    },
    "invoice": {
        "category": "accounting",
        "name_ar": "فاتورة",
        "description_ar": "بنود الفاتورة مع المبلغ دون ضريبة ومبلغ الضريبة والمجموع مع الضريبة.",
        "builder": invoice_plan,
    },
    "student_grades": {
        "category": "education",
        "name_ar": "نقط التلاميذ",
        "description_ar": "الفروض والأنشطة، والمعدل والتقدير يُحسبان تلقائيًا.",
        "builder": student_grades_plan,
    },
    "sales_orders": {
        "category": "sales",
        "name_ar": "طلبات البيع",
        "description_ar": "طلبات الزبناء بالكمية والثمن والمجموع المحسوب وحالة التسليم.",
        "builder": sales_orders_plan,
    },
    "personal_budget": {
        "category": "personal_finance",
        "name_ar": "الميزانية الشخصية",
        "description_ar": "الدخل والمصاريف بالأصناف وطريقة الأداء، مع مجموع المبالغ.",
        "builder": personal_budget_plan,
    },
    "project_tasks": {
        "category": "projects",
        "name_ar": "مهام المشروع",
        "description_ar": "المهام والمسؤول والأولوية والآجال ونسبة التقدم والحالة.",
        "builder": project_tasks_plan,
    },
    "payroll": {
        "category": "hr",
        "name_ar": "كشف الرواتب الشهرية",
        "description_ar": "الأجر الأساسي والتعويضات والاقتطاعات، والصافي يُحسب تلقائيًا مع المجاميع.",
        "builder": payroll_plan,
    },
    "leaves": {
        "category": "hr",
        "name_ar": "تتبع الإجازات",
        "description_ar": "طلبات الإجازة بأنواعها وتواريخها وعدد أيامها المحسوب وحالتها.",
        "builder": leaves_plan,
    },
    "contracts": {
        "category": "admin_shared",
        "name_ar": "تتبع العقود",
        "description_ar": "العقود بتواريخها وقيمتها والأيام المتبقية قبل انتهائها.",
        "builder": contracts_plan,
    },
    "procurement": {
        "category": "accounting",
        "name_ar": "تتبع المشتريات",
        "description_ar": "طلبات الشراء بالكمية وثمن الوحدة والمبلغ الإجمالي المحسوب وحالة التسليم.",
        "builder": procurement_plan,
    },
    "summary_report": {
        "category": "reports",
        "name_ar": "تقرير ملخص",
        "description_ar": "مؤشرات النشاط وقيمها وفترتها وتغيرها، مع رسم بياني بالأعمدة.",
        "builder": summary_report_plan,
    },
}

# v0.3.1: 100 extra data-driven templates (see templates_extra.py).
from .templates_extra import EXTRA_TEMPLATES as _EXTRA  # noqa: E402
# v0.3.2: Moroccan administration by level + certificates section
# (see templates_admin.py); existing admin templates move to their level.
from .templates_admin import ADMIN_TEMPLATES as _ADMIN  # noqa: E402
from .templates_admin import CATEGORY_REMAP as _REMAP  # noqa: E402

for _key, _meta in _EXTRA.items():
    assert _key not in TEMPLATES, f"duplicate template id: {_key}"
    if _key in _REMAP:
        _meta = {**_meta, "category": _REMAP[_key]}
    TEMPLATES[_key] = _meta

for _key, _meta in _ADMIN.items():
    assert _key not in TEMPLATES, f"duplicate template id: {_key}"
    TEMPLATES[_key] = _meta
