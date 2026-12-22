# -*- coding: utf-8 -*-
"""محوّل (mapper) من ملف «تقرير الإبلاغ العام» للموقع الجديد (88 عموداً، مفاتيح camelCase) إلى الشكل القديم (44 عموداً)
الذي يفهمه برنامج/موقع تحليل البيانات (شيت «محل سكن»، العناوين ReportingGov ... ID).
  python report_to_legacy.py ملف_جديد.xlsx [ملف_قديم_الشكل.xlsx]
الدوال نقية (بلا شبكة) وتُختبر في test_report_to_legacy.py؛ قواعد AgeGroup والأسبوع مُتحقَّق منها على آلاف سجلات الشهور القديمة."""
import datetime, re, sys
from pathlib import Path

LEGACY_COLS = ["ReportingGov", "ReportingDistrict", "ReportSource", "ResidenceGov", "ResidenceDistrict", "HealthOffice", "reptdate_gen", "Sex", "dob_gen",
               "age_gen", "agetype", "occupattion", "MaritalStatus", "disease", "spectype_1", "laboratorytest_1", "labresult_1", "spectype_2", "laboratorytest_2",
               "labresult_2", "status", "OnsetDate", "AdmissionDate", "Outcome", "HospitalID", "DischargeDate", "FinalDiagnosis", "physicianname", "InsertDate",
               "Nationality", "Department", "school_Name", "AgeGroup", "Year", "Month", "Week", "NationalID", "Phone", "Address", "FullName",
               "DurationBetweenInsertAndReportDate", "InvestigationForm-TESTNotFinal", "TimeLiness", "ID"]

AGETYPE = {"سنة": "سنين", "سنين": "سنين", "شهر": "شهور", "شهور": "شهور", "يوم": "ايام", "ايام": "ايام", "أيام": "ايام"}
MARITAL = {"غير محدد": "لم يتحدد", "أرمل/ة": "أرمل", "أرمل / ة": "أرمل", "مطلق/ة": "مطلق", "متزوج/ة": "متزوج"}
DEPARTMENT = {"خارجى": "عيادة خارجية", "خارجي": "عيادة خارجية", "داخلى": "قسم داخلى", "داخلي": "قسم داخلى"}


def s(v):
    return "" if v is None else str(v).strip()


def parse_date(v):
    """'20/12/2026' أو datetime/ISO → datetime أو None."""
    if isinstance(v, datetime.datetime): return v
    if isinstance(v, datetime.date): return datetime.datetime(v.year, v.month, v.day)
    t = s(v)
    if not t: return None
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?", t)
    if m:
        d, mo, y, hh, mm = m.groups(); return datetime.datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0))
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?", t)
    if m:
        y, mo, d, hh, mm = m.groups(); return datetime.datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0))
    return None


def age_group(age, agetype):
    """نفس فئات الملفات القديمة: [0-2] [>2-5] [>5-15] [>15-35] [>35-50] [>50-65] [>65] (شهور/أيام ⇒ [0-2])."""
    try: a = float(age)
    except (TypeError, ValueError): return ""
    k = AGETYPE.get(s(agetype), s(agetype))
    if k == "شهور": a = a // 12   # الشهور ← سنوات كاملة (كما في الملفات القديمة: 35 شهر ← [0-2]، 36 ← [>2-5])
    elif k not in ("سنين", ""): return "[0-2]"   # أيام/أسابيع
    return "[0-2]" if a <= 2 else "[>2-5]" if a <= 5 else "[>5-15]" if a <= 15 else "[>15-35]" if a <= 35 else "[>35-50]" if a <= 50 else "[>50-65]" if a <= 65 else "[>65]"


def week_no(d):
    """رقم الأسبوع كما في الملفات القديمة: الأسبوع يبدأ الأحد (strftime %U + 1 عندما يبدأ العام بغير الأحد). تحقق: نوفمبر 2026 (1→44، 9→45، 15→46)."""
    first_sunday = datetime.datetime(d.year, 1, 1)
    first_sunday += datetime.timedelta(days=(6 - first_sunday.weekday()) % 7)           # أول أحد في العام
    return 1 + (d.replace(hour=0, minute=0) - first_sunday).days // 7 if d >= first_sunday else 53   # أيام يناير قبل أول أحد = الأسبوع 53 في الملفات القديمة (مستخرج من 30 ملفاً)


def convert_row(r):
    """r: dict بمفاتيح الموقع الجديد (القيم عربية: الملف يُستخرج بـ Accept-Language: ar) → dict بالأعمدة القديمة."""
    rep = parse_date(r.get("caseDiscoveryDate"))
    ins = parse_date(r.get("createdDate"))
    at = AGETYPE.get(s(r.get("ageType")), s(r.get("ageType")))
    try: age = int(float(s(r.get("age")))) if s(r.get("age")) else ""
    except ValueError: age = ""
    name = " ".join(x for x in (s(r.get("firstName")), s(r.get("secondName")), s(r.get("thirdName")), s(r.get("familyName"))) if x)
    addr = " - ".join(x for x in (s(r.get("homeCity")), s(r.get("homePrincipality")), s(r.get("livingAddress"))) if x)
    cat, jname = s(r.get("patientJobCategory")), s(r.get("patientJobName"))
    # الملفات القديمة (87 ألف سجل) تعرض المهنة الفعلية (عامل/فلاح/سائق...) وتكتب «أخرى» عند عدم التحديد؛ الموقع الجديد يفصلها: تصنيف «آخر» + اسم وظيفة
    job = (jname or "أخرى") if cat in ("آخر", "اخر", "أخرى", "اخرى") else (cat or jname)
    o = {
        "ReportingGov": s(r.get("incidentGovernment")), "ReportingDistrict": s(r.get("incidentHealthAdministration")), "ReportSource": s(r.get("incidentSource")),
        "ResidenceGov": s(r.get("homeGovernment")), "ResidenceDistrict": s(r.get("homeHealthAdministration")), "HealthOffice": s(r.get("homeHealthOffice")),
        "reptdate_gen": rep, "Sex": s(r.get("gender")), "dob_gen": parse_date(r.get("birthDate")), "age_gen": age, "agetype": at,
        "occupattion": job, "MaritalStatus": MARITAL.get(s(r.get("maritalStatus")), s(r.get("maritalStatus"))), "disease": s(r.get("initialDiagnosis")),
        "spectype_1": s(r.get("labSample")), "laboratorytest_1": s(r.get("labTest")), "labresult_1": s(r.get("labResult")),
        "spectype_2": "", "laboratorytest_2": "", "labresult_2": "",
        "status": s(r.get("caseResultCategory")), "OnsetDate": parse_date(r.get("infectionDate")), "AdmissionDate": parse_date(r.get("hospitalEntryDate")),
        "Outcome": s(r.get("finalResult")), "HospitalID": s(r.get("patientHospitalNo")), "DischargeDate": parse_date(r.get("hospitalLeaveDate")),
        "FinalDiagnosis": s(r.get("finalDiagnosis")) or s(r.get("finalDiagnosisByTicket")), "physicianname": s(r.get("doctorName")), "InsertDate": ins,
        "Nationality": s(r.get("nationality")), "Department": DEPARTMENT.get(s(r.get("incidentDepartment")), s(r.get("incidentDepartment"))),
        "school_Name": s(r.get("workAddress")), "AgeGroup": age_group(age, at),
        "Year": str(rep.year) if rep else "", "Month": str(rep.month) if rep else "", "Week": str(week_no(rep)) if rep else "",
        "NationalID": s(r.get("nationalId")), "Phone": s(r.get("phoneNo1")), "Address": addr, "FullName": name,
        "DurationBetweenInsertAndReportDate": (ins.date() - rep.date()).days if rep and ins else "", "InvestigationForm-TESTNotFinal": "", "TimeLiness": "", "ID": r.get("id", ""),
    }
    return o


def read_new(path):
    """يقرأ ورقة «بيانات» + تعريف الأعمدة من «meta» (key ← header) ويرجع قائمة dict بمفاتيح الموقع."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb["بيانات"].iter_rows(values_only=True)); m = list(wb["meta"].iter_rows(values_only=True))
    st = [i for i, x in enumerate(m) if str(x[0]).startswith("تعريف")][0]
    keys = [x[0] for x in m[st + 1:]]
    return [dict(zip(keys, r)) for r in rows[2:]]


def write_legacy(rows, path, sheet="محل سكن"):
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet
    ws.append(LEGACY_COLS)
    for r in rows: ws.append([r.get(c, "") if r.get(c) is not None else "" for c in LEGACY_COLS])
    for i, c in enumerate(LEGACY_COLS, 1):
        if c in ("reptdate_gen", "dob_gen", "OnsetDate", "AdmissionDate", "DischargeDate", "InsertDate"):
            for cell in ws.iter_cols(min_col=i, max_col=i, min_row=2): 
                for x in cell: x.number_format = "yyyy-mm-dd hh:mm" if c == "InsertDate" else "yyyy-mm-dd"
    wb.save(path)


def convert_file(src, dst=None):
    src = Path(src); dst = Path(dst) if dst else src.with_name(src.stem + "_legacy.xlsx")
    rows = [convert_row(r) for r in read_new(src)]
    write_legacy(rows, dst); return dst, len(rows)



# Ministry's direct Arabic export has two header rows (group, label).
# Duplicate labels such as المحافظة are distinguished by their group.
MINISTRY_FIELDS = {
    ("بيانات السجل", "رقم السجل"): "id",
    ("بيانات السجل", "تاريخ التسجيل"): "createdDate",
    ("بيانات الإبلاغ", "المحافظة"): "incidentGovernment",
    ("بيانات الإبلاغ", "الإدارة"): "incidentHealthAdministration",
    ("بيانات الإبلاغ", "مصدر الإبلاغ"): "incidentSource",
    ("بيانات الإبلاغ", "القسم"): "incidentDepartment",
    ("بيانات الإبلاغ", "تاريخ اكتشاف الحالة"): "caseDiscoveryDate",
    ("بيانات الإبلاغ", "الجنسية"): "nationality",
    ("بيانات الإبلاغ", "الرقم القومي"): "nationalId",
    ("البيانات الديموجرافية", "الاسم الأول"): "firstName",
    ("البيانات الديموجرافية", "اسم الأب"): "secondName",
    ("البيانات الديموجرافية", "اسم الجد"): "thirdName",
    ("البيانات الديموجرافية", "اسم العائلة"): "familyName",
    ("البيانات الديموجرافية", "رقم التليفون 1"): "phoneNo1",
    ("البيانات الديموجرافية", "الجنس"): "gender",
    ("البيانات الديموجرافية", "تاريخ الميلاد"): "birthDate",
    ("البيانات الديموجرافية", "العمر"): "age",
    ("البيانات الديموجرافية", "نوع العمر"): "ageType",
    ("البيانات الديموجرافية", "الحالة الاجتماعية"): "maritalStatus",
    ("البيانات الديموجرافية", "التصنيف الوظيفي"): "patientJobCategory",
    ("البيانات الديموجرافية", "الوظيفة"): "patientJobName",
    ("البيانات الديموجرافية", "مكان العمل / اسم المدرسة"): "workAddress",
    ("محل الإقامة", "المحافظة"): "homeGovernment",
    ("محل الإقامة", "الإدارة"): "homeHealthAdministration",
    ("محل الإقامة", "مكتب الصحة التابع له"): "homeHealthOffice",
    ("محل الإقامة", "المنطقة - القرية"): "homePrincipality",
    ("محل الإقامة", "العنوان التفصيلي"): "livingAddress",
    ("التشخيص", "رقم المريض بالمستشفى"): "patientHospitalNo",
    ("التشخيص", "اسم الطبيب مكتشف الحالة"): "doctorName",
    ("التشخيص", "التشخيص الابتدائي"): "initialDiagnosis",
    ("التشخيص", "تاريخ بداية الأعراض"): "infectionDate",
    ("التشخيص", "تاريخ دخول المستشفى"): "hospitalEntryDate",
    ("التشخيص", "تاريخ الخروج"): "hospitalLeaveDate",
    ("التشخيص", "حالة المريض"): "finalResult",
    ("التشخيص", "تصنيف الحالة"): "caseResultCategory",
    ("التشخيص", "التشخيص النهائي حسب نتيجة المعمل"): "finalDiagnosis",
    ("التشخيص", "التشخيص النهائي حسب تذكرة المريض"): "finalDiagnosisByTicket",
    ("الفحوص المعملية", "المرض"): "labDisease",
    ("الفحوص المعملية", "العينة"): "labSample",
    ("الفحوص المعملية", "الاختبار المعملى"): "labTest",
    ("الفحوص المعملية", "نتيجة الاختبار المعملى"): "labResult",
}

def read_ministry(file):
    import openpyxl
    if hasattr(file, "seek"): file.seek(0)
    wb = openpyxl.load_workbook(file, read_only=True, data_only=True)
    try:
        ws = wb["الإبلاغ العام"]
        it = ws.iter_rows(values_only=True)
        groups, labels = next(it), next(it)
        keys = [MINISTRY_FIELDS.get((s(g), s(h))) for g, h in zip(groups, labels)]
        needed = {"id", "caseDiscoveryDate", "gender", "age", "ageType",
                  "homeHealthAdministration", "homeHealthOffice", "initialDiagnosis"}
        if not needed.issubset(set(keys)):
            raise ValueError("عناوين تقرير الإبلاغ العام غير مدعومة أو ناقصة")
        used = [k for k in keys if k]
        if len(used) != len(set(used)):
            raise ValueError("عناوين مكررة في تقرير الإبلاغ العام")
        return [dict((k, v) for k, v in zip(keys, row) if k)
                for row in it if any(v is not None and v != "" for v in row)]
    finally:
        wb.close()

def maybe_convert(file):
    """إن كان الملف بصيغة الموقع الجديد (ورقتا «بيانات» + «meta») يرجع ملفاً بالشكل القديم (BytesIO بنفس الاسم)؛ وإلا يرجع الملف كما هو."""
    import io as _io, openpyxl
    try:
        pos = file.tell() if hasattr(file, "tell") else 0
        wb = openpyxl.load_workbook(file, read_only=True, data_only=True)
        names = list(wb.sheetnames); wb.close()
        if hasattr(file, "seek"): file.seek(pos)
    except Exception:
        if hasattr(file, "seek"): file.seek(0)
        return file
    if "الإبلاغ العام" in names:
        rows = [convert_row(r) for r in read_ministry(file)]
    elif "بيانات" in names and "meta" in names:
        rows = [convert_row(r) for r in read_new(file)]
    else:
        return file
    buf = _io.BytesIO(); write_legacy(rows, buf); buf.seek(0); buf.name = getattr(file, "name", "new_site.xlsx")
    return buf
