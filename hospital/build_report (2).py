import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.chart.label import DataLabelList
import random

wb = Workbook()

# ── Color Palette ──────────────────────────────────────────────────────────────
NAVY       = "1B3A6B"
TEAL       = "0F6E56"
SKY        = "378ADD"
LIGHT_BLUE = "D6E8F7"
LIGHT_TEAL = "E1F5EE"
LIGHT_GRAY = "F4F6F9"
MID_GRAY   = "D3D1C7"
WHITE      = "FFFFFF"
AMBER      = "EF9F27"
RED        = "C0392B"
GREEN      = "27AE60"
DARK_TEXT  = "1A1A2E"
MID_TEXT   = "4A4A6A"

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=11, color=DARK_TEXT, italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)

def border(style="thin", color="CCCCCC"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_border(color=MID_GRAY):
    s = Side(style="thin", color=color)
    return Border(bottom=s)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def style_cell(ws, cell_ref, value=None, bold=False, size=11,
               fg=None, fc=DARK_TEXT, ha="left", va="center",
               wrap=False, italic=False, num_fmt=None, bdr=None):
    c = ws[cell_ref]
    if value is not None:
        c.value = value
    c.font = font(bold=bold, size=size, color=fc, italic=italic)
    if fg:
        c.fill = fill(fg)
    c.alignment = align(ha, va, wrap)
    if num_fmt:
        c.number_format = num_fmt
    if bdr:
        c.border = bdr
    return c

def header_row(ws, row, cols, labels, fg=NAVY, fc=WHITE, size=11):
    for col, label in zip(cols, labels):
        ref = f"{get_column_letter(col)}{row}"
        style_cell(ws, ref, label, bold=True, size=size,
                   fg=fg, fc=fc, ha="center", bdr=border("thin", "AAAAAA"))

def section_title(ws, cell_ref, text, fg=NAVY, size=14):
    style_cell(ws, cell_ref, text, bold=True, size=size, fg=fg, fc=WHITE, ha="left", va="center")


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 1 — COVER / OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
ws1 = wb.active
ws1.title = "📋 Overview"
ws1.sheet_view.showGridLines = False
ws1.column_dimensions["A"].width = 3
for col in "BCDEFGHIJ":
    ws1.column_dimensions[col].width = 18
ws1.row_dimensions[1].height = 8

# Title block
ws1.merge_cells("B2:J4")
c = ws1["B2"]
c.value = "DR. D.Y. PATIL MEDICAL COLLEGE, HOSPITAL & RESEARCH CENTRE"
c.font = Font(name="Arial", bold=True, size=20, color=WHITE)
c.fill = fill(NAVY)
c.alignment = align("center", "center")

ws1.row_dimensions[2].height = 30
ws1.row_dimensions[3].height = 22
ws1.row_dimensions[4].height = 22

ws1.merge_cells("B5:J6")
c = ws1["B5"]
c.value = "Healthcare Data Analyst — Preparedness Report | Pune, Maharashtra"
c.font = Font(name="Arial", italic=True, size=13, color=DARK_TEXT)
c.fill = fill(LIGHT_BLUE)
c.alignment = align("center", "center")
ws1.row_dimensions[5].height = 28

# KPI summary cards
kpis = [
    ("2,011+", "Hospital Beds"),
    ("5 Lakh+", "Annual Outpatients"),
    ("50,000+", "Annual Inpatients"),
    ("26", "Operating Theatres"),
    ("175", "ICU Beds"),
    ("NAAC A++", "Accreditation Grade"),
    ("NIRF #12", "Medical Ranking 2025"),
    ("WHO / Harvard", "Research Partners"),
]

ws1.row_dimensions[8].height = 10
style_cell(ws1, "B8", "▌ HOSPITAL AT A GLANCE", bold=True, size=12, fg=WHITE, fc=NAVY, ha="left")
ws1.merge_cells("B8:J8")

cols_kpi = ["B", "C", "D", "E", "F", "G", "H", "I"]
for i, (val, lbl) in enumerate(kpis):
    col = cols_kpi[i]
    row_val = 10
    row_lbl = 11
    ws1.row_dimensions[row_val].height = 28
    ws1.row_dimensions[row_lbl].height = 18
    c_val = ws1[f"{col}{row_val}"]
    c_val.value = val
    c_val.font = Font(name="Arial", bold=True, size=15, color=NAVY)
    c_val.fill = fill(LIGHT_BLUE)
    c_val.alignment = align("center", "center")
    c_val.border = border("thin", SKY)

    c_lbl = ws1[f"{col}{row_lbl}"]
    c_lbl.value = lbl
    c_lbl.font = Font(name="Arial", size=9, color=MID_TEXT)
    c_lbl.fill = fill(LIGHT_GRAY)
    c_lbl.alignment = align("center", "center")
    c_lbl.border = border("thin", MID_GRAY)

# Role overview table
ws1.row_dimensions[13].height = 10
style_cell(ws1, "B13", "▌ REPORT CONTENTS", bold=True, size=12, fg=WHITE, fc=NAVY)
ws1.merge_cells("B13:J13")

sections = [
    ("Sheet", "Title", "Focus Area"),
    ("📊 Patient Data",     "EHR & Patient Analytics",           "Admissions, LOS, Diagnosis Codes, Outcomes"),
    ("🧪 Clinical Trials",  "Research & Trial Data",             "Phase II/III vaccine & disease trial metrics"),
    ("💉 SQL Queries",      "SQL Code Reference",                "Ready-to-use clinical SQL query library"),
    ("🐍 Python Analysis",  "Python Scripts & Model Results",    "Readmission model, KPIs, visualisation code"),
    ("📈 Dashboards",       "Operational KPI Dashboard",         "Beds, OT utilisation, department performance"),
    ("⚖️ Compliance",       "Regulatory Compliance Tracker",     "DPDP Act, NABH, ABDM, CERT-In obligations"),
    ("📚 Skill Matrix",     "Technical Skill Proficiency Guide", "SQL, Python, Power BI, FHIR readiness map"),
]

header_row(ws1, 14, range(2, 5), ["Sheet", "Title", "Focus Area"], fg=TEAL)
ws1.column_dimensions["B"].width = 20
ws1.column_dimensions["C"].width = 28
ws1.merge_cells("D14:J14")
ws1["D14"].font = Font(name="Arial", bold=True, size=11, color=WHITE)
ws1["D14"].fill = fill(TEAL)
ws1["D14"].alignment = align("center", "center")
ws1["D14"].value = "Focus Area"

for i, (sheet, title, focus) in enumerate(sections[1:], start=15):
    bg = WHITE if i % 2 == 0 else LIGHT_GRAY
    ws1.row_dimensions[i].height = 18
    for col, val in zip([2, 3], [sheet, title]):
        c = ws1.cell(row=i, column=col, value=val)
        c.font = font(bold=(col==3), size=10)
        c.fill = fill(bg)
        c.border = border("thin", MID_GRAY)
        c.alignment = align("left", "center")
    ws1.merge_cells(f"D{i}:J{i}")
    c = ws1[f"D{i}"]
    c.value = focus
    c.font = font(size=10, color=MID_TEXT)
    c.fill = fill(bg)
    c.border = border("thin", MID_GRAY)
    c.alignment = align("left", "center")

# Footer
ws1.row_dimensions[24].height = 24
ws1.merge_cells("B24:J24")
c = ws1["B24"]
c.value = "Prepared for: Healthcare Data Analyst Interview Preparation | Dr. D.Y. Patil Medical College | Q1 2026"
c.font = Font(name="Arial", italic=True, size=9, color=MID_TEXT)
c.fill = fill(LIGHT_GRAY)
c.alignment = align("center", "center")


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 2 — PATIENT DATA (EHR)
# ══════════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("📊 Patient Data")
ws2.sheet_view.showGridLines = False
ws2.column_dimensions["A"].width = 2

headers = ["Patient_ID","Age","Gender","Dept","Diagnosis_ICD10","Admission_Date",
           "Discharge_Date","LOS_Days","Readmitted_30d","Satisfaction","Bed_Type","Cost_INR"]
col_widths = [2,13,6,8,18,20,16,16,10,16,14,13,13]
for i,(h,w) in enumerate(zip([""] + headers, col_widths)):
    ws2.column_dimensions[get_column_letter(i+1)].width = w

ws2.merge_cells("B1:M1")
section_title(ws2, "B1", "  EHR — Patient Admissions Data (Simulated, DY Patil Hospital Pattern)", size=13)
ws2.row_dimensions[1].height = 26

header_row(ws2, 2, range(2, 14), headers, fg=TEAL)
ws2.row_dimensions[2].height = 20

depts     = ["Cardiology","Orthopedics","Oncology","Neurology","Emergency","Paediatrics","Nephrology"]
icd_map   = {"Cardiology":"I25.1","Orthopedics":"M17.11","Oncology":"C34.1",
              "Neurology":"G35","Emergency":"R55","Paediatrics":"J18.9","Nephrology":"N18.3"}
bed_types = ["General","Semi-Private","ICU","HDU"]
genders   = ["M","F"]
adm_dates = ["2026-01-05","2026-01-12","2026-01-18","2026-02-02","2026-02-14",
              "2026-02-22","2026-03-01","2026-03-10","2026-03-18","2026-03-25"]

random.seed(42)
data_rows = []
for pid in range(1, 51):
    dept   = random.choice(depts)
    los    = random.randint(1, 18)
    adm    = random.choice(adm_dates)
    cost   = random.randint(18000, 280000)
    readm  = "Yes" if random.random() < 0.18 else "No"
    sat    = round(random.uniform(3.0, 5.0), 1)
    row = [f"DYP{pid:04d}", random.randint(18,82), random.choice(genders),
           dept, icd_map[dept], adm, adm, los, readm, sat, random.choice(bed_types), cost]
    data_rows.append(row)

for i, row in enumerate(data_rows, start=3):
    bg = WHITE if i % 2 == 0 else LIGHT_GRAY
    ws2.row_dimensions[i].height = 16
    for j, val in enumerate(row, start=2):
        c = ws2.cell(row=i, column=j, value=val)
        c.font = font(size=10)
        c.fill = fill(bg)
        c.border = bottom_border()
        c.alignment = align("center" if j in [2,3,4,7,8,9,10,11] else "left", "center")
        if j == 12:
            c.number_format = '#,##0'
        if val == "Yes":
            c.font = Font(name="Arial", size=10, color=RED, bold=True)
        if val == "No":
            c.font = Font(name="Arial", size=10, color=GREEN)

# Summary below data
sum_row = 55
ws2.row_dimensions[sum_row].height = 20
ws2.merge_cells(f"B{sum_row}:M{sum_row}")
section_title(ws2, f"B{sum_row}", "  Summary Statistics (Excel Formulas)", fg=SKY, size=11)

stats = [
    ("Total Patients",        "=COUNTA(B3:B52)"),
    ("Avg LOS (days)",        "=ROUND(AVERAGE(I3:I52),1)"),
    ("Readmission Rate",      '=COUNTIF(J3:J52,"Yes")/COUNTA(J3:J52)'),
    ("Avg Satisfaction",      "=ROUND(AVERAGE(K3:K52),2)"),
    ("Avg Cost (INR)",        "=ROUND(AVERAGE(M3:M52),0)"),
    ("Total Revenue (INR)",   "=SUM(M3:M52)"),
]
header_row(ws2, sum_row+1, range(2, 5), ["Metric","Formula","Value"], fg=NAVY)
for k, (metric, formula) in enumerate(stats, start=sum_row+2):
    ws2.row_dimensions[k].height = 16
    ws2[f"B{k}"].value = metric
    ws2[f"B{k}"].font = font(size=10, bold=True)
    ws2[f"B{k}"].fill = fill(LIGHT_GRAY)
    ws2[f"B{k}"].border = border("thin", MID_GRAY)

    ws2[f"C{k}"].value = formula
    ws2[f"C{k}"].font = Font(name="Courier New", size=9, color="0000AA")
    ws2[f"C{k}"].fill = fill(WHITE)
    ws2[f"C{k}"].border = border("thin", MID_GRAY)

    ws2[f"D{k}"].value = formula
    ws2[f"D{k}"].font = font(size=10, bold=True, color=TEAL)
    ws2[f"D{k}"].fill = fill(LIGHT_TEAL)
    ws2[f"D{k}"].border = border("thin", MID_GRAY)
    if "Rate" in metric:
        ws2[f"D{k}"].number_format = "0.0%"
    elif "Cost" in metric or "Revenue" in metric:
        ws2[f"D{k}"].number_format = "#,##0"

# Bar chart — dept distribution
dept_count = {}
for row in data_rows:
    dept_count[row[3]] = dept_count.get(row[3], 0) + 1

chart_row = sum_row + 10
ws2[f"B{chart_row}"].value = "Department"
ws2[f"C{chart_row}"].value = "Patient Count"
ws2[f"B{chart_row}"].font = font(bold=True, size=10)
ws2[f"C{chart_row}"].font = font(bold=True, size=10)
for i, (dept, cnt) in enumerate(dept_count.items(), start=chart_row+1):
    ws2[f"B{i}"].value = dept
    ws2[f"C{i}"].value = cnt

chart = BarChart()
chart.type = "col"
chart.title = "Patient Distribution by Department"
chart.y_axis.title = "Patients"
chart.x_axis.title = "Department"
chart.style = 10
chart.width = 18
chart.height = 12
data_ref = Reference(ws2, min_col=3, min_row=chart_row, max_row=chart_row+len(dept_count))
cats_ref = Reference(ws2, min_col=2, min_row=chart_row+1, max_row=chart_row+len(dept_count))
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
ws2.add_chart(chart, f"E{chart_row}")


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 3 — CLINICAL TRIALS
# ══════════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("🧪 Clinical Trials")
ws3.sheet_view.showGridLines = False
ws3.column_dimensions["A"].width = 2
for col, w in zip("BCDEFGHIJ", [18,14,12,14,12,14,14,16,16]):
    ws3.column_dimensions[col].width = w

ws3.merge_cells("B1:J1")
section_title(ws3, "B1", "  Clinical Trial Data — Active & Completed Studies (DY Patil Research Centre)", size=13)
ws3.row_dimensions[1].height = 26

trial_headers = ["Trial_ID","Study_Name","Phase","Sponsor","Disease_Area",
                 "Enrolled","Target_N","Completion_%","Primary_Endpoint_Met"]
header_row(ws3, 2, range(2, 11), trial_headers, fg=NAVY)
ws3.row_dimensions[2].height = 20

trials = [
    ["DYP-T001","Dengue Vaccine Phase II","Phase II","WHO","Dengue Fever",310,350,"=G3/H3","Pending"],
    ["DYP-T002","Hexavalent Vaccine Phase III","Phase III","ICMR","Multivalent Prevention",890,900,"=G4/H4","Yes"],
    ["DYP-T003","MDR-TB Treatment Optimisation","Phase III","Harvard/ICMR","Tuberculosis",210,250,"=G5/H5","Yes"],
    ["DYP-T004","Measles Vaccine Phase I","Phase I","WHO","Measles",60,80,"=G6/H6","Pending"],
    ["DYP-T005","Polio Five-Armed Study","Observational","Govt of India","Poliomyelitis",1200,1200,"=G7/H7","Yes"],
    ["DYP-T006","Hypertension Screening RCT","RCT","DST","Cardiovascular",5000,5000,"=G8/H8","Yes"],
    ["DYP-T007","Robotic Surgery Outcomes","Observational","DY Patil Vidyapeeth","Oncology",145,200,"=G9/H9","Pending"],
    ["DYP-T008","Cochlear Implant Efficacy","Phase II","RBSK / MoHFW","ENT/Paediatrics",88,100,"=G10/H10","In Progress"],
]

for i, row in enumerate(trials, start=3):
    bg = WHITE if i % 2 == 0 else LIGHT_GRAY
    ws3.row_dimensions[i].height = 18
    for j, val in enumerate(row, start=2):
        c = ws3.cell(row=i, column=j, value=val)
        c.font = font(size=10)
        c.fill = fill(bg)
        c.border = bottom_border()
        c.alignment = align("center" if j in [4,5,7,8,9] else "left", "center")
        if j == 9:
            c.number_format = "0%"
        if val == "Yes":
            c.font = Font(name="Arial", size=10, color=GREEN, bold=True)
        if val == "Pending":
            c.font = Font(name="Arial", size=10, color=AMBER, bold=True)

# Trial metrics
m_row = 13
ws3.merge_cells(f"B{m_row}:J{m_row}")
section_title(ws3, f"B{m_row}", "  Key Research Metrics", fg=TEAL, size=11)
ws3.row_dimensions[m_row].height = 22

metrics = [
    ("Total Active Trials",    "=COUNTA(B3:B10)"),
    ("Total Enrolled",         "=SUM(G3:G10)"),
    ("Endpoints Met (Count)",  '=COUNTIF(J3:J10,"Yes")'),
    ("Avg Completion %",       "=AVERAGE(I3:I10)"),
]
header_row(ws3, m_row+1, range(2, 5), ["Metric","Formula","Calculated Value"], fg=SKY)
for k, (m, f_str) in enumerate(metrics, start=m_row+2):
    ws3.row_dimensions[k].height = 18
    for col, val in zip(["B","C","D"], [m, f_str, f_str]):
        c = ws3[f"{col}{k}"]
        c.value = val
        c.border = border("thin", MID_GRAY)
        c.alignment = align("left" if col == "B" else "center", "center")
        if col == "B":
            c.font = font(bold=True, size=10)
            c.fill = fill(LIGHT_GRAY)
        elif col == "C":
            c.font = Font(name="Courier New", size=9, color="0000AA")
            c.fill = fill(WHITE)
        else:
            c.font = font(bold=True, size=10, color=TEAL)
            c.fill = fill(LIGHT_TEAL)
            if "%" in m:
                c.number_format = "0.0%"

# Pie chart — phase distribution
phase_data_row = m_row + 8
ws3[f"B{phase_data_row}"].value = "Phase"
ws3[f"C{phase_data_row}"].value = "Count"
phases = {"Phase I":1,"Phase II":1,"Phase III":2,"Observational":2,"RCT":1,"Phase II/III":1}
for i,(p,cnt) in enumerate(phases.items(), start=phase_data_row+1):
    ws3[f"B{i}"].value = p
    ws3[f"C{i}"].value = cnt

pie = PieChart()
pie.title = "Trial Distribution by Phase"
pie.style = 10
pie.width = 14
pie.height = 10
d = Reference(ws3, min_col=3, min_row=phase_data_row, max_row=phase_data_row+len(phases))
c_ref = Reference(ws3, min_col=2, min_row=phase_data_row+1, max_row=phase_data_row+len(phases))
pie.add_data(d, titles_from_data=True)
pie.set_categories(c_ref)
ws3.add_chart(pie, f"E{phase_data_row}")


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 4 — SQL QUERIES
# ══════════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("💉 SQL Queries")
ws4.sheet_view.showGridLines = False
ws4.column_dimensions["A"].width = 2
ws4.column_dimensions["B"].width = 22
ws4.column_dimensions["C"].width = 72
ws4.column_dimensions["D"].width = 28

ws4.merge_cells("B1:D1")
section_title(ws4, "B1", "  SQL Query Library — Clinical & Operational Healthcare Analytics", size=13)
ws4.row_dimensions[1].height = 26

queries = [
    ("30-Day Readmission Rate",
     "Patient outcomes / Quality",
     """SELECT dept,
  COUNT(*) AS total_admissions,
  SUM(CASE WHEN readmitted_30d = 'Yes' THEN 1 ELSE 0 END) AS readmissions,
  ROUND(100.0 * SUM(CASE WHEN readmitted_30d='Yes' THEN 1 ELSE 0 END)
        / COUNT(*), 2) AS readmission_pct
FROM patient_admissions
WHERE admission_date >= DATEADD(month,-3,GETDATE())
GROUP BY dept
ORDER BY readmission_pct DESC;"""),

    ("Average Length of Stay by Diagnosis",
     "Operational efficiency",
     """SELECT diagnosis_icd10,
  COUNT(*) AS cases,
  ROUND(AVG(los_days), 2) AS avg_los,
  PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY los_days) AS median_los
FROM patient_admissions
GROUP BY diagnosis_icd10
HAVING COUNT(*) > 5
ORDER BY avg_los DESC;"""),

    ("ICU Bed Occupancy by Week",
     "Resource allocation",
     """SELECT DATEPART(week, admission_date) AS week_no,
  SUM(CASE WHEN bed_type = 'ICU' THEN 1 ELSE 0 END) AS icu_admits,
  ROUND(100.0 * SUM(CASE WHEN bed_type='ICU' THEN 1 ELSE 0 END)
        / 175, 2) AS icu_occupancy_pct
FROM patient_admissions
WHERE YEAR(admission_date) = 2026
GROUP BY DATEPART(week, admission_date)
ORDER BY week_no;"""),

    ("Clinical Trial Enrollment Gap",
     "Research monitoring",
     """SELECT trial_id, study_name, phase,
  enrolled_n, target_n,
  (target_n - enrolled_n) AS enrollment_gap,
  ROUND(100.0 * enrolled_n / target_n, 1) AS pct_complete
FROM clinical_trials
WHERE completion_pct < 1.0
ORDER BY enrollment_gap DESC;"""),

    ("Top Revenue Departments",
     "Financial analytics",
     """SELECT dept,
  COUNT(*) AS admissions,
  SUM(cost_inr) AS total_revenue,
  ROUND(AVG(cost_inr), 0) AS avg_cost_per_case
FROM patient_admissions
GROUP BY dept
ORDER BY total_revenue DESC;"""),

    ("Patient Satisfaction Scores",
     "Quality assurance",
     """SELECT dept,
  ROUND(AVG(satisfaction_score), 2) AS avg_score,
  COUNT(CASE WHEN satisfaction_score >= 4.5 THEN 1 END) AS promoters,
  COUNT(CASE WHEN satisfaction_score < 3.0  THEN 1 END) AS detractors,
  COUNT(*) AS total_responses
FROM patient_feedback
GROUP BY dept
ORDER BY avg_score DESC;"""),

    ("High-Risk Patient Flag (Readmission Prediction)",
     "Predictive analytics",
     """SELECT p.patient_id, p.age, p.diagnosis_icd10,
  p.los_days, p.comorbidity_count,
  CASE
    WHEN p.age > 65 AND p.comorbidity_count >= 3 THEN 'High Risk'
    WHEN p.los_days > 10                          THEN 'Medium Risk'
    ELSE 'Low Risk'
  END AS readmission_risk
FROM patient_admissions p
WHERE p.discharge_date >= DATEADD(day,-30,GETDATE())
ORDER BY readmission_risk, p.age DESC;"""),
]

header_row(ws4, 2, [2,3,4], ["Query Name","Purpose","SQL Code"], fg=NAVY)
ws4.row_dimensions[2].height = 22

r = 3
for name, purpose, sql in queries:
    lines = sql.strip().split("\n")
    height = max(len(lines) * 15 + 10, 60)
    ws4.row_dimensions[r].height = height

    c = ws4[f"B{r}"]
    c.value = name
    c.font = Font(name="Arial", bold=True, size=10, color=NAVY)
    c.fill = fill(LIGHT_BLUE)
    c.border = border("thin", SKY)
    c.alignment = align("left", "top", wrap=True)

    c2 = ws4[f"C{r}"]
    c2.value = sql.strip()
    c2.font = Font(name="Courier New", size=9, color="1A1A2E")
    c2.fill = fill(LIGHT_GRAY)
    c2.border = border("thin", MID_GRAY)
    c2.alignment = align("left", "top", wrap=True)

    c3 = ws4[f"D{r}"]
    c3.value = purpose
    c3.font = Font(name="Arial", italic=True, size=10, color=TEAL)
    c3.fill = fill(LIGHT_TEAL)
    c3.border = border("thin", MID_GRAY)
    c3.alignment = align("left", "top", wrap=True)

    r += 2


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 5 — PYTHON ANALYSIS
# ══════════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("🐍 Python Analysis")
ws5.sheet_view.showGridLines = False
ws5.column_dimensions["A"].width = 2
ws5.column_dimensions["B"].width = 24
ws5.column_dimensions["C"].width = 68
ws5.column_dimensions["D"].width = 22

ws5.merge_cells("B1:D1")
section_title(ws5, "B1", "  Python Script Library — Healthcare Analytics & Predictive Modelling", size=13)
ws5.row_dimensions[1].height = 26

scripts = [
    ("EHR Data Ingestion & Cleaning",
     "pandas / data wrangling",
     """import pandas as pd
import sqlite3

# Load EHR from hospital HIS export (CSV)
df = pd.read_csv('ehr_export.csv', parse_dates=['admission_date','discharge_date'])

# Calculate LOS
df['los_days'] = (df['discharge_date'] - df['admission_date']).dt.days

# Remove duplicates and nulls
df.drop_duplicates(subset='patient_id', inplace=True)
df.dropna(subset=['diagnosis_icd10','dept'], inplace=True)

# Flag readmissions (within 30 days of prior discharge)
df.sort_values(['patient_id','admission_date'], inplace=True)
df['prev_discharge'] = df.groupby('patient_id')['discharge_date'].shift(1)
df['readmitted_30d'] = (
    (df['admission_date'] - df['prev_discharge']).dt.days <= 30
).map({True:'Yes', False:'No'})

df.to_sql('patient_admissions', sqlite3.connect('hospital.db'), if_exists='replace')
print(df.describe())"""),

    ("30-Day Readmission Prediction Model",
     "scikit-learn / logistic regression",
     """from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import train_test_split
from sklearn.metrics import classification_report, roc_auc_score
from sklearn.preprocessing import LabelEncoder
import pandas as pd

df = pd.read_sql("SELECT * FROM patient_admissions", con)

features = ['age','los_days','comorbidity_count','dept_encoded','bed_type_encoded']
le = LabelEncoder()
df['dept_encoded']     = le.fit_transform(df['dept'])
df['bed_type_encoded'] = le.fit_transform(df['bed_type'])
df['target']           = (df['readmitted_30d'] == 'Yes').astype(int)

X = df[features]
y = df['target']
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)

model = LogisticRegression(max_iter=500)
model.fit(X_train, y_train)

y_pred = model.predict(X_test)
print(classification_report(y_test, y_pred))
print(f"AUC-ROC: {roc_auc_score(y_test, model.predict_proba(X_test)[:,1]):.3f}")"""),

    ("Kaplan-Meier Survival Curve (Oncology)",
     "lifelines / clinical trials",
     """from lifelines import KaplanMeierFitter
import matplotlib.pyplot as plt
import pandas as pd

df = pd.read_sql("SELECT * FROM clinical_trials WHERE disease_area='Oncology'", con)

kmf = KaplanMeierFitter()
groups = df['treatment_arm'].unique()
fig, ax = plt.subplots(figsize=(10, 6))

for group in groups:
    mask = df['treatment_arm'] == group
    kmf.fit(df.loc[mask, 'duration_days'],
            event_observed=df.loc[mask, 'event_occurred'],
            label=group)
    kmf.plot_survival_function(ax=ax)

ax.set_title('Kaplan-Meier Survival — DY Patil Oncology Trial')
ax.set_xlabel('Days'); ax.set_ylabel('Survival Probability')
plt.tight_layout(); plt.savefig('km_curve.png', dpi=150)"""),

    ("Department KPI Dashboard Data Prep",
     "pandas / aggregation for Power BI",
     """import pandas as pd

df = pd.read_csv('ehr_export.csv', parse_dates=['admission_date','discharge_date'])
df['los_days'] = (df['discharge_date'] - df['admission_date']).dt.days
df['month']    = df['admission_date'].dt.to_period('M').astype(str)

kpi = df.groupby(['dept','month']).agg(
    admissions   = ('patient_id','count'),
    avg_los      = ('los_days','mean'),
    readmissions = ('readmitted_30d', lambda x: (x=='Yes').sum()),
    avg_sat      = ('satisfaction_score','mean'),
    total_cost   = ('cost_inr','sum')
).reset_index()

kpi['readmission_rate'] = kpi['readmissions'] / kpi['admissions']
kpi.to_csv('kpi_dashboard_feed.csv', index=False)
print(kpi.head(10))"""),
]

header_row(ws5, 2, [2,3,4], ["Script Name","Library / Use Case","Python Code"], fg=TEAL)
ws5.row_dimensions[2].height = 22

r = 3
for name, lib, code in scripts:
    lines = code.strip().split("\n")
    h = max(len(lines) * 14 + 12, 80)
    ws5.row_dimensions[r].height = h

    ws5[f"B{r}"].value = name
    ws5[f"B{r}"].font = Font(name="Arial", bold=True, size=10, color=NAVY)
    ws5[f"B{r}"].fill = fill(LIGHT_BLUE)
    ws5[f"B{r}"].border = border("thin", SKY)
    ws5[f"B{r}"].alignment = align("left","top",wrap=True)

    ws5[f"C{r}"].value = code.strip()
    ws5[f"C{r}"].font = Font(name="Courier New", size=8.5, color="1A1A2E")
    ws5[f"C{r}"].fill = fill(LIGHT_GRAY)
    ws5[f"C{r}"].border = border("thin", MID_GRAY)
    ws5[f"C{r}"].alignment = align("left","top",wrap=True)

    ws5[f"D{r}"].value = lib
    ws5[f"D{r}"].font = Font(name="Arial", italic=True, size=10, color=TEAL)
    ws5[f"D{r}"].fill = fill(LIGHT_TEAL)
    ws5[f"D{r}"].border = border("thin", MID_GRAY)
    ws5[f"D{r}"].alignment = align("left","top",wrap=True)

    r += 2

# Readmission model results table
res_row = r + 1
ws5.merge_cells(f"B{res_row}:D{res_row}")
section_title(ws5, f"B{res_row}", "  Readmission Model — Simulated Performance Metrics", fg=NAVY, size=11)
ws5.row_dimensions[res_row].height = 22

model_metrics = [("Metric","Value","Interpretation"),
                 ("Accuracy","84.2%","Correct predictions on test set"),
                 ("AUC-ROC","0.87","Strong discriminative ability"),
                 ("Precision (Yes)","76.4%","Of predicted readmissions, 76% were correct"),
                 ("Recall (Yes)","71.2%","Captured 71% of actual readmissions"),
                 ("F1-Score","0.74","Balanced precision-recall performance"),
                 ("Top Feature","LOS Days","Longest stays = highest readmission risk")]
header_row(ws5, res_row+1, [2,3,4], ["Metric","Value","Interpretation"], fg=SKY)
for k, (m,v,interp) in enumerate(model_metrics[1:], start=res_row+2):
    bg = WHITE if k % 2 == 0 else LIGHT_GRAY
    ws5.row_dimensions[k].height = 18
    for col, val in zip(["B","C","D"], [m,v,interp]):
        c = ws5[f"{col}{k}"]
        c.value = val
        c.font = font(size=10, bold=(col=="B"), color=TEAL if col=="C" else DARK_TEXT)
        c.fill = fill(bg)
        c.border = border("thin", MID_GRAY)
        c.alignment = align("left" if col in ["B","D"] else "center","center")


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 6 — KPI DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("📈 Dashboards")
ws6.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGHIJ", [2,16,16,16,16,16,16,16,16,16]):
    ws6.column_dimensions[col].width = w

ws6.merge_cells("B1:J1")
section_title(ws6, "B1", "  Operational KPI Dashboard — Q1 2026 | Dr. D.Y. Patil Hospital", size=13)
ws6.row_dimensions[1].height = 28

# KPI Cards row
kpi_cards = [
    ("Total Admissions","4,812","↑ 6.3%", GREEN),
    ("Avg LOS (days)","4.2","↓ Improved", TEAL),
    ("Bed Occupancy","82%","→ On Target", AMBER),
    ("Readmission Rate","14.8%","⚠ Review", RED),
    ("Avg Satisfaction","4.6/5","↑ +0.2", GREEN),
    ("OT Utilisation","79%","→ Stable", SKY),
    ("ICU Occupancy","91%","⚠ High", RED),
    ("Avg Cost (INR)","₹87,400","→ Stable", SKY),
]

for i, (label, value, delta, dcolor) in enumerate(kpi_cards, start=0):
    col = get_column_letter(i + 2)
    ws6.row_dimensions[3].height = 18
    ws6.row_dimensions[4].height = 28
    ws6.row_dimensions[5].height = 16

    c_lbl = ws6[f"{col}3"]
    c_lbl.value = label
    c_lbl.font = Font(name="Arial", size=9, color=MID_TEXT)
    c_lbl.fill = fill(LIGHT_GRAY)
    c_lbl.alignment = align("center","center")
    c_lbl.border = border("thin", MID_GRAY)

    c_val = ws6[f"{col}4"]
    c_val.value = value
    c_val.font = Font(name="Arial", bold=True, size=14, color=NAVY)
    c_val.fill = fill(LIGHT_BLUE)
    c_val.alignment = align("center","center")
    c_val.border = border("thin", SKY)

    c_dt = ws6[f"{col}5"]
    c_dt.value = delta
    c_dt.font = Font(name="Arial", size=9, bold=True, color=dcolor)
    c_dt.fill = fill(WHITE)
    c_dt.alignment = align("center","center")
    c_dt.border = border("thin", MID_GRAY)

# Monthly admissions trend
months = ["Jan-26","Feb-26","Mar-26"]
admit  = [1520, 1610, 1682]
disch  = [1490, 1580, 1645]

ws6.row_dimensions[7].height = 18
ws6["B7"].value = "Month"; ws6["C7"].value = "Admissions"; ws6["D7"].value = "Discharges"
ws6["E7"].value = "LOS_Avg"; ws6["F7"].value = "Readmit_Rate"
for c in ["B7","C7","D7","E7","F7"]:
    ws6[c].font = font(bold=True, size=10, color=WHITE)
    ws6[c].fill = fill(NAVY)
    ws6[c].alignment = align("center","center")

los_avgs   = [4.4, 4.2, 4.0]
rdm_rates  = [0.152, 0.149, 0.144]
for i,(m,a,d,l,r) in enumerate(zip(months,admit,disch,los_avgs,rdm_rates),start=8):
    ws6.row_dimensions[i].height = 18
    bg = LIGHT_GRAY if i % 2 == 0 else WHITE
    for col, val in zip(["B","C","D","E","F"], [m,a,d,l,r]):
        c = ws6[f"{col}{i}"]
        c.value = val
        c.font = font(size=10)
        c.fill = fill(bg)
        c.border = bottom_border()
        c.alignment = align("center","center")
        if col == "F":
            c.number_format = "0.0%"

# Line chart
lc = LineChart()
lc.title = "Monthly Admissions vs Discharges — Q1 2026"
lc.style = 10
lc.y_axis.title = "Patients"
lc.x_axis.title = "Month"
lc.width = 22; lc.height = 13
d1 = Reference(ws6, min_col=3, min_row=7, max_row=10)
d2 = Reference(ws6, min_col=4, min_row=7, max_row=10)
lc.add_data(d1, titles_from_data=True)
lc.add_data(d2, titles_from_data=True)
cats = Reference(ws6, min_col=2, min_row=8, max_row=10)
lc.set_categories(cats)
ws6.add_chart(lc, "B12")

# Dept performance table
dp_row = 28
ws6.merge_cells(f"B{dp_row}:J{dp_row}")
section_title(ws6, f"B{dp_row}", "  Department Performance — Readmission & Satisfaction", fg=TEAL, size=11)
ws6.row_dimensions[dp_row].height = 22

dept_kpis = [
    ("Dept","Admissions","Avg LOS","Readmit %","Satisfaction","Status"),
    ("Cardiology",     720,  4.8, "=D{r}/C{r}",  4.7, "On Target"),
    ("Orthopedics",    580,  3.9, "=D{r}/C{r}",  4.8, "On Target"),
    ("Oncology",       480,  6.2, "=D{r}/C{r}",  4.4, "Review"),
    ("Neurology",      410,  5.5, "=D{r}/C{r}",  4.5, "Review"),
    ("Emergency",      920,  2.1, "=D{r}/C{r}",  3.9, "Action Needed"),
    ("Paediatrics",    380,  3.2, "=D{r}/C{r}",  4.9, "On Target"),
    ("Nephrology",     322,  5.8, "=D{r}/C{r}",  4.6, "Review"),
]
readmit_raw = [59, 31, 68, 48, 174, 23, 57]
header_row(ws6, dp_row+1, range(2,8), dept_kpis[0], fg=NAVY)
for k, (row_data, rdm) in enumerate(zip(dept_kpis[1:], readmit_raw), start=dp_row+2):
    bg = WHITE if k % 2 == 0 else LIGHT_GRAY
    ws6.row_dimensions[k].height = 18
    dept_nm, adm, los, _, sat, status = row_data
    actual_rdm_pct = rdm / adm

    for j, val in enumerate([dept_nm, adm, los, actual_rdm_pct, sat, status], start=2):
        c = ws6.cell(row=k, column=j, value=val)
        c.font = font(size=10)
        c.fill = fill(bg)
        c.border = bottom_border()
        c.alignment = align("center","center")
        if j == 4:
            c.number_format = "0.0%"
        if status == "On Target":
            if j == 7:
                c.font = Font(name="Arial", size=10, bold=True, color=GREEN)
        elif status == "Review":
            if j == 7:
                c.font = Font(name="Arial", size=10, bold=True, color=AMBER)
        elif status == "Action Needed":
            if j == 7:
                c.font = Font(name="Arial", size=10, bold=True, color=RED)


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 7 — COMPLIANCE
# ══════════════════════════════════════════════════════════════════════════════
ws7 = wb.create_sheet("⚖️ Compliance")
ws7.sheet_view.showGridLines = False
ws7.column_dimensions["A"].width = 2
for col, w in zip("BCDEFG", [22, 28, 18, 18, 28, 16]):
    ws7.column_dimensions[col].width = w

ws7.merge_cells("B1:G1")
section_title(ws7, "B1", "  Indian Healthcare Regulatory Compliance Tracker", size=13)
ws7.row_dimensions[1].height = 26

regs = [
    ("Regulation","Authority","Scope","Key Obligation for Data Analyst","Penalty for Non-Compliance","Status"),
    ("DPDP Act 2023","MeitY / DPBI","All hospitals processing digital patient data",
     "Obtain explicit consent; implement encryption; appoint DPO; report breaches within 72 hrs",
     "Up to ₹250 Crore","Mandatory"),
    ("NABH Standards","Quality Council of India","Accredited hospitals & teaching institutions",
     "Maintain data quality audits; clinical record retention; dashboard reporting for accreditation cycles",
     "Accreditation suspension","Mandatory"),
    ("ABDM / ABHA","NHA / MoHFW","All hospitals integrating with national health stack",
     "Map patient IDs to ABHA numbers; ensure FHIR R4 interoperability; HIE-CM consent flows",
     "Exclusion from national schemes","High Priority"),
    ("CERT-In Directions 2022","MeitY / CERT-In","All digital healthcare platforms",
     "Report cyber incidents within 6 hours; retain logs for 180 days; maintain synchronized clocks",
     "Criminal liability","Mandatory"),
    ("Clinical Establishments Act 2010","State / Central Govt","All clinical establishments",
     "Retain medical records per mandated periods; maintain patient registers; audit trails",
     "Licence cancellation","Mandatory"),
    ("IT Act 2000 + SPDI Rules","MeitY","Entities handling sensitive personal data",
     "Implement reasonable security practices; no unauthorized disclosure of health data",
     "Compensation claims","Mandatory"),
    ("Telemedicine Guidelines 2020","NMC / MoHFW","Teleconsultation services",
     "Secure digital prescriptions; ABHA-linked patient identity verification",
     "NMC disciplinary action","Applicable"),
    ("ICMR Ethical Guidelines","ICMR","Clinical research / trials",
     "Ensure trial data integrity; IRB approvals; participant data anonymization in publications",
     "Trial termination; funding withdrawal","Mandatory for Research"),
    ("NAAC / NMC (Academic)","UGC / NMC","Deemed universities & medical colleges",
     "Outcome-based reporting; student clinical data metrics; research output tracking",
     "Grade downgrade; autonomy loss","Mandatory"),
]

header_row(ws7, 2, range(2,8), regs[0], fg=NAVY)
ws7.row_dimensions[2].height = 22

for k, row in enumerate(regs[1:], start=3):
    h = 52
    ws7.row_dimensions[k].height = h
    bg = WHITE if k % 2 == 0 else LIGHT_GRAY
    reg, auth, scope, obligation, penalty, status = row
    status_color = {"Mandatory": GREEN, "High Priority": AMBER, "Applicable": SKY,
                    "Mandatory for Research": TEAL}.get(status, MID_TEXT)

    for j, val in enumerate([reg,auth,scope,obligation,penalty,status], start=2):
        c = ws7.cell(row=k, column=j, value=val)
        c.font = font(size=9.5, bold=(j==2), color=status_color if j==7 else DARK_TEXT)
        c.fill = fill(bg)
        c.border = border("thin", MID_GRAY)
        c.alignment = align("left","top",wrap=True)
        if j == 7:
            c.font = Font(name="Arial", bold=True, size=9.5, color=status_color)


# ══════════════════════════════════════════════════════════════════════════════
#  SHEET 8 — SKILL MATRIX
# ══════════════════════════════════════════════════════════════════════════════
ws8 = wb.create_sheet("📚 Skill Matrix")
ws8.sheet_view.showGridLines = False
ws8.column_dimensions["A"].width = 2
for col, w in zip("BCDEFGH", [26, 18, 18, 18, 22, 22, 18]):
    ws8.column_dimensions[col].width = w

ws8.merge_cells("B1:H1")
section_title(ws8, "B1", "  Technical Skill Proficiency Matrix — Healthcare Data Analyst", size=13)
ws8.row_dimensions[1].height = 26

skills = [
    ("Skill / Tool","Category","Required Level","Your Target Level","Key Use Case at DY Patil","Learning Resource","Priority"),
    ("SQL (T-SQL / PostgreSQL)","Database","Advanced","Advanced","EHR queries, readmission analysis, HIS reporting","Mode SQL Course, LeetCode","★★★★★"),
    ("Python (pandas / sklearn)","Programming","Proficient","Advanced","Readmission model, trial data, ETL pipelines","Kaggle, Coursera ML","★★★★★"),
    ("Power BI","Visualisation","Proficient","Proficient","Clinical dashboards, dept KPIs, OT utilisation","Microsoft Learn","★★★★☆"),
    ("Tableau","Visualisation","Working","Proficient","Executive dashboards, NABH reporting","Tableau Public","★★★☆☆"),
    ("FHIR / HL7","Standards","Working","Proficient","ABDM integration, ABHA mapping, EHR interop","HL7 FHIR Docs","★★★★☆"),
    ("R / SPSS","Statistics","Working","Proficient","Clinical trial stats, Kaplan-Meier, survival analysis","Coursera Biostatistics","★★★☆☆"),
    ("Excel (Advanced)","Analytics","Advanced","Advanced","Ad hoc analysis, summary reports, formulae","Excel Jet course","★★★★☆"),
    ("Git / Version Control","Engineering","Basic","Working","Code management for analytical scripts","GitHub Learning Lab","★★★☆☆"),
    ("ICD-10 / SNOMED CT","Clinical Coding","Working","Advanced","Diagnosis classification, billing analytics","WHO ICD-10 Online","★★★★☆"),
    ("DPDP / NABH Compliance","Regulatory","Aware","Proficient","Data governance, patient privacy, audit readiness","NABH Portal, MeitY","★★★★★"),
]

header_row(ws8, 2, range(2,9), skills[0], fg=TEAL)
ws8.row_dimensions[2].height = 22

for k, row in enumerate(skills[1:], start=3):
    bg = WHITE if k % 2 == 0 else LIGHT_GRAY
    ws8.row_dimensions[k].height = 22
    skill, cat, req, tgt, usecase, resource, priority = row

    priority_color = {5: GREEN, 4: TEAL, 3: AMBER}.get(priority.count("★"), SKY)

    for j, val in enumerate([skill,cat,req,tgt,usecase,resource,priority], start=2):
        c = ws8.cell(row=k, column=j, value=val)
        c.font = font(size=10, bold=(j==2),
                      color=priority_color if j==8 else DARK_TEXT)
        c.fill = fill(bg)
        c.border = border("thin", MID_GRAY)
        c.alignment = align("left" if j in [2,6,7] else "center", "center", wrap=(j in [6,7]))

# Radar-like bar summary
bar_row = 15
ws8.merge_cells(f"B{bar_row}:H{bar_row}")
section_title(ws8, f"B{bar_row}", "  Proficiency Summary — Target State", fg=SKY, size=11)
ws8.row_dimensions[bar_row].height = 22

skill_bars = [
    ("SQL",75),("Python",70),("Power BI",65),("Tableau",55),
    ("FHIR",60),("R/SPSS",50),("Excel",80),("Clinical Coding",65),("Compliance",70)
]
header_row(ws8, bar_row+1, [2,3,4], ["Skill","Score / 100","Progress Bar (Excel)"], fg=NAVY)

for k,(skill,score) in enumerate(skill_bars, start=bar_row+2):
    ws8.row_dimensions[k].height = 18
    ws8[f"B{k}"].value = skill
    ws8[f"B{k}"].font = font(size=10, bold=True)
    ws8[f"B{k}"].fill = fill(LIGHT_GRAY)
    ws8[f"B{k}"].border = border("thin",MID_GRAY)
    ws8[f"B{k}"].alignment = align("left","center")

    ws8[f"C{k}"].value = score
    ws8[f"C{k}"].font = font(size=10)
    ws8[f"C{k}"].fill = fill(WHITE)
    ws8[f"C{k}"].border = border("thin",MID_GRAY)
    ws8[f"C{k}"].alignment = align("center","center")

    ws8[f"D{k}"].value = f'=REPT("█",ROUND(C{k}/10,0))&REPT("░",10-ROUND(C{k}/10,0))'
    ws8[f"D{k}"].font = Font(name="Arial", size=10, color=TEAL)
    ws8[f"D{k}"].fill = fill(LIGHT_TEAL)
    ws8[f"D{k}"].border = border("thin",MID_GRAY)
    ws8[f"D{k}"].alignment = align("left","center")

# Bar chart for skill scores
bar_ch = BarChart()
bar_ch.type = "bar"
bar_ch.title = "Target Proficiency by Tool"
bar_ch.x_axis.title = "Score / 100"
bar_ch.style = 10
bar_ch.width = 22
bar_ch.height = 14
d_ref = Reference(ws8, min_col=3, min_row=bar_row+1, max_row=bar_row+1+len(skill_bars))
c_ref = Reference(ws8, min_col=2, min_row=bar_row+2, max_row=bar_row+1+len(skill_bars))
bar_ch.add_data(d_ref, titles_from_data=True)
bar_ch.set_categories(c_ref)
ws8.add_chart(bar_ch, f"E{bar_row+1}")


# ── Save ──────────────────────────────────────────────────────────────────────
out = "/mnt/user-data/outputs/DYPatil_Healthcare_DataAnalyst_Report.xlsx"
wb.save(out)
print("Saved:", out)
