import sys, json
sys.path.insert(0, r"C:\Users\17839\.cache\codex-runtimes\codex-primary-runtime\dependencies\python")

# Load texts
exec(open(r"B:\Github_File\vocab-estimator-main\report_texts.py", encoding="utf-8").read())
T = TEXTS

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

doc = Document()
for s in doc.sections:
    s.top_margin = Cm(2.54)
    s.bottom_margin = Cm(2.54)
    s.left_margin = Cm(3.17)
    s.right_margin = Cm(3.17)
st = doc.styles["Normal"]
st.font.name = "SimSun"
st.font.size = Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
st.paragraph_format.line_spacing = 1.5

def sc(cell, color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>'))

def sf(run, name="SimSun", size=12, bold=False):
    run.font.name = name
    run.font.bold = bold
    run.element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)

def ap(text, name="SimSun", size=12, bold=False, align=None, before=0, after=0, ls=1.5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, name, size, bold)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = ls
    return p

def hd(text, level=1):
    sz = 14 if level == 1 else 12
    return ap(text, "SimHei", sz, True, before=12, after=6)

def bl(text, ic=1.0):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, "SimSun", 12)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Cm(ic)
    return p

output_path = r"B:\Github_File\vocab-estimator-main\课程设计报告_英语词汇量估算工具.docx"

# ===== COVER =====
for _ in range(4): ap("")
ap(T["title"], "SimHei", 26, True, WD_ALIGN_PARAGRAPH.CENTER)
ap("")
ap(T["subtitle"], "SimHei", 22, True, WD_ALIGN_PARAGRAPH.CENTER)
for _ in range(3): ap("")

cover_data = [
    (T["project"], T["project_val"]),
    (T["college"], T["college_val"]),
    (T["major"], T["major_val"]),
    (T["members"], T["a"]),
    ("                ", T["b"]),
    ("                ", T["c"]),
]
for label, value in cover_data:
    p = doc.add_paragraph()
    r1 = p.add_run(label)
    sf(r1, "SimSun", 14, True)
    r2 = p.add_run(value)
    sf(r2, "SimSun", 14)
    p.paragraph_format.line_spacing = 1.8
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_page_break()
print("Cover done")

# ===== MEMBER TABLE =====
ap(T["completion"], "SimHei", 16, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 6)

table = doc.add_table(rows=4, cols=5)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"

headers = [T["sid"], T["name"], T["role"], T["task"], T["pct"]]
data = [
    ["2023001", "a", T["role"] + "长", T["a_task"], "40%"],
    ["2023002", "b", T["b"][0].replace("（", "（") + "组员", T["b_task"], "35%"],
    ["2023003", "c", T["c"][0].replace("（", "（") + "组员", T["c_task"], "25%"],
]

# Fix: use proper strings
data = [
    ["2023001", "a", "组长", T["a_task"], "40%"],
    ["2023002", "b", "组员", T["b_task"], "35%"],
    ["2023003", "c", "组员", T["c_task"], "25%"],
]

for j, h in enumerate(headers):
    cell = table.rows[0].cells[j]
    cell.text = ""
    p = cell.paragraphs[0]
    r = p.add_run(h)
    sf(r, "SimHei", 11, True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sc(cell, "D9E2F3")

for i, row_data in enumerate(data):
    for j, val in enumerate(row_data):
        cell = table.rows[i+1].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        r = p.add_run(val)
        sf(r, "SimSun", 11)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

ap("")

def info_line(label, value):
    p = doc.add_paragraph()
    r1 = p.add_run(label)
    sf(r1, "SimSun", 12, True)
    r2 = p.add_run(value)
    sf(r2, "SimSun", 12)
    p.paragraph_format.line_spacing = 1.5

info_line(T["basic_func"], T["basic_func_val"])
info_line(T["extra_func"], T["extra_func_val"])
info_line(T["highlight"], T["highlight_val"])
info_line(T["defect"], T["defect_val"])

# ===== SECTION 1 =====
doc.add_page_break()
hd(T["s1_title"])
ap(T["s1_p1"])
ap(T["s1_p2"])

# ===== SECTION 2 =====
hd(T["s2_title"])
ap(T["s2_design_topic"], "SimSun", 12, True)

hd(T["s2_sub1"], 2)
ap(T["s2_p1"])
for f in T["s2_funcs"]:
    bl(f, 0.8)

hd(T["s2_sub2"], 2)
ap(T["s2_p2"])

hd(T["s2_sub3"], 2)
for s in T["s2_subs"]:
    bl(s, 0.8)

# ===== SECTION 3 =====
hd(T["s3_title"])
hd(T["s3_sub1"], 2)
ap(T["s3_hw"])
hd(T["s3_sub2"], 2)

env_data = [
    ("类别", "要求"),
    ("操作系统", "Windows 10/11 或 Linux (Ubuntu 20.04+)"),
    ("后端运行环境", "JDK 17+, Maven 3.8+"),
    ("前端运行环境", "Node.js 18+, npm 9+"),
    ("数据库", "MySQL 8.0+"),
    ("开发工具", "IntelliJ IDEA / VS Code"),
    ("测试工具", "Playwright (Chrome自动化)"),
]
env_table = doc.add_table(rows=7, cols=2)
env_table.style = "Table Grid"
env_table.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (c1, c2) in enumerate(env_data):
    env_table.rows[i].cells[0].text = c1
    env_table.rows[i].cells[1].text = c2
    for j in range(2):
        p = env_table.rows[i].cells[j].paragraphs[0]
        r = p.add_run(env_data[i][j])
        sf(r, "SimHei" if i == 0 else "SimSun", 11, i == 0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if i == 0:
        for j in range(2):
            sc(env_table.rows[i].cells[j], "D9E2F3")

# ===== SECTION 4 =====
doc.add_page_break()
hd(T["s4_title"])
hd(T["s4_sub1"], 2)
for m in T["s4_modules"]:
    bl("● " + m, 0.5)

hd(T["s4_sub2"], 2)
ap(T["s4_db_intro"])

db_table = doc.add_table(rows=6, cols=4)
db_table.style = "Table Grid"
db_table.alignment = WD_TABLE_ALIGNMENT.CENTER
for j, h in enumerate(T["s4_db_headers"]):
    db_table.rows[0].cells[j].text = h
    sc(db_table.rows[0].cells[j], "D9E2F3")
    p = db_table.rows[0].cells[j].paragraphs[0]
    r = p.add_run(h)
    sf(r, "SimHei", 11, True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
for i, d in enumerate(T["s4_db_data"]):
    for j, val in enumerate(d):
        db_table.rows[i+1].cells[j].text = val
        p = db_table.rows[i+1].cells[j].paragraphs[0]
        r = p.add_run(val)
        sf(r, "SimSun", 11)

hd(T["s4_sub3"], 2)
hd(T["s4_algo1_title"], 2)
ap(T["s4_algo1_intro"])
ap(T["s4_algo1_label"], "SimSun", 12, True)
for pt in T["s4_algo1_points"]:
    bl(pt, 1.0)

hd(T["s4_algo2_title"], 2)
ap(T["s4_algo2_intro"])
ap(T["s4_algo2_label"], "SimSun", 12, True)
for pt in T["s4_algo2_points"]:
    bl(pt, 1.0)

hd(T["s4_sub4"], 2)
ap(T["s4_val_intro"])
hd(T["s4_val_sub1"], 2)
ap(T["s4_val_p1"])
for vp in T["s4_val_points"]:
    bl(vp, 1.0)
hd(T["s4_val_sub2"], 2)
ap(T["s4_val_p2"])

hd(T["s4_sub5"], 2)
ap(T["s4_corpus_intro"])
for cp in T["s4_corpus_points"]:
    bl(cp, 1.0)
ap(T["s4_corpus_p1"])
ap(T["s4_corpus_p2"])

# ===== SECTION 5 =====
doc.add_page_break()
hd(T["s5_title"])
hd(T["s5_sub1"], 2)
ap(T["s5_p1"])
hd(T["s5_sub2"], 2)
ap(T["s5_p2"])
hd(T["s5_sub3"], 2)
ap(T["s5_p3"])
for bp in T["s5_batch_points"]:
    bl(bp, 1.0)
ap(T["s5_p3b"])
hd(T["s5_sub4"], 2)
ap(T["s5_p4"])
hd(T["s5_sub5"], 2)
ap(T["s5_p5"])

# ===== SECTION 6 =====
hd(T["s6_title"])
hd(T["s6_sub1"], 2)
ap(T["s6_p1"])
for tp in T["s6_team_points"]:
    bl(tp, 1.0)

hd(T["s6_sub2"], 2)
hd(T["s6_a_title"], 2)
ap(T["s6_a"])
hd(T["s6_b_title"], 2)
ap(T["s6_b"])
hd(T["s6_c_title"], 2)
ap(T["s6_c"])

hd(T["s6_sub3"], 2)
ap(T["s6_summary"])

doc.save(output_path)
print("Final report saved to: " + output_path)
