from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_TAB_ALIGNMENT

OUT = r"C:\Users\Uncle-Lin\Documents\ChatGPT\week33\澳洲职业教育教师转型规划报告_2026-08-12.docx"

NAVY = "17324D"
BLUE = "2E74B5"
TEAL = "2D6F73"
GOLD = "B38728"
LIGHT = "F2F4F7"
PALE_BLUE = "E8EEF5"
PALE_TEAL = "EAF4F3"
PALE_GOLD = "FFF6DD"
RED = "9B1C1C"
GRAY = "667085"
WHITE = "FFFFFF"
BLACK = "111827"


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar')
        tcPr.append(tcMar)
    for m, v in [('top', top), ('start', start), ('bottom', bottom), ('end', end)]:
        node = tcMar.find(qn(f'w:{m}'))
        if node is None:
            node = OxmlElement(f'w:{m}')
            tcMar.append(node)
        node.set(qn('w:w'), str(v))
        node.set(qn('w:type'), 'dxa')


def set_table_geometry(table, widths_dxa, indent=120):
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(sum(widths_dxa)))
    tblW.set(qn('w:type'), 'dxa')
    tblInd = tblPr.find(qn('w:tblInd'))
    if tblInd is None:
        tblInd = OxmlElement('w:tblInd')
        tblPr.append(tblInd)
    tblInd.set(qn('w:w'), str(indent))
    tblInd.set(qn('w:type'), 'dxa')
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for w in widths_dxa:
        col = OxmlElement('w:gridCol')
        col.set(qn('w:w'), str(w))
        grid.append(col)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW')
                tcPr.append(tcW)
            tcW.set(qn('w:w'), str(widths_dxa[i]))
            tcW.set(qn('w:type'), 'dxa')
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_run_font(run, size=None, bold=None, color=BLACK, name='Microsoft YaHei'):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn('w:ascii'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:hAnsi'), name)
    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)
    cant = OxmlElement('w:cantSplit')
    trPr.append(cant)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cant = OxmlElement('w:cantSplit')
    trPr.append(cant)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run('第 ')
    set_run_font(run, 9, color=GRAY)
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = ' PAGE '
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run._r.extend([fldChar1, instrText, fldChar2])
    run2 = paragraph.add_run(' 页')
    set_run_font(run2, 9, color=GRAY)


def add_hyperlink(paragraph, text, url, color='0563C1'):
    part = paragraph.part
    r_id = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    c = OxmlElement('w:color'); c.set(qn('w:val'), color); rPr.append(c)
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rPr.append(u)
    rFonts = OxmlElement('w:rFonts'); rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei'); rFonts.set(qn('w:ascii'), 'Microsoft YaHei'); rFonts.set(qn('w:hAnsi'), 'Microsoft YaHei'); rPr.append(rFonts)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '19'); rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement('w:t'); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_para(doc, text='', bold_lead=None, style=None, after=6, before=0, align=None, color=BLACK, size=10.5):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.15
    if align is not None:
        p.alignment = align
    if bold_lead and text.startswith(bold_lead):
        r1 = p.add_run(bold_lead)
        set_run_font(r1, size, True, color)
        r2 = p.add_run(text[len(bold_lead):])
        set_run_font(r2, size, False, color)
    else:
        r = p.add_run(text)
        set_run_font(r, size, False, color)
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Inches(0.5 + level * 0.25)
    p.paragraph_format.first_line_indent = Inches(-0.25)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    set_run_font(p.add_run(text), 10.5)
    return p


def add_number(doc, text):
    p = doc.add_paragraph(style='List Number')
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.25)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    set_run_font(p.add_run(text), 10.5)
    return p


def add_callout(doc, label, text, fill=PALE_BLUE, accent=BLUE):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(t, [9360])
    set_cell_shading(t.cell(0, 0), fill)
    c = t.cell(0, 0)
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    set_run_font(p.add_run(label + '  '), 10.5, True, accent)
    set_run_font(p.add_run(text), 10.5, False, BLACK)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.keep_with_next = True
    return p


def add_table(doc, headers, rows, widths, font_size=9.2):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(t, widths)
    set_repeat_table_header(t.rows[0])
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        set_cell_shading(cell, PALE_BLUE)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        set_run_font(p.add_run(h), font_size, True, NAVY)
    for ridx, row in enumerate(rows):
        cells = t.add_row().cells
        prevent_row_split(t.rows[-1])
        for i, value in enumerate(row):
            if ridx % 2 == 1:
                set_cell_shading(cells[i], 'FAFBFC')
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            if i == 0 and len(value) < 16:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run_font(p.add_run(value), font_size, False, BLACK)
    set_table_geometry(t, widths)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(1)
sec.header_distance = sec.footer_distance = Inches(0.492)

styles = doc.styles
normal = styles['Normal']
normal.font.name = 'Microsoft YaHei'
normal._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(BLACK)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.15

for name, size, color, before, after in [
    ('Title', 28, NAVY, 0, 8), ('Subtitle', 13, GRAY, 0, 8),
    ('Heading 1', 16, BLUE, 16, 8), ('Heading 2', 13, BLUE, 12, 6), ('Heading 3', 11.5, TEAL, 8, 4)
]:
    st = styles[name]
    st.font.name = 'Microsoft YaHei'
    st._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    st.font.size = Pt(size)
    st.font.bold = name != 'Subtitle'
    st.font.color.rgb = RGBColor.from_string(color)
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)

for lname in ['List Bullet', 'List Number']:
    st = styles[lname]
    st.font.name = 'Microsoft YaHei'
    st._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    st.font.size = Pt(10.5)

# Running furniture
hp = sec.header.paragraphs[0]
hp.text = ''
hp.paragraph_format.space_after = Pt(0)
set_run_font(hp.add_run('AUSTRALIA VET CAREER BRIEF  |  2026'), 8.5, True, GRAY)
fp = sec.footer.paragraphs[0]
add_page_number(fp)

# Cover
add_para(doc, '职业转型研究报告', size=11, color=GOLD, align=WD_ALIGN_PARAGRAPH.CENTER, after=18)
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_before = Pt(92)
title.paragraph_format.space_after = Pt(8)
set_run_font(title.add_run('从汽车功能安全到澳洲职业教育'), 27, True, NAVY)
sub = doc.add_paragraph(style='Subtitle')
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_run_font(sub.add_run('面向物理学博士的岗位选择、准入路径与12个月行动计划'), 14, False, TEAL)

doc.add_paragraph().paragraph_format.space_after = Pt(40)
add_callout(doc, '核心判断', '你具备高水平理工科训练与汽车安全关键行业经验，但目前缺少澳洲VET教学资质、可直接映射的本地职业资格，以及澳洲工作权。最佳策略不是从传统汽修技工课切入，而是优先争取工业功能安全培训/教学型物理岗位，同时完成TAE40122，再转入非技工类工程与科学职业教育。', PALE_TEAL, TEAL)

meta = doc.add_table(rows=4, cols=2)
meta.style = 'Table Grid'
set_table_geometry(meta, [2300, 7060])
metadata = [
    ('报告对象', '西北工业大学物理学博士；比亚迪汽车工程研究院功能安全岗位2年'),
    ('目标', '赴澳洲TAFE、Polytechnic、职业学院或应用型高等教育机构任教'),
    ('信息截点', '2026年8月12日（招聘岗位可能随时关闭或更新）'),
    ('报告性质', '职业规划与公开信息研究；不构成移民法律意见')
]
for i, (k, v) in enumerate(metadata):
    set_cell_shading(meta.cell(i, 0), LIGHT)
    p1 = meta.cell(i, 0).paragraphs[0]; p1.paragraph_format.space_after = Pt(0); set_run_font(p1.add_run(k), 9.5, True, NAVY)
    p2 = meta.cell(i, 1).paragraphs[0]; p2.paragraph_format.space_after = Pt(0); set_run_font(p2.add_run(v), 9.5)

doc.add_page_break()

# Executive summary
add_heading(doc, '执行摘要', 1)
add_callout(doc, '建议排序', '首选：工业/机器功能安全培训师；第二：大学或高等教育学院的教学型物理/工程讲师；第三：完成TAE40122后申请非技工类VET教师。传统汽车维修、电工、钳工类TAFE教师暂不作为主攻方向。', PALE_GOLD, GOLD)
add_para(doc, '你的优势不是“博士学历高”，而是能够把复杂物理、系统工程、危害分析和安全论证转化为可教、可评、可落地的工程能力。澳洲职业教育强调“双重专业性”：既懂行业，也懂成人学习与能力评估。你的行业侧基础不错，但教学侧凭证与本地课程映射尚未建立。')

add_table(doc,
          ['路径', '当前匹配度', '主要优势', '关键缺口', '建议'],
          [
              ('A', '高', '功能安全、风险分析、技术表达；与Pilz等工业培训岗位高度接近', '英语授课证据；机器安全/AS 4024经验；签证', '立即投递'),
              ('B', '中高', '物理学博士，具备教学型物理/量化科学岗位的学科门槛', '论文与研究方向匹配；英文教学材料；竞争强', '同步投递'),
              ('C', '中', '博士可支持非技工类科学、工程基础、质量/风险课程', 'TAE40122；VET教学记录；澳洲行业经验', '6-12个月布局'),
              ('D', '低', '汽车企业经历可作行业背景', '缺澳洲Cert III技工资格及3-5年工种经验', '暂不投入')
          ], [550, 900, 2600, 2800, 2510])

add_heading(doc, '一、个人画像与可迁移能力', 1)
add_heading(doc, '1.1 可直接变现的能力', 2)
for x in [
    '物理学博士训练：建模、实验/数据、复杂概念解释、研究方法与证据意识。',
    '比亚迪功能安全经历：可围绕ISO 26262生命周期、HARA、安全目标、ASIL、FMEA/FTA、验证确认和安全文化构建课程案例。',
    '汽车工程研究院环境：能把企业真实流程、跨部门协作和质量门槛带入课堂，适合成人学习与在职培训。',
    '院士团队科研背景：有利于形成可信的研究与技术叙事，但申请中应强调本人贡献，而非导师头衔。'
]: add_bullet(doc, x)

add_heading(doc, '1.2 影响录用的缺口', 2)
add_table(doc, ['缺口', '影响', '补齐方式', '优先级'], [
    ('澳洲工作权/雇主担保', '多数公立TAFE会先筛掉无工作权申请人；TAFE NSW部分职位限定公民、PR或新西兰公民', '优先投可担保的大学/国际工业企业；与雇主确认482/494可能性', '最高'),
    ('TAE40122', '是VET训练与评估的核心凭证；没有时岗位面显著缩小', '选择合规RTO，6-18个月完成；同步积累成人培训证据', '最高'),
    ('课程映射', '博士学位不能自动替代AUR/UEE/MEM等技工资格', '转向非技工类科学、工程基础、质量、合规、风险课程；逐单元制作能力矩阵', '高'),
    ('英语授课证据', '面试会检验课堂表达、学习者支持与书面反馈', '准备15分钟英文试讲、教学大纲、评分量规和学员反馈', '高'),
    ('澳洲行业语境', 'ISO 26262经验很强，但需衔接澳洲WHS、机器安全、VET合规', '补AS 4024/IEC 61508基础及澳洲WHS框架；争取短期合作或线上授课', '中高')
], [1600, 2450, 3730, 1580], 8.8)

add_heading(doc, '二、澳洲VET教师准入逻辑', 1)
add_heading(doc, '2.1 法规与行业要求', 2)
add_para(doc, '自2025年修订的RTO标准实施后，培训与评估人员仍需满足Credential Policy，并拥有与所授训练产品相关、且不低于课程层级的行业能力、技能和知识。TAE40122是当前主流入口凭证；部分机构允许尚未取得者在合格教师监督下任职并完成资格。')
add_number(doc, '取得TAE40122 Certificate IV in Training and Assessment，或符合政策的更高成人教育资格。')
add_number(doc, '证明“vocational competence”：学历/资格与所授课程高度相关，并有当前行业经验。')
add_number(doc, '持续保持行业与VET教学能力，包括课程开发、评估工具、学习者支持和合规记录。')
add_number(doc, '满足岗位所在州的儿童工作审查、无犯罪记录及工作权要求。')

add_callout(doc, '重要区别', 'TAFE的“汽车教师”通常是教汽车维修技工课程，而不是讲汽车技术概论。公开岗位常要求AUR类Cert III、技工熟练证明及近年维修经验。因此，功能安全工程经验更应映射到非技工类工程、系统安全、质量风险或企业技术培训。', PALE_GOLD, GOLD)

add_heading(doc, '2.2 TAE40122时间与预算', 2)
add_para(doc, '国家培训注册信息显示该证书典型学习量为6个月至2年。公开课程示例中，TAFE Queensland线上课程平均可达18个月、全费约AUD 3,520；South West TAFE线上/工作坊模式约46周、全费约AUD 5,295。境外报读、观察性评估、学员授课实践和补贴资格需逐校确认。')
add_table(doc, ['方案', '周期', '费用示例', '适用情形'], [
    ('先求职、后由雇主支持', '视岗位', '可能由雇主承担', '若雇主允许在监督下入职；成本低但机会有限'),
    ('赴澳前自费线上完成', '约6-18个月', '约AUD 2,000-5,300+', '能显著提升VET岗位可信度；须确认境外实践安排'),
    ('取得工作权后在当地完成', '约9-18个月', '可能享补贴，取决于身份和州政策', '更容易完成观察与本地教学实践')
], [2100, 1300, 1900, 4060], 9)

add_heading(doc, '三、最适合你的岗位与机构', 1)
add_heading(doc, '3.1 岗位优先级', 2)
add_table(doc, ['优先级', '目标职位', '为什么适合', '检索关键词'], [
    ('1', 'Industrial / Functional Safety Trainer', '功能安全与风险分析最直接变现；不一定受TAFE技工资格约束', 'industrial safety trainer; functional safety trainer; machinery safety trainer'),
    ('2', 'Education-focused Lecturer in Physics/Engineering', '博士学科门槛匹配；行业经历能支持work-integrated learning', 'education focused physics; teaching specialist; lecturer applied physics'),
    ('3', 'VET Teacher - Applied Engineering / Science', '适合工程数学、物理、电子基础、质量与系统思维', 'VET teacher applied engineering; science teacher TAFE; associate teacher'),
    ('4', 'Corporate Trainer / Learning Designer - Engineering', '可从企业培训过渡到公立TAFE，积累澳洲教学证据', 'technical trainer automotive; engineering learning designer; capability trainer'),
    ('5', 'Automotive/Electrical Trade Teacher', '仅在取得对应Cert III和足够工种经验后考虑', 'automotive light vehicle teacher; electrical teacher')
], [900, 2500, 3400, 2560], 8.8)

add_heading(doc, '3.2 地区建议', 2)
add_table(doc, ['地区', '适配度', '机会结构', '建议'], [
    ('维州/墨尔本', '高', '先进制造、自动化、工业安全培训与RMIT/多所TAFE并存', '首选工业培训与应用工程；生活成本较高'),
    ('新州/悉尼-纽卡斯尔', '高但受工作权限制', 'VET教师数量最大；大学物理与制造中心岗位活跃', '先走大学/企业担保，取得PR后再进TAFE NSW'),
    ('南澳/阿德莱德', '中高', '国防、制造、TAFE SA工程岗位较多；生活成本相对可控', '关注非技工工程与企业培训，避免硬碰技工资格'),
    ('西澳/珀斯及区域', '中高', '应用工程、矿业与区域TAFE需求；固定期限岗位可接受工作签证', '愿意去区域将增加机会，但需行业年限与课程资格'),
    ('昆州/布里斯班及区域', '中', 'TAFE规模大、工程与电气岗位多，但常强调本地工作权/资格', '适合补TAE并建立本地网络')
], [1450, 1450, 3630, 2830], 8.8)

add_heading(doc, '四、2026年8月在招岗位扫描', 1)
add_para(doc, '以下职位按2026年8月12日公开页面整理。招聘页面可能提前关闭；投递前须再次确认工作权、担保、研究方向和资格条件。')
add_table(doc, ['岗位/机构', '截止', '匹配判断', '行动建议'], [
    ('Industrial Safety Trainer / Pilz Australia（墨尔本）', '未列明', '高：要求工程背景、功能安全/机器安全、培训交付；与你最接近，但需证明工程等同性及AS 4024能力', '本周投递；邮件询问签证担保；用ISO 26262案例展示可迁移性'),
    ('Lecturer/Senior Lecturer - Education Focused - Physics / UNSW', '2026-08-20', '中高：博士直接匹配；更看重教学卓越、课程改进与行业参与', '立即投递；弱化“离开科研”，强化“工程场景驱动的物理教学”'),
    ('Lecturer in Mathematics / Quantitative Science / UQ', '2026-08-26', '中：仅当博士研究含数值计算、统计、建模或数据科学时', '研究方向匹配则投；否则不分散精力'),
    ('Data Scientist / TAFE NSW', '2026-08-23', '能力可能中等，但岗位明确要求澳洲公民、PR或新西兰公民', '作为未来桥梁岗位观察；当前无相应身份则不投'),
    ('Trainer & Assessor Talent Pool / Australian Compliance Institute', '长期EOI', '中：风险与合规可迁移，但要求TAE及澳洲本地行业经验；可接受在读TAE者按监督路径登记', '完成TAE并积累澳洲合规语境后申请'),
    ('WHS Trainer & Assessor / AIWT（珀斯）', '2026-08-23', '低-中：需TAE、WHS职业资格与多年度培训经验；功能安全不等同WHS', '不建议当前直接投，除非已有WHS Cert IV/教学证据'),
    ('Teacher Automotive Light Vehicle / TAFE NSW', '2026-08-24', '低：要求Light Vehicle Cert III、熟练证明、近5年内至少3年相关经验，且限定公民/PR/新西兰公民', '不投；用于理解TAFE技工教师门槛'),
    ('Lecturer Mechanical Engineering / TAFE SA', '2026-08-16', '低：要求Mechanical Fitter Cert III及资格后至少5年行业经验', '不投；博士不能替代技工资格')
], [2750, 1150, 3590, 1870], 8.3)

add_callout(doc, '岗位判断', '现有公开岗位中，Pilz工业安全培训师最贴近你的“功能安全+技术沟通”组合；UNSW教学型物理岗位最贴近博士学科身份。真正意义上的TAFE教师岗位目前没有发现一项同时满足你的资格结构与工作权现状。', PALE_TEAL, TEAL)

doc.add_page_break()
add_heading(doc, '五、签证与工作权策略', 1)
add_heading(doc, '5.1 可行路径', 2)
add_table(doc, ['路径', '逻辑', '对你的意义', '风险'], [
    ('482 Skills in Demand', '由获批雇主提名；需职位、技能、英语和薪资门槛匹配，可停留最长4年', 'CSOL包含University Lecturer与Vocational Education Teacher；大学和国际工业企业更可能操作担保', '是否担保取决于雇主；公立TAFE常优先已有工作权者'),
    ('186 TRT永居', '通常持457/482并在符合条件的受担保全职岗位工作至少2年后，由雇主提名', '可作为“先482、后186”的主路径', '一般有45岁限制；大学学术职位存在特定豁免，需逐案确认'),
    ('190/491州担保', '依据职业清单、技能评估、EOI分数和州政策', '可研究242211 VET Teacher或其他与实际工作更匹配的职业', '你目前缺VET教师相关就业，短期难通过242211技能评估'),
    ('先企业技术岗再转教学', '先以功能安全/安全保证工程师取得工作权和澳洲经验，再兼职培训/完成TAE', '成功率通常高于直接从境外进公立TAFE', '路径更长，但风险更低')
], [1500, 2800, 3000, 2060], 8.7)

add_heading(doc, '5.2 对242211技能评估的现实判断', 2)
add_para(doc, 'VETASSESS公开指引把Vocational Education Teacher (non-trades)列为Group A：通常要求AQF学士或以上、专业与授课领域高度相关，并在近5年内具备至少1年、每周20小时以上的高度相关资格后有偿教学工作。你目前的2年功能安全工作不是VET教师工作，因此不能仅凭博士和企业经历推定可获得242211正面评估。')
add_callout(doc, '移民合规提醒', '签证职业代码必须与实际岗位职责一致。不要为了进入清单而把功能安全工程师包装成VET教师。正式申请前应让澳洲注册移民代理依据年龄、英语、家庭情况、论文/任教记录和雇主方案出具个案意见。', 'FCECEC', RED)

add_heading(doc, '六、12个月行动路线', 1)
add_table(doc, ['阶段', '核心动作', '交付物/里程碑'], [
    ('0-30天', '投Pilz与教学型物理岗位；确认年龄、英语和家庭约束；建立澳洲版LinkedIn与2页简历；向目标雇主询问482担保', '英文CV两版；15分钟试讲；10个STAR案例；至少8次定向沟通'),
    ('1-3个月', '选择合规TAE40122课程；制作课程能力映射；补AS 4024/IEC 61508与澳洲WHS框架；开展内部英文技术分享', 'TAE在读证明；课程地图；2次可录像的英文培训；学员反馈'),
    ('3-6个月', '申请企业技术培训、教学型讲师、Associate Teacher和受监督VET岗位；建立澳洲同行网络', '累计30个高质量申请；3名澳洲行业联系人；1套英文教学作品集'),
    ('6-9个月', '完成TAE主要单元与观察评估；把BYD经验匿名化为案例；尝试线上短课或行业协会分享', '3个完整教案；评估工具与rubric；PD日志；教学录像'),
    ('9-12个月', '集中申请非技工类VET工程/科学岗位；若TAFE受阻，优先企业功能安全岗落地澳洲，再转兼职教学', 'TAE证书或接近完成；签证路径确定；获得面试/offer或明确转向')
], [1400, 5050, 2910], 8.8)

add_heading(doc, '七、申请材料定位', 1)
add_heading(doc, '7.1 一句话职业定位', 2)
add_callout(doc, '英文定位示例', 'Physics PhD and automotive functional-safety professional who translates complex safety-critical engineering into practical, evidence-based learning for engineers and adult learners.', PALE_BLUE, BLUE)
add_heading(doc, '7.2 简历应突出', 2)
for x in [
    '按“教学影响/能力建设”重写工作成果：培训多少人、覆盖哪些部门、降低了什么返工或审核风险。',
    '明确个人承担的安全活动和标准：HARA、FSC/TSC、安全需求、ASIL分解、确认措施、审核与工具链。',
    '用可公开的匿名化案例展示从复杂问题到学习目标、案例练习和评估证据的转换。',
    '列出授课、助教、学术报告、内部培训、学生指导和课程开发经历；没有正式课堂也要量化技术分享。',
    '每份申请逐条回应selection criteria；澳洲教育岗位通常不会只凭通用简历筛选。'
]: add_bullet(doc, x)

add_heading(doc, '7.3 作品集建议', 2)
add_table(doc, ['作品', '主题建议', '证明什么'], [
    ('15分钟英文试讲', 'From HARA to Safety Goals: a worked EV example', '课堂结构、英语、板书/幻灯片、学习者互动'),
    ('90分钟短课教案', 'Functional Safety for Non-Safety Engineers', '成人学习设计、练习与时间控制'),
    ('评估包', '案例分析+评分量规+反馈模板', 'TAE要求的有效、公平、灵活与可靠评估思维'),
    ('课程地图', '物理/数学/风险/系统工程能力对应具体VET单元', 'vocational competence与课程相关性'),
    ('教学反思', '一次培训如何根据学员反馈改进', '持续改进与学习者支持')
], [1800, 4100, 3460], 9)

add_heading(doc, '八、决策门槛与备选方案', 1)
add_para(doc, '建议把“是否赴澳”拆成三个可验证门槛，而不是一次性辞职迁移。')
add_number(doc, '90天门槛：至少获得2次澳洲雇主实质沟通或1次面试；否则调整岗位定位与英文材料。')
add_number(doc, '6个月门槛：TAE进展明确，并形成可展示的英文教学证据；否则暂缓直接申请VET教师。')
add_number(doc, '12个月门槛：获得可执行的工作权方案或offer；否则转为“先功能安全工程师赴澳、后兼职教学”。')
add_callout(doc, '最终建议', '你的目标可行，但最优路线是“行业培训/教学型高教先落地，VET资质后补齐”，而不是直接竞争技工型TAFE教师。若你更看重稳定移民与成功率，先申请澳洲功能安全或安全保证工程岗位，再用TAE40122转教学，是更稳健的两阶段方案。', PALE_TEAL, TEAL)

add_heading(doc, '附录A：岗位与信息源', 1)
sources = [
    ('Jobs and Skills Australia：Vocational Education Teachers职业画像（就业、薪资、州分布）', 'https://www.jobsandskills.gov.au/data/occupation-and-industry-profiles/occupations/2422-vocational-education-teachers'),
    ('DEWR：Revised Standards for RTOs FAQ', 'https://www.dewr.gov.au/standards-for-rtos/revised-standards-rtos-frequently-asked-questions'),
    ('training.gov.au：TAE40122 Certificate IV in Training and Assessment', 'https://training.gov.au/Training/Details/TAE40122'),
    ('Home Affairs：Core Skills Occupation List', 'https://immi.homeaffairs.gov.au/Documents/core-sol.pdf'),
    ('Home Affairs：Skills in Demand visa (subclass 482)', 'https://immi.homeaffairs.gov.au/visas/getting-a-visa/visa-listing/skills-in-demand-visa-subclass-482'),
    ('Home Affairs：Employer Nomination Scheme 186 TRT', 'https://immi.homeaffairs.gov.au/visas/getting-a-visa/visa-listing/employer-nomination-scheme-186/temporary-residence-transition-stream'),
    ('VETASSESS：Vocational Education Teacher (non-trades) 242211', 'https://www.vetassess.com.au/sites/default/files/fact-sheets/202109%20Information%20Sheet%20-%20Vocational%20Education%20Teacher%20%28non-trades%29.pdf'),
    ('Pilz Australia：Industrial Safety Trainer', 'https://www.pilz.com/en-AU/company/careers/articles/243012'),
    ('UNSW：Lecturer/Senior Lecturer - Education Focused - Physics', 'https://internal-careers.jobs.unsw.edu.au/mob/cw/en/job/541759/lecturersenior-lecturer-education-focused-physics'),
    ('UQ：Lecturer in Mathematics / Quantitative Science', 'https://academicjobsonline.org/ajo/jobs/32374'),
    ('TAFE NSW：Teacher of Automotive Light Vehicle', 'https://careers.tafensw.edu.au/jobs/teacher-of-automotive-light-vehicle-broken-hill-nsw-australia'),
    ('TAFE NSW：Data Scientist', 'https://careers.tafensw.edu.au/jobs/data-scientist-meadowbank-nsw-australia-kingswood-39723ad3-feba-45ea-b749-ffa492bb65a5'),
    ('Australian Compliance Institute：Trainer & Assessor Talent Pool', 'https://compliance.org.au/expression-of-interest-trainer-and-assessor-talent-pool/'),
    ('TAFE Queensland：TAE40122课程示例', 'https://tafeqld.edu.au/course/17/17694/certificate-iv-in-training-and-assessment'),
    ('South West TAFE：TAE40122课程示例', 'https://www.swtafe.edu.au/courses/training-assessment/certificate-iv-in-training-and-assessment/')
]
for i, (label, url) in enumerate(sources, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.22)
    set_run_font(p.add_run(f'[{i}] '), 9.5, True, NAVY)
    add_hyperlink(p, label, url)

add_heading(doc, '附录B：后续检索清单', 1)
for x in [
    '每周：TAFE NSW Careers、TAFE Queensland SmartJobs、TAFE SA Careers、Jobs WA、TasTAFE、RMIT Careers。',
    '关键词：functional safety trainer、industrial safety trainer、education focused physics、VET teacher applied engineering、associate teacher、technical trainer automotive、learning designer engineering。',
    '对每个岗位先核对四项：工作权/担保、TAE要求、行业资格映射、近年行业经验年限。',
    '设置岗位提醒时同时覆盖Melbourne、Adelaide、Perth、Brisbane、Newcastle及regional Australia。'
]: add_bullet(doc, x)

add_para(doc, '资料截至2026年8月12日。薪资均为澳元税前公开口径；课程费用和签证费用可能变化。', size=9, color=GRAY, before=10)

# Prevent isolated headings where possible
for p in doc.paragraphs:
    if p.style.name.startswith('Heading'):
        p.paragraph_format.keep_with_next = True

# Set document metadata
doc.core_properties.title = '从汽车功能安全到澳洲职业教育：转型规划报告'
doc.core_properties.subject = '澳洲TAFE与高等教育岗位规划'
doc.core_properties.author = 'OpenAI Codex'
doc.core_properties.keywords = 'Australia, TAFE, VET, Physics, Functional Safety, Career Plan'

doc.save(OUT)
print(OUT)
