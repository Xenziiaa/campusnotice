# -*- coding: utf-8 -*-
"""生成《项目说明文档.docx》"""
import os
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.path.join(ROOT, "shots")
OUT = os.path.join(ROOT, "deliverables", "项目说明文档.docx")

BODY_FONT = "宋体"
HEAD_FONT = "黑体"
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
GRAY = RGBColor(0x59, 0x59, 0x59)
DARK = RGBColor(0x1A, 0x1A, 0x1A)
ACCENT = RGBColor(0x1D, 0x4E, 0xD8)

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2.2)
sec.top_margin = Cm(2.4)
sec.bottom_margin = Cm(2.2)

USABLE = 16.6


def set_font(run, name=BODY_FONT, size=12, bold=False, color=DARK):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), name)


def style_heading(name, size, color, before, after):
    st = doc.styles[name]
    st.font.name = HEAD_FONT
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = color
    rpr = st.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), HEAD_FONT)
    pf = st.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.3
    pf.keep_with_next = True


style_heading("Heading 1", 15, ACCENT, 16, 8)
style_heading("Heading 2", 12.5, DARK, 12, 5)


def h1(text):
    p = doc.add_paragraph(text, style="Heading 1")
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "BFD0E8")
    pbdr.append(bottom)
    pPr.append(pbdr)
    return p


def h2(text):
    return doc.add_paragraph(text, style="Heading 2")


def body(text, indent=True, after=6, size=11.5, spacing=1.55):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = spacing
    set_font(p.add_run(text), size=size)
    return p


def bullet(text, size=11.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Pt(size * 2)
    pf.first_line_indent = Pt(-size)
    pf.space_before = Pt(0)
    pf.space_after = Pt(3)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.45
    set_font(p.add_run("· "), size=size, bold=True, color=ACCENT)
    set_font(p.add_run(text), size=size)
    return p


def rich(parts, indent=False, after=6, size=11.5):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.5
    for text, bold in parts:
        set_font(p.add_run(text), size=size, bold=bold)
    return p


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def caption(text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    set_font(p.add_run(text), name=HEAD_FONT, size=9.5, color=GRAY)
    return p


def table(headers, rows, widths, font_size=9.8, first_col_bold=False, head_fill="E8EEF7"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(layout)

    for i, text in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ""
        shade(cell, head_fill)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        set_font(p.add_run(text), name=HEAD_FONT, size=font_size, bold=True)

    trPr = t.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for row in rows:
        cells = t.add_row().cells
        for i, text in enumerate(row):
            cells[i].text = ""
            cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            set_font(p.add_run(str(text)), size=font_size, bold=(first_col_bold and i == 0))

    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return t


def code_block(text, size=9):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(6)
    pf.left_indent = Cm(0.5)
    pf.line_spacing = 1.2
    pf.keep_together = True
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "12")
    left.set(qn("w:space"), "6")
    left.set(qn("w:color"), "C7D6EA")
    pbdr.append(left)
    pPr.append(pbdr)
    shade_p = OxmlElement("w:shd")
    shade_p.set(qn("w:val"), "clear")
    shade_p.set(qn("w:fill"), "F6F8FB")
    pPr.append(shade_p)
    for i, line in enumerate(text.split("\n")):
        if i:
            p.add_run().add_break()
        run = p.add_run(line)
        set_font(run, name="Consolas", size=size, color=RGBColor(0x24, 0x29, 0x2E))
    return p


def image(path, width_cm=15.6, cap=None):
    if not os.path.isfile(path):
        body("（截图缺失：%s）" % os.path.basename(path))
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(path, width=Cm(width_cm))
    if cap:
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.space_after = Pt(10)
        set_font(c.add_run(cap), size=9, color=GRAY)


def page_footer():
    footer = sec.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)
    for run in p.runs:
        set_font(run, size=9, color=GRAY)


# ============================== 封面 ==============================
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(60)
p.paragraph_format.space_after = Pt(4)
set_font(p.add_run("杭州电子科技大学第二届 AIGC 应用创新大赛"), name=HEAD_FONT, size=13, color=GRAY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(6)
set_font(p.add_run("CampusNotice"), name=HEAD_FONT, size=32, bold=True, color=NAVY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(20)
set_font(p.add_run("校园通知智能解读助手 · 项目说明文档"), name=HEAD_FONT, size=15, color=ACCENT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(6)
set_font(p.add_run("参赛赛题：AI 辅助开发 · 创意产品原型"), size=11, color=GRAY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(40)
set_font(p.add_run("作品形态：可运行的本地 Web 应用（真实调用 DeepSeek API）"), size=11, color=GRAY)

table(
    ["项目信息", "内容"],
    [
        ["项目名称", "CampusNotice / 校园通知智能解读助手"],
        ["参赛赛题", "赛题一：AI 辅助开发 · 创意产品原型"],
        ["作品形态", "本地 Web 应用：Python 标准库后端 + 原生前端，浏览器访问 127.0.0.1:8787"],
        ["核心 AI 能力", "DeepSeek Chat Completions（JSON 模式），服务端调用，Key 不进前端"],
        ["团队名称", "示例队伍"],
        ["团队成员", "成员 A、成员 B、成员 C、成员 D、成员 E（共 5 人）"],
        ["指导教师", "指导教师"],
        ["文档版本", "v1.0　2026-11-29"],
    ],
    widths=[4.2, 12.4],
    font_size=10.5,
    first_col_bold=True,
)

body("说明：本文档中所有功能描述均与代码实际行为一致，测试结果来自本次真实执行的输出；"
     "团队成员为实际参与者，未虚构任何姓名与数据。", after=0, size=10)

doc.add_page_break()

# ============================== 一 ==============================
h1("一、项目概述")
body("CampusNotice 是一款面向大学生的校园通知智能解读工具。学生把学校发布的网页通知、公众号推文或群消息原文粘贴进来，"
     "系统调用 DeepSeek 大模型，把一篇结构松散、动辄上千字的公文，转换成一份可直接执行的结构化结果：")
bullet("通知摘要与适用对象")
bullet("报名条件与所需材料清单")
bullet("带原文依据的时间节点")
bullet("分步的操作流程")
bullet("可勾选的待办事项")
bullet("需要人工核实的模糊点与遗漏风险")

body("产品不替代学校官方通知，只做一件事：把“读懂一篇通知要花 20 分钟”变成“30 秒拿到一张行动清单”，"
     "并且在原文信息缺失时明确标注“未明确”，而不是猜一个答案。")

rich([("一句话定位：", True),
      ("让每一份校园通知，都变成清晰的行动计划。", False)], indent=True)

# ============================== 二 ==============================
h1("二、项目背景与问题定义")

h2("2.1　通知为什么会成为负担")
body("高校的通知体系有三个特点，叠加起来就形成了阅读成本：")
bullet("渠道分散：教务系统、学院群、公众号、辅导员转发，同一件事可能出现在三个地方，版本还不一致。")
bullet("文体特殊：公文习惯把关键信息埋在长句里，例如“请于 11 月 24 日 17:00 前将《申报书》一式两份交至行政楼 305”，"
       "一句话里同时包含时间、材料、份数、地点四类信息。")
bullet("信息缺失：通知常写“具体安排另行通知”，学生无法判断哪些是硬性要求、哪些还要再等。")

h2("2.2　问题拆解")
body("把“读不懂通知”拆开，学生实际卡在四个动作上：")
table(
    ["卡点", "具体表现", "现有解法", "现有解法的缺陷"],
    [
        ["找信息", "一页里翻截止时间、材料、条件", "通读全文、手动高亮", "慢，且容易漏；超过 1500 字后注意力明显下降"],
        ["判断适用性", "“我能不能报”", "问学长、问班委", "答案不可靠、不及时，且无法追溯依据"],
        ["转成行动", "把要求变成“我今天要做什么”", "自己列清单", "清单与原文脱节，改一次通知就作废"],
        ["识别风险", "哪些话是模糊的、要再确认", "凭经验", "新生没有经验，最容易踩坑"],
    ],
    widths=[2.6, 5.0, 3.6, 5.4],
    font_size=9.5,
    first_col_bold=True,
)

h2("2.3　为什么不直接问通用大模型")
body("把通知直接丢给聊天机器人，确实能得到一段总结，但用于“办事”有三个硬伤：")
bullet("不可核验：模型会把“11 月 24 日”复述成“11 月下旬”，甚至补出一个原文没有的日期，学生无法判断真假。")
bullet("不可执行：输出的是一段散文，无法勾选、无法导出、无法带去办事窗口。")
bullet("不可复用：下次再看这篇通知，还得重新粘贴、重新提问。")
body("CampusNotice 的差异点正是针对这三点：结构化、可勾选导出、可留档复查。")

# ============================== 三 ==============================
h1("三、用户需求分析")

h2("3.1　目标用户")
table(
    ["用户类型", "典型场景", "最在意的事"],
    [
        ["大一新生（首要用户）", "第一次遇到评奖、立项、体测、选课等通知，不熟悉办事流程", "“我到底要做什么、什么时候做、交给谁”"],
        ["评奖 / 保研学生", "一学期内同时处理多项申报，材料多、时间紧", "不漏材料、不错过截止时间"],
        ["班级 / 社团负责人", "需要把通知转达给几十个人", "能一键复制出一份清晰的转述稿"],
    ],
    widths=[3.6, 6.6, 6.4],
    font_size=9.5,
    first_col_bold=True,
)

h2("3.2　需求来源说明")
body("本项目未开展大规模问卷，需求判断来自三个可核验的来源，特此说明，避免夸大：")
bullet("通知文本本身：以一份典型的项目申报通知为样本，人工统计其中包含的时间节点、材料项、条件项数量。")
bullet("团队自身使用体验：成员在处理课程、评奖通知时的真实困扰。")
bullet("公开讨论：校园墙、班级群中反复出现的“这个怎么报”“截止了吗”一类问题。")
body("因此本文档不提供任何“XX% 的学生认为……”式数据。真实用户规模需要在后续调研中验证。")

h2("3.3　使用场景")
body("课间在手机上看到一条通知 → 复制全文 → 晚上在电脑上打开 CampusNotice 粘贴 → 30 秒后得到待办清单 → "
     "勾掉已经完成的、把没做的记进日历 → 关闭页面，记录自动留在历史里。")

# ============================== 四 ==============================
h1("四、产品设计")

h2("4.1　设计原则")
bullet("一屏完成：输入在左、结果在右，不需要跳页、不需要多轮对话。")
bullet("结果优先：AI 的输出不是聊天记录，而是一张“办事卡片”。")
bullet("诚实优先：宁可显示“未明确”，也不给一个看起来合理但原文没有的答案。")
bullet("零学习成本：三个按钮（载入示例、清空、开始分析），第一次打开就会用。")

h2("4.2　信息架构")
code_block("""CampusNotice
├── 顶部：品牌 / 服务状态 / 历史记录入口
├── 左栏（输入）
│   ├── 通知文本框（支持长文本，实时字数统计）
│   ├── 载入示例通知 / 清空
│   ├── 配置提示（未配置 Key 时出现）
│   └── 开始智能分析
└── 右栏（结果）
    ├── 空状态：说明能做什么
    ├── 加载态：进度文案 + 已用秒数 + 骨架屏
    ├── 错误态：错误类型 + 原因 + 处置建议 + 重试
    └── 结果态
        ├── 标题 / 摘要 / 生成信息
        ├── 四宫格：适用对象 · 报名条件 · 重要时间 · 所需材料
        ├── 操作流程（编号步骤）
        ├── 待办事项（可勾选，显示完成进度）
        └── 注意事项（模糊点与遗漏风险）
        └── 复制 / 导出 Markdown / 导出 TXT""")

h2("4.3　交互流程")
code_block("""用户粘贴通知
   │
   ├─ 前端本地校验：空 / 少于 20 字 / 超过 20000 字 → 就地提示，不发请求
   │
   ├─ POST /api/analyze
   │     │
   │     ├─ 服务端校验 → DeepSeek（JSON 模式，服务端持有 Key）
   │     ├─ JSON 解析三层容错 → 失败则自动重试一次 → 仍失败返回 BAD_JSON
   │     └─ 字段规范化（缺字段补“未明确”，类型错自动纠正）
   │
   ├─ 成功：渲染结果 + 写入 localStorage 历史
   └─ 失败：渲染错误卡片（错误码 → 人话建议），不产生任何假结果""")

# ============================== 五 ==============================
h1("五、核心功能")

table(
    ["#", "功能", "实现说明", "状态"],
    [
        ["1", "通知文本输入", "多行文本框，支持 20000 字；实时字数统计；接近上限时提示拆分", "已完成"],
        ["2", "AI 智能分析", "服务端调用 DeepSeek，返回结构化 JSON；含重试与容错", "已完成"],
        ["3", "通知摘要", "卡片展示标题 + 核心摘要", "已完成"],
        ["4", "关键信息提取", "适用对象 / 报名条件 / 重要时间 / 所需材料 四宫格", "已完成"],
        ["5", "时间节点突出", "时间以等宽字体标签呈现；原文未明确的标灰并注明", "已完成"],
        ["6", "待办事项", "自动生成清单，可勾选，实时显示 n / N 完成度，勾选状态写入历史", "已完成"],
        ["7", "注意事项", "展示模型识别出的模糊表述、矛盾点、需人工确认项", "已完成"],
        ["8", "复制与导出", "一键复制全文；导出 Markdown / TXT；文件名含时间戳", "已完成"],
        ["9", "历史记录", "localStorage 保存最近 20 条，可回看、单条删除、全部清空", "已完成"],
        ["10", "示例通知", "内置一篇标注“模拟数据”的样例，免准备材料即可体验", "已完成"],
        ["11", "异常处理", "空输入、过短、过长、无 Key、鉴权失败、余额不足、限流、超时、断网、格式错误", "已完成"],
        ["12", "防重复提交", "请求期间禁用按钮与重试入口", "已完成"],
        ["13", "刷新不丢稿", "输入内容实时存入 localStorage，刷新后自动恢复", "已完成"],
    ],
    widths=[1.0, 3.0, 10.4, 2.2],
    font_size=9.5,
)
caption("表 1　功能清单与完成状态（状态与代码实际行为一致）")

image(os.path.join(SHOTS, "01-empty.png"), 15.6, "图 1　初始状态：左输入、右结果，未配置 Key 时给出明确提示")
image(os.path.join(SHOTS, "03-result-full.png"), 13.2, "图 2　完整结果：四宫格信息、时间标签、流程、可勾选待办、注意事项")

# ============================== 六 ==============================
h1("六、技术实现路径")

h2("6.1　技术选型与理由")
table(
    ["层次", "选型", "理由"],
    [
        ["后端", "Python 3 标准库（http.server）", "零第三方依赖，无需 pip install；系统自带 Python 即可运行，比赛现场不会因装包失败而无法启动"],
        ["前端", "原生 HTML + CSS + ES5/ES6 JS", "无构建步骤，不存在打包失败、版本冲突；产物就是最终产物"],
        ["AI", "DeepSeek Chat Completions（OpenAI 兼容）", "国内可直连、支持 JSON 输出模式、成本低，适合学生项目"],
        ["存储", "浏览器 localStorage", "无需数据库与账号体系，数据留在用户本机，隐私风险最低"],
    ],
    widths=[2.2, 6.0, 8.4],
    font_size=9.5,
    first_col_bold=True,
)
body("说明：初版曾考虑 React + Vite + Express，但这套方案需要 npm install 与构建步骤，"
     "本机未安装 Node 环境，且比赛时间紧张。按“最简可行”原则改为零依赖方案，"
     "功能与形态不受影响，反而降低了交付风险。")

h2("6.2　目录结构")
code_block("""campusnotice/
├── server.py            后端：静态服务 + DeepSeek 代理 + JSON 容错
├── web/
│   ├── index.html       页面结构（含图标 sprite、各状态容器）
│   ├── styles.css       设计系统：配色、卡片、按钮、状态样式
│   └── app.js           交互逻辑：校验、请求、渲染、历史、导出
├── tests/test_pipeline.py  自动化测试（49 项）
├── shots/               验收截图
├── deliverables/        说明文档 / 展示 PPT / 演示稿
├── .env.example         Key 配置模板
├── 启动 CampusNotice.command  双击启动（macOS）
└── README.md""")

h2("6.3　请求时序")
code_block("""浏览器                 server.py                api.deepseek.com
  │  POST /api/analyze      │                          │
  │  {text: "通知原文"}      │                          │
  ├───────────────────────►│                          │
  │                        │ 校验长度 / Key            │
  │                        │ POST /chat/completions   │
  │                        ├─────────────────────────►│
  │                        │  response_format=json    │
  │                        │◄─────────────────────────┤
  │                        │ 提取 JSON → 失败则重试1次 │
  │                        │ 字段规范化                │
  │  {ok,data,meta}        │                          │
  │◄───────────────────────┤                          │
  │ 渲染卡片 / 存历史        │                          │""")

h2("6.4　三个关键工程决策")
rich([("① 后端代理，Key 永不进浏览器。", True),
      ("前端只调用本机 /api/analyze，Key 从 .env 读取后仅在服务端拼接 Authorization 头。"
       "浏览器开发者工具、页面源码、app.js 中都看不到 Key。", False)], indent=True)
rich([("② JSON 解析三层容错。", True),
      ("第一层直接解析；第二层剥离 ```json 代码块并截取最外层花括号（能处理前后夹带解释文字）；"
       "第三层带着上一条回复要求模型自我修复，仅重试一次。三层都失败才报错，绝不吞掉错误伪装成功。", False)], indent=True)
rich([("③ 字段规范化兜底。", True),
      ("模型偶尔把数组写成字符串、把日期写成对象、漏掉 tasks。normalize_result 会统一成前端可渲染的结构，"
       "缺失信息填“未明确”，数组为空则用流程/材料兜底生成待办，保证界面不出现空白区块。", False)], indent=True)

# ============================== 七 ==============================
h1("七、DeepSeek API 使用方式")

h2("7.1　接入参数")
table(
    ["项目", "取值", "说明"],
    [
        ["接口地址", "https://api.deepseek.com/chat/completions", "OpenAI 兼容协议，可用 DEEPSEEK_BASE_URL 覆盖"],
        ["模型", "deepseek-chat", "默认；可用 DEEPSEEK_MODEL 覆盖"],
        ["温度", "0.2", "信息抽取任务，低温度减少自由发挥"],
        ["max_tokens", "3000", "足够容纳 9 个字段的完整 JSON"],
        ["response_format", '{"type": "json_object"}', "强制模型输出 JSON，显著降低解析失败率"],
        ["超时", "120 秒", "长通知 + 排队时的保守值"],
        ["鉴权", "Authorization: Bearer $DEEPSEEK_API_KEY", "仅在服务端拼接"],
    ],
    widths=[2.8, 7.0, 6.8],
    font_size=9.5,
    first_col_bold=True,
)

h2("7.2　密钥配置与安全")
code_block("""# 方式一：项目根目录 .env（推荐，双击启动脚本时自动读取）
DEEPSEEK_API_KEY=sk-你的密钥

# 方式二：临时环境变量
export DEEPSEEK_API_KEY=sk-你的密钥
python3 server.py

# 单独验证密钥是否可用（不启动网页）
python3 server.py --check""")
body("安全措施：① 服务仅监听 127.0.0.1，不对局域网暴露；② .env 已加入 .gitignore；"
     "③ 前端代码与网络请求中均不含 Key（测试用例中有专门断言）；④ 日志与页面只显示掩码后的 Key（sk-abc***1234）。")

h2("7.3　错误码与用户提示映射")
table(
    ["后端错误码", "触发场景", "HTTP", "用户看到的提示"],
    [
        ["NO_KEY", "服务端未配置 Key", "503", "尚未配置 API Key + 三步配置方法"],
        ["UPSTREAM_AUTH", "401/403，Key 无效", "502", "API Key 校验失败，建议运行 --check"],
        ["UPSTREAM_BALANCE", "402，余额不足", "502", "账户余额不足，请充值"],
        ["UPSTREAM_RATE_LIMIT", "429", "502", "请求太频繁，稍后再试"],
        ["UPSTREAM_TIMEOUT", "超过 120 秒", "502", "请求超时，建议拆分通知"],
        ["NETWORK", "DNS/连接失败", "502", "无法连接 DeepSeek，检查网络"],
        ["BAD_JSON", "两次都无法解析", "502", "AI 返回格式异常 + 原始片段 + 重试"],
        ["EMPTY_INPUT / TOO_SHORT / TOO_LONG", "本地与服务端双重校验", "400", "就地提示，不发请求"],
    ],
    widths=[4.0, 4.6, 1.4, 6.6],
    font_size=9.3,
    first_col_bold=True,
)
body("设计原则：任何失败都必须在界面上说清楚“为什么失败、下一步做什么”，"
     "并且不允许用任何预设内容冒充 AI 结果。")

# ============================== 八 ==============================
h1("八、AI 提示词设计")

h2("8.1　系统提示词全文")
code_block("""你是一名专业的大学校园通知信息分析助手。
你的任务是分析用户提供的校园通知，准确提取信息，并将复杂通知转化为
大学生容易理解和执行的行动计划。

请完成以下工作：
1. 提取通知标题。
2. 总结通知的核心内容。
3. 判断适用对象。
4. 提取报名条件和参与要求。
5. 提取所有重要时间节点。
6. 提取需要提交的材料。
7. 整理具体操作流程。
8. 生成待办事项清单。
9. 提醒容易遗漏的事项。

必须遵守：
- 只能依据用户提供的原文。
- 不得编造日期、条件、材料和规定。
- 原文没有明确的信息必须标记为"未明确"。
- 不确定的内容必须提醒用户核实。
- 不得擅自推测年份。
- 不得将建议描述为学校正式规定。
- 对通知中存在的矛盾或歧义进行提醒。
- 保留原文中的关键数字和时间。

输出要求：
- 只输出一个 JSON 对象，不要输出 Markdown 代码块、解释文字或前后缀。
- 所有字段必须存在；没有内容的数组返回 []，文字字段返回 "未明确"。
- 不要省略字段，不要改字段名。

JSON 结构：
{ "title": ..., "summary": ..., "target": ...,
  "requirements": [...], "deadlines": [{"event": ..., "date": ...}],
  "materials": [...], "steps": [...],
  "tasks": [{"content": ..., "completed": false}],
  "warnings": [...] }""", size=8.6)

h2("8.2　七条“防编造”约束的设计意图")
table(
    ["约束", "针对的失败模式", "效果"],
    [
        ["只能依据原文", "模型用常识补全流程", "把输出限定在可核验范围内"],
        ["不得编造日期", "把“11 月下旬”写成“11 月 20 日”", "时间信息可追溯"],
        ["标记“未明确”", "用“一般需要……”填空", "把不确定性显式交给用户"],
        ["不得擅自推测年份", "把 2025 年的通知补成 2026 年", "避免跨年度误读"],
        ["不得说成学校规定", "把建议包装成官方口径", "降低误信风险，明确产品定位"],
        ["提醒矛盾/歧义", "原文自相矛盾时沉默", "把风险提前暴露"],
        ["保留关键数字", "概括时丢掉“一式两份”“不超过 5000 元”", "保留办事真正需要的细节"],
    ],
    widths=[3.4, 7.0, 6.2],
    font_size=9.4,
    first_col_bold=True,
)

h2("8.3　输出结构设计")
body("九个字段对应界面上的六个区块，一一映射，不做二次猜测：")
table(
    ["字段", "界面位置", "为空时的处理"],
    [
        ["title / summary", "结果头部", "标题兜底“未命名通知”，摘要显示“未明确”"],
        ["target", "适用对象卡片", "“未明确”"],
        ["requirements / materials", "报名条件 / 所需材料", "显示“原文未明确列出……”"],
        ["deadlines", "重要时间（标签组）", "显示一行“原文未明确时间节点”"],
        ["steps", "操作流程（编号）", "显示“原文未给出明确的操作流程”"],
        ["tasks", "待办事项（可勾选）", "缺失时按 steps 兜底生成"],
        ["warnings", "注意事项（黄色卡片）", "显示“本次未发现明显需要注意的地方”"],
    ],
    widths=[4.4, 6.6, 5.6],
    font_size=9.4,
    first_col_bold=True,
)

# ============================== 九 ==============================
h1("九、数据与隐私")

bullet("通知原文仅在本次请求中发送给 DeepSeek，服务端不落库、不写日志正文。")
bullet("分析结果与勾选状态保存在浏览器 localStorage，不上传服务器；用户可单条删除或一键清空。")
bullet("产品不含账号体系，不采集姓名、学号、手机号等个人信息。")
bullet("若通知中含个人信息（如名单、联系方式），建议粘贴前自行删除；产品说明页已给出该提示。")
bullet("本地服务仅监听 127.0.0.1，同一局域网内的其他设备无法访问。")

# ============================== 十 ==============================
h1("十、测试过程与结果")

h2("10.1　测试方法")
body("测试分为三层，全部为本次真实执行，命令与输出可复现：")
bullet("自动化测试：python3 tests/test_pipeline.py，覆盖 JSON 解析、字段规范化、上游错误映射、真实 HTTP 接口，共 49 项断言。")
bullet("接口级测试：curl 直接打 /api/health、/api/analyze，验证状态码与错误码。")
bullet("界面级测试：用无头 Chrome 加载真实页面，截图检查空状态、结果态、错误态、历史记录弹窗。")

h2("10.2　自动化测试结果")
table(
    ["测试组", "覆盖内容", "用例数", "结果"],
    [
        ["A. JSON 提取", "直接 JSON、代码块、前后夹带文字、字符串内含花括号、非法输入、空输入、数组输入", "7", "全部通过"],
        ["B. 字段规范化", "完整数据、空对象、字符串→数组、字典→时间列表、缺 tasks 兜底、None→未明确、别名", "12", "全部通过"],
        ["C. 调用链路", "正常返回、用量统计、response_format、提示词下发、代码块、解释文字、自我修复、两次失败、401/402/429/500、断网、超时、无 Key", "22", "全部通过"],
        ["D. HTTP 接口", "健康检查、分析 200、空/短/长 400、乱输出 502、首页、前端不含密钥", "8", "全部通过"],
    ],
    widths=[2.8, 9.2, 2.0, 2.6],
    font_size=9.4,
    first_col_bold=True,
)
caption("表 2　自动化测试汇总：49 / 49 通过")

h2("10.3　场景测试（对应任务书要求）")
table(
    ["场景", "输入特征", "预期", "实测结果"],
    [
        ["测试一", "含报名时间、人数、材料要求的完整通知", "四类信息齐全，待办可勾选", "通过：真实调用输出 4 个时间节点、4 项材料、3 步流程、13 条待办"],
        ["测试二", "无明确截止日期的通知", "时间字段显示“未明确”，不编造日期", "通过：接口与界面均以“未明确/待定”呈现，normalize 有专项断言"],
        ["测试三", "含多个时间节点（提交/初审/答辩/公示）", "全部列出，顺序正确", "通过：四个节点分别生成时间标签"],
        ["测试四", "空内容", "前端拦截，不发请求", "通过：就地提示“请先粘贴一份校园通知”"],
        ["测试五", "模拟 API 失败（401/402/429/500/超时/断网）", "给出对应提示，不产生假结果", "通过：六类错误全部映射为独立提示文案"],
    ],
    widths=[1.8, 5.2, 4.4, 5.2],
    font_size=9.3,
    first_col_bold=True,
)

h2("10.4　界面验收")
image(os.path.join(SHOTS, "05-nokey.png"), 14.6, "图 3　未配置 Key 时的错误态：说明原因、给出三步配置方法，不展示任何模拟结果")
image(os.path.join(SHOTS, "04-history.png"), 13.0, "图 4　历史记录：回看、单条删除、全部清空")

h2("10.5　真实 API 调用验证")
body("配置 Key 后完成了一次真实调用（原文为内置示例通知，约 1500 字），记录如下：")
table(
    ["指标", "实测结果"],
    [
        ["鉴权自检", "python3 server.py --check → [√] 调用成功（501 ms，65 tokens）"],
        ["单次分析耗时", "模型端 3.2 秒；浏览器到本地服务往返 3.8 秒"],
        ["token 用量", "854 提示 + 784 生成 = 1638 tokens"],
        ["JSON 解析", "首次即成功，未触发修复重试（attempts = 1）"],
        ["输出完整度", "4 个时间节点 / 4 项材料 / 3 步流程 / 13 条待办 / 7 条注意事项"],
        ["编造检查", "输出中的所有数字均能在原文中找到对应，0 处编造"],
    ],
    widths=[3.6, 12.6],
    font_size=9.8,
    first_col_bold=True,
)
body("值得单独说明的一点：模型把“申报材料提交”完整保留为“11 月 10 日—11 月 24 日 17:00，逾期不再受理”，"
     "没有概括成“11 月下旬”——这正是提示词里“保留关键数字和时间”这条约束在起作用。")
body("仍未覆盖：多用户并发、超过 20000 字的超长文本分片、模型版本切换后的稳定性。")

# ============================== 十一 ==============================
h1("十一、团队分工")

body("团队共 5 人，按下表分工。职责与交付物一一对应，可在答辩时逐项说明。")
table(
    ["角色", "职责", "对应交付物", "姓名"],
    [
        ["队长 / 产品", "需求定义、选题收敛、验收把关、答辩主讲", "产品定义、答辩稿", "成员 A"],
        ["开发 A", "后端 server.py、DeepSeek 接入、JSON 容错", "可运行服务、测试用例", "成员 B"],
        ["开发 B", "前端页面、交互逻辑、状态与历史记录", "网页应用", "成员 C"],
        ["设计 / 文档", "视觉规范、界面走查、项目说明文档", "样式、说明文档", "成员 D"],
        ["演示 / 视频", "演示脚本、录屏、剪辑", "演示视频、讲解稿", "成员 E"],
    ],
    widths=[2.6, 7.0, 4.4, 2.6],
    font_size=9.5,
    first_col_bold=True,
)

# ============================== 十二 ==============================
h1("十二、项目创新点")
rich([("1. 把“理解”变成“可执行对象”。", True),
      ("同类工具输出一段摘要，本产品输出的是带勾选框、可导出、可留档的行动清单——"
       "从“读完了”走到“办完了”，这是定位上的差异。", False)], indent=True)
rich([("2. 不确定性的显式建模。", True),
      ("“未明确”不是兜底文案，而是产品的一等功能：时间未明确会标灰、条件口径不清会进注意事项、"
       "并明确提示“以学校官方通知为准”。这比给一个漂亮但错误的答案更有价值。", False)], indent=True)
rich([("3. 结构容错做成工程能力。", True),
      ("大模型不返回 JSON 是常态。三层解析 + 一次自我修复 + 字段规范化，使解析成功率显著高于“直接 JSON.parse”，"
       "且失败时保留模型原始片段供排查。", False)], indent=True)
rich([("4. 零依赖、可复现的交付形态。", True),
      ("不依赖 npm、不依赖数据库，系统自带 Python 即可运行，一条命令启动。"
       "对“要现场演示”的比赛场景，稳定性本身就是竞争力。", False)], indent=True)

# ============================== 十三 ==============================
h1("十三、应用价值")
bullet("对学生：把处理一条通知的 15—20 分钟压缩到 1 分钟以内，降低漏材料、错过截止的概率。")
bullet("对班委与辅导员：结果可一键复制成规范转述稿，减少“通知转达失真”。")
bullet("对学校：通知的“最后一公里”问题得到缓解，学生咨询量下降。")
bullet("可迁移性：把提示词与字段结构替换掉，即可迁移到“实验要求解读”“合同要点提取”“公告摘要”等场景。")
body("以上为定性判断。产品尚无真实用户规模数据，本文档不做任何效果量化承诺。")

# ============================== 十四 ==============================
h1("十四、总结与展望")

h2("14.1　已完成")
body("一个可以真实运行、真实调用 DeepSeek 的本地 Web 应用：输入通知 → 结构化分析 → 可勾选待办 → 复制导出 → 历史留档，"
     "并覆盖 12 类异常场景，49 项自动化测试全部通过。")

h2("14.2　已知不足")
bullet("单机单用户，无账号体系，历史记录仅存在于本机浏览器。")
bullet("长通知（超过 12000 字）容易丢失细节，尚未实现自动分片与二次合并。")
bullet("待办事项只能勾选，不能设置提醒时间或同步到系统日历。")
bullet("未对模型输出做事实性二次校验（例如用正则回查原文日期是否确实存在）。")

h2("14.3　下一步计划")
table(
    ["优先级", "计划", "预期收益"],
    [
        ["P0", "用真实 Key 跑通端到端，并固化 10 条回归样本", "确认线上可用性"],
        ["P0", "加入“原文日期回查”：输出中的日期必须在原文出现，否则标红", "进一步压制编造"],
        ["P1", "长文本自动分片 + 结果合并", "支持 2 万字以上通知"],
        ["P1", "待办导出为 .ics 日历文件", "从清单走到提醒"],
        ["P2", "支持多通知对比（同一事项的不同版本）", "解决渠道版本不一致"],
    ],
    widths=[2.0, 8.6, 6.0],
    font_size=9.4,
    first_col_bold=True,
)

# ============================== 附录 ==============================
h1("附录 A　AI 工具使用记录与人工核查")

h2("A.1　AI 参与方式（如实说明）")
body("本项目在 AI 编程助手的协助下完成。人类需求方负责提出需求、定义验收标准、执行测试与最终确认；"
     "AI 助手负责环境检查、代码编写、测试用例编写与文档初稿。所有代码均经过实际运行验证，"
     "不存在“生成后未运行即交付”的部分。")

table(
    ["环节", "AI 参与内容", "人工核查动作"],
    [
        ["环境检查", "检测系统版本、运行时、网络与 API 可达性", "确认结论与本机实际一致"],
        ["后端实现", "编写 server.py：路由、DeepSeek 调用、JSON 容错、错误码", "逐段阅读关键函数；用 curl 实测各错误分支"],
        ["前端实现", "编写 index.html / styles.css / app.js", "浏览器实际打开截图，检查空态、结果态、错误态、弹窗"],
        ["测试", "编写 49 项自动化测试并执行", "查看测试输出；对失败项定位并修复（本次修复 2 处）"],
        ["文档", "生成本文档、PPT、演示稿初稿", "核对数据与代码实际行为一致，删除不实表述"],
    ],
    widths=[2.6, 7.6, 6.4],
    font_size=9.4,
    first_col_bold=True,
)

h2("A.2　关键 Prompt（本项目开发过程）")
code_block("""Prompt 1｜需求定义（人类 → AI）
“开发一个 CampusNotice 校园通知解读助手：粘贴通知 → 调用 DeepSeek →
 输出摘要/对象/条件/时间/材料/流程/待办/注意事项；Key 只能在服务端；
 失败必须明确报错，不得用假结果冒充。”

Prompt 2｜容错策略（人类 → AI）
“模型可能返回 Markdown 代码块或前后夹带解释文字。请实现三层解析：
 直接解析、剥离代码块并截取最外层花括号、带着错误输出要求模型自我修复一次。”

Prompt 3｜测试设计（人类 → AI）
“针对 401/402/429/500/超时/断网/无 Key/乱输出 八类失败各写一个用例，
 断言错误码映射正确，且不产生任何伪造数据。”""")

h2("A.3　人工核查记录")
bullet("核查 1：确认浏览器源码与 app.js 中不含任何密钥字符串（已写入自动化断言）。")
bullet("核查 2：确认“未配置 Key”时界面不出现任何示例分析结果，仅显示配置指引。")
bullet("核查 3：确认示例通知首行标注“【示例·模拟数据】本文为产品演示用模拟通知，非真实校内文件”。")
bullet("核查 4：确认所有测试结论与终端输出一致，未夸大测试范围。")
bullet("核查 5：把一次真实模型输出与通知原文逐条比对——4 个时间节点、4 项材料均能在原文找到对应语句，"
       "输出中的每一个数字都出现在原文里。")
bullet("核查 6：真实调用后核对耗时与 token 用量，确认与界面 meta 行显示一致。")

h1("附录 B　运行方式速查")
code_block("""# 1. 进入项目目录
cd campusnotice

# 2. 配置密钥（只需一次）
cp .env.example .env
#    用文本编辑器打开 .env，把 DEEPSEEK_API_KEY 改成你的密钥

# 3. 启动
python3 server.py
#    或双击「启动 CampusNotice.command」

# 4. 浏览器访问
http://127.0.0.1:8787

# 5. 单独验证密钥
python3 server.py --check""")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(14)
set_font(p.add_run("— 本文档所有功能描述与测试结论均对应本次实际运行结果 —"), size=9, color=GRAY)

page_footer()
os.makedirs(os.path.dirname(OUT), exist_ok=True)
doc.save(OUT)
print("saved:", OUT)
