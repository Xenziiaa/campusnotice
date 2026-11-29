# -*- coding: utf-8 -*-
"""生成《视频演讲稿》docx + 纯口播版 md"""
import os
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DOCX = os.path.join(ROOT, "deliverables", "视频演讲稿.docx")
OUT_MD = os.path.join(ROOT, "deliverables", "视频演讲稿.md")

BODY = "宋体"
HEAD = "黑体"
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
BLUE = RGBColor(0x1D, 0x4E, 0xD8)
GRAY = RGBColor(0x6B, 0x77, 0x88)
DARK = RGBColor(0x14, 0x18, 0x1F)
RED = RGBColor(0xB4, 0x1E, 0x1E)

# ----------------------------------------------------------------------------
# 讲稿正文：(时间, 画面提示, 口播文字, 备注)
# ----------------------------------------------------------------------------
SEGMENTS = [
    ("0:00 – 0:15", "满屏展示一份真实校园通知（手机截图或文档），缓慢下滚",
     "这是我上周收到的一条校园通知。一千二百字，四个附件，两个截止日期。"
     "我看完第一遍，还是不确定——材料到底要交几份。",
     ""),

    ("0:15 – 0:45", "保持通知画面，可叠加几行高亮的关键词",
     "这不是个例。一份典型的校园通知里，同时藏着四件事：我能不能报、什么时候截止、"
     "要交什么、先做什么。",
     "停顿半秒再继续下一段。"),

    ("0:45 – 1:02", "切到 CampusNotice 首页，鼠标停在标题上",
     "学校发通知的方式是“告知”，但学生真正需要的是一张“清单”。中间这段落差，就是要填的地方。",
     ""),

    ("1:02 – 1:20", "画面停在两栏界面上，鼠标从左划到右",
     "我们做了 CampusNotice。左边粘贴通知，右边出结果。"
     "它不是聊天机器人——它不跟你对话，它直接给你一份能照着办的清单。",
     ""),

    ("1:20 – 1:35", "点击「载入示例通知」，文本瞬间填满",
     "我先载入一篇示例通知。说明一下，这是产品演示用的模拟数据，不是真实的校内文件，页面上也标注了。",
     "这句“模拟数据”必须说，评审很看重这一点。"),

    ("1:35 – 1:55", "点击「开始智能分析」，出现加载态与秒数",
     "点开始分析。这里是真的在调 DeepSeek，通常三秒左右。等待时的秒数是实时的，没有假进度条。",
     "如果你的网络慢，这句改成“通常十几秒”，不要说死。"),

    ("1:55 – 2:15", "结果页出现，鼠标指向标题与摘要",
     "结果出来了。最上面是标题和一句话摘要，三十秒就能知道这条通知在讲什么。",
     ""),

    ("2:15 – 2:45", "鼠标依次指向「适用对象」「报名条件」「所需材料」",
     "往下四个格子。适用对象——它连“26 级新生可以参与、但不能当负责人”这种限定条件都单独提出来了；"
     "报名条件五条，可以逐条对照；所需材料四项，包括“一式两份”和“预算不超过五千”这种最容易漏的细节。",
     "条数按你屏幕上的实际数字念，见后面「数字核对表」。"),

    ("2:45 – 3:10", "鼠标在「重要时间」四个标签上逐一点过",
     "我把“重要时间”单独放大：四个节点，时间是原文原话，用标签跳出来。"
     "因为漏掉截止日期，是这类事情里代价最高的错误。",
     ""),

    ("3:10 – 3:40", "滚到待办区，勾选第一条，显示 1 / 13",
     "再往下是待办。它从流程和材料里生成了十三条，每一条都能勾。"
     "比如“组建三到五人团队并确定指导教师”，办完了，勾掉——上面显示一杠十三。",
     "这一勾是全场最重要的动作，手要慢，让镜头看清。"),

    ("3:40 – 4:00", "画面停在待办列表，可轻滚一下",
     "这就是它和“一段总结”的区别：它给你的是可以一条条划掉的东西。"
     "勾选状态会跟着历史记录保存，下次打开还在。",
     ""),

    ("4:00 – 4:25", "滚到「注意事项」黄色卡片",
     "最后是注意事项。原文没写答辩地点；预算能不能调整没说；“综测排名前 50%”按什么口径统计，也没说。",
     ""),

    ("4:25 – 4:50", "保持注意事项画面",
     "我们特意把“不确定”做成一个功能。提示词里明确要求：原文没有的必须标“未明确”，"
     "不许猜、不许补年份、不许说成学校规定。"
     "一个看起来漂亮但编出来的答案，比“我不知道”危险得多。",
     ""),

    ("4:50 – 5:05", "点击「导出 Markdown」，再点「历史记录」",
     "结果可以一键复制，也能导出 Markdown 或 TXT，直接发到班级群。"
     "所有分析都留在历史记录里，最近二十条，存在本机浏览器，不上传服务器，随时可以删。",
     ""),

    ("5:05 – 5:20", "可切回一段失败提示画面（可选，时间不够就跳过）",
     "技术上我们还做了一件事：模型不按 JSON 返回是常态，我们有三层解析和一次自动修复，"
     "失败时明确告诉你失败在哪，不会拿假结果糊弄你。",
     "这句是加分项，时间紧可以删。"),

    ("5:20 – 5:45", "画面回到首页或团队页",
     "当然它现在还很初级：单机运行、不能同步、超长通知会丢细节。"
     "下一步我们想做“日期回查”——输出里的每一个日期，必须在原文里真的出现过。",
     "主动说局限，评审反而加分。"),

    ("5:45 – 5:55", "定格在标题页",
     "我们要补的，就是“读完通知”和“开始办事”之间那段空白。谢谢。",
     ""),
]

# ----------------------------------------------------------------------------
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2.4)
sec.top_margin = Cm(2.2)
sec.bottom_margin = Cm(2.2)


def set_font(run, name=BODY, size=12, bold=False, color=DARK, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), name)


def h1(text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after = Pt(8)
    pf.keep_with_next = True
    set_font(p.add_run(text), HEAD, 15, True, BLUE)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "BFD0E8")
    pbdr.append(bottom)
    pPr.append(pbdr)


def h2(text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    set_font(p.add_run(text), HEAD, 12, True, NAVY)


def para(text, size=11.5, color=DARK, before=0, after=6, spacing=1.7,
         indent=False, bold=False, italic=False, align=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = spacing
    if indent:
        pf.left_indent = Cm(0.6)
    if align:
        p.alignment = align
    set_font(p.add_run(text), BODY, size, bold, color, italic)
    return p


def bullet(text, size=11.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Pt(size * 2)
    pf.first_line_indent = Pt(-size)
    pf.space_before = Pt(0)
    pf.space_after = Pt(3)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.5
    set_font(p.add_run("· "), BODY, size, True, BLUE)
    set_font(p.add_run(text), BODY, size)
    return p


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def table(headers, rows, widths, font_size=9.5, first_col_bold=False):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(layout)
    for i, text in enumerate(headers):
        c = t.rows[0].cells[i]
        c.text = ""
        shade(c, "E8EEF7")
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        set_font(p.add_run(text), HEAD, font_size, True)
    trPr = t.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for row in rows:
        cells = t.add_row().cells
        for i, text in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            set_font(p.add_run(str(text)), BODY, font_size, first_col_bold and i == 0)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


# ------------------------------- 封面 -------------------------------
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(50)
set_font(p.add_run("CampusNotice · 校园通知智能解读助手"), HEAD, 12, False, GRAY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after = Pt(4)
set_font(p.add_run("演示视频 逐字演讲稿"), HEAD, 26, True, NAVY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("示例队伍　·　指导教师：指导教师　·　2026.11"), BODY, 11, False, GRAY)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(10)
p.paragraph_format.space_after = Pt(16)
set_font(p.add_run("全文约 900 字　|　正常语速约 4 分 40 秒　|　留 20 秒余量"), BODY, 10.5, False, GRAY)

# ------------------------------- 使用说明 -------------------------------
h1("一、怎么用这份稿子")
bullet("正文按时间切成 18 段，每段前面有【画面】提示——黑字念出来，灰字是动作。")
bullet("每段单独录、单独剪，卡了就重录这一段，不用整条重来。")
bullet("时间轴会随语速漂移，不用死抠；总时长控制在 5 分钟以内即可。")
bullet("带数字的地方（几条待办、几个时间节点）录制时必须按屏幕实际显示改口，见第五节。")
bullet("第五节的「纯口播版」没有任何提示符号，可以全选复制到提词器里连续念。")

h2("录制前 3 件事（5 分钟）")
para("① 终端执行 python3 server.py --check，看到 [√] 调用成功 再开录。", size=11)
para("② 重启服务，浏览器打开 127.0.0.1:8787，确认右上角是绿色「已连接 DeepSeek」。", size=11)
para("③ 清一次历史记录（点「历史记录」→「清空全部」），画面更干净。", size=11)

# ------------------------------- 时间轴 -------------------------------
h1("二、时间轴总表")
table(
    ["时间", "这一段在干什么", "画面重点"],
    [
        ["0:00 – 0:15", "开场：一条真实的通知", "通知原文"],
        ["0:15 – 0:45", "痛点：通知里藏着四件事", "高亮关键词"],
        ["0:45 – 1:02", "转折：告知 vs 清单", "转场到首页"],
        ["1:02 – 1:20", "一句话讲清产品是什么", "两栏界面"],
        ["1:20 – 1:35", "载入示例（声明模拟数据）", "点击按钮"],
        ["1:35 – 1:55", "点击分析，真实调用", "加载态 + 秒数"],
        ["1:55 – 2:15", "标题与摘要", "结果页顶部"],
        ["2:15 – 2:45", "四宫格：对象 / 条件 / 材料", "鼠标依次指过"],
        ["2:45 – 3:10", "重要时间（重点段）", "四个时间标签"],
        ["3:10 – 3:40", "待办 + 勾选（最重要动作）", "勾第一条，显示 1/13"],
        ["3:40 – 4:00", "待办的价值：可划掉、可留档", "列表轻滚"],
        ["4:00 – 4:25", "注意事项：三个原文没说的事", "黄色卡片"],
        ["4:25 – 4:50", "把“不确定”做成功能", "保持画面"],
        ["4:50 – 5:05", "复制 / 导出 / 历史", "点导出、开历史"],
        ["5:05 – 5:20", "技术细节：三层容错（可选）", "失败提示画面"],
        ["5:20 – 5:45", "局限 + 下一步", "回首页"],
        ["5:45 – 5:55", "收尾一句话", "标题页定格"],
    ],
    [3.2, 7.4, 5.6],
    font_size=9.5,
)

# ------------------------------- 分镜逐字稿 -------------------------------
h1("三、分镜逐字稿")
para("【黑字念出来，灰字是做动作】", size=10, color=GRAY, italic=True, after=10)

for i, (t, cue, text, note) in enumerate(SEGMENTS, 1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(2)
    pf.keep_with_next = True
    set_font(p.add_run("%02d　" % i), HEAD, 10, True, GRAY)
    set_font(p.add_run(t), HEAD, 10, True, BLUE)
    set_font(p.add_run("　　【画面】" + cue), BODY, 9, False, GRAY, True)

    p2 = doc.add_paragraph()
    pf2 = p2.paragraph_format
    pf2.space_before = Pt(2)
    pf2.space_after = Pt(4 if note else 8)
    pf2.left_indent = Cm(0.7)
    pf2.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf2.line_spacing = 1.9
    set_font(p2.add_run(text), BODY, 13.5)

    if note:
        p3 = doc.add_paragraph()
        pf3 = p3.paragraph_format
        pf3.space_before = Pt(0)
        pf3.space_after = Pt(8)
        pf3.left_indent = Cm(0.7)
        set_font(p3.add_run("※ " + note), BODY, 9.5, False, RED, True)

doc.add_page_break()

# ------------------------------- 数字核对 -------------------------------
h1("四、录制前必看：四处要按屏幕实际数字改口")
para("大模型每次输出不完全一样，稿子里的数字是上一次真实运行的结果。录制时先看一眼屏幕，再开口。", after=8)
table(
    ["稿子里写的", "录制时核对什么", "如果不一样"],
    [
        ["“报名条件五条”", "「报名条件」卡片里有几条", "直接改口成实际条数"],
        ["“所需材料四项”", "「所需材料」卡片里有几项", "同上"],
        ["“四个时间节点”", "「重要时间」里有几个标签", "同上"],
        ["“生成了十三条待办”", "待办标题右侧的“x / N”里的 N", "改成实际数字"],
        ["“一杠十三”", "勾完第一条后显示的进度", "改成“一杠 N”"],
    ],
    [4.6, 7.0, 4.8],
    font_size=10,
    first_col_bold=True,
)
para("口诀：宁可说“十几条”，也不要念一个和屏幕对不上的数字。", size=11, bold=True, color=RED, before=8)

# ------------------------------- 纯口播版 -------------------------------
h1("五、纯口播版（可直接复制进提词器）")
para("删掉了所有画面提示和备注，可以连续念。", size=10, color=GRAY, italic=True, after=10)

for i, (t, cue, text, note) in enumerate(SEGMENTS, 1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(9)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.9
    set_font(p.add_run(text), BODY, 13)

doc.add_page_break()

# ------------------------------- 录制参数 -------------------------------
h1("六、录制与技术参数")
h2("画面")
bullet("1080p 全屏录屏；浏览器按 ⌘ + Shift + B 隐藏书签栏，画面更干净。")
bullet("鼠标移动放慢，点击前停顿半秒，让镜头看清点了哪里。")
bullet("结果页滚动要慢，每屏停留 2 秒以上；评委要能看清字。")
bullet("不要加速、不要跳剪——加速会让“真实调用”看起来像摆拍。")

h2("声音")
bullet("耳机麦克风，房间关窗，离麦 15 厘米左右。")
bullet("不加 BGM，或压到 10% 以下，绝不能盖过人声。")
bullet("一句话一换气，不要一口气念三段，听感会紧。")

h2("导出")
bullet("H.264 / MP4，1080p，码率 5—8 Mbps，文件控制在 80 MB 以内（要求 ≤100 MB）。")
bullet("加中文字幕（剪映可一键识别），专有名词手动改：CampusNotice、DeepSeek、JSON。")
bullet("文件名：CampusNotice_03_演示视频_示例队伍.mp4")

h2("卡壳了怎么办")
para("每段单独录。念错了就停两秒、深呼吸、从这一段的开头重来，后期在时间轴上剪掉。"
     "不要试图“接着错的往下念”，气口会乱。", size=11)

# ------------------------------- 备答 -------------------------------
h1("七、现场可能被追问（备答口径）")
table(
    ["问题", "回答要点"],
    [
        ["这和直接把通知发给 ChatGPT 有什么区别？",
         "三条：输出是结构化可勾选清单，不是散文；原文没有的会标“未明确”，不编；结果能留档、能导出、能回看。"],
        ["AI 提取错了怎么办？",
         "提示词里有七条硬约束；缺字段显示“未明确”而不是空白；页面写明“以学校官方通知为准”。下一版加日期回查。"],
        ["为什么不用 React？",
         "有意的取舍：比赛现场最怕跑不起来。零依赖、一条命令启动，稳定性优先于技术栈先进。"],
        ["真实用户有多少？",
         "原型阶段，没有真实用户数据，不做效果承诺。下一步先在班级内试用 20 人收集反馈。"],
        ["Key 会不会泄露？",
         "只在服务端读取，前端只调本机接口；自动化测试里有一条断言专门检查前端不含密钥。"],
    ],
    [5.4, 11.0],
    font_size=9.5,
    first_col_bold=True,
)

para("— 讲稿到此为止，剩下的靠录 —", size=9, color=GRAY, before=16, align=WD_ALIGN_PARAGRAPH.CENTER)

# 页脚
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
r = OxmlElement("w:r")
tt = OxmlElement("w:t")
tt.text = "1"
r.append(tt)
fld.append(r)
fp._p.append(fld)
for run in fp.runs:
    set_font(run, BODY, 9, False, GRAY)

os.makedirs(os.path.dirname(OUT_DOCX), exist_ok=True)
doc.save(OUT_DOCX)

# ------------------------------- md 版 -------------------------------
lines = ["# CampusNotice 演示视频 · 逐字演讲稿", "",
         "示例队伍 · 指导教师：指导教师 · 2026.11", "",
         "全文约 900 字，正常语速约 4 分 40 秒。", "",
         "---", "", "## 分镜逐字稿", ""]
for i, (t, cue, text, note) in enumerate(SEGMENTS, 1):
    lines.append("### %02d　%s" % (i, t))
    lines.append("")
    lines.append("`【画面】%s`" % cue)
    lines.append("")
    lines.append("> %s" % text)
    lines.append("")
    if note:
        lines.append("*%s*" % note)
        lines.append("")
lines += ["---", "", "## 纯口播版（连续朗读）", ""]
for i, (t, cue, text, note) in enumerate(SEGMENTS, 1):
    lines.append("**%s**  " % t)
    lines.append(text)
    lines.append("")
lines += ["---", "", "## 录制前核对", "",
          "- 「报名条件」条数、 「所需材料」项数、 「重要时间」节点数、待办总数 N — 全部按屏幕实际数字念",
          "- 宁可说“十几条”，也不要念一个和屏幕对不上的数字", ""]
with open(OUT_MD, "w", encoding="utf-8") as fh:
    fh.write("\n".join(lines))

print("saved:", OUT_DOCX)
print("saved:", OUT_MD)
print("段落数:", len(SEGMENTS), "| 字数约:", sum(len(s[2]) for s in SEGMENTS))
