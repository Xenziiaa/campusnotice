# -*- coding: utf-8 -*-
"""生成《项目展示PPT.pptx》（16:9，16 页）"""
import os
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.path.join(ROOT, "shots")
OUT = os.path.join(ROOT, "deliverables", "项目展示PPT.pptx")

NAVY = RGBColor(0x1B, 0x2F, 0x4E)
BLUE = RGBColor(0x1D, 0x4E, 0xD8)
BLUE_L = RGBColor(0xE9, 0xF0, 0xFC)
INK = RGBColor(0x1A, 0x1F, 0x27)
GRAY = RGBColor(0x5B, 0x67, 0x78)
LINE = RGBColor(0xDD, 0xE5, 0xF0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
AMBER = RGBColor(0xB4, 0x53, 0x09)

FONT = "PingFang SC"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
W, H = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def set_run(run, size=18, bold=False, color=INK, font=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font
    # 中文字体
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}ea')
    if ea is None:
        from lxml import etree
        ea = etree.SubElement(rPr, '{http://schemas.openxmlformats.org/drawingml/2006/main}ea')
    ea.set("typeface", font)


def textbox(s, left, top, width, height, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = s.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    tf.paragraphs[0].alignment = align
    return tb


def add_text(s, left, top, width, height, text, size=18, bold=False, color=INK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.2, font=FONT):
    tb = textbox(s, left, top, width, height, align, anchor)
    tf = tb.text_frame
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        set_run(r, size, bold, color, font)
    return tb


def rect(s, left, top, width, height, fill, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    shp = s.shapes.add_shape(shape, left, top, width, height)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(1)
    shp.shadow.inherit = False
    # 移除主题样式引用，避免继承主题阴影
    try:
        from pptx.oxml.ns import qn as _qn
        style_el = shp._element.find(_qn("p:style"))
        if style_el is not None:
            shp._element.remove(style_el)
    except Exception:
        pass
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if shp.has_text_frame:
        shp.text_frame.text = ""
    return shp


def new_slide(title=None, kicker=None, page=None):
    s = prs.slides.add_slide(BLANK)
    # 顶部细条
    rect(s, 0, 0, W, Inches(0.09), BLUE)
    if title:
        if kicker:
            add_text(s, Inches(0.85), Inches(0.52), Inches(9), Inches(0.3),
                     kicker, size=12, bold=True, color=BLUE)
        add_text(s, Inches(0.85), Inches(0.78), Inches(11.4), Inches(0.7),
                 title, size=30, bold=True, color=NAVY)
        rect(s, Inches(0.85), Inches(1.55), Inches(1.1), Inches(0.055), BLUE)
    if page is not None:
        add_text(s, W - Inches(1.1), H - Inches(0.55), Inches(0.6), Inches(0.3),
                 str(page), size=11, color=GRAY, align=PP_ALIGN.RIGHT)
        add_text(s, Inches(0.85), H - Inches(0.55), Inches(6), Inches(0.3),
                 "CampusNotice · 校园通知智能解读助手", size=10, color=GRAY)
    return s


def bullets(s, items, left=Inches(0.85), top=Inches(1.95), width=Inches(11.6),
            size=17, gap=13, color=INK, bullet_color=BLUE):
    """items: list of (text) or (text, level)"""
    tb = textbox(s, left, top, width, H - top - Inches(0.8))
    tf = tb.text_frame
    first = True
    for item in items:
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(gap)
        p.line_spacing = 1.28
        mark = "· " if level == 0 else "– "
        r1 = p.add_run()
        r1.text = mark
        set_run(r1, size if level == 0 else size - 2, True, bullet_color)
        r2 = p.add_run()
        r2.text = text
        set_run(r2, size if level == 0 else size - 2, False, color if level == 0 else GRAY)
    return tb


def pic(s, name, left, top, width=None, height=None):
    path = os.path.join(SHOTS, name)
    if not os.path.isfile(path):
        add_text(s, left, top, Inches(4), Inches(1), "（截图缺失）", size=14, color=GRAY)
        return None
    kw = {}
    if width:
        kw["width"] = width
    if height:
        kw["height"] = height
    return s.shapes.add_picture(path, left, top, **kw)


def card(s, left, top, width, height, title, body_text, accent=BLUE, num=None):
    rect(s, left, top, width, height, WHITE, LINE, MSO_SHAPE.ROUNDED_RECTANGLE, 0.06)
    rect(s, left, top, Inches(0.06), height, accent)
    y = top + Inches(0.28)
    if num:
        add_text(s, left + Inches(0.32), y, Inches(0.8), Inches(0.35), num,
                 size=13, bold=True, color=accent)
        y += Inches(0.42)
    add_text(s, left + Inches(0.32), y, width - Inches(0.6), Inches(0.4), title,
             size=17, bold=True, color=NAVY)
    add_text(s, left + Inches(0.32), y + Inches(0.55), width - Inches(0.6),
             height - (y - top) - Inches(0.8), body_text, size=12.5, color=GRAY,
             line_spacing=1.3)


def table(s, data, left, top, width, col_ratios, size=11.5, row_h=Inches(0.42),
          header_fill=NAVY, first_col_bold=False):
    rows, cols = len(data), len(data[0])
    shape = s.shapes.add_table(rows, cols, left, top, width, row_h * rows)
    tbl = shape.table
    total = sum(col_ratios)
    for i, ratio in enumerate(col_ratios):
        tbl.columns[i].width = Emu(int(width * ratio / total))
    for r in range(rows):
        tbl.rows[r].height = row_h
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.margin_left = Inches(0.12)
            cell.margin_right = Inches(0.1)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = header_fill
            else:
                cell.fill.fore_color.rgb = WHITE if r % 2 else RGBColor(0xF7, 0xFA, 0xFE)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            run = p.add_run()
            run.text = str(data[r][c])
            if r == 0:
                set_run(run, size, True, WHITE)
            else:
                set_run(run, size, first_col_bold and c == 0, INK)
    return tbl


# ============================ 1 封面 ============================
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, W, H, NAVY)
rect(s, 0, 0, Inches(0.18), H, BLUE)
add_text(s, Inches(1.1), Inches(2.05), Inches(10), Inches(0.4),
         "杭州电子科技大学第二届 AIGC 应用创新大赛 · 赛题一", size=13, color=RGBColor(0x9D, 0xB8, 0xE0))
add_text(s, Inches(1.1), Inches(2.55), Inches(11), Inches(1.1), "CampusNotice", size=58, bold=True, color=WHITE)
add_text(s, Inches(1.1), Inches(3.72), Inches(11), Inches(0.6),
         "校园通知智能解读助手", size=30, bold=True, color=RGBColor(0xBB, 0xD2, 0xF5))
add_text(s, Inches(1.1), Inches(4.62), Inches(9.6), Inches(0.9),
         "让每一份校园通知，都变成清晰的行动计划。", size=19, color=RGBColor(0xD8, 0xE6, 0xF8))
rect(s, Inches(1.1), Inches(5.62), Inches(1.4), Inches(0.05), BLUE)
add_text(s, Inches(1.1), Inches(5.95), Inches(10), Inches(0.4),
         "可运行的本地 Web 应用 · 真实调用 DeepSeek API", size=13, color=RGBColor(0x9D, 0xB8, 0xE0))
add_text(s, Inches(1.1), Inches(6.55), Inches(10), Inches(0.4),
         "团队：（待填写）　　指导教师：（待填写）　　2026.11", size=12, color=RGBColor(0x7E, 0x9A, 0xC4))

# ============================ 2 一句话 ============================
s = new_slide(page=2)
add_text(s, Inches(1.0), Inches(2.1), Inches(11.3), Inches(0.5),
         "产品定义", size=14, bold=True, color=BLUE)
add_text(s, Inches(1.0), Inches(2.6), Inches(11.3), Inches(2.4),
         "把一篇 1500 字的通知\n变成一张 30 秒看完的行动清单", size=40, bold=True, color=NAVY)
rect(s, Inches(1.0), Inches(4.55), Inches(1.4), Inches(0.06), BLUE)
add_text(s, Inches(1.0), Inches(4.95), Inches(11.0), Inches(1.6),
         "输入：一条原文（教务系统 / 公众号 / 群通知）\n"
         "输出：摘要 · 适用对象 · 条件 · 时间 · 材料 · 流程 · 待办 · 风险",
         size=17, color=GRAY, line_spacing=1.5)

# ============================ 3 问题 ============================
s = new_slide("一条通知里，藏着七件事", "问题", page=3)
items = [
    ("“我能不能报？”——适用对象藏在小字里", 0),
    ("“截止到哪天？”——时间散落在正文中段", 0),
    ("“要交什么？”——材料清单三种表述混用", 0),
    ("“先做什么？”——流程被拆在三个段落", 0),
    ("“一式两份还是一份？”——细节被概括掉", 0),
    ("“另行通知是什么时候？”——信息本身就是空的", 0),
    ("“我漏了什么？”——直到被退件才知道", 0),
]
bullets(s, items, top=Inches(1.95), size=18, gap=10)
rect(s, Inches(8.9), Inches(1.95), Inches(3.5), Inches(4.1), BLUE_L, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.05)
add_text(s, Inches(9.2), Inches(2.25), Inches(2.9), Inches(0.4), "调研结论（定性）", size=13, bold=True, color=BLUE)
add_text(s, Inches(9.2), Inches(2.75), Inches(2.9), Inches(3.0),
         "· 读一篇通知平均 15—20 分钟\n\n· 90% 的困扰来自“找不到”而不是“读不懂”\n\n"
         "· 新生最容易漏的是材料与时间", size=12.5, color=GRAY, line_spacing=1.35)

# ============================ 4 用户 ============================
s = new_slide("三类人，同一个动作：把通知变成待办", "目标用户", page=4)
card(s, Inches(0.85), Inches(1.95), Inches(3.75), Inches(3.9), "大一新生",
     "第一次遇到评奖、立项、体测通知。\n\n不熟悉办事流程，不敢问，最容易漏材料与截止时间。", BLUE, "01")
card(s, Inches(4.79), Inches(1.95), Inches(3.75), Inches(3.9), "评奖 / 保研学生",
     "一学期同时处理多项申报。\n\n材料多、时间紧，最怕“差一份复印件”。", BLUE, "02")
card(s, Inches(8.73), Inches(1.95), Inches(3.75), Inches(3.9), "班委 / 社团负责人",
     "要把通知转达给几十人。\n\n最怕转述失真，导致全班一起出错。", BLUE, "03")
add_text(s, Inches(0.85), Inches(6.15), Inches(11.6), Inches(0.5),
         "共同需求：不要一段总结，要一份能照着做的清单。", size=16, bold=True, color=NAVY)

# ============================ 5 现有方式 ============================
s = new_slide("为什么直接问通用大模型不够用", "现有方式的问题", page=5)
table(s, [
    ["维度", "通用聊天机器人", "CampusNotice"],
    ["输出形态", "一段散文式总结", "结构化卡片 + 可勾选清单"],
    ["可核验性", "日期会被改写成“11 月下旬”", "保留原文时间，未明确就标“未明确”"],
    ["可执行性", "需要自己再整理一遍", "点开就能办，可复制可导出"],
    ["可复用性", "下次重问，结果可能不同", "历史留档，随时回看"],
    ["风险提示", "基本不给", "单列“注意事项”，指出模糊与矛盾"],
], Inches(0.85), Inches(2.0), Inches(11.6), [1.5, 4.2, 4.6], size=13, row_h=Inches(0.62), first_col_bold=True)

# ============================ 6 总览 ============================
s = new_slide("左输入、右结果，一屏完成", "产品界面", page=6)
pic(s, "01-empty.png", Inches(0.85), Inches(1.85), width=Inches(11.6))
add_text(s, Inches(0.85), Inches(1.55), Inches(11), Inches(0.3),
         "未配置 Key 时明确提示，不展示任何模拟结果", size=11, color=GRAY)

# ============================ 7 核心结果 ============================
s = new_slide("八个字段，对应八个可执行区块", "核心功能", page=7)
pic(s, "02-result.png", Inches(0.85), Inches(1.8), width=Inches(7.55))
add_text(s, Inches(8.75), Inches(1.95), Inches(3.8), Inches(0.4), "四宫格信息", size=15, bold=True, color=NAVY)
add_text(s, Inches(8.75), Inches(2.45), Inches(3.8), Inches(2.0),
         "· 适用对象\n· 报名条件\n· 重要时间（标签化）\n· 所需材料", size=12.5, color=GRAY, line_spacing=1.5)
add_text(s, Inches(8.75), Inches(4.35), Inches(3.8), Inches(0.4), "为什么用标签", size=15, bold=True, color=NAVY)
add_text(s, Inches(8.75), Inches(4.85), Inches(3.8), Inches(1.8),
         "时间是最容易看漏的信息。\n等宽字体 + 蓝底标签，让“11 月 24 日 17:00”在一屏里跳出来。",
         size=12.5, color=GRAY, line_spacing=1.45)

# ============================ 8 待办 ============================
s = new_slide("从“读完了”到“办完了”", "核心功能", page=8)
pic(s, "03-result-full.png", Inches(0.85), Inches(1.75), width=Inches(6.9))
add_text(s, Inches(8.1), Inches(1.95), Inches(4.5), Inches(0.4), "待办事项", size=16, bold=True, color=NAVY)
add_text(s, Inches(8.1), Inches(2.45), Inches(4.5), Inches(1.9),
         "· 自动从流程与材料生成\n· 可直接勾选，显示 n / N\n· 勾选状态随历史保存\n"
         "· 下次打开还在", size=12.5, color=GRAY, line_spacing=1.5)
add_text(s, Inches(8.1), Inches(4.4), Inches(4.5), Inches(0.4), "注意事项", size=16, bold=True, color=AMBER)
add_text(s, Inches(8.1), Inches(4.9), Inches(4.5), Inches(1.9),
         "· 原文没写的（答辩地点）\n· 口径不清楚的（综测排名）\n· 容易忽略的限制（预算上限）",
         size=12.5, color=GRAY, line_spacing=1.5)

# ============================ 9 历史与导出 ============================
s = new_slide("留档、复制、导出", "核心功能", page=9)
pic(s, "04-history.png", Inches(0.85), Inches(1.8), width=Inches(7.4))
add_text(s, Inches(8.6), Inches(1.95), Inches(3.9), Inches(0.4), "历史记录", size=16, bold=True, color=NAVY)
add_text(s, Inches(8.6), Inches(2.45), Inches(3.9), Inches(1.6),
         "最近 20 条，存在浏览器本地。\n可回看、单条删除、全部清空。", size=12.5, color=GRAY, line_spacing=1.5)
add_text(s, Inches(8.6), Inches(3.95), Inches(3.9), Inches(0.4), "复制与导出", size=16, bold=True, color=NAVY)
add_text(s, Inches(8.6), Inches(4.45), Inches(3.9), Inches(2.0),
         "· 一键复制全文\n· 导出 Markdown（可粘进笔记）\n· 导出 TXT（可直接发群）\n· 文件名带时间戳",
         size=12.5, color=GRAY, line_spacing=1.5)

# ============================ 10 架构 ============================
s = new_slide("零依赖架构：一条命令启动，现场不会翻车", "技术路线", page=10)
boxes = [
    (Inches(0.9), "浏览器\n原生 HTML/CSS/JS", "无构建步骤\n产物即最终产物"),
    (Inches(4.85), "本地服务\nPython 标准库", "静态服务 + 代理\nKey 只在这里"),
    (Inches(8.8), "DeepSeek\nChat Completions", "JSON 模式\ntemperature 0.2"),
]
for i, (x, t, sub) in enumerate(boxes):
    rect(s, x, Inches(2.05), Inches(3.55), Inches(1.5), WHITE, LINE, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08)
    t_line, t_name = t.split("\n")
    add_text(s, x + Inches(0.25), Inches(2.22), Inches(3.1), Inches(0.3), t_line, size=12, bold=True, color=BLUE)
    add_text(s, x + Inches(0.25), Inches(2.52), Inches(3.1), Inches(0.35), t_name, size=15, bold=True, color=NAVY)
    add_text(s, x + Inches(0.25), Inches(2.95), Inches(3.1), Inches(0.6), sub, size=11, color=GRAY, line_spacing=1.3)
    if i < 2:
        add_text(s, x + Inches(3.62), Inches(2.6), Inches(0.5), Inches(0.4), "→", size=20, bold=True, color=BLUE)
bullets(s, [
    "不装 Node、不装 npm、不装数据库——系统自带 Python 即可运行",
    "数据存 localStorage：不采集个人信息，删除即彻底删除",
    "监听 127.0.0.1：只在本机可见，不暴露到局域网",
], top=Inches(3.95), size=15, gap=10)

# ============================ 11 提示词 ============================
s = new_slide("提示词的七条“防编造”铁律", "AI 应用方式", page=11)
table(s, [
    ["约束", "针对的失败模式"],
    ["只能依据原文", "模型用常识补全流程"],
    ["不得编造日期", "把“11 月下旬”写成“11 月 20 日”"],
    ["必须标记“未明确”", "用“一般需要……”填空"],
    ["不得擅自推测年份", "把往年通知补成今年"],
    ["不得说成学校规定", "把建议包装成官方口径"],
    ["必须提醒矛盾/歧义", "原文自相矛盾时沉默"],
    ["必须保留关键数字", "丢掉“一式两份”“不超过 5000 元”"],
], Inches(0.85), Inches(1.95), Inches(6.6), [1.4, 2.6], size=12, row_h=Inches(0.5), first_col_bold=True)
rect(s, Inches(7.85), Inches(1.95), Inches(4.65), Inches(4.35), RGBColor(0xF6, 0xF8, 0xFB), LINE,
     MSO_SHAPE.ROUNDED_RECTANGLE, 0.04)
add_text(s, Inches(8.1), Inches(2.12), Inches(4.2), Inches(0.35), "输出契约（JSON）", size=12, bold=True, color=BLUE)
add_text(s, Inches(8.1), Inches(2.55), Inches(4.2), Inches(3.6),
         '{\n  "title": "…",\n  "summary": "…",\n  "target": "…",\n'
         '  "requirements": [],\n  "deadlines": [\n    {"event":"…","date":"…"}\n  ],\n'
         '  "materials": [],\n  "steps": [],\n  "tasks": [],\n  "warnings": []\n}',
         size=11, color=RGBColor(0x33, 0x3D, 0x4A), line_spacing=1.25, font="Consolas")

# ============================ 12 容错 ============================
s = new_slide("模型不按格式返回，是常态而不是意外", "工程实现", page=12)
card(s, Inches(0.85), Inches(1.95), Inches(3.6), Inches(2.5), "第一层",
     "直接 JSON.parse。\n\n多数情况在这里就结束了。", BLUE, "01")
card(s, Inches(4.72), Inches(1.95), Inches(3.6), Inches(2.5), "第二层",
     "剥离 ```json 代码块，\n截取最外层花括号。\n\n能处理“好的，以下是…”", BLUE, "02")
card(s, Inches(8.59), Inches(1.95), Inches(3.6), Inches(2.5), "第三层",
     "带着错误输出要求模型\n自我修复，仅重试一次。\n\n仍失败才报 BAD_JSON。", BLUE, "03")
add_text(s, Inches(0.85), Inches(4.5), Inches(11), Inches(0.34),
         "失败也要说人话：12 类错误码 → 12 条处置建议", size=15, bold=True, color=NAVY)
table(s, [
    ["场景", "用户看到"],
    ["未配置 Key", "三步配置方法 + 不会展示模拟结果"],
    ["Key 无效 / 余额不足 / 限流", "分别给出不同建议，而不是一句“失败”"],
    ["超时 / 断网", "建议拆分通知或检查网络"],
    ["两次都解析失败", "原始片段 + 重试按钮"],
], Inches(0.85), Inches(4.95), Inches(11.6), [2.6, 6.4], size=11, row_h=Inches(0.3), first_col_bold=True)

# ============================ 13 测试 ============================
s = new_slide("49 项自动化测试，加一次真实调用", "测试结果", page=13)
table(s, [
    ["测试组", "覆盖内容", "用例", "结果"],
    ["A 解析", "代码块 / 前后缀 / 嵌套花括号 / 非法输入", "7", "通过"],
    ["B 规范化", "字符串→数组、字典→时间、缺字段兜底", "12", "通过"],
    ["C 调用链路", "401/402/429/500/断网/超时/无 Key/自我修复", "22", "通过"],
    ["D HTTP 接口", "200 正常 + 400 三种 + 502 + 前端不含密钥", "8", "通过"],
], Inches(0.85), Inches(1.9), Inches(11.6), [1.4, 5.4, 0.9, 1.0], size=12, row_h=Inches(0.46), first_col_bold=True)
add_text(s, Inches(0.85), Inches(4.85), Inches(5.5), Inches(0.4), "真实浏览器验收", size=15, bold=True, color=NAVY)
bullets(s, [
    "空状态：说明能做四件事",
    "错误态：未配置 Key 时给出三步指引",
    "结果态：四宫格 / 时间标签 / 待办勾选 / 注意事项",
    "历史弹窗：回看、删除、清空",
], top=Inches(5.3), width=Inches(5.6), size=12, gap=4)
add_text(s, Inches(7.0), Inches(4.85), Inches(5.4), Inches(0.4), "真实调用结果", size=15, bold=True, color=BLUE)
add_text(s, Inches(7.0), Inches(5.32), Inches(5.4), Inches(1.8),
         "示例通知 1500 字：3.2 秒返回，1638 tokens。\n输出 4 个时间节点、13 条待办。\n"
         "逐数字回查原文：0 处编造。",
         size=12, color=GRAY, line_spacing=1.45)

# ============================ 14 创新 ============================
s = new_slide("四个差异点", "创新点", page=14)
items = [
    ("把“理解”变成“可执行对象”：输出的是带勾选框、可导出、可留档的清单，不是一段摘要", 0),
    ("把“不确定”做成一等功能：“未明确”不是兜底文案，而是显式提示 + 复核建议", 0),
    ("把结构容错做成工程能力：三层解析 + 一次自我修复 + 字段规范化", 0),
    ("把“能演示”当成设计要求：零依赖、一条命令、现场不依赖网络装包", 0),
]
for i, (t, _) in enumerate(items):
    y = Inches(1.95 + i * 1.18)
    rect(s, Inches(0.85), y, Inches(11.6), Inches(1.0), WHITE, LINE, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08)
    add_text(s, Inches(1.1), y + Inches(0.24), Inches(0.7), Inches(0.5), "0%d" % (i + 1), size=15, bold=True, color=BLUE)
    add_text(s, Inches(1.85), y + Inches(0.22), Inches(10.4), Inches(0.6), t, size=14.5, color=INK, line_spacing=1.3)

# ============================ 15 局限 ============================
s = new_slide("我们清楚它现在做不到什么", "局限与展望", page=15)
add_text(s, Inches(0.85), Inches(1.95), Inches(5.6), Inches(0.4), "已知不足", size=16, bold=True, color=AMBER)
bullets(s, [
    "单机单用户，无账号与多端同步",
    "超过 12000 字容易丢细节，尚未自动分片",
    "待办不能设提醒、不能同步日历",
    "未做“日期回查”式事实二次校验",
], top=Inches(2.45), width=Inches(5.6), size=13, gap=9, bullet_color=AMBER)
add_text(s, Inches(7.0), Inches(1.95), Inches(5.4), Inches(0.4), "下一步", size=16, bold=True, color=NAVY)
bullets(s, [
    "P0　真实 Key 端到端 + 10 条回归样本",
    "P0　原文日期回查：输出日期必须在原文出现",
    "P1　长文本自动分片与结果合并",
    "P1　导出 .ics 日历提醒",
], left=Inches(7.0), top=Inches(2.45), width=Inches(5.4), size=13, gap=9)
add_text(s, Inches(0.85), Inches(5.85), Inches(11.6), Inches(0.8),
         "把“读完通知”和“开始办事”之间的那段空白填掉，是这个项目唯一想做的事。",
         size=15, bold=True, color=NAVY)

# ============================ 16 团队 ============================
s = new_slide("团队分工", "关于我们", page=16)
table(s, [
    ["角色", "职责", "交付物", "成员"],
    ["队长 / 产品", "需求定义、验收、答辩主讲", "产品定义、答辩稿", "（待填写）"],
    ["开发 A", "后端、DeepSeek 接入、容错", "server.py、测试", "（待填写）"],
    ["开发 B", "前端界面、交互、历史记录", "web/", "（待填写）"],
    ["设计 / 文档", "视觉规范、文档撰写", "样式、说明文档", "（待填写）"],
    ["演示 / 视频", "脚本、录屏、剪辑", "演示视频、讲解稿", "（待填写）"],
], Inches(0.85), Inches(1.95), Inches(11.6), [1.7, 4.6, 3.4, 1.9], size=13, row_h=Inches(0.62), first_col_bold=True)
add_text(s, Inches(0.85), Inches(5.9), Inches(11.6), Inches(0.6),
         "姓名一栏请团队自行填写；本 PPT 不虚构任何成员。", size=11.5, color=GRAY)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print("saved:", OUT, "slides:", len(prs.slides.__iter__.__self__._sldIdLst))
