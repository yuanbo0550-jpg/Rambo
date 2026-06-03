#!/usr/bin/env python3
"""生成 GB 34660-2017 与 GB 34660-2026 对比分析 PPT"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── 配色方案 ──
C_DARK = RGBColor(0x0F, 0x17, 0x2A)          # 深蓝黑背景
C_PRIMARY = RGBColor(0x00, 0xB4, 0xD8)        # 主色：科技蓝
C_ACCENT = RGBColor(0x00, 0xE5, 0xA0)         # 强调：青绿
C_WARN = RGBColor(0xF5, 0xA6, 0x23)           # 警告：琥珀
C_RED = RGBColor(0xEF, 0x44, 0x44)            # 删除/红色
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT_GRAY = RGBColor(0x94, 0xA3, 0xB8)
C_DARK_CARD = RGBColor(0x1A, 0x24, 0x3A)
C_DARK_CARD2 = RGBColor(0x16, 0x21, 0x33)
C_BORDER = RGBColor(0x2A, 0x3A, 0x55)

prs = Presentation()
prs.slide_width = Inches(13.333)   # 16:9 宽屏
prs.slide_height = Inches(7.5)


def add_bg(slide, color=C_DARK):
    """填充幻灯片背景"""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_accent_bar(slide, left, top, width, height, color=C_PRIMARY):
    """装饰色条"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 color=C_WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    """添加文本框"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_rich_text_box(slide, left, top, width, height, lines, font_name='Microsoft YaHei'):
    """添加多行富文本框, lines = [(text, size, color, bold), ...]"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        text, size, color, bold = line[0], line[1], line[2], line[3]
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = text
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.space_after = Pt(line[4] if len(line) > 4 else 4)
    return txBox


def add_card(slide, left, top, width, height, color=C_DARK_CARD, radius=None):
    """圆角矩形卡片"""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.color.rgb = C_BORDER
    shape.line.width = Pt(0.5)
    return shape


def add_table(slide, left, top, width, height, rows, cols, data, col_widths=None):
    """添加格式化表格, data: [[(text, color, bold), ...], ...]"""
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table

    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = w

    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            # 填充
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C_PRIMARY
            elif r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C_DARK_CARD
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C_DARK_CARD2
            # 边框
            cell.margin_left = Pt(8)
            cell.margin_right = Pt(8)
            cell.margin_top = Pt(4)
            cell.margin_bottom = Pt(4)

            entry = data[r][c]
            text, color, bold = entry[0], entry[1], entry[2]
            p = cell.text_frame.paragraphs[0]
            p.text = text
            p.font.size = Pt(13)
            p.font.color.rgb = color
            p.font.bold = bold
            p.font.name = 'Microsoft YaHei'
            p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT
    return table_shape


def add_slide_number(slide, num):
    add_text_box(slide, Inches(12.3), Inches(7.05), Inches(0.8), Inches(0.35),
                 str(num), font_size=11, color=C_LIGHT_GRAY, alignment=PP_ALIGN.RIGHT)


def add_section_title(slide, title, subtitle=None):
    """统一章节标题"""
    add_accent_bar(slide, Inches(0.8), Inches(1.0), Inches(0.06), Inches(0.5), C_PRIMARY)
    add_text_box(slide, Inches(1.05), Inches(0.88), Inches(10), Inches(0.75),
                 title, font_size=32, color=C_WHITE, bold=True)
    if subtitle:
        add_text_box(slide, Inches(1.05), Inches(1.55), Inches(10), Inches(0.4),
                     subtitle, font_size=14, color=C_LIGHT_GRAY)


# ════════════════════════════════════════════════════════
# Slide 1: 封面
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide)

# 顶部装饰线
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
# 侧边装饰
add_accent_bar(slide, Inches(0), Inches(0), Inches(0.06), Inches(7.5), C_PRIMARY)

# 标题
add_text_box(slide, Inches(1.5), Inches(1.8), Inches(10.5), Inches(1.2),
             'GB 34660 标准对比分析', font_size=48, color=C_WHITE, bold=True)
# 副标题
add_text_box(slide, Inches(1.5), Inches(2.9), Inches(10.5), Inches(0.8),
             '2017 版 vs 2026 版 — 差异与共性解读', font_size=24, color=C_PRIMARY)
# 分隔线
add_accent_bar(slide, Inches(1.5), Inches(3.7), Inches(3), Inches(0.04), C_ACCENT)
# 说明
add_rich_text_box(slide, Inches(1.5), Inches(4.1), Inches(10), Inches(2.5), [
    ('道路车辆 电磁兼容性要求和试验方法', 18, C_LIGHT_GRAY, False, 8),
    ('Road Vehicles — Electromagnetic Compatibility Requirements and Test Methods', 14, RGBColor(0x64, 0x7A, 0x8C), False, 16),
    ('适用车型：M / N / L 类  |  L类除外：O / T 类参照执行', 13, C_LIGHT_GRAY, False, 6),
    ('编制单位：全国汽车标准化技术委员会（SAC/TC 114）', 13, C_LIGHT_GRAY, False, 6),
])
add_text_box(slide, Inches(1.5), Inches(6.2), Inches(10), Inches(0.5),
             '2026 年 7 月  |  电磁兼容（EMC）领域  |  专家参考', font_size=14, color=RGBColor(0x64, 0x7A, 0x8C))
add_slide_number(slide, 1)

# ════════════════════════════════════════════════════════
# Slide 2: 目录
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '目  录', 'CONTENTS')

toc_items = [
    ('01', '标准基本信息对比', '发布日期 · 实施日期 · 归口单位 · 国际对标'),
    ('02', '核心变化总览', '七大维度变化速览'),
    ('03', '辐射发射限值变化', '窄带辐射发射 · 限值收紧详情'),
    ('04', '抗扰度要求变化', '高频段扩展 · 场强要求'),
    ('05', '试验方法变化', '删除的方法 · 新增的方法'),
    ('06', 'ESA 瞬态传导抗扰度', '脉冲调整 · 功能状态要求'),
    ('07', '型式检验与判定', '同一型式判定技术条件'),
    ('08', '过渡期安排', 'M/N类 · L类 执行时间表'),
    ('09', '相同之处', '两版标准的延续性内容'),
    ('10', '总结与建议', '应对策略'),
]

for i, (num, title, desc) in enumerate(toc_items):
    row = i % 5
    col = i // 5
    x = Inches(1.0 + col * 6.2)
    y = Inches(2.3 + row * 1.02)

    add_text_box(slide, x, y, Inches(0.65), Inches(0.55),
                 num, font_size=28, color=C_PRIMARY, bold=True)
    add_accent_bar(slide, x + Inches(0.7), y + Inches(0.15), Inches(0.04), Inches(0.32), C_PRIMARY)
    add_text_box(slide, x + Inches(0.9), y, Inches(4.5), Inches(0.4),
                 title, font_size=17, color=C_WHITE, bold=True)
    add_text_box(slide, x + Inches(0.9), y + Inches(0.38), Inches(4.5), Inches(0.3),
                 desc, font_size=11, color=C_LIGHT_GRAY)

add_slide_number(slide, 2)

# ════════════════════════════════════════════════════════
# Slide 3: 基本信息对比
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '01  标准基本信息对比', 'Basic Information Comparison')

table_data = [
    [('对比维度', C_WHITE, True), ('GB 34660-2017', C_WHITE, True), ('GB 34660-2026', C_WHITE, True)],
    [('标准全称', C_WHITE, False), ('道路车辆 电磁兼容性要求和试验方法', C_LIGHT_GRAY, False), ('道路车辆 电磁兼容性要求和试验方法', C_LIGHT_GRAY, False)],
    [('标准状态', C_WHITE, False), ('现行（即将被替代）', C_WARN, False), ('即将实施（2027-07-01）', C_ACCENT, True)],
    [('发布日期', C_WHITE, False), ('2017 年 11 月 1 日', C_LIGHT_GRAY, False), ('2026 年 2 月 27 日', C_WHITE, False)],
    [('实施日期', C_WHITE, False), ('2018 年 1 月 1 日', C_LIGHT_GRAY, False), ('2027 年 7 月 1 日', C_WARN, True)],
    [('版本属性', C_WHITE, False), ('首次发布', C_LIGHT_GRAY, False), ('第一次修订（替代 2017 版）', C_ACCENT, False)],
    [('国际对标', C_WHITE, False), ('UN R10 第三版', RGBColor(0x64, 0x7A, 0x8C), False), ('UN R10 第七版 + ISO 标准', C_ACCENT, False)],
    [('归口单位', C_WHITE, False), ('SAC/TC 114 全国汽车标准化技术委员会', C_LIGHT_GRAY, False), ('SAC/TC 114 全国汽车标准化技术委员会', C_LIGHT_GRAY, False)],
]

add_table(slide, Inches(1.0), Inches(2.2), Inches(11.3), Inches(4.8),
          len(table_data), len(table_data[0]), table_data,
          col_widths=[Inches(2.8), Inches(4.25), Inches(4.25)])
add_slide_number(slide, 3)

# ════════════════════════════════════════════════════════
# Slide 4: 核心变化总览
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '02  核心变化总览', 'Seven Key Changes at a Glance')

changes = [
    ('🟢', '辐射发射限值收紧', '窄带发射限值大幅收紧\n10m 法明确限值要求'),
    ('🟢', '抗扰度频段扩展', '新增 2GHz ~ 6GHz 频段\n覆盖 5G / 毫米波雷达'),
    ('🔴', '删除过时方法', '广播频段替代法\n800mm 带状线法\n整车 BCI 替代法'),
    ('🟡', '新增混响室法', '整车及 ESA 辐射抗扰度\n可替代测试方案'),
    ('🟡', 'ESA 瞬态脉冲调整', '删除脉冲 4\n新增/调整试验脉冲参数'),
    ('🟢', '型式检验管理', '新增车辆同一型式\n判定技术条件'),
    ('🟡', '术语定义更新', '抗扰度相关功能定义\n扩展至 ADAS / ADS'),
]

for i, (icon, title, desc) in enumerate(changes):
    x = Inches(0.8 + (i % 4) * 3.1)
    y = Inches(2.2 + (i // 4) * 2.45)

    card = add_card(slide, x, y, Inches(2.85), Inches(2.15), C_DARK_CARD)
    add_text_box(slide, x + Inches(0.15), y + Inches(0.15), Inches(2.5), Inches(0.5),
                 f'{icon}  {title}', font_size=16, color=C_WHITE, bold=True)
    add_text_box(slide, x + Inches(0.2), y + Inches(0.7), Inches(2.4), Inches(1.2),
                 desc, font_size=12, color=C_LIGHT_GRAY)

add_slide_number(slide, 4)

# ════════════════════════════════════════════════════════
# Slide 5: 辐射发射限值变化
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '03  辐射发射限值变化', 'Radiated Emission Limits — Narrowband')

# 左侧说明
add_text_box(slide, Inches(0.8), Inches(2.0), Inches(5.5), Inches(0.4),
             '车辆窄带电磁辐射发射限值（10m 法）', font_size=18, color=C_PRIMARY, bold=True)

table_data2 = [
    [('频段', C_WHITE, True), ('2017 版限值', C_WHITE, True), ('2026 版限值', C_WHITE, True), ('变化', C_WHITE, True)],
    [('30 MHz ~ 230 MHz', C_WHITE, False), ('原有宽松限值', C_LIGHT_GRAY, False), ('28 dBμV/m', C_ACCENT, True), ('✅ 收紧', C_ACCENT, False)],
    [('230 MHz ~ 1000 MHz', C_WHITE, False), ('原有宽松限值', C_LIGHT_GRAY, False), ('35 dBμV/m', C_ACCENT, True), ('✅ 收紧', C_ACCENT, False)],
    [('测试方法', C_WHITE, False), ('10m 法 / 3m 法', C_LIGHT_GRAY, False), ('10m 法为主', C_ACCENT, True), ('规范化', C_WARN, False)],
    [('天线极化', C_WHITE, False), ('水平 + 垂直', C_LIGHT_GRAY, False), ('水平 + 垂直', C_LIGHT_GRAY, False), ('一致', C_LIGHT_GRAY, False)],
    [('检波方式', C_WHITE, False), ('峰值 / 准峰值 / 平均值', C_LIGHT_GRAY, False), ('峰值 / 准峰值 / 平均值', C_LIGHT_GRAY, False), ('一致', C_LIGHT_GRAY, False)],
]
add_table(slide, Inches(0.8), Inches(2.5), Inches(7.8), Inches(3.6),
          len(table_data2), len(table_data2[0]), table_data2,
          col_widths=[Inches(2.3), Inches(1.9), Inches(1.8), Inches(1.8)])

# 右侧关键结论
card = add_card(slide, Inches(9.0), Inches(2.5), Inches(3.8), Inches(3.6), C_DARK_CARD)
add_text_box(slide, Inches(9.3), Inches(2.7), Inches(3.2), Inches(0.5),
             '📌 关键影响', font_size=18, color=C_WARN, bold=True)
add_rich_text_box(slide, Inches(9.3), Inches(3.3), Inches(3.2), Inches(2.5), [
    ('限值大幅收紧，整车厂需：', 13, C_WHITE, False, 10),
    ('① 优化电子部件布置', 13, C_LIGHT_GRAY, False, 6),
    ('② 加强屏蔽与滤波设计', 13, C_LIGHT_GRAY, False, 6),
    ('③ 提前摸底测试验证', 13, C_LIGHT_GRAY, False, 6),
    ('④ 关注 PCB 级 EMC', 13, C_LIGHT_GRAY, False, 6),
    ('', 8, C_LIGHT_GRAY, False, 10),
    ('宽带发射限值基本保持不变', 12, C_ACCENT, False, 4),
])
add_slide_number(slide, 5)

# ════════════════════════════════════════════════════════
# Slide 6: 抗扰度要求变化
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '04  抗扰度要求变化', 'Immunity Requirements — Frequency Extension')

# 左侧：频率范围对比
table_data3 = [
    [('试验项目', C_WHITE, True), ('2017 版', C_WHITE, True), ('2026 版', C_WHITE, True)],
    [('整车辐射抗扰度\n(30V/m)', C_WHITE, False),
     ('20 MHz ~ 2 000 MHz', C_LIGHT_GRAY, False),
     ('20 MHz ~ 2 000 MHz\n+ 新增 2 000 ~ 6 000 MHz\n（10 V/m）', C_ACCENT, True)],
    [('ESA 辐射抗扰度\n(30V/m)', C_WHITE, False),
     ('20 MHz ~ 2 000 MHz', C_LIGHT_GRAY, False),
     ('20 MHz ~ 2 000 MHz\n+ 新增 2 000 ~ 6 000 MHz\n（10 V/m）', C_ACCENT, True)],
    [('ESA 辐射抗扰度\n(100V/m)', C_WHITE, False),
     ('仅特定频段', C_LIGHT_GRAY, False),
     ('扩展至高频段\n10 V/m（2000-6000MHz）', C_ACCENT, True)],
    [('混响室法', C_WHITE, False),
     ('不包含', C_RED, False),
     ('新增为可替代方法', C_ACCENT, True)],
]
add_table(slide, Inches(0.8), Inches(2.2), Inches(7.8), Inches(4.3),
          len(table_data3), len(table_data3[0]), table_data3,
          col_widths=[Inches(2.8), Inches(2.5), Inches(2.5)])

# 右侧说明
add_text_box(slide, Inches(9.0), Inches(2.2), Inches(3.8), Inches(0.5),
             '📡 新增背景', font_size=18, color=C_WARN, bold=True)
add_rich_text_box(slide, Inches(9.0), Inches(2.8), Inches(3.8), Inches(3.5), [
    ('2GHz ~ 6GHz 频段覆盖：', 14, C_WHITE, False, 10),
    ('▸ 5G 移动通信', 13, C_LIGHT_GRAY, False, 6),
    ('▸ WiFi 6E / 7', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 毫米波雷达 (24/77/79GHz)', 13, C_LIGHT_GRAY, False, 6),
    ('▸ V2X 车联网通信', 13, C_LIGHT_GRAY, False, 6),
    ('▸ UWB 超宽带', 13, C_LIGHT_GRAY, False, 8),
    ('', 8, C_LIGHT_GRAY, False, 8),
    ('✏️ 低频段 30V/m 要求保持不变', 13, C_PRIMARY, True, 4),
    ('✏️ 高频段新增 10V/m 抗扰度', 13, C_PRIMARY, True, 4),
])
add_slide_number(slide, 6)

# ════════════════════════════════════════════════════════
# Slide 7: 试验方法变化
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '05  试验方法变化', 'Test Methods — Removed & Added')

# 左侧：删除的方法
add_text_box(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(0.5),
             '🔴 删除的方法', font_size=20, color=C_RED, bold=True)
card = add_card(slide, Inches(0.8), Inches(2.6), Inches(5.8), Inches(3.5), C_DARK_CARD)
add_rich_text_box(slide, Inches(1.1), Inches(2.8), Inches(5.2), Inches(3.0), [
    ('1. 广播频段替代测量法（2017 版 4.3.3）', 14, C_RED, True, 8),
    ('   — 原用于特定频段简化测试，精度不足', 12, C_LIGHT_GRAY, False, 12),
    ('2. ESA 800mm 带状线法', 14, C_RED, True, 8),
    ('   — 辐射抗扰度试验中的带状线方法被移除', 12, C_LIGHT_GRAY, False, 12),
    ('3. 整车 BCI 大电流注入替代法', 14, C_RED, True, 8),
    ('   — 整车级大电流注入替代测试方法不再认可', 12, C_LIGHT_GRAY, False, 12),
    ('4. ESA 瞬态传导抗扰度 — 脉冲 4', 14, C_RED, True, 8),
    ('   — 删除原有脉冲 4 试验要求', 12, C_LIGHT_GRAY, False, 12),
])

# 右侧：新增的方法
add_text_box(slide, Inches(7.2), Inches(2.0), Inches(5.5), Inches(0.5),
             '🟢 新增的方法', font_size=20, color=C_ACCENT, bold=True)
card = add_card(slide, Inches(7.2), Inches(2.6), Inches(5.5), Inches(3.5), C_DARK_CARD)
add_rich_text_box(slide, Inches(7.5), Inches(2.8), Inches(4.9), Inches(3.0), [
    ('1. 整车混响室法', 14, C_ACCENT, True, 8),
    ('   — 整车辐射抗扰度可替代测试方案', 12, C_LIGHT_GRAY, False, 12),
    ('2. ESA 混响室法', 14, C_ACCENT, True, 8),
    ('   — ESA 辐射抗扰度可替代测试方案', 12, C_LIGHT_GRAY, False, 12),
    ('3. 新增 / 调整试验脉冲参数', 14, C_ACCENT, True, 8),
    ('   — ESA 瞬态传导抗扰度脉冲波形更新', 12, C_LIGHT_GRAY, False, 12),
    ('4. 型式检验管理规范', 14, C_ACCENT, True, 8),
    ('   — 同一型式判定技术条件及试验项目', 12, C_LIGHT_GRAY, False, 12),
])
add_slide_number(slide, 7)

# ════════════════════════════════════════════════════════
# Slide 8: ESA 瞬态传导 + 术语定义
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '06  ESA 瞬态传导抗扰度 & 术语更新', 'ESA Transient & Terminology')

# 左卡片
add_text_box(slide, Inches(0.8), Inches(2.0), Inches(5.8), Inches(0.5),
             '⚡ ESA 瞬态传导抗扰度变化', font_size=18, color=C_WARN, bold=True)
card = add_card(slide, Inches(0.8), Inches(2.5), Inches(5.8), Inches(3.6), C_DARK_CARD)
add_rich_text_box(slide, Inches(1.1), Inches(2.7), Inches(5.2), Inches(3.2), [
    ('删除项目：', 14, C_RED, True, 6),
    ('▸ 删除脉冲 4（Pulse 4）试验', 13, C_LIGHT_GRAY, False, 10),
    ('调整项目：', 14, C_WARN, True, 6),
    ('▸ 新增 / 调整试验脉冲参数', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 更改功能特性状态（FPS）要求', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 脉冲波形和严酷度等级更新', 13, C_LIGHT_GRAY, False, 10),
    ('保留项目：', 14, C_ACCENT, True, 6),
    ('▸ 脉冲 1、2a/2b、3a/3b 基本框架保留', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 沿电源线的瞬态传导抗扰度', 13, C_LIGHT_GRAY, False, 6),
])

# 右卡片
add_text_box(slide, Inches(7.2), Inches(2.0), Inches(5.5), Inches(0.5),
             '📖 术语定义更新', font_size=18, color=C_PRIMARY, bold=True)
card = add_card(slide, Inches(7.2), Inches(2.5), Inches(5.5), Inches(3.6), C_DARK_CARD)
add_rich_text_box(slide, Inches(7.5), Inches(2.7), Inches(4.9), Inches(3.2), [
    ('"抗扰度相关功能"定义更新：', 14, C_ACCENT, True, 8),
    ('2017版定义范围较窄，仅覆盖基础安全功能', 12, C_LIGHT_GRAY, False, 12),
    ('2026版扩展涵盖：', 14, C_WARN, True, 8),
    ('▸ 组合驾驶辅助系统（ADAS）', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 自动驾驶系统（ADS）', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 高级别智能驾驶功能', 13, C_LIGHT_GRAY, False, 6),
    ('▸ 车联网通信（V2X）', 13, C_LIGHT_GRAY, False, 12),
    ('意义：L2+ / L3 智能驾驶系统需额外验证 EMC', 13, C_PRIMARY, True, 4),
])
add_slide_number(slide, 8)

# ════════════════════════════════════════════════════════
# Slide 9: 型式检验
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '07  型式检验管理与同一型式判定', 'Type Approval & Same-Type Determination')

add_text_box(slide, Inches(0.8), Inches(2.0), Inches(11), Inches(0.5),
             '🆕 2026 版新增：车辆型式检验相关管理规定', font_size=20, color=C_ACCENT, bold=True)

add_text_box(slide, Inches(0.8), Inches(2.6), Inches(5.5), Inches(0.4),
             '同一型式判定 — 需满足一致性的项目：', font_size=16, color=C_WHITE, bold=True)

items_judge = [
    '车身材料（金属 / 非金属）及其电磁特性',
    '电子部件的布置位置与安装方式',
    '发动机舱总体形状、尺寸与屏蔽结构',
    '整车总线（CAN / LIN / FlexRay / Ethernet）布置与拓扑',
    '天线分布及射频系统架构',
    '接地策略与搭铁点布置方案',
    '高压系统（新能源车）布局与屏蔽方案',
]
for i, item in enumerate(items_judge):
    row = i // 2
    col = i % 2
    x = Inches(0.8 + col * 5.8)
    y = Inches(3.15 + row * 0.52)
    add_text_box(slide, x, y, Inches(5.5), Inches(0.4),
                 f'▸ {item}', font_size=13, color=C_LIGHT_GRAY)

add_text_box(slide, Inches(0.8), Inches(6.5), Inches(11), Inches(0.5),
             '💡 提示：同一型式判定通过后，可减少重复试验，降低认证成本。但需确保上述项目任一变更均需重新评估。',
             font_size=13, color=C_WARN)

add_slide_number(slide, 9)

# ════════════════════════════════════════════════════════
# Slide 10: 过渡期安排
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '08  过渡期安排', 'Transition Schedule — 2027-07-01 起执行')

table_data4 = [
    [('车辆类别', C_WHITE, True), ('新申请型式批准', C_WHITE, True), ('已获批准车辆', C_WHITE, True)],
    [('M、N 类\n（乘用车 / 商用车）', C_WHITE, False),
     ('2027-07-01 起\n立即执行新标准', C_RED, True),
     ('实施日起第 13 个月\n开始执行', C_WARN, True)],
    [('L 类 — 窄带发射\n+ 抗扰度要求', C_WHITE, False),
     ('2027-07-01 起\n立即执行', C_RED, True),
     ('实施日起第 13 个月\n开始执行', C_WARN, True)],
    [('L 类 — 宽带发射\n限值要求', C_WHITE, False),
     ('给予 13 个月过渡期\n（2028-08-01 起）', C_WARN, True),
     ('实施日起第 13 个月\n开始执行', C_WARN, True)],
]
add_table(slide, Inches(0.8), Inches(2.2), Inches(11.3), Inches(3.6),
          len(table_data4), len(table_data4[0]), table_data4,
          col_widths=[Inches(3.3), Inches(4.0), Inches(4.0)])

card = add_card(slide, Inches(0.8), Inches(6.1), Inches(11.3), Inches(1.0), C_DARK_CARD)
add_rich_text_box(slide, Inches(1.0), Inches(6.2), Inches(10.8), Inches(0.8), [
    ('⏰ 时间线：2026 年 2 月发布 → 2027 年 7 月实施（约 17 个月缓冲） → M/N 类已获批车辆最迟 2028 年 8 月达标（约 30 个月总缓冲）',
     13, C_ACCENT, True, 4),
])
add_slide_number(slide, 10)

# ════════════════════════════════════════════════════════
# Slide 11: 相同之处
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '09  两版标准的相同之处', 'What Remains Unchanged')

same_items = [
    ('适用范围',
     'M、N、L 类车辆仍为主要适用对象（O、T 类参照执行），不涉及车辆安全碰撞等非 EMC 领域'),
    ('标准定位',
     '仍为国家强制性标准（GB 而非 GB/T），法律效力不变，仍是汽车产品公告认证的核心 EMC 依据'),
    ('试验框架',
     '整车辐射发射（宽带 + 窄带）、整车辐射抗扰度、ESA 辐射发射、ESA 辐射抗扰度、ESA 传导发射与抗扰度 —— 六大试验模块主框架不变'),
    ('基础测试原理',
     'ALSE（吸波屏蔽室）法、天线测量距离（10m / 3m）、峰值/准峰值/平均值检波方式、天线极化要求等基础方法延续'),
    ('功能状态分类',
     'A/B/C/D 四级功能状态分类体系保留，仍是判定合格与否的基石'),
    ('国际协调性',
     '继续对标 UN R10 法规体系，确保中国汽车出口认证互认基础'),
    ('L 类车简化要求',
     'L 类车辆（摩托车等）仍享有相对简化的试验要求，宽带发射限值保持原有水平'),
]

for i, (title, desc) in enumerate(same_items):
    y = Inches(2.05 + i * 0.72)
    add_text_box(slide, Inches(1.0), y, Inches(1.6), Inches(0.4),
                 title, font_size=14, color=C_ACCENT, bold=True)
    add_accent_bar(slide, Inches(2.6), y + Inches(0.1), Inches(0.04), Inches(0.24), C_BORDER)
    add_text_box(slide, Inches(2.85), y, Inches(9.5), Inches(0.5),
                 desc, font_size=12, color=C_LIGHT_GRAY)

add_slide_number(slide, 11)

# ════════════════════════════════════════════════════════
# Slide 12: 总结与建议
# ════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), C_PRIMARY)
add_section_title(slide, '10  总结与应对建议', 'Summary & Recommendations')

# 三栏卡片
cols_data = [
    ('🔴 挑战', C_RED, [
        '限值收紧，不达标风险增加',
        '2-6 GHz 高频测试能力需补齐',
        '混响室法设备投入大',
        'ADAS/ADS EMC 验证经验不足',
        'L 类车过渡期紧',
    ]),
    ('🟡 机遇', C_WARN, [
        '同一型式判定降低重复试验成本',
        '混响室法效率更高（宽频带）',
        '国际互认助力出口认证',
        '推动 EMC 设计能力升级',
        '智能驾驶 EMC 新赛道',
    ]),
    ('🟢 行动建议', C_ACCENT, [
        '① 尽早摸底：按 2026 版限值预测试',
        '② 能力建设：采购 2-6 GHz 功放/天线',
        '③ 设计整改：加强屏蔽滤波',
        '④ 跟踪解读：参与 TC114 宣贯培训',
        '⑤ 出口对标：同步关注 UN R10 第七版',
    ]),
]

for i, (title, color, items) in enumerate(cols_data):
    x = Inches(0.8 + i * 4.1)
    add_text_box(slide, x, Inches(2.1), Inches(3.6), Inches(0.5),
                 title, font_size=20, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    card = add_card(slide, x, Inches(2.7), Inches(3.8), Inches(3.6), C_DARK_CARD)
    for j, item in enumerate(items):
        add_text_box(slide, x + Inches(0.2), Inches(2.9 + j * 0.48), Inches(3.4), Inches(0.4),
                     f'▸ {item}', font_size=12, color=C_LIGHT_GRAY)

# 底部总结
add_accent_bar(slide, Inches(0.8), Inches(6.6), Inches(11.5), Inches(0.04), C_PRIMARY)
add_text_box(slide, Inches(0.8), Inches(6.8), Inches(11.5), Inches(0.5),
             '核心结论：GB 34660-2026 从"单一限值管控"转向"全链条精准防护"——纳入智能驾驶抗扰、扩展高频覆盖、强化同一型式判定，与国际 UN R10 第七版全面接轨。',
             font_size=14, color=C_PRIMARY, bold=True, alignment=PP_ALIGN.CENTER)
add_slide_number(slide, 12)

# ════════════════════════════════════════════════════════
# 保存
# ════════════════════════════════════════════════════════
output_path = r'c:\Users\Rambo\Desktop\新建文件夹\GB34660_2017_vs_2026_对比分析.pptx'
prs.save(output_path)
print(f'PPT saved: {output_path}')
print(f'Total slides: {len(prs.slides)}')
