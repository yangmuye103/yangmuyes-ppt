# -*- coding: utf-8 -*-
"""
Minimal 3-slide runnable demo showcasing yangmuye's ppt fixed taste:
- Slide 1: Cover (navy top bar, title, abstract callout box, 3 meta cards, clean page number)
- Slide 2: Native editable table + native editable horizontal bar chart + caveat box
- Slide 3: Structured findings + verified reference style
"""

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from ppt_kit import (
    C_AMBER, C_AMBER_BG, C_BLUE, C_BORDER, C_BORDER2, C_DARK, C_ICE, C_NAVY,
    C_QUOTE, C_RED, C_RED_BG, C_SKY, C_SUB, C_TEAL, C_TEAL_BG, C_WHITE,
    add_bottom_bar, add_card, add_hbar_list, add_header_and_banner,
    add_quote_box, add_rect, add_rich_textbox, add_styled_table, add_textbox,
    new_presentation,
)

TOTAL = 3


def build_demo(out_path: Path):
    prs, blank = new_presentation()

    # ------------------------------------------------------------------
    # Slide 1: Cover
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = C_WHITE
    add_rect(s1, 0, 0, 13.333, 0.14, fill=C_NAVY)
    add_rect(s1, 0, 0.14, 13.333, 0.04, fill=C_BLUE)

    add_rect(s1, 0.45, 0.50, 5.40, 0.38, fill=C_SKY, line=C_BORDER, line_w=1.0, rounded=True)
    add_textbox(
        s1, 0.50, 0.50, 5.30, 0.38, "学术汇报模板样例 · 蓝白科研风与华文楷体",
        size=11.8, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE
    )
    add_textbox(
        s1, 0.42, 1.10, 12.20, 1.25, "yangmuye's ppt 最小可运行样例\n——固定视觉规范、原生图表与学术严谨标准",
        size=24.5, bold=True, color=C_NAVY, line_spacing=1.28
    )
    add_textbox(
        s1, 0.45, 2.50, 11.80, 0.40, "全原生 python-pptx 构建 · 零 AI 生图 · 逐页渲染验收",
        size=14.0, bold=True, color=C_BLUE
    )

    add_quote_box(
        s1, 0.45, 3.06, 12.40, 1.48, "规范摘要",
        "本样例演示固定五层版心、华文楷体 XML 三字族锁定、原生可编辑表格与原生横向条形图，以及去 AI 味与统计口径边界写法，供跨 Agent 直接复用。",
        accent=C_RED, bg=C_ICE, text_size=12.0
    )

    metas = [
        ("版式与字体", "16:9 宽屏蓝白学术风\n全稿锁定华文楷体"),
        ("图表与照片", "表格/条形图 100% 原生\n配图仅用官方可溯源实景"),
        ("质量底线", "文献联网逐条核实\n导出 PDF/PNG 逐页验图"),
    ]
    mx = 0.45
    for mt, mv in metas:
        add_rect(s1, mx, 4.86, 3.96, 1.44, fill=C_WHITE, line=C_BORDER, line_w=1.0, rounded=True)
        add_rect(s1, mx, 4.86, 3.96, 0.36, fill=C_SKY, line=None)
        add_textbox(s1, mx + 0.08, 4.86, 3.80, 0.36, mt, size=12.0, bold=True, color=C_NAVY,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(s1, mx + 0.10, 5.26, 3.76, 0.96, mv, size=11.0, color=C_DARK,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.28)
        mx += 4.22

    add_rect(s1, 0.45, 6.76, 12.43, 0.02, fill=C_BORDER)
    add_textbox(s1, 0.45, 6.84, 10.6, 0.36, "关键词：蓝白学术风；华文楷体；原生可编辑表格；可溯源配图；视觉渲染验收",
                size=10.8, color=C_SUB, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s1, 11.4, 6.84, 1.48, 0.36, f"01 / {TOTAL:02d}", size=11.0, bold=True, color=C_NAVY,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)

    # ------------------------------------------------------------------
    # Slide 2: Native Table + Native Horizontal Bar Chart
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    add_header_and_banner(
        s2,
        "一、组件示范 | 原生可编辑表格与原生横向条形图",
        "组件展示 · 表与图",
        [("表格与简单占比图一律原生绘制，", 14.0, True, C_DARK),
         ("兼顾字迹清晰度、色板统一性与 PowerPoint 二次编辑能力。", 14.0, True, C_RED)],
        2, TOTAL
    )

    add_card(s2, 0.32, 1.32, 6.50, 5.28, "表 1：示例相关性检验表（原生表格组件）", right_tag="0.75 pt 淡蓝网格线")
    add_styled_table(
        s2, 0.46, 1.86,
        col_widths=[2.05, 1.25, 1.10, 1.82],
        headers=["核心指标", "相关系数", "p 值", "统计结论"],
        rows=[
            ("指标 A（规模类）", "0.18", "0.241", "不显著"),
            ("指标 B（人员类）", "0.11", "0.498", "不显著"),
            ("指标 C（能力类）", "0.69", "<0.001", "显著正相关"),
            ("指标 D（短板类）", "-0.42", "0.014", "显著负相关"),
        ],
        header_h=0.40, row_h=0.48, highlight_rows={3}, warn_rows={4}
    )
    add_quote_box(
        s2, 0.46, 4.46, 6.22, 1.92, "统计边界示例",
        "显著行用淡青绿（#EAF7F5）高亮，警示或短板行用淡红（#FEF2F2）高亮；横截面检验一律表述为“显著相关 / 正向关联”，不夸大为因果关系。",
        accent=C_NAVY, bg=C_QUOTE, text_size=10.6
    )

    add_card(s2, 7.00, 1.32, 6.01, 5.28, "示例结构占比分布（原生横向条形图）")
    add_hbar_list(
        s2, 7.12, 1.92, 5.74,
        items=[
            ("核心项一", 65.0, "65.0%", C_NAVY),
            ("核心项二", 50.0, "50.0%", C_BLUE),
            ("核心项三", 45.0, "45.0%", C_TEAL),
            ("待补强项", 20.0, "20.0%", C_RED),
        ],
        max_val=75.0, row_h=0.56, label_w=1.40, val_w=0.90, bar_h=0.28, font_size=10.8
    )
    add_rect(s2, 7.16, 4.46, 5.69, 1.92, fill=C_TEAL_BG, line=C_BORDER2, line_w=0.8, rounded=True)
    add_rich_textbox(
        s2, 7.28, 4.54, 5.45, 1.76,
        [
            [("组件复用要点：", 11.4, True, C_TEAL)],
            [("1. 超过 12 行的长表拆成多张并排小表，不硬缩字号；\n"
              "2. 所有照片通过 add_photo_box 等比装框，严禁拉伸；\n"
              "3. 导出 PDF/PNG 后逐页排查溢出与行首孤立标点。", 10.4, False, C_DARK)],
        ],
        valign=MSO_ANCHOR.MIDDLE, line_spacing=1.28
    )
    add_bottom_bar(s2, "小结：原生表格与原生条形图打开 PowerPoint 即可直接改数字，彻底告别糊图与排版错位。")

    # ------------------------------------------------------------------
    # Slide 3: Summary & Quality Gates
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    add_header_and_banner(
        s3,
        "二、交付标准 | 去 AI 味、可溯源与真机渲染验收",
        "交付清单",
        [("不追求花哨装饰，重点守住", 14.0, True, C_DARK),
         ("“文献真实、图片可溯、口径严谨、版面干净”四条底线。", 14.0, True, C_RED)],
        3, TOTAL
    )

    cols = [
        ("一、文献零虚构", C_NAVY, C_ICE,
         "• 所有参考文献联网核实真实存在；\n"
         "• 查无出处的条目如实披露或替换为知网权威期刊；\n"
         "• 正文引文观点与真实原文摘要逐条对齐。"),
        ("二、配图零生图", C_TEAL, C_TEAL_BG,
         "• 仅用政府官网或权威媒体无水印实景图；\n"
         "• 保存报道原链与图片直链备查；\n"
         "• 非调研地实拍一律注明地点与（行业案例）。"),
        ("三、渲染零溢出", C_AMBER, C_AMBER_BG,
         "• 全稿三字族锁定华文楷体；\n"
         "• 底部零灰色“资料来源”，右下角仅留纯页码；\n"
         "• 逐页核查 PNG，清零溢出与行首孤立标点。"),
    ]
    cx = 0.32
    for ttl, col, bgc, body in cols:
        add_card(s3, cx, 1.32, 4.09, 5.28, ttl, header_fill=bgc, title_color=col, border_color=C_BORDER)
        add_textbox(s3, cx + 0.16, 1.96, 3.77, 4.30, body, size=11.4, color=C_DARK, line_spacing=1.42)
        cx += 4.30

    add_bottom_bar(s3, "汇报完毕，感谢聆听，敬请批评指正！")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    print("Saved demo PPTX:", out_path)


if __name__ == "__main__":
    build_demo(ROOT / "examples" / "out" / "minimal_demo.pptx")
