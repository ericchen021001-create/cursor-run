# -*- coding: utf-8 -*-
"""Build the MiniMax (0100.HK) CITIC-style IB pitchbook (native, editable PPTX).

Content facts are sourced from public disclosure (HKEX prospectus / press) and
live market data in data/market_data.json (Yahoo Finance via yfinance).
Run:  python3 build_pitchbook.py [n_pages]
"""
from __future__ import annotations
import sys, json
from pathlib import Path
from datetime import datetime

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

import citic_theme as T
from citic_theme import (
    RED, RED_DK, RED_SOFT, INK, BODY, GREY, LINE, PANEL, PANEL_2, WHITE,
    GOLD, NAVY, CHART_SER, F_DISPLAY, F_BODY_CJK, F_LATIN,
    PAGE_W, PAGE_H, MARGIN, CONTENT_W,
)

HERE = Path(__file__).resolve().parent
IN = Inches
MD = json.loads((HERE / "data" / "market_data.json").read_text(encoding="utf-8")) \
    if (HERE / "data" / "market_data.json").exists() else {"companies": {}}


# ============================================================ PAGE 1 — COVER
def page_cover(prs):
    s = T.blank_slide(prs)
    T.cover_chrome(s)
    # ---- left red band: house identity ----
    tb, tf = T.textbox(s, IN(0.4), IN(0.5), IN(2.4), IN(1.2))
    T.para(tf, ("中信证券", {"size": 26, "color": WHITE, "bold": True, "cjk": F_DISPLAY}),
           first=True, line=1.05)
    T.para(tf, ("CITIC SECURITIES", {"size": 10.5, "color": WHITE, "bold": True}),
           space_before=2, line=1.0)
    T.para(tf, ("投资银行部  Investment Banking", {"size": 9, "color": RED_SOFT, "cjk": F_BODY_CJK}),
           space_before=1, line=1.0)
    T.hline(s, IN(0.42), IN(1.62), IN(2.2), color=GOLD, weight=1.4)
    # bottom of red band: confidential + date
    tb, tf = T.textbox(s, IN(0.42), PAGE_H - IN(1.35), IN(2.35), IN(1.0))
    T.para(tf, ("严格保密", {"size": 12, "color": WHITE, "bold": True, "cjk": F_DISPLAY}),
           first=True, line=1.1)
    T.para(tf, ("Strictly Private & Confidential", {"size": 8, "color": RED_SOFT}),
           space_before=1, line=1.05)
    T.para(tf, ("2026 年 · 中国上海", {"size": 8.5, "color": WHITE, "cjk": F_BODY_CJK}),
           space_before=8, line=1.05)

    # ---- right white area: deal title ----
    x = IN(3.5)
    tb, tf = T.textbox(s, x, IN(1.5), IN(6.0), IN(0.4))
    T.para(tf, ("项目建议书 · 股权价值故事", {"size": 12, "color": RED, "bold": True, "cjk": F_DISPLAY}),
           first=True, line=1.0)
    T.para(tf, ("PROJECT AURORA  |  EQUITY STORY & POSITIONING", {"size": 9, "color": GREY, "bold": True}),
           space_before=2, line=1.0)

    tb, tf = T.textbox(s, x, IN(2.15), IN(6.1), IN(1.5))
    T.para(tf, ("MiniMax 稀宇科技", {"size": 40, "color": INK, "bold": True, "cjk": F_DISPLAY}),
           first=True, line=1.0)
    T.para(tf, [("MiniMax Group Inc.   ", {"size": 15, "color": BODY, "bold": True}),
                ("(0100.HK)", {"size": 15, "color": RED, "bold": True})],
           space_before=4, line=1.0)

    T.hline(s, x, IN(3.75), IN(6.0), color=RED, weight=1.6)
    tb, tf = T.textbox(s, x, IN(3.9), IN(6.1), IN(0.9))
    T.para(tf, ("全球全模态大模型独角兽 —— 港股 AI 应用层标杆", {"size": 13, "color": INK, "bold": True, "cjk": F_DISPLAY}),
           first=True, line=1.15)
    T.para(tf, ("Global multimodal foundation-model leader · benchmark of the "
                "HK-listed AI application layer", {"size": 9, "color": GREY, "italic": True}),
           space_before=3, line=1.1)

    # cover stat strip
    stats = [("US$6.5", "十亿", "IPO 发行估值"), ("2.12", "亿+", "全球个人用户"),
             (">70", "%", "海外收入占比"), ("+175", "%", "9M25 营收增速")]
    cw = IN(1.46); gap = IN(0.06); sx = x; sy = IN(5.15)
    for v, u, lab in stats:
        T.rect(s, sx, sy, cw, IN(1.0), fill=PANEL)
        T.rect(s, sx, sy, cw, IN(0.05), fill=RED)
        tb, tf = T.textbox(s, sx + IN(0.08), sy + IN(0.12), cw - IN(0.16), IN(0.8),
                           anchor=MSO_ANCHOR.MIDDLE)
        T.para(tf, [(v, {"size": 17, "color": RED, "bold": True}),
                    (u, {"size": 9, "color": RED, "bold": True, "cjk": F_BODY_CJK})],
               first=True, line=1.0, space_after=2)
        T.para(tf, (lab, {"size": 8.5, "color": INK, "cjk": F_BODY_CJK}), line=1.0)
        sx += cw + gap

    tb, tf = T.textbox(s, x, PAGE_H - IN(0.7), IN(6.0), IN(0.4))
    T.para(tf, ("本材料基于公开信息编制，仅用于内部讨论之示例用途，不构成投资建议或要约。"
                "数据来源：港交所招股说明书、公司公告及 Yahoo Finance。",
                {"size": 6.8, "color": GREY, "cjk": F_BODY_CJK}), first=True, line=1.1)


# ============================================ PAGE 2 — EXECUTIVE SUMMARY
def page_exec_summary(prs):
    s = T.blank_slide(prs)
    y0 = T.page_header(s, "01", "执行摘要", "投资摘要与核心亮点", "Executive Summary & Investment Highlights")

    # KPI strip
    kpis = [("US$16.8", "十亿", "当前市值", "HK$130.8bn @ HK$417"),
            ("US$79", "百万", "2025E 营收", "9M25 US$53.4m / +175%"),
            ("2.12", "亿+", "全球个人用户", "覆盖 200+ 国家和地区"),
            ("US$1.05", "十亿", "在手现金", "2025Q3 末，充裕"),
            ("7", "轮", "上市前融资", "累计约 US$1.5bn")]
    n = len(kpis); gap = IN(0.1)
    cw = Emu(int((CONTENT_W - gap * (n - 1)) / n))
    x = MARGIN
    for v, u, lab, sub in kpis:
        T.stat_card(s, x, y0, cw, IN(1.02), v, u, lab, sub)
        x = Emu(int(x) + int(cw) + int(gap))

    # two highlight columns
    top = y0 + IN(1.22)
    colw = Emu(int((CONTENT_W - IN(0.2)) / 2))
    T.bullet_panel(s, MARGIN, top, colw, IN(2.55), "投资亮点  Investment Highlights", [
        ("全模态技术领先", "自研 MiniMax-M2 / Hailuo-02 / Speech-02 模型矩阵，具备超长上下文与文本、语音、视频、音乐全模态能力。"),
        ("消费级爆款验证", "Talkie／星野、海螺 AI 双旗舰跑通全球化 AI 原生产品，用户与口碑领先。"),
        ("全球化基因", "海外收入占比逾 70%，覆盖 200+ 国家；企业与开发者客户逾 10 万。"),
        ("顶级股东背书", "阿里巴巴、腾讯、米哈游、高瓴、红杉中国、IDG 等 30 家机构加持。"),
        ("最快上市纪录", "成立四年即登陆港交所（2026/01/09），刷新全球 AI 公司上市速度。"),
    ], body_size=9.2)

    x2 = MARGIN + colw + IN(0.2)
    T.bullet_panel(s, x2, top, colw, IN(2.55), "关键议题  Key Considerations", [
        ("高增长 · 高投入", "9M25 营收 US$53.4m（+175%），研发投入 US$180m，仍处战略亏损期。"),
        ("估值溢价", "发行价对应 2025-27E PS 约 77x / 32x / 16x，高于商汤、第四范式。"),
        ("商业化爬坡", "毛利率由 2025 约 23% 目标提升至 2027 约 50%，企业业务占比回升是关键。"),
        ("版权诉讼", "Disney／Warner Bros 就海螺 AI 提起诉讼，最高索赔约 US$75m（约占资源 4.9%）。"),
        ("竞争加剧", "面临智谱、月之暗面、阶跃、DeepSeek 及全球厂商的持续竞争。"),
    ], body_size=9.2, title_fill=NAVY)

    # bottom thesis band
    by = top + IN(2.7)
    T.rect(s, MARGIN, by, CONTENT_W, IN(0.62), fill=RED)
    tb, tf = T.textbox(s, MARGIN + IN(0.16), by, CONTENT_W - IN(0.3), IN(0.62),
                       anchor=MSO_ANCHOR.MIDDLE)
    T.para(tf, [("核心结论：", {"size": 11, "color": WHITE, "bold": True, "cjk": F_DISPLAY}),
                ("MiniMax 兼具前沿模型能力与验证过的全球化产品变现路径，是港股 AI 应用层稀缺标的；"
                 "建议以“全球全模态 + 消费级爆款 + 企业 API 放量”为主线构建股权故事。",
                 {"size": 9.5, "color": WHITE, "cjk": F_BODY_CJK})], first=True, line=1.12)

    T.page_footer(s, 2, "资料来源：港交所招股说明书、公司公告；市值按 Yahoo Finance 快照（HKD/USD≈7.8 换算）。")


# ================================================ PAGE 3 — COMPANY OVERVIEW
def page_company(prs):
    s = T.blank_slide(prs)
    y0 = T.page_header(s, "02", "公司概览", "公司概况、股东结构与发展沿革", "Company Overview, Ownership & Milestones")

    colw = Emu(int((CONTENT_W - IN(0.2)) / 2))
    # left: profile + product family
    T.bullet_panel(s, MARGIN, y0, colw, IN(2.35), "公司概况  Company Profile", [
        ("成立时间", "2021 年 12 月，总部位于中国上海。"),
        ("创始团队", "闫俊杰（CEO）、杨斌、周昱聪，核心成员来自商汤及全球顶尖 AI 机构。"),
        ("定位", "全球通用人工智能（AGI）公司，使命“Intelligence with Everyone”。"),
        ("上市", "2026/01/09 港交所主板挂牌（0100.HK），联席保荐人中金、瑞银。"),
        ("团队", "约 300 人研发团队，来自微软、谷歌、Meta、阿里、字节、DeepSeek。"),
    ], body_size=9.2)

    T.bullet_panel(s, MARGIN, y0 + IN(2.5), colw, IN(2.35), "产品矩阵  Product Portfolio", [
        ("Talkie / 星野", "AI 情感陪伴，用户约 1.47 亿，收入占比 35.1%（第一大）。"),
        ("海螺 AI Hailuo", "全模态内容创作（视频/图像/语音/音乐），用户约 4,235 万，占比 32.6%。"),
        ("开放平台 Open Platform", "面向企业与开发者的 API，收入占比 28.9%。"),
        ("MiniMax / Audio", "通用助手与语音产品，合计占比约 3.4%。"),
        ("MiniMax Agent", "通用智能体，自主执行复杂任务。"),
    ], body_size=9.2, title_fill=NAVY)

    # right: ownership table + milestones
    x2 = MARGIN + colw + IN(0.2)
    T.kicker_band(s, x2, y0, colw, "主要股东结构  Ownership (Pre-IPO)", fill=RED, size=10.5)
    own = [["股东 Shareholder", "角色", "持股约"],
           ["阿里巴巴 Alibaba", "最大外部股东", "13-15%"],
           ["高瓴 Hillhouse", "天使轮领投", "7.1%"],
           ["红杉中国 HongShan", "财务投资", "3.8%"],
           ["腾讯 Tencent", "战略投资", "2.4%"],
           ["米哈游 / 小红书 / 小米 / 金山", "战略投资", "—"],
           ["创始团队（AB 股）", "投票权", ">60%"]]
    T.styled_table(s, x2, y0 + IN(0.34), colw, len(own), [3.2, 1.7, 1.2], own,
                   header_h=IN(0.0001), row_h=IN(0.255), font_size=8.4,
                   align_map={0: PP_ALIGN.LEFT, 1: PP_ALIGN.CENTER, 2: PP_ALIGN.CENTER})

    my = y0 + IN(2.5)
    T.kicker_band(s, x2, my, colw, "发展沿革  Funding & Milestones", fill=NAVY, size=10.5)
    miles = [("2022 初", "成立；高瓴天使轮领投，估值约 US$0.2bn"),
             ("2023", "A 轮 US$257m，投后估值 US$1.16bn；腾讯等入股"),
             ("2024/03", "阿里领投 B 轮 US$654m，投后估值 US$2.55bn"),
             ("2024/03", "发布海螺 AI 全模态创作平台"),
             ("2025", "Pre-B 系列融资，上海国资等加入"),
             ("2026/01/09", "港交所上市，发行价 HK$165，募资约 US$0.62bn")]
    tb, tf = T.textbox(s, x2 + IN(0.12), my + IN(0.4), colw - IN(0.24), IN(2.0))
    for i, (d, e) in enumerate(miles):
        T.para(tf, [(d + "  ", {"size": 8.8, "color": RED, "bold": True, "latin": F_LATIN}),
                    (e, {"size": 8.8, "color": BODY, "cjk": F_BODY_CJK})],
               first=(i == 0), line=1.08, space_after=4, bullet="\u25AA", bullet_color=RED)

    T.page_footer(s, 3, "资料来源：港交所招股说明书、公司公告及公开报道；持股比例为区间估计。")


# ================================================ PAGE 4 — MARKET OPPORTUNITY
def page_market(prs):
    s = T.blank_slide(prs)
    y0 = T.page_header(s, "03", "行业与市场", "生成式 AI 市场机遇与增长驱动", "Market Opportunity & Growth Drivers")

    # left: TAM column chart
    lw = IN(4.55)
    T.kicker_band(s, MARGIN, y0, lw, "全球生成式 AI 市场规模（示意）  Global GenAI TAM (illustrative, US$bn)",
                  fill=RED, size=9.5)
    T.column_chart(s, MARGIN, y0 + IN(0.36), lw, IN(2.5),
                   ["2023", "2024", "2025E", "2027E", "2030E"],
                   [("市场规模 US$bn", [45, 90, 175, 460, 1005])],
                   colors=[RED], data_labels=True, label_fmt='#,##0',
                   title=None, num_fmt='#,##0')
    tb, tf = T.textbox(s, MARGIN, y0 + IN(2.9), lw, IN(0.5))
    T.para(tf, ("说明：市场规模为综合第三方研究的示意区间，用于展示行业量级与斜率，非精确预测。",
                {"size": 7.5, "color": GREY, "italic": True, "cjk": F_BODY_CJK}), first=True, line=1.1)

    # right: growth drivers panel
    x2 = MARGIN + lw + IN(0.2)
    rw = CONTENT_W - lw - IN(0.2)
    T.bullet_panel(s, x2, y0, rw, IN(2.86), "四大增长驱动  Four Growth Drivers", [
        ("模态跃迁", "从文本走向语音、图像、视频、音乐全模态，内容创作需求爆发。"),
        ("智能体化", "Agent 从对话走向自主执行任务，打开企业级付费空间。"),
        ("消费级渗透", "AI 陪伴、创作类 App 全球渗透，海外市场付费意愿强。"),
        ("企业智能化", "API 调用与私有化部署放量，10 万+ 企业与开发者接入。"),
    ], body_size=9.6, title_fill=NAVY)

    # bottom: three segment cards
    by = y0 + IN(3.05)
    segs = [("AI 陪伴 / 社交", "US$70bn+", "Talkie / 星野卡位，情感陪伴高粘性、高付费"),
            ("多模态内容创作", "US$120bn+", "海螺 AI 覆盖视频/图像/音频，创作者经济红利"),
            ("企业 AI / API", "US$200bn+", "开放平台承接企业智能化与开发者生态")]
    n = len(segs); gap = IN(0.16)
    cw = Emu(int((CONTENT_W - gap * (n - 1)) / n))
    x = MARGIN
    for name, size, desc in segs:
        T.rect(s, x, by, cw, IN(1.5), fill=PANEL, line=LINE, line_w=0.75)
        T.rect(s, x, by, cw, IN(0.34), fill=RED)
        tb, tf = T.textbox(s, x + IN(0.12), by, cw - IN(0.24), IN(0.34), anchor=MSO_ANCHOR.MIDDLE)
        T.para(tf, (name, {"size": 10, "color": WHITE, "bold": True, "cjk": F_DISPLAY}), first=True, line=1.0)
        tb, tf = T.textbox(s, x + IN(0.12), by + IN(0.42), cw - IN(0.24), IN(1.0))
        T.para(tf, (size, {"size": 18, "color": RED, "bold": True}), first=True, line=1.0, space_after=3)
        T.para(tf, ("可及市场（示意）", {"size": 7.5, "color": GREY, "cjk": F_BODY_CJK}), line=1.0, space_after=4)
        T.para(tf, (desc, {"size": 8.5, "color": BODY, "cjk": F_BODY_CJK}), line=1.1)
        x = Emu(int(x) + int(cw) + int(gap))

    T.page_footer(s, 4, "资料来源：公司披露、第三方行业研究综合整理；市场规模为示意量级。")


PAGES = [page_cover, page_exec_summary, page_company, page_market]


def main():
    n = int(sys.argv[1]) if len(sys.argv) > 1 else len(PAGES)
    prs = Presentation()
    prs.slide_width = PAGE_W
    prs.slide_height = PAGE_H
    for fn in PAGES[:n]:
        fn(prs)
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    out = HERE / "exports" / f"MiniMax_Pitchbook_CITIC_{ts}.pptx"
    out.parent.mkdir(exist_ok=True)
    prs.save(str(out))
    # also stable-name copy for convenience
    stable = HERE / "exports" / "MiniMax_Pitchbook_CITIC_latest.pptx"
    prs.save(str(stable))
    print(f"Saved {n} page(s): {out}")
    print(f"Also: {stable}")


if __name__ == "__main__":
    main()
