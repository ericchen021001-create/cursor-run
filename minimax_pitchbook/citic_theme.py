# -*- coding: utf-8 -*-
"""CITIC-style investment-banking design system for python-pptx.

Encodes the chenm CITIC IB preset (ppt43 canvas, primary #C01C20, 楷体_GB2312
display + 宋体/Arial body, dense IB layout) as reusable, low-level helpers so the
builder can focus on page content. All coordinates are in EMU via Inches/Pt.

Fonts are written as *names only* (楷体_GB2312 / 宋体 / Arial). Rendering happens
in PowerPoint on the user's Windows machine where those fonts exist, so the deck
inherits the template's signature look without needing the fonts on this host.
"""
from __future__ import annotations

from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from copy import deepcopy

# ----------------------------------------------------------------------------
# Canvas (ppt43 = 10in x 7.5in, CITIC IB default)
# ----------------------------------------------------------------------------
EMU_IN = 914400
PAGE_W = Inches(10)
PAGE_H = Inches(7.5)
MARGIN = Inches(0.46)
CONTENT_W = PAGE_W - 2 * MARGIN

# ----------------------------------------------------------------------------
# Palette — CITIC red anchored, disciplined greyscale, one muted gold accent
# ----------------------------------------------------------------------------
RED       = RGBColor(0xC0, 0x1C, 0x20)   # primary — CITIC red
RED_DK    = RGBColor(0x8C, 0x15, 0x19)   # deep red (shadows / headers)
RED_SOFT  = RGBColor(0xE8, 0xD4, 0xD2)   # tinted red panel
INK       = RGBColor(0x1F, 0x1F, 0x1F)   # near-black heading
BODY      = RGBColor(0x39, 0x39, 0x39)   # body text
GREY      = RGBColor(0x6E, 0x6E, 0x6E)   # secondary text
GREY_LT   = RGBColor(0xBF, 0xBF, 0xBF)
LINE      = RGBColor(0xD6, 0xD6, 0xD6)   # hairlines
PANEL     = RGBColor(0xF4, 0xF2, 0xEF)   # warm panel (kraft/beige hint)
PANEL_2   = RGBColor(0xEC, 0xE8, 0xE3)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
GOLD      = RGBColor(0xB8, 0x8A, 0x2E)   # restrained gold accent for figures
NAVY      = RGBColor(0x2B, 0x35, 0x45)   # deep slate for secondary series
CHART_SER = [RED, NAVY, GOLD, GREY, RGBColor(0xC9, 0x8B, 0x8D), RGBColor(0x8A, 0x97, 0xA6)]

# ----------------------------------------------------------------------------
# Fonts
# ----------------------------------------------------------------------------
F_DISPLAY = "楷体_GB2312"   # kai — template signature (titles / kickers / section no.)
F_BODY_CJK = "宋体"          # song — dense body & tables (crisp at small sizes)
F_LATIN   = "Arial"          # latin & numerals

# ----------------------------------------------------------------------------
# Low-level helpers
# ----------------------------------------------------------------------------

def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _set_run_font(run, size=None, color=None, bold=None, italic=None,
                  cjk=F_BODY_CJK, latin=F_LATIN):
    f = run.font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = color
    f.name = latin  # latin typeface
    rPr = run._r.get_or_add_rPr()
    # East-Asian typeface
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = rPr.makeelement(qn('a:ea'), {})
        rPr.append(ea)
    ea.set('typeface', cjk)
    cs = rPr.find(qn('a:cs'))
    if cs is None:
        cs = rPr.makeelement(qn('a:cs'), {})
        rPr.append(cs)
    cs.set('typeface', latin)


def rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, shadow=False,
         shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, x, y, w, h)
    sp.shadow.inherit = False
    if shadow:
        el = sp._element.spPr
        # lightweight outer shadow
        effLst = el.makeelement(qn('a:effectLst'), {})
        outer = el.makeelement(qn('a:outerShdw'),
                               {'blurRad': '40000', 'dist': '20000',
                                'dir': '5400000', 'rotWithShape': '0'})
        clr = el.makeelement(qn('a:srgbClr'), {'val': '404040'})
        alpha = el.makeelement(qn('a:alpha'), {'val': '30000'})
        clr.append(alpha)
        outer.append(clr)
        effLst.append(outer)
        el.append(effLst)
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    return sp


def hline(slide, x, y, w, color=LINE, weight=1.0):
    ln = slide.shapes.add_connector(2, x, y, x + w, y)
    ln.line.color.rgb = color
    ln.line.width = Pt(weight)
    return ln


def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, 0)
    return tb, tf


def _apply_para(p, align=None, space_after=None, space_before=None, line=None):
    if align is not None:
        p.alignment = align
    if space_after is not None:
        p.space_after = Pt(space_after)
    if space_before is not None:
        p.space_before = Pt(space_before)
    if line is not None:
        p.line_spacing = line


def para(tf, runs, align=PP_ALIGN.LEFT, space_after=2, space_before=0,
         line=1.0, first=False, bullet=None, bullet_color=RED):
    """runs: str | (text, dict) | list of those. dict keys: size,color,bold,
    italic,cjk,latin."""
    p = tf.paragraphs[0] if first and not tf.paragraphs[0].runs else tf.add_paragraph()
    _apply_para(p, align, space_after, space_before, line)
    if isinstance(runs, (str, tuple)):
        runs = [runs]
    for item in runs:
        if isinstance(item, tuple):
            txt, kw = item
        else:
            txt, kw = item, {}
        r = p.add_run()
        r.text = txt
        _set_run_font(r, **kw)
    if bullet is not None:
        _add_bullet(p, bullet, bullet_color)
    return p


def _add_bullet(p, char, color):
    pPr = p._pPr
    if pPr is None:
        pPr = p._p.get_or_add_pPr()
    buClr = pPr.makeelement(qn('a:buClr'), {})
    srgb = pPr.makeelement(qn('a:srgbClr'), {'val': '%02X%02X%02X' % (color[0], color[1], color[2])})
    buClr.append(srgb)
    buFont = pPr.makeelement(qn('a:buFont'), {'typeface': 'Arial'})
    buChar = pPr.makeelement(qn('a:buChar'), {'char': char})
    for el in (buClr, buFont, buChar):
        pPr.append(el)


# ---- page chrome ----------------------------------------------------------

def cover_chrome(slide):
    # full red left column band + thin gold rule
    rect(slide, 0, 0, PAGE_W, PAGE_H, fill=WHITE)
    rect(slide, 0, 0, Inches(3.05), PAGE_H, fill=RED)
    rect(slide, Inches(3.05), 0, Inches(0.045), PAGE_H, fill=GOLD)


def page_header(slide, section_no, section_cn, title_cn, title_en):
    """Standard content-page header. Returns y of content-start (EMU)."""
    rect(slide, 0, 0, PAGE_W, PAGE_H, fill=WHITE)
    # top red tab with section number
    rect(slide, MARGIN, Inches(0.34), Inches(0.62), Inches(0.62), fill=RED)
    tb, tf = textbox(slide, MARGIN, Inches(0.34), Inches(0.62), Inches(0.62),
                     anchor=MSO_ANCHOR.MIDDLE)
    para(tf, (section_no, {"size": 22, "color": WHITE, "bold": True, "cjk": F_DISPLAY}),
         align=PP_ALIGN.CENTER, first=True, line=1.0)
    # kicker + title
    kx = MARGIN + Inches(0.78)
    tb, tf = textbox(slide, kx, Inches(0.30), Inches(7.2), Inches(0.34))
    para(tf, [(section_cn + "  ", {"size": 11, "color": RED, "bold": True, "cjk": F_DISPLAY}),
              (title_en, {"size": 9.5, "color": GREY, "italic": True})],
         first=True, line=1.0)
    tb, tf = textbox(slide, kx, Inches(0.58), Inches(8.6), Inches(0.42))
    para(tf, (title_cn, {"size": 19, "color": INK, "bold": True, "cjk": F_DISPLAY}),
         first=True, line=1.0)
    # header rule
    hline(slide, MARGIN, Inches(1.12), CONTENT_W, color=RED, weight=1.6)
    hline(slide, MARGIN, Inches(1.135), Inches(1.4), color=GOLD, weight=1.6)
    # top-right identity
    tb, tf = textbox(slide, PAGE_W - Inches(3.4), Inches(0.30), Inches(2.94), Inches(0.3),
                     anchor=MSO_ANCHOR.TOP)
    para(tf, [("MiniMax Group  ", {"size": 9, "color": INK, "bold": True}),
              ("| 0100.HK", {"size": 9, "color": RED, "bold": True})],
         align=PP_ALIGN.RIGHT, first=True, line=1.0)
    return Inches(1.30)


def page_footer(slide, page_no, source=None):
    y = PAGE_H - Inches(0.34)
    hline(slide, MARGIN, y, CONTENT_W, color=LINE, weight=0.75)
    tb, tf = textbox(slide, MARGIN, y + Inches(0.02), Inches(6.4), Inches(0.3))
    para(tf, [("中信证券投资银行部  ", {"size": 7.5, "color": RED, "bold": True, "cjk": F_DISPLAY}),
              ("严格保密 · 仅供内部讨论  |  Strictly Private & Confidential",
               {"size": 7.5, "color": GREY, "cjk": F_BODY_CJK})],
         first=True, line=1.0)
    if source:
        tb, tf = textbox(slide, MARGIN, y - Inches(0.20), CONTENT_W, Inches(0.2))
        para(tf, (source, {"size": 6.8, "color": GREY, "italic": True, "cjk": F_BODY_CJK}),
             first=True, line=1.0)
    tb, tf = textbox(slide, PAGE_W - Inches(1.4), y + Inches(0.02), Inches(0.94), Inches(0.3))
    para(tf, (str(page_no), {"size": 9, "color": INK, "bold": True}),
         align=PP_ALIGN.RIGHT, first=True, line=1.0)


# ---- composite components -------------------------------------------------

def kicker_band(slide, x, y, w, text, fill=RED, tcolor=WHITE, size=10.5, h=Inches(0.3)):
    rect(slide, x, y, w, h, fill=fill)
    tb, tf = textbox(slide, x + Inches(0.1), y, w - Inches(0.2), h, anchor=MSO_ANCHOR.MIDDLE)
    para(tf, (text, {"size": size, "color": tcolor, "bold": True, "cjk": F_DISPLAY}),
         first=True, line=1.0)
    return y + h


def stat_card(slide, x, y, w, h, value, unit, label, sub=None,
              vcolor=RED, panel=PANEL):
    rect(slide, x, y, w, h, fill=panel)
    rect(slide, x, y, Inches(0.05), h, fill=RED)
    tb, tf = textbox(slide, x + Inches(0.14), y + Inches(0.10), w - Inches(0.2), h - Inches(0.16),
                     anchor=MSO_ANCHOR.MIDDLE)
    para(tf, [(value, {"size": 21, "color": vcolor, "bold": True, "latin": F_LATIN}),
              ("  " + unit, {"size": 10, "color": vcolor, "bold": True, "cjk": F_BODY_CJK})],
         first=True, line=1.0, space_after=2)
    para(tf, (label, {"size": 9.5, "color": INK, "bold": True, "cjk": F_BODY_CJK}),
         line=1.0, space_after=0)
    if sub:
        para(tf, (sub, {"size": 7.5, "color": GREY, "cjk": F_BODY_CJK}), line=1.0, space_before=1)


def bullet_panel(slide, x, y, w, h, title, items, panel=WHITE, title_fill=RED,
                 body_size=9.5, title_size=11):
    rect(slide, x, y, w, h, fill=panel, line=LINE, line_w=0.75)
    kicker_band(slide, x, y, w, title, fill=title_fill, size=title_size, h=Inches(0.32))
    tb, tf = textbox(slide, x + Inches(0.16), y + Inches(0.42), w - Inches(0.30), h - Inches(0.52))
    for i, it in enumerate(items):
        if isinstance(it, tuple):
            head, desc = it
            para(tf, [(head + "  ", {"size": body_size, "color": INK, "bold": True, "cjk": F_BODY_CJK}),
                      (desc, {"size": body_size, "color": BODY, "cjk": F_BODY_CJK})],
                 first=(i == 0), line=1.06, space_after=4, bullet="\u25AA", bullet_color=RED)
        else:
            para(tf, (it, {"size": body_size, "color": BODY, "cjk": F_BODY_CJK}),
                 first=(i == 0), line=1.06, space_after=4, bullet="\u25AA", bullet_color=RED)


# ---- tables ---------------------------------------------------------------

def styled_table(slide, x, y, w, rows, col_widths, data, header_fill=RED,
                 header_color=WHITE, row_h=Inches(0.26), header_h=Inches(0.30),
                 font_size=8.5, header_size=8.8, align_map=None, zebra=True,
                 first_col_bold=True, highlight_rows=None):
    ncols = len(col_widths)
    nrows = len(data)
    gtbl = slide.shapes.add_table(nrows, ncols, x, y, w, header_h + row_h * (nrows - 1))
    tbl = gtbl.table
    tbl.first_row = False
    tbl.horz_banding = False
    # column widths
    total = sum(col_widths)
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = Emu(int(w * cw / total))
    tbl.rows[0].height = header_h
    for i in range(1, nrows):
        tbl.rows[i].height = row_h
    highlight_rows = highlight_rows or set()
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            a = (align_map or {}).get(j, PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
            p.alignment = a
            r = p.add_run()
            r.text = "" if val is None else str(val)
            if i == 0:
                _set_run_font(r, size=header_size, color=header_color, bold=True,
                              cjk=F_BODY_CJK)
                cell.fill.solid(); cell.fill.fore_color.rgb = header_fill
            else:
                is_hl = i in highlight_rows
                _set_run_font(r, size=font_size,
                              color=(RED if is_hl else INK if (j == 0 and first_col_bold) else BODY),
                              bold=(is_hl or (j == 0 and first_col_bold)),
                              cjk=F_BODY_CJK)
                cell.fill.solid()
                if is_hl:
                    cell.fill.fore_color.rgb = RED_SOFT
                elif zebra and i % 2 == 0:
                    cell.fill.fore_color.rgb = PANEL
                else:
                    cell.fill.fore_color.rgb = WHITE
    return gtbl


# ---- native charts --------------------------------------------------------

def _style_chart(chart, legend=True, legend_bottom=True, size=8, num_fmt=None,
                 series_colors=None, y_gridlines=False, data_labels=False,
                 label_fmt=None, title=None):
    from pptx.enum.chart import XL_LEGEND_POSITION
    chart.has_title = bool(title)
    if title:
        chart.chart_title.text_frame.text = title
        for r in chart.chart_title.text_frame.paragraphs[0].runs:
            _set_run_font(r, size=9, color=INK, bold=True, cjk=F_BODY_CJK)
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM if legend_bottom else XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(size)
        chart.legend.font.name = F_BODY_CJK
    for plot in chart.plots:
        try:
            plot.gap_width = 60
        except Exception:
            pass
        if data_labels:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.font.size = Pt(size)
            dl.font.bold = True
            dl.font.name = F_LATIN
            if label_fmt:
                dl.number_format = label_fmt
                dl.number_format_is_linked = False
    # axis fonts
    try:
        for ax in (chart.category_axis, chart.value_axis):
            ax.tick_labels.font.size = Pt(size)
            ax.tick_labels.font.name = F_BODY_CJK
        va = chart.value_axis
        va.has_major_gridlines = y_gridlines
        if y_gridlines:
            va.major_gridlines.format.line.color.rgb = LINE
            va.major_gridlines.format.line.width = Pt(0.5)
        if num_fmt:
            va.tick_labels.number_format = num_fmt
            va.tick_labels.number_format_is_linked = False
    except Exception:
        pass
    # series colors
    if series_colors:
        for i, ser in enumerate(chart.series):
            try:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = series_colors[i % len(series_colors)]
                ser.format.line.fill.background()
            except Exception:
                pass


def column_chart(slide, x, y, w, h, categories, series, colors=None,
                 data_labels=True, label_fmt='0', legend=None, title=None,
                 num_fmt='#,##0'):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, w, h, cd)
    chart = gf.chart
    show_legend = (len(series) > 1) if legend is None else legend
    _style_chart(chart, legend=show_legend, num_fmt=num_fmt,
                 series_colors=colors or CHART_SER, y_gridlines=True,
                 data_labels=data_labels, label_fmt=label_fmt, title=title)
    return chart


def line_chart(slide, x, y, w, h, categories, series, colors=None,
               data_labels=True, label_fmt='0%', title=None, num_fmt='0%'):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, x, y, w, h, cd)
    chart = gf.chart
    _style_chart(chart, legend=len(series) > 1, num_fmt=num_fmt,
                 y_gridlines=True, data_labels=data_labels, label_fmt=label_fmt,
                 title=title)
    for i, ser in enumerate(chart.series):
        try:
            ser.format.line.color.rgb = (colors or CHART_SER)[i % len(CHART_SER)]
            ser.format.line.width = Pt(2.25)
            ser.smooth = False
        except Exception:
            pass
    return chart


def doughnut_chart(slide, x, y, w, h, labels, values, colors=None, title=None):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series('mix', values)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, x, y, w, h, cd)
    chart = gf.chart
    chart.has_title = bool(title)
    if title:
        chart.chart_title.text_frame.text = title
        for r in chart.chart_title.text_frame.paragraphs[0].runs:
            _set_run_font(r, size=9, color=INK, bold=True, cjk=F_BODY_CJK)
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(8)
    chart.legend.font.name = F_BODY_CJK
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.number_format = '0.0"%"'
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.font.size = Pt(8)
    plot.data_labels.font.bold = True
    plot.data_labels.font.color.rgb = WHITE
    pie = chart.series[0]
    cols = colors or CHART_SER
    for i, pt in enumerate(pie.points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = cols[i % len(cols)]
        pt.format.line.color.rgb = WHITE
        pt.format.line.width = Pt(1.25)
    return chart
