"""PDF versions of the reports (A4 landscape, Helio green), built natively with ReportLab.

    build_summary_pdf(metadata, extra_info, analysis, stamp, tester="")   -> bytes   (single-device Charging Summary)
    build_comparison_pdf(cmp_, series_list, meta, stamp)                  -> bytes   (charging comparison)

Content mirrors the Excel "Charging Summary" sheet; every page carries the authentication stamp (Report ID and
generation time) and "Page x of y" in its footer.

Security: all text that comes from the user or from an uploaded file is XML-escaped before it reaches ReportLab's
Paragraph, because Paragraph understands markup such as <img src=...> that could otherwise read files or URLs.
"""
from __future__ import annotations

import io
from xml.sax.saxutils import escape

import numpy as np
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import BaseDocTemplate, Frame, Image, PageTemplate, Paragraph, Spacer, Table, TableStyle

import report_engine as eng

GREEN, GREEN_MID, ACCENT = colors.HexColor("#004743"), colors.HexColor("#0B6B5F"), colors.HexColor("#2FA394")
TINT, PALE, LINE = colors.HexColor("#E6F1EF"), colors.HexColor("#F6FAF9"), colors.HexColor("#CFE0DD")
INK, MUTED = colors.HexColor("#202020"), colors.HexColor("#595959")
BEST = colors.HexColor("#E2F0D9")
PAGE = landscape(A4)
MARGIN = 12 * mm
USABLE = PAGE[0] - 2 * MARGIN


# ----------------------------------------------------------------------------
# Text helpers
# ----------------------------------------------------------------------------
def clean(value):
    """Plain, printable text for the built-in PDF font (Latin-1)."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    text = str(value).replace("→", "to").replace("–", "-").replace("—", "-").replace(" ", " ")
    return text.encode("latin-1", "replace").decode("latin-1")


def esc(value):
    return escape(clean(value))


def style(name, size=8, bold=False, color=INK, align=TA_CENTER, leading=None):
    return ParagraphStyle(name, fontName="Helvetica-Bold" if bold else "Helvetica", fontSize=size,
                          leading=leading or size * 1.25, textColor=color, alignment=align)


def P(value, st):
    return Paragraph(esc(value), st)


def fmt_value(v, fmt):
    if v is None or (isinstance(v, float) and np.isnan(v)) or (v is pd.NaT):
        return ""
    if fmt == "h:mm AM/PM" and hasattr(v, "strftime"):
        return v.strftime("%I:%M %p").lstrip("0")
    if fmt == '0"%"':
        return f"{float(v):g}%"
    if fmt in ("0", "0.0", "0.00", "0.000"):
        try:
            return f"{float(v):.{len(fmt) - 2 if '.' in fmt else 0}f}"
        except (TypeError, ValueError):
            return clean(v)
    if isinstance(v, (float, np.floating)):
        return f"{float(v):g}"
    return clean(v)


# ----------------------------------------------------------------------------
# Page furniture
# ----------------------------------------------------------------------------
class _NumberedCanvas(canvas.Canvas):
    """Canvas that knows the total page count, for 'Page x of y' and the footer stamp."""
    stamp_text = ""

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._saved = []

    def showPage(self):
        self._saved.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._saved)
        for state in self._saved:
            self.__dict__.update(state)
            self._footer(total)
            super().showPage()
        super().save()

    def _footer(self, total):
        self.setStrokeColor(LINE)
        self.setLineWidth(0.5)
        self.line(MARGIN, 11 * mm, PAGE[0] - MARGIN, 11 * mm)
        self.setFont("Helvetica-Oblique", 6.5)
        self.setFillColor(MUTED)
        self.drawString(MARGIN, 7 * mm, clean(self.stamp_text)[:230])
        self.setFont("Helvetica", 7)
        self.drawRightString(PAGE[0] - MARGIN, 7 * mm, f"Page {self._pageNumber} of {total}")


def _document(buf, title, stamp, author=""):
    doc = BaseDocTemplate(buf, pagesize=PAGE, leftMargin=MARGIN, rightMargin=MARGIN, topMargin=MARGIN,
                          bottomMargin=16 * mm, title=clean(title), author=clean(author or "Helio Report Generator"),
                          subject=stamp["id"], keywords=stamp["id"], creator="Helio Report Generator")
    frame = Frame(MARGIN, 16 * mm, USABLE, PAGE[1] - MARGIN - 16 * mm, leftPadding=0, rightPadding=0,
                  topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="p", frames=[frame])])

    class Canvas(_NumberedCanvas):
        stamp_text = stamp["text"]
    return doc, Canvas


def _banner(title, subtitle):
    cells = []
    if eng.LOGO_PATH.exists():
        w, h = ImageReader(str(eng.LOGO_PATH)).getSize()
        cells.append(Image(str(eng.LOGO_PATH), width=26 * mm * 1.0, height=26 * mm * h / w))
    else:
        cells.append("")
    cells.append([P(title, style("bt", 16, True, colors.white, TA_LEFT, 20)),
                  P(subtitle, style("bs", 8.5, False, colors.HexColor("#CFE9E4"), TA_LEFT, 11))])
    t = Table([cells], colWidths=[40 * mm, USABLE - 40 * mm], rowHeights=[17 * mm])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), GREEN), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                           ("LEFTPADDING", (0, 0), (0, 0), 8), ("LEFTPADDING", (1, 0), (1, 0), 6)]))
    return t


def _section(text):
    t = Table([[P(text, style("sec", 8.5, True, colors.white))]], colWidths=[USABLE], rowHeights=[6.5 * mm])
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), GREEN_MID), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return t


def _pairs_table(pairs, label_w, value_w, label_style, value_style):
    """Label/value pairs, two per row."""
    rows = []
    for k in range(0, len(pairs), 2):
        row = []
        for label, value in pairs[k:k + 2]:
            row += [P(label, label_style), P(value, value_style)]
        while len(row) < 4:
            row += ["", ""]
        rows.append(row)
    t = Table(rows, colWidths=[label_w, value_w, label_w, value_w])
    st = [("GRID", (0, 0), (-1, -1), 0.5, LINE), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("TOPPADDING", (0, 0), (-1, -1), 3.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 3.2),
          ("BACKGROUND", (0, 0), (0, -1), TINT), ("BACKGROUND", (2, 0), (2, -1), TINT)]
    if len(pairs) % 2:
        st.append(("BACKGROUND", (2, len(rows) - 1), (3, len(rows) - 1), colors.white))
    t.setStyle(TableStyle(st))
    return t


# ----------------------------------------------------------------------------
# Single-device report
# ----------------------------------------------------------------------------
def build_summary_pdf(metadata, extra_info, analysis, stamp, tester=""):
    """The Charging Summary as a PDF. `analysis` is what report_engine.build_report returned."""
    extra_info = extra_info or {}
    specs, has_power, pairs = eng.summary_layout(metadata, extra_info, analysis)
    body_specs = specs[:-2]                                       # the last two columns become the result boxes
    tbl = analysis["table"]
    n_cols = len(body_specs)
    size = 8 if n_cols <= 9 else 7 if n_cols <= 12 else 6
    head_st = style("th", size, True, colors.white)
    label_st = style("lab", 8, True, GREEN_MID, TA_CENTER)         # information grid: centred like the Excel report
    value_st = style("val", 8, False, INK, TA_CENTER)
    stat_label_st = style("slab", 8, True, GREEN_MID, TA_LEFT)       # analysis labels stay left, values centred

    story = [_banner("CHARGING TEST SUMMARY",
                     "   |   ".join(x for x in [clean(metadata.get("Model Name")), clean(metadata.get("Sample Type")),
                                                  clean(metadata.get("Testing Date"))] if x)),
             Spacer(1, 4 * mm), _pairs_table(pairs, 38 * mm, (USABLE - 76 * mm) / 2, label_st, value_st),
             Spacer(1, 4 * mm)]

    # result boxes: green = Full Charge Time, yellow = Charging Stop (same colours as the Excel report)
    def box(title, text, bg):
        t = Table([[P(title, style("bt1", 7.5, True, colors.black))], [P(text, style("bt2", 12, True, colors.black))]],
                  colWidths=[95 * mm])
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), bg), ("BOX", (0, 0), (-1, -1), 0.5, LINE),
                               ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        return t
    boxes = Table([[box("FULL CHARGE TIME", analysis["full_text"], colors.HexColor("#00B050")), "",
                    box("CHARGING STOP", analysis["stop_text"], colors.HexColor("#FFFF00"))]],
                  colWidths=[95 * mm, USABLE - 190 * mm, 95 * mm])
    boxes.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    story += [boxes, Spacer(1, 4 * mm)]

    # readings table
    widths = np.array([sp[3] for sp in body_specs], float)
    col_w = list(widths / widths.sum() * USABLE)
    data = [[P(sp[0], head_st) for sp in body_specs]]
    cell_st = style("td", size)
    for n, row in tbl.iterrows():
        vals = []
        for sp in body_specs:
            if sp[1] == "power":
                v_, c_ = row.get("volt"), row.get("cur")
                ok = pd.notna(v_) and pd.notna(c_)
                vals.append(fmt_value(((v_ / 1000 if v_ > 100 else v_) * c_) if ok else None, sp[2]))
            else:
                vals.append(fmt_value(sp[4](n, row), sp[2]))
        data.append([v if len(v) <= 40 else v[:37] + "..." for v in vals])
    t = Table(data, colWidths=col_w, repeatRows=1)
    ts = [("BACKGROUND", (0, 0), (-1, 0), GREEN_MID), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
          ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
          ("FONTSIZE", (0, 1), (-1, -1), size), ("TEXTCOLOR", (0, 1), (-1, -1), INK),
          ("GRID", (0, 0), (-1, -1), 0.4, LINE), ("TOPPADDING", (0, 0), (-1, -1), 2.6),
          ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6), ("LINEBELOW", (0, 0), (-1, 0), 1.2, GREEN)]
    for i, (_, row) in enumerate(tbl.iterrows(), start=1):
        ts.append(("BACKGROUND", (0, i), (-1, i), colors.white if i % 2 else PALE))
        if row["key"]:
            ts += [("FONTNAME", (0, i), (-1, i), "Helvetica-Bold"), ("TEXTCOLOR", (0, i), (-1, i), GREEN)]
    t.setStyle(TableStyle(ts))
    story += [t, Spacer(1, 5 * mm)]

    # analysis
    block = [_section("CHARGING ANALYSIS"), _pairs_table(analysis["stats"], 55 * mm, (USABLE - 110 * mm) / 2,
                                                          stat_label_st, value_st),
             Spacer(1, 2 * mm),
             P(analysis["note"] + "  Charged (%) = gain since the previous row.", style("note", 7, False, MUTED, TA_LEFT))]
    story += [Table([[b] for b in block], colWidths=[USABLE], style=[("LEFTPADDING", (0, 0), (-1, -1), 0),
                                                                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                                                                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                                                                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0)])]
    buf = io.BytesIO()
    doc, canvas_cls = _document(buf, f"{clean(metadata.get('Model Name'))} Charging Test Summary", stamp,
                                tester or metadata.get("Tester", ""))
    doc.build(story, canvasmaker=canvas_cls)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Comparison report
# ----------------------------------------------------------------------------
def build_comparison_pdf(cmp_, series_list, meta, stamp):
    """The comparison (test information, results, battery level over time, findings and checks) as a PDF."""
    import comparison_engine as ce
    meta = meta or {}
    names, ms, rows = cmp_["names"], cmp_["metrics"], cmp_["rows"]
    nd = len(names)
    dev_colors = [colors.HexColor("#" + c) for c in ce.DEVICE_COLORS]
    label_st = style("lab", 8, True, GREEN_MID, TA_CENTER)
    val_st = style("val", 8)
    head_st = style("th", 8, True, colors.white)
    first_w = 62 * mm
    other_w = (USABLE - first_w) / (nd + nd - 1)
    col_w = [first_w] + [other_w] * (nd + nd - 1)

    def header(first):
        return [P(first, head_st)] + [P(n, head_st) for n in names] + \
               [P(f"Difference ({names[k]} - {names[0]})", head_st) for k in range(1, nd)]

    def style_for(n_rows, best=None):
        st = [("GRID", (0, 0), (-1, -1), 0.4, LINE), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
              ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("BACKGROUND", (0, 0), (0, 0), GREEN_MID),
              ("BACKGROUND", (nd + 1, 0), (-1, 0), GREEN_MID), ("BACKGROUND", (0, 1), (0, -1), TINT),
              ("TOPPADDING", (0, 0), (-1, -1), 2.8), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
              ("FONTSIZE", (0, 1), (-1, -1), 8), ("FONTNAME", (0, 1), (-1, -1), "Helvetica")]
        st += [("BACKGROUND", (1 + k, 0), (1 + k, 0), dev_colors[k]) for k in range(nd)]
        st += [("BACKGROUND", (1, i), (-1, i), colors.white if i % 2 else PALE) for i in range(1, n_rows)]
        for (i, c) in (best or []):
            st += [("BACKGROUND", (1 + c, i), (1 + c, i), BEST), ("FONTNAME", (1 + c, i), (1 + c, i), "Helvetica-Bold")]
        return TableStyle(st)

    story = [_banner("CHARGING COMPARISON SUMMARY",
                     "   |   ".join(x for x in [" vs ".join(clean(n) for n in names),
                                                  f"Tester: {clean(meta['Tester'])}" if meta.get("Tester") else "",
                                                  f"Date: {clean(meta['Testing Date'])}" if meta.get("Testing Date") else ""]
                                     if x)), Spacer(1, 4 * mm)]

    # test information
    info_keys = [k for k in ce.INFO_KEYS if any(s["info"].get(k) for s in series_list)]
    if info_keys:
        data = [header("TEST INFORMATION")]
        for key in info_keys:
            data.append([P(key, label_st)] + [P(s["info"].get(key) or "-", val_st) for s in series_list] +
                        [""] * (nd - 1))
        t = Table(data, colWidths=col_w)
        t.setStyle(style_for(len(data)))
        story += [t, Spacer(1, 4 * mm)]

    # results
    data, best = [header("RESULTS")], []
    for i, (label, key, fmt, better, dfmt) in enumerate(rows, start=1):
        vals = [m.get(key) for m in ms]
        present = [v for v in vals if v is not None]
        target = None
        if better and len(present) >= 2 and max(present) - min(present) > 1e-9:
            target = min(present) if better == "low" else max(present)
        dec = len(fmt.split(".")[1]) if "." in fmt else 0
        row = [P(label, label_st)] + ["" if v is None else f"{v:.{dec}f}" for v in vals]
        for k in range(1, nd):
            d = None if vals[k] is None or vals[0] is None else vals[k] - vals[0]
            row.append("" if d is None else f"{d:+.{dec}f}")
        data.append(row)
        best += [(i, k) for k, v in enumerate(vals) if target is not None and v is not None and abs(v - target) < 1e-9]
    t = Table(data, colWidths=col_w, repeatRows=1)
    t.setStyle(style_for(len(data), best))
    story += [t, Spacer(1, 2 * mm),
              P("Green cells mark the best value in a row (faster, higher charge rate or cooler).",
                style("n1", 7, False, MUTED, TA_LEFT)), Spacer(1, 4 * mm)]

    # battery level at elapsed time
    iv = cmp_["interval"]
    data = [header("BATTERY LEVEL (%) AT ELAPSED TIME (min)")]
    for _, r in iv.iterrows():
        lv = [None if np.isnan(r[n]) else float(r[n]) for n in names]
        data.append([str(int(r["Elapsed (min)"]))] + ["" if v is None else f"{v:.1f}" for v in lv] +
                    ["" if (lv[k] is None or lv[0] is None) else f"{lv[k] - lv[0]:+.1f}" for k in range(1, nd)])
    t = Table(data, colWidths=col_w, repeatRows=1)
    t.setStyle(style_for(len(data)))
    story += [t, Spacer(1, 5 * mm)]

    for title, lines in (("KEY FINDINGS", cmp_["findings"]),
                         ("CHECKS", cmp_["warnings"] or ["No inconsistencies were found between the devices."])):
        rows_ = [[P(line, style("ln", 8, False, INK, TA_LEFT))] for line in (lines or ["-"])]
        t = Table(rows_, colWidths=[USABLE])
        t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, LINE), ("TOPPADDING", (0, 0), (-1, -1), 3),
                               ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        story += [_section(title), t, Spacer(1, 4 * mm)]
    story.append(P("Milestone times are found by linear interpolation between readings, measured from each device's "
                   "first reading. Results depend on the charger, starting level, room temperature and software, so "
                   "compare tests made under the same conditions.", style("n2", 7, False, MUTED, TA_LEFT)))
    buf = io.BytesIO()
    doc, canvas_cls = _document(buf, " vs ".join(names) + " Charging Comparison", stamp, meta.get("Tester", ""))
    doc.build(story, canvasmaker=canvas_cls)
    return buf.getvalue()
