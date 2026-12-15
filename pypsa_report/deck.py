"""Deck builder: slide furniture, text, tables and native charts in the house style.

Every position and size comes from style/style.toml. Slide code should call
the archetype helpers (Deck.box) and the element functions here and never type
positions in by hand, so that every report has the same layout.
"""
import copy
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_LABEL_POSITION)
from pptx.enum.dml import MSO_LINE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN, MSO_AUTO_SIZE
from pptx.util import Emu, Pt
from .config import ROOT, load_style

PROTO = ["cover", "disclaimer", "content", "section", "appendix",
         "backmatter_divider", "about_1", "about_2", "end"]
ALIGN = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}


class _IdSet(set):
    """Set of id(element) that also keeps the elements alive."""
    def __init__(self, keep):
        super().__init__()
        self._k = keep

    def add_el(self, el):
        self._k.append(el)
        self.add(id(el))


def rgb(hexstr):
    return RGBColor.from_string(hexstr)


class Deck:
    def __init__(self, study, style=None):
        self.study = study
        self.style = style or load_style()
        self.prs = Presentation(str(ROOT / self.style["slide"]["template"]))
        self.proto = dict(zip(PROTO, list(self.prs.slides)))
        self.c = self.style["colours"]
        self.f = self.style["fonts"]
        self.built = []          # (slide, slide_id, section_title) in build order
        self._keep = []          # element references, so that id() of an lxml proxy stays valid
        self._chrome = _IdSet(self._keep)   # furniture shapes (title, footer, message, note): never moved
        self._est = {}           # id of a text box element -> estimated text height in EMU
        self._tables = {}        # id of a table graphic frame -> (rows, size, bold_first_col) for refitting
        self.sections = []       # (number, title, first slide object)
        self._set_text(self.proto["cover"].shapes[0], study.title.upper())
        self._set_text(self.proto["cover"].shapes[1], study.date_label.upper())
        for name in ("disclaimer", "about_1", "about_2"):
            for sh in self.proto[name].shapes:
                if sh.is_placeholder and sh.placeholder_format.type is not None and \
                        "FOOTER" in str(sh.placeholder_format.type):
                    self._set_text(sh, study.title.upper())
            for sh in self.proto[name].shapes:
                if sh.has_text_frame and sh.name.startswith("Date"):
                    self._set_text(sh, study.date_label.upper())
        for name in ("about_1", "about_2"):
            sh = self.proto[name].shapes[1]
            if sh.has_text_frame:
                self._set_text(sh, "ABOUT APV")

    # ---------- geometry ----------
    def box(self, archetype, part):
        """Return (x, y, w, h) of a named box of a slide archetype."""
        return tuple(self.style["archetypes"][archetype][part])

    # ---------- slides ----------
    @staticmethod
    def _set_text(shape, text):
        tf = shape.text_frame
        runs = [r for p in tf.paragraphs for r in p.runs]
        if runs:
            runs[0].text = text
            for r in runs[1:]:
                r.text = ""
        else:
            tf.text = text

    def _clone(self, proto):
        s = self.prs.slides.add_slide(proto.slide_layout)
        for sh in list(s.shapes):
            sh._element.getparent().remove(sh._element)
        for sh in proto.shapes:
            s.shapes._spTree.append(copy.deepcopy(sh._element))
        for sh in s.shapes:
            self._chrome.add_el(sh._element)
        return s

    def content(self, title, tag, message=None, slide_id=None, draft_flag=None):
        """A standard content slide: title, section tag, footer, optional message line."""
        s = self._clone(self.proto["content"])
        self._set_text(s.shapes[0], title)
        self._set_text(s.shapes[1], tag.upper())
        self._set_text(s.shapes[2], self.study.date_label.upper())
        self._set_text(s.shapes[3], self.study.title.upper())
        if message:
            x, y, w, h = self.style["chrome"]["message"]
            tb = s.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            r = tf.paragraphs[0].add_run()
            r.text = message
            r.font.size = Pt(self.f["message"])
            r.font.bold = True
            r.font.color.rgb = rgb(self.c["brand_green"])
            self._chrome.add_el(tb._element)
        if draft_flag:
            self.draft_flag(s, draft_flag)
        self.built.append((s, slide_id or title, tag))
        return s

    def section(self, title, appendix=False):
        s = self._clone(self.proto["appendix" if appendix else "section"])
        self._set_text(s.shapes[0], title.upper())
        self.built.append((s, "divider:" + title, title))
        if not appendix:
            self.sections.append((len(self.sections) + 1, title, s))
        return s

    def remove(self, slide):
        """Take a slide (for example an empty section divider) out of the deck."""
        self.built = [b for b in self.built if b[0] is not slide]
        self.sections = [(i + 1, t, s) for i, (_, t, s) in enumerate(x for x in self.sections if x[2] is not slide)]
        lst = self.prs.slides._sldIdLst
        for sl, sid in zip(self.prs.slides, list(lst)):
            if sl is slide or sl._element is slide._element:
                self.prs.part.drop_rel(sid.rId)
                lst.remove(sid)
                break

    def finalize(self, path, include_about=True):
        """Order the slides, drop the prototypes, fill the contents page and save."""
        lst = self.prs.slides._sldIdLst
        ids = {id(sl._element): sid for sl, sid in zip(self.prs.slides, list(lst))}
        get = lambda sl: ids[id(sl._element)]
        order = [get(self.proto["cover"]), get(self.proto["disclaimer"])]
        order += [get(s) for s, _, _ in self.built]
        back = ["backmatter_divider", "about_1", "about_2", "end"] if include_about else ["end"]
        order += [get(self.proto[n]) for n in back]
        drop = [n for n in PROTO if get(self.proto[n]) not in order]
        for n in drop:
            sid = get(self.proto[n])
            self.prs.part.drop_rel(sid.rId)
            lst.remove(sid)
        for sid in order:
            lst.remove(sid)
            lst.append(sid)
        self.prs.save(str(path))

    def slide_number(self, slide):
        """1-based position the slide will have after finalize()."""
        for i, (s, _, _) in enumerate(self.built):
            if s is slide:
                return i + 3
        raise KeyError

    # ---------- text ----------
    def text_height(self, items, w, size, heading=None):
        """Estimated height in EMU of a bullet list of this width and font size."""
        import math
        cw = self.style["fit"]["char_width"] * size * 12700
        per_line = max(8, int((w - 2 * 91440 - 164592) / cw))
        lh = size * 12700 * self.style["fit"]["line_height"]
        tot = 2 * 45720
        if heading:
            tot += self.f["heading"] * 12700 * 1.2 + 4 * 12700
        for it in items:
            txt = "".join(it) if isinstance(it, (tuple, list)) else str(it)
            tot += math.ceil(max(1, len(txt)) / per_line) * lh + 5 * 12700
        return int(tot)

    def fit_size(self, items, box, size, heading=None, max_size=None):
        """Largest font size from `size` up to `max_size` at which the list still fits its box."""
        max_size = max_size or self.style["fit"]["bullet_max"]
        best, t = size, size
        while t <= max_size + 1e-9:
            if self.text_height(items, box[2], t, heading) <= box[3]:
                best = t
            t += 0.5
        t = size
        while self.text_height(items, box[2], best, heading) > box[3] and best > self.style["fit"]["bullet_min"]:
            best -= 0.5                     # too much text for the box: step down to the floor
        return best

    def bullets(self, slide, box, items, heading=None, size=None, fit=True, max_size=None):
        """Bullet list. An item may be 'text' or ('Bold lead. ', 'rest of the sentence').
        With fit, the font grows from `size` until the text fills the box."""
        x, y, w, h = box
        size = size or self.f["bullet"]
        gap = 5.0
        if fit and items:
            size = self.fit_size(items, box, size, heading, max_size)
            spare = h - self.text_height(items, w, size, heading)
            if spare > 0:                   # spread what is left between the bullets
                gap = min(self.style["fit"]["max_gap_pt"], 5.0 + spare / 12700.0 / len(items))
        tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        first = True
        if heading:
            r = tf.paragraphs[0].add_run()
            r.text = heading
            r.font.bold = True
            r.font.size = Pt(self.f["heading"])
            r.font.color.rgb = rgb(self.c["brand_green"])
            tf.paragraphs[0].space_after = Pt(4)
            first = False
        for it in items:
            para = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            lead, rest = it if isinstance(it, (tuple, list)) else (None, it)
            if lead:
                r = para.add_run(); r.text = lead; r.font.size = Pt(size); r.font.bold = True
            r = para.add_run(); r.text = rest; r.font.size = Pt(size); r.font.bold = False
            para.space_after = Pt(gap)
            pPr = para._p.get_or_add_pPr()
            pPr.set("marL", "164592"); pPr.set("indent", "-164592")
            ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
            bf = pPr.makeelement(ns + "buFont", {"typeface": "Arial"})
            bc = pPr.makeelement(ns + "buChar", {"char": "•"})
            pPr.append(bf); pPr.append(bc)
        self._keep.append(tb._element)
        self._est[id(tb._element)] = self.text_height(items, w, size, heading) + int((gap - 5.0) * 12700 * len(items))
        return tb

    def panel(self, slide, box, items, heading=None, size=None, max_size=None):
        """Tinted text panel beside a chart: heading and bullets on a light fill that runs
        the full height of the box, with the text grown to fill it."""
        x, y, w, h = box
        bg = slide.shapes.add_shape(1, Emu(x), Emu(y), Emu(w), Emu(h))
        bg.fill.solid(); bg.fill.fore_color.rgb = rgb(self.c["panel_fill"])
        bg.line.fill.background(); bg.shadow.inherit = False
        pad = self.style["fit"]["panel_pad"]
        inner = (x + pad, y + pad, w - 2 * pad, int((h - 2 * pad) * 0.9))   # narrow columns wrap more than estimated
        tb = self.bullets(slide, inner, items, heading=heading, size=size,
                          max_size=max_size or self.style["fit"]["panel_max"])
        self._est[id(tb._element)] = h - 2 * pad     # the panel always occupies its full box
        return tb

    def heading(self, slide, box, text, size=11):
        x, y, w, h = box
        tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = text; r.font.size = Pt(size); r.font.bold = True
        r.font.color.rgb = rgb(self.c["brand_green"])
        return tb

    def note(self, slide, text, box=None):
        """Small grey note at the foot of the slide (definitions, sources)."""
        x, y, w, h = box or self.style["chrome"]["note"]
        tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        tb.text_frame.word_wrap = True
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = text; r.font.size = Pt(self.f["note"])
        r.font.color.rgb = rgb(self.c["note_grey"])
        if box is None:
            self._chrome.add_el(tb._element)   # a note in its own box is content and moves with it
        return tb

    def draft_flag(self, slide, text):
        x, y, w, h = self.style["chrome"]["draft_flag"]
        b = slide.shapes.add_shape(5, Emu(x), Emu(y), Emu(w), Emu(h))
        b.fill.solid(); b.fill.fore_color.rgb = rgb(self.c["draft_flag_fill"])
        b.line.fill.background()
        tf = b.text_frame; tf.margin_top = tf.margin_bottom = 0
        r = tf.paragraphs[0].add_run(); r.text = text
        r.font.size = Pt(9); r.font.bold = True; r.font.color.rgb = rgb(self.c["draft_flag_text"])
        self._chrome.add_el(b._element)
        return b

    # ---------- tables ----------
    def table(self, slide, box, rows, widths=None, size=None, aligns=None,
              bold_first_col=True, band=True, row_height=None, fit=True):
        """House table: green header row, white text, light banding, tight margins."""
        x, y, w, h = box
        size = size or self.f["table"]
        nr, nc = len(rows), len(rows[0])
        if row_height:
            h = row_height * nr
        gf = slide.shapes.add_table(nr, nc, Emu(x), Emu(y), Emu(w), Emu(h))
        t = gf.table
        widths = widths or [1.6] + [1.0] * (nc - 1)
        tot = float(sum(widths))
        if fit:
            size = self.table_size(rows, [w * wd / tot for wd in widths], h / nr, size, bold_first_col)
        self._keep.append(gf._element)
        self._tables[id(gf._element)] = (gf, rows, [w * wd / tot for wd in widths], size, bold_first_col, fit)
        for i, wd in enumerate(widths):
            t.columns[i].width = Emu(int(w * wd / tot))
        aligns = aligns or ["l"] + ["r"] * (nc - 1)
        mx, my = self.style["table"]["margin_x"], self.style["table"]["margin_y"]
        for ri, row in enumerate(rows):
            t.rows[ri].height = Emu(int(h / nr))
            for ci, v in enumerate(row):
                cell = t.cell(ri, ci)
                cell.text = ""
                para = cell.text_frame.paragraphs[0]
                para.alignment = ALIGN[aligns[ci]]
                r = para.add_run(); r.text = str(v); r.font.size = Pt(size)
                head = ri == 0
                r.font.bold = head or (bold_first_col and ci == 0)
                if head:
                    r.font.color.rgb = rgb(self.c["table_header_text"])
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(self.c["brand_green"] if head else (
                    self.c["table_band"] if band and ri % 2 == 0 else "FFFFFF"))
                cell.margin_left = cell.margin_right = Emu(mx)
                cell.margin_top = cell.margin_bottom = Emu(my)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        return t

    def side_table_text(self, slide, archetype, rows, bullets, widths=None, size=None, max_row=380000,
                        max_size=13, heading=None):
        """Table with its bullets directly underneath, sharing one column down to the content
        bottom: the rows take the height the text does not need, so the column is filled."""
        tb, xb = self.box(archetype, "table"), self.box(archetype, "text")
        bottom = min(self.style["chrome"]["content_bottom"], xb[1] + xb[3])
        need = self.text_height(bullets, xb[2], self.f["bullet"], heading) if bullets else 0
        gap = 110000 if bullets else 0
        rh = int(max(170000, min(max_row, (bottom - tb[1] - need - gap) // len(rows))))
        self.table(slide, tb, rows, widths=widths, size=size, row_height=rh)
        if bullets:
            y = tb[1] + rh * len(rows) + gap
            self.bullets(slide, (xb[0], y, xb[2], max(need, bottom - y)), bullets, heading=heading,
                         size=self.f["bullet_small"], max_size=max_size)

    def table_size(self, rows, col_w, row_h, size, bold_first_col=True):
        """Largest font from `size` up to the table maximum at which every cell still fits."""
        import math
        ft = self.style["fit"]
        mx, my = self.style["table"]["margin_x"], self.style["table"]["margin_y"]
        best, t = size, size
        while t <= ft["table_max"] + 1e-9:
            ok = True
            for ri, row in enumerate(rows):
                for ci, v in enumerate(row):
                    bold = ri == 0 or (bold_first_col and ci == 0)
                    cw = ft["char_width"] * (1.08 if bold else 1.0) * t * 12700
                    per_line = max(1, int((col_w[ci] - 2 * mx) / cw))
                    txt = str(v)
                    longest = max((len(x) for x in txt.split()), default=0)
                    n = math.ceil(max(1, len(txt)) / per_line)
                    if longest > per_line or n * t * 12700 * 1.2 + 2 * my > row_h:
                        ok = False
                        break
                if not ok:
                    break
            if ok:
                best = t
            t += 0.5
        return best

    def _set_table_font(self, gf, size):
        for row in gf.table.rows:
            for cell in row.cells:
                for para in cell.text_frame.paragraphs:
                    for r in para.runs:
                        r.font.size = Pt(size)

    # ---------- fill the slide ----------
    def fill_slide(self, slide):
        """Stretch the content of a slide downwards so that it ends at the content bottom.

        Everything between the content top and the lowest content edge is scaled about the
        content top: charts and tables get taller, text boxes move down. Furniture (title,
        message line, note, footer) stays where it is. Tables are then re-fitted to a larger
        font where the taller rows allow it."""
        ch, ft = self.style["chrome"], self.style["fit"]
        items = []
        for sh in slide.shapes:
            if id(sh._element) in self._chrome:
                continue
            h = self._est.get(id(sh._element))
            if h is None:
                h = sh.height
                if sh.has_text_frame and sh.text_frame.text.strip():
                    sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                    if sizes:
                        chars = max(1, int(sh.width / 12700 / (max(sizes) * 0.5)))
                        n = sum(max(1, -(-len(p) // chars)) for p in sh.text_frame.text.split("\n"))
                        h = max(h, int(n * max(sizes) * 1.35 * 12700))
            items.append((sh, sh.top, h))
        if not items:
            return
        top = min(t for _, t, _ in items)
        low = max(t + h for _, t, h in items)
        bottom = ch["content_bottom"]
        if low <= top or low >= bottom - ft["min_gap"]:
            return
        k = ft["max_stretch"]
        for sh, t, h in items:
            scaled = id(sh._element) not in self._est and (
                sh.has_chart or (getattr(sh, "has_table", False) and sh.has_table))
            if scaled:
                k = min(k, (bottom - top) / float(t + h - top))
            elif t > top:
                k = min(k, (bottom - h - top) / float(t - top))
        if k < 1.02:
            return
        for sh, t, h in items:
            sh.top = Emu(int(top + (t - top) * k))
            if id(sh._element) in self._est:
                continue                       # text keeps its size and moves
            if sh.has_chart:
                sh.height = Emu(int(sh.height * k))
            elif getattr(sh, "has_table", False) and sh.has_table:
                gf, rows, col_w, size, bfc, fit = self._tables.get(id(sh._element), (sh, None, None, None, True, False))
                for row in sh.table.rows:
                    row.height = Emu(int(row.height * k))
                if rows and fit:
                    new = self.table_size(rows, col_w, sh.table.rows[0].height, size, bfc)
                    if new > size:
                        self._set_table_font(sh, new)
            elif sh.shape_type is not None and sh.has_text_frame and sh.height < 400000:
                pass                           # legend labels and small headings: move only
            elif sh.height < 200000:
                pass                           # legend squares

    def fill_all(self):
        for s, sid, _ in self.built:
            if not sid.startswith("divider:"):
                self.fill_slide(s)

    # ---------- charts ----------
    def _axes(self, ch, y_title=None, ymax=None, ymin=0, number_format=None):
        fs = Pt(self.f["chart"])
        ch.font.size = fs
        ch.font.color.rgb = rgb(self.c["text_grey"])
        va = ch.value_axis
        va.tick_labels.font.size = fs
        va.tick_labels.number_format = number_format or self.style["chart"]["number_format"]
        va.tick_labels.number_format_is_linked = False
        va.major_gridlines.format.line.color.rgb = rgb(self.c["gridline"])
        va.major_gridlines.format.line.width = Emu(6350)
        va.format.line.fill.background()
        if ymin is not None:
            va.minimum_scale = ymin
        if ymax:
            va.maximum_scale = ymax
        if y_title:
            va.has_title = True
            va.axis_title.text_frame.text = y_title
            r = va.axis_title.text_frame.paragraphs[0].runs[0]
            r.font.size = fs; r.font.bold = False
        try:
            ca = ch.category_axis
            ca.tick_labels.font.size = fs
            ca.format.line.color.rgb = rgb(self.c["axis_line"])
            ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        except Exception:
            pass

    def _title_legend(self, ch, title, legend):
        ch.has_title = bool(title)
        if title:
            ch.chart_title.text_frame.text = title
            r = ch.chart_title.text_frame.paragraphs[0].runs[0]
            r.font.size = Pt(self.f["chart_title"]); r.font.bold = True
        ch.has_legend = legend
        if legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(self.f["legend"])

    def line_chart(self, slide, box, cats, series, title=None, legend=True,
                   y_title=None, ymax=None, ymin=0, decimals=0):
        """series: list of (name, values, colour hex, dashed bool)."""
        x, y, w, h = box
        cd = CategoryChartData()
        cd.categories = [str(c) for c in cats]
        for nm, vals, *_ in series:
            cd.add_series(nm, [None if v is None else round(float(v), decimals) for v in vals])
        ch = slide.shapes.add_chart(XL_CHART_TYPE.LINE, Emu(x), Emu(y), Emu(w), Emu(h), cd).chart
        self._title_legend(ch, title, legend)
        st = self.style["chart"]
        for se, spec in zip(ch.plots[0].series, series):
            dashed = len(spec) > 3 and spec[3]
            se.smooth = False
            se.format.line.color.rgb = rgb(spec[2])
            se.format.line.width = Pt(st["line_width_dashed"] if dashed else st["line_width"])
            if dashed:
                se.format.line.dash_style = MSO_LINE.DASH
            se.marker.style = XL_MARKER_STYLE.NONE
        self._axes(ch, y_title, ymax, ymin)
        return ch

    def bar_chart(self, slide, box, cats, series, stacked=True, title=None, legend=True,
                  y_title=None, ymax=None, ymin=None, data_labels=False, decimals=1):
        """series: list of (name, values, colour hex). Stacked or clustered columns."""
        x, y, w, h = box
        cd = CategoryChartData()
        cd.categories = [str(c) for c in cats]
        for nm, vals, *_ in series:
            cd.add_series(nm, [None if v is None else round(float(v), decimals) for v in vals])
        kind = XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED
        ch = slide.shapes.add_chart(kind, Emu(x), Emu(y), Emu(w), Emu(h), cd).chart
        self._title_legend(ch, title, legend)
        pl = ch.plots[0]
        st = self.style["chart"]
        pl.gap_width = st["gap_width_stacked"] if stacked else st["gap_width_clustered"]
        if stacked:
            pl.overlap = 100
        for se, spec in zip(pl.series, series):
            se.format.fill.solid()
            se.format.fill.fore_color.rgb = rgb(spec[2])
            se.invert_if_negative = False
        if data_labels:
            pl.has_data_labels = True
            dl = pl.data_labels
            dl.number_format = st["number_format"]; dl.number_format_is_linked = False
            dl.font.size = Pt(self.f["chart"]); dl.position = XL_LABEL_POSITION.OUTSIDE_END
        self._axes(ch, y_title, ymax, ymin)
        return ch

    def xy_chart(self, slide, box, series, title=None, legend=True, y_title=None,
                 ymax=None, xmax=None):
        """Scatter with straight lines, for duration curves. series: (name, xs, ys, colour)."""
        x, y, w, h = box
        cd = XyChartData()
        for nm, xs, ys, _ in series:
            s = cd.add_series(nm)
            for a, b in zip(xs, ys):
                s.add_data_point(a, b)
        ch = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS,
                                    Emu(x), Emu(y), Emu(w), Emu(h), cd).chart
        self._title_legend(ch, title, legend)
        for se, spec in zip(ch.plots[0].series, series):
            se.smooth = False
            se.format.line.color.rgb = rgb(spec[3])
            se.format.line.width = Pt(self.style["chart"]["line_width"])
        self._axes(ch, y_title, ymax, 0)
        if xmax:
            ch.category_axis.maximum_scale = xmax
            ch.category_axis.minimum_scale = 0
        return ch

    def legend_strip(self, slide, box, entries, pitch=None, per_row=8):
        """Shared legend under several charts: list of (label, colour hex)."""
        x, y, w, h = box
        pitch = pitch or w // per_row
        for i, (label, col) in enumerate(entries):
            cx = x + (i % per_row) * pitch
            cy = y + (i // per_row) * h
            sq = slide.shapes.add_shape(1, Emu(cx), Emu(cy + 50893), Emu(118872), Emu(110267))
            sq.fill.solid(); sq.fill.fore_color.rgb = rgb(col); sq.line.fill.background()
            tb = slide.shapes.add_textbox(Emu(cx + 155448), Emu(cy), Emu(pitch - 155448), Emu(h))
            tf = tb.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.word_wrap = True
            tf.paragraphs[0].alignment = PP_ALIGN.LEFT
            r = tf.paragraphs[0].add_run(); r.text = label
            r.font.size = Pt(self.f["legend"]); r.font.color.rgb = rgb(self.c["text_grey"])
