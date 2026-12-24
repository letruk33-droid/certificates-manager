# -*- coding: utf-8 -*-
"""
Мини-САПР для чертежей багги.
Единая геометрия -> экспорт в SVG и PDF (мм на бумаге, масштаб 1:1 листа).

Система координат листа: миллиметры, начало в левом нижнем углу, Y вверх.
Система координат вида: реальные миллиметры багги, масштаб задаётся на вид.
"""
import math
import os

MM = 72.0 / 25.4
FONT_DIR = "/usr/share/fonts/truetype/dejavu"
FONT = "DejaVuSans"
FONT_B = "DejaVuSans-Bold"

# ----------------------------------------------------------------------------
# Стили линий (толщины в мм бумаги)
# ----------------------------------------------------------------------------
STYLES = {
    "frame":  dict(w=0.90, dash=None),
    "thick":  dict(w=0.55, dash=None),
    "main":   dict(w=0.35, dash=None),
    "thin":   dict(w=0.18, dash=None),
    "dim":    dict(w=0.15, dash=None),
    "axis":   dict(w=0.15, dash=(16, 2.5, 2.5, 2.5)),
    "hidden": dict(w=0.15, dash=(3.0, 1.6)),
    "phantom": dict(w=0.20, dash=(9, 2.5, 1.5, 2.5)),
    "guide":  dict(w=0.12, dash=(1.0, 1.6)),
}

A2 = (594.0, 420.0)
A3 = (420.0, 297.0)


def _esc(s):
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def _round(v):
    return round(v, 3)


# ----------------------------------------------------------------------------
# Лист
# ----------------------------------------------------------------------------
class Sheet:
    def __init__(self, w=594.0, h=420.0, margin=(20, 5, 5, 5), bg="white"):
        self.w = float(w)
        self.h = float(h)
        self.ops = []           # список примитивов в координатах листа (мм, Y вверх)
        self.margin = margin    # left, bottom, right, top
        self.bg = bg
        self._draw_frame()

    # ---------------- примитивы (координаты листа) ----------------
    def line(self, a, b, style="main", color="#000"):
        st = STYLES[style] if isinstance(style, str) else style
        self.ops.append(("line", a[0], a[1], b[0], b[1], st["w"], st.get("dash"), color))

    def polyline(self, pts, style="main", color="#000", close=False):
        st = STYLES[style] if isinstance(style, str) else style
        self.ops.append(("poly", [tuple(p) for p in pts], st["w"], st.get("dash"),
                         color, None, close))

    def polygon(self, pts, style="main", color="#000", fill=None, close=True):
        st = STYLES[style] if isinstance(style, str) else style
        self.ops.append(("poly", [tuple(p) for p in pts], st["w"], st.get("dash"),
                         color, fill, close))

    def rect(self, x, y, w, h, style="main", color="#000", fill=None):
        self.polygon([(x, y), (x + w, y), (x + w, y + h), (x, y + h)],
                     style=style, color=color, fill=fill)

    def circle(self, c, r, style="main", color="#000", fill=None):
        st = STYLES[style] if isinstance(style, str) else style
        self.ops.append(("circle", c[0], c[1], r, st["w"], st.get("dash"), color, fill))

    def arc(self, c, r, a0, a1, style="main", color="#000"):
        st = STYLES[style] if isinstance(style, str) else style
        self.ops.append(("arc", c[0], c[1], r, a0, a1, st["w"], st.get("dash"), color))

    def text(self, p, s, size=3.2, anchor="start", angle=0.0, bold=False,
             color="#000", halo=False, family=None):
        self.ops.append(("text", p[0], p[1], s, size, anchor, angle, bold, color,
                         halo, family or (FONT_B if bold else FONT)))

    def hatch(self, pts, spacing=1.8, angle=45.0, style="thin", color="#000"):
        """Штриховка многоугольника (в координатах листа)."""
        self._hatch_poly([tuple(p) for p in pts], spacing, angle, style, color)

    # ---------------- служебная рама ----------------
    def _draw_frame(self):
        l, b, r, t = self.margin
        # поле подшивки слева
        self.line((5, 5), (5, self.h - 5), "thin")
        self.rect(l, b, self.w - l - r, self.h - b - t, "frame")

    def titleblock(self, desig, name, scale="1:10", mass="", sheet=1, total=1,
                   material="", author="Проект «Кросс-1»", date="24.12.2026",
                   checker="", format="A2", extra=None):
        W, H = 185.0, 52.0
        x0 = self.w - self.margin[2] - W
        y0 = self.margin[1]
        self.rect(x0, y0, W, H, "thick")
        # вертикальные разделители
        self.line((x0 + 46, y0), (x0 + 46, y0 + H), "thin")
        self.line((x0, y0 + 18), (x0 + W, y0 + 18), "thin")
        self.line((x0 + 46, y0 + 34), (x0 + W, y0 + 34), "thin")
        # левая колонка — подписи
        rows = ["Разраб.", "Пров.", "Н.контр.", "Утв."]
        for i, rr in enumerate(rows):
            yy = y0 + H - 8 - i * 8.0
            self.text((x0 + 2, yy), rr, 2.6)
            self.text((x0 + 13, yy), "______", 2.6)
        # обозначение
        self.text((x0 + 49, y0 + 40), desig, 4.6, bold=True)
        # наименование
        self.text((x0 + 49, y0 + 30), name, 3.4, bold=True)
        # лит./масса/масштаб
        self.line((x0 + 108, y0 + 18), (x0 + 108, y0 + 34), "thin")
        self.line((x0 + 142, y0 + 18), (x0 + 142, y0 + 34), "thin")
        self.text((x0 + 48, y0 + 28.5), "", 2.5)
        self.text((x0 + 49, y0 + 25.5), "Лит.", 2.4)
        self.text((x0 + 109, y0 + 25.5), "Масса", 2.4)
        self.text((x0 + 143, y0 + 25.5), "Масштаб", 2.4)
        self.text((x0 + 49, y0 + 20.5), material or "—", 3.0)
        self.text((x0 + 109, y0 + 20.5), mass or "—", 3.0)
        self.text((x0 + 143, y0 + 20.5), scale, 3.2, bold=True)
        # лист / листов
        self.text((x0 + 4, y0 + 11), "Лист %d" % sheet, 3.0)
        self.text((x0 + 4, y0 + 4), "Листов %d" % total, 3.0)
        self.text((x0 + 40, y0 + 11), format, 3.0, bold=True)
        self.text((x0 + 40, y0 + 4), date, 2.6)
        self.text((x0 + 70, y0 + 11), author, 2.8)
        self.text((x0 + 70, y0 + 4), "Частная мастерская", 2.4)
        if extra:
            self.text((x0 + 120, y0 + 11), extra, 2.6)

    # ---------------- таблицы ----------------
    def table(self, x, y, widths, rows, size=2.6, row_h=4.6, header=True,
              align=None, bold_header=True):
        """Таблица растёт вниз от (x, y) — y это верхняя линия."""
        total_w = sum(widths)
        n = len(rows)
        h = row_h * n
        self.rect(x, y - h, total_w, h, "thin")
        cx = x
        for wdt in widths[:-1]:
            cx += wdt
            self.line((cx, y - h), (cx, y), "thin")
        for i in range(1, n):
            self.line((x, y - i * row_h), (x + total_w, y - i * row_h), "thin")
        align = align or ["start"] * len(widths)
        for i, row in enumerate(rows):
            cy = y - i * row_h - row_h * 0.68
            bold = header and i == 0 and bold_header
            cx = x
            for j, cell in enumerate(row):
                a = align[j] if j < len(align) else "start"
                px = cx + 1.2 if a == "start" else (cx + widths[j] / 2 if a == "center" else cx + widths[j] - 1.2)
                self.text((px, cy), str(cell), size, anchor=a, bold=bold)
                cx += widths[j]

    def notes(self, x, y, items, size=2.8, line_h=4.2, numbered=True, title=None):
        yy = y
        if title:
            self.text((x, yy), title, size + 0.4, bold=True)
            yy -= line_h * 1.15
        for i, it in enumerate(items):
            if numbered:
                self.text((x, yy), "%d." % (i + 1), size)
                self.text((x + 5, yy), it, size)
            else:
                self.text((x, yy), "— " + it, size)
            yy -= line_h
        return yy

    def view_label(self, p, title, scale_txt=None, size=5.0):
        self.text(p, title, size, bold=True)
        if scale_txt:
            wname = 0.635 * size * len(title)
            self.text((p[0] + wname + 5, p[1]), "(%s)" % scale_txt, size * 0.68)

    # ---------------- вид с масштабом ----------------
    def view(self, ox, oy, scale, rot=0.0, name=""):
        return View(self, ox, oy, scale, rot, name)

    # ---------------- экспорт ----------------
    def to_svg(self, path):
        H = self.h
        out = []
        out.append('<?xml version="1.0" encoding="UTF-8"?>')
        out.append('<svg xmlns="http://www.w3.org/2000/svg" width="%.1fmm" height="%.1fmm" '
                   'viewBox="0 0 %.1f %.1f">' % (self.w, H, self.w, H))
        out.append('<rect width="100%%" height="100%%" fill="%s"/>' % self.bg)
        out.append('<g stroke-linecap="round" stroke-linejoin="round">')
        for op in self.ops:
            k = op[0]
            if k == "line":
                _, x1, y1, x2, y2, w, dash, color = op
                out.append('<line x1="%.3f" y1="%.3f" x2="%.3f" y2="%.3f" stroke="%s" '
                           'stroke-width="%.3f"%s/>' % (x1, H - y1, x2, H - y2, color, w,
                                                        _dash_svg(dash)))
            elif k == "poly":
                _, pts, w, dash, color, fill, close = op
                d = " ".join("%.3f,%.3f" % (p[0], H - p[1]) for p in pts)
                tag = "polygon" if close else "polyline"
                out.append('<%s points="%s" fill="%s" stroke="%s" stroke-width="%.3f"%s/>'
                           % (tag, d, fill or "none", color, w, _dash_svg(dash)))
            elif k == "circle":
                _, cx, cy, r, w, dash, color, fill = op
                out.append('<circle cx="%.3f" cy="%.3f" r="%.3f" fill="%s" stroke="%s" '
                           'stroke-width="%.3f"%s/>' % (cx, H - cy, r, fill or "none", color, w,
                                                        _dash_svg(dash)))
            elif k == "arc":
                _, cx, cy, r, a0, a1, w, dash, color = op
                p0 = (cx + r * math.cos(math.radians(a0)), cy + r * math.sin(math.radians(a0)))
                p1 = (cx + r * math.cos(math.radians(a1)), cy + r * math.sin(math.radians(a1)))
                large = 1 if abs(a1 - a0) > 180 else 0
                sweep = 0 if a1 > a0 else 1
                out.append('<path d="M %.3f %.3f A %.3f %.3f 0 %d %d %.3f %.3f" fill="none" '
                           'stroke="%s" stroke-width="%.3f"%s/>'
                           % (p0[0], H - p0[1], r, r, large, sweep, p1[0], H - p1[1], color, w,
                              _dash_svg(dash)))
            elif k == "text":
                _, x, y, s, size, anchor, angle, bold, color, halo, fam = op
                fam_svg = "DejaVu Sans"
                tr = ' transform="rotate(%.3f %.3f %.3f)"' % (-angle, x, H - y) if angle else ""
                if halo:
                    tw = 0.60 * size * len(s)
                    x0 = x - (0 if anchor == "start" else (tw / 2 if anchor == "middle" else tw))
                    out.append('<rect x="%.3f" y="%.3f" width="%.3f" height="%.3f" fill="white" '
                               'opacity="0.92"%s/>' % (x0 - 0.5, H - y - size * 0.78, tw + 1.0,
                                                       size * 1.05, tr))
                out.append('<text x="%.3f" y="%.3f" font-family="%s" font-size="%.2f" '
                           'font-weight="%s" fill="%s" text-anchor="%s"%s>%s</text>'
                           % (x, H - y, fam_svg, size, "bold" if bold else "normal", color,
                              anchor, tr, _esc(s)))
        out.append("</g></svg>")
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(out))

    def to_pdf(self, path):
        from reportlab.pdfgen import canvas
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        try:
            pdfmetrics.getFont(FONT)
        except Exception:
            pdfmetrics.registerFont(TTFont(FONT, os.path.join(FONT_DIR, "DejaVuSans.ttf")))
            pdfmetrics.registerFont(TTFont(FONT_B, os.path.join(FONT_DIR, "DejaVuSans-Bold.ttf")))
        c = canvas.Canvas(path, pagesize=(self.w * MM, self.h * MM))
        c.saveState()
        c.scale(MM, MM)
        c.setLineCap(1)
        c.setLineJoin(1)
        for op in self.ops:
            k = op[0]
            if k == "line":
                _, x1, y1, x2, y2, w, dash, color = op
                c.setStrokeColor(_hex(color))
                c.setLineWidth(w)
                _dash_pdf(c, dash)
                c.line(x1, y1, x2, y2)
            elif k == "poly":
                _, pts, w, dash, color, fill, close = op
                p = c.beginPath()
                p.moveTo(*pts[0])
                for q in pts[1:]:
                    p.lineTo(*q)
                if close:
                    p.close()
                c.setLineWidth(w)
                _dash_pdf(c, dash)
                if fill:
                    c.setFillColor(_hex(fill))
                c.setStrokeColor(_hex(color))
                c.drawPath(p, stroke=1, fill=1 if fill else 0)
            elif k == "circle":
                _, cx, cy, r, w, dash, color, fill = op
                c.setLineWidth(w)
                _dash_pdf(c, dash)
                if fill:
                    c.setFillColor(_hex(fill))
                c.setStrokeColor(_hex(color))
                c.circle(cx, cy, r, stroke=1, fill=1 if fill else 0)
            elif k == "arc":
                _, cx, cy, r, a0, a1, w, dash, color = op
                c.setLineWidth(w)
                _dash_pdf(c, dash)
                c.setStrokeColor(_hex(color))
                c.arc(cx - r, cy - r, cx + r, cy + r, startAng=a0, extent=a1 - a0)
            elif k == "text":
                _, x, y, s, size, anchor, angle, bold, color, halo, fam = op
                fname = FONT_B if bold else FONT
                c.setFont(fname, size)
                c.setFillColor(_hex(color))
                tw = pdfmetrics.stringWidth(s, fname, size)
                dx = 0 if anchor == "start" else (-tw / 2 if anchor == "middle" else -tw)
                c.saveState()
                c.translate(x, y)
                if angle:
                    c.rotate(angle)
                if halo:
                    c.setFillColorRGB(1, 1, 1)
                    c.rect(dx - 0.5, -0.8, tw + 1.0, size * 1.02, stroke=0, fill=1)
                    c.setFillColor(_hex(color))
                    c.setFont(fname, size)
                c.drawString(dx, 0, s)
                c.restoreState()
        c.restoreState()
        c.showPage()
        c.save()

    # ---------------- штриховка ----------------
    def _hatch_poly(self, poly, spacing, angle, style, color):
        a = math.radians(angle)
        ca, sa = math.cos(a), math.sin(a)
        rot = [(p[0] * ca + p[1] * sa, -p[0] * sa + p[1] * ca) for p in poly]
        ymin = min(p[1] for p in rot)
        ymax = max(p[1] for p in rot)
        n = int((ymax - ymin) / spacing) + 1
        for i in range(n + 1):
            yy = ymin + i * spacing
            xs = []
            m = len(rot)
            for j in range(m):
                p1 = rot[j]
                p2 = rot[(j + 1) % m]
                if (p1[1] - yy) * (p2[1] - yy) < 0:
                    t = (yy - p1[1]) / (p2[1] - p1[1])
                    xs.append(p1[0] + t * (p2[0] - p1[0]))
            xs.sort()
            for j in range(0, len(xs) - 1, 2):
                x1, x2 = xs[j], xs[j + 1]
                q1 = (x1 * ca - yy * sa, x1 * sa + yy * ca)
                q2 = (x2 * ca - yy * sa, x2 * sa + yy * ca)
                self.line(q1, q2, style, color)


def _hex(color):
    if color.startswith("#") and len(color) == 7:
        return color
    if color.startswith("#") and len(color) == 4:      # #fff -> #ffffff
        return "#" + "".join(ch * 2 for ch in color[1:])
    return "#000000"


def _dash_svg(dash):
    if not dash:
        return ""
    return ' stroke-dasharray="%s"' % " ".join("%.2f" % d for d in dash)


def _dash_pdf(c, dash):
    if not dash:
        c.setDash([])
    else:
        c.setDash(list(dash), 0)


# ----------------------------------------------------------------------------
# Вид с масштабом
# ----------------------------------------------------------------------------
class View:
    """Вид: реальные мм багги -> мм листа."""

    def __init__(self, sheet, ox, oy, scale, rot=0.0, name=""):
        self.s = float(scale)
        self.ox, self.oy = float(ox), float(oy)
        self.rot = math.radians(rot)
        self.sheet = sheet
        self.name = name

    # преобразование
    def p(self, p):
        x, y = float(p[0]), float(p[1])
        if self.rot:
            c, s = math.cos(self.rot), math.sin(self.rot)
            x, y = x * c - y * s, x * s + y * c
        return (self.ox + x * self.s, self.oy + y * self.s)

    def pts(self, ps):
        return [self.p(q) for q in ps]

    # ---------------- линии ----------------
    def line(self, a, b, style="main", color="#000"):
        self.sheet.line(self.p(a), self.p(b), style, color)

    def polyline(self, ps, style="main", color="#000", close=False):
        self.sheet.polyline(self.pts(ps), style, color, close)

    def polygon(self, ps, style="main", color="#000", fill=None, close=True):
        self.sheet.polygon(self.pts(ps), style, color, fill, close)

    def circle(self, c, r, style="main", color="#000", fill=None):
        self.sheet.circle(self.p(c), r * self.s, style, color, fill)

    def arc(self, c, r, a0, a1, style="main", color="#000"):
        self.sheet.arc(self.p(c), r * self.s, a0 + math.degrees(self.rot),
                       a1 + math.degrees(self.rot), style, color)

    def circle_real(self, c, r, style="main", color="#000", fill=None):
        self.sheet.circle(self.p(c), r * self.s, style, color, fill)

    def rect(self, x, y, w, h, style="main", color="#000", fill=None):
        self.polygon([(x, y), (x + w, y), (x + w, y + h), (x, y + h)], style, color, fill)

    def text(self, p, s, size=3.0, anchor="start", angle=0.0, bold=False, color="#000",
             halo=True, rot_real=False):
        ang = angle
        if rot_real:
            ang = angle  # угол задан в реальной СК
        self.sheet.text(self.p(p), s, size, anchor, ang + math.degrees(self.rot), bold, color, halo)

    def hatch(self, ps, spacing=1.8, angle=45.0, style="thin", color="#000"):
        self.sheet.hatch(self.pts(ps), spacing, angle, style, color)

    # ---------------- конструктивные элементы ----------------
    def tube(self, a, b, d=40.0, style="main", color="#000", cap=True, fill=None):
        """Труба диаметром d между реальными точками a и b."""
        ax, ay = a
        bx, by = b
        dx, dy = bx - ax, by - ay
        L = math.hypot(dx, dy) or 1.0
        nx, ny = -dy / L * d / 2.0, dx / L * d / 2.0
        p1 = (ax + nx, ay + ny)
        p2 = (bx + nx, by + ny)
        p3 = (bx - nx, by - ny)
        p4 = (ax - nx, ay - ny)
        self.polygon([p1, p2, p3, p4], style=style, color=color, close=True, fill=fill)
        if cap:
            self.circle(a, d / 2.0, style, color, fill=fill or color)
            self.circle(b, d / 2.0, style, color, fill=fill or color)

    def centreline(self, a, b, style="axis"):
        self.line(a, b, style)

    def dim_h(self, x1, x2, y, off=8.0, text=None, size=3.0, arrows="auto",
              ext=True, gap=1.5, over=2.0, dec=0):
        a = self.p((x1, y))
        b = self.p((x2, y))
        sign = 1.0 if off >= 0 else -1.0
        ya = a[1] + off
        if ext:
            self.sheet.line((a[0], a[1] + sign * gap), (a[0], ya + sign * over), "thin")
            self.sheet.line((b[0], b[1] + sign * gap), (b[0], ya + sign * over), "thin")
        self.sheet.line((a[0], ya), (b[0], ya), "dim")
        val = text if text is not None else _fmt(abs(x2 - x1), dec)
        self._arrows_h((a[0], ya), (b[0], ya), val, size, arrows, off)

    def dim_v(self, y1, y2, x, off=8.0, text=None, size=3.0, arrows="auto",
              ext=True, gap=1.5, over=2.0, dec=0):
        a = self.p((x, y1))
        b = self.p((x, y2))
        sign = 1.0 if off >= 0 else -1.0
        xa = a[0] + off
        if ext:
            self.sheet.line((a[0] + sign * gap, a[1]), (xa + sign * over, a[1]), "thin")
            self.sheet.line((b[0] + sign * gap, b[1]), (xa + sign * over, b[1]), "thin")
        self.sheet.line((xa, a[1]), (xa, b[1]), "dim")
        val = text if text is not None else _fmt(abs(y2 - y1), dec)
        self._arrows_v((xa, a[1]), (xa, b[1]), val, size, arrows, off)

    def dim_aligned(self, p1, p2, off=8.0, text=None, size=3.0, dec=0):
        a = self.p(p1)
        b = self.p(p2)
        dx, dy = b[0] - a[0], b[1] - a[1]
        L = math.hypot(dx, dy)
        if L < 0.1:
            return
        ux, uy = dx / L, dy / L
        nx, ny = -uy, ux
        if (nx * off + ny * off) < 0 and off > 0:
            pass
        a2 = (a[0] + nx * off, a[1] + ny * off)
        b2 = (b[0] + nx * off, b[1] + ny * off)
        self.sheet.line((a[0] - nx * 1.2, a[1] - ny * 1.2), (a2[0] + nx * 2, a2[1] + ny * 2), "thin")
        self.sheet.line((b[0] - nx * 1.2, b[1] - ny * 1.2), (b2[0] + nx * 2, b2[1] + ny * 2), "thin")
        self.sheet.line(a2, b2, "dim")
        val = text if text is not None else _fmt(abs(_dist(p1, p2)), dec)
        ang = math.degrees(math.atan2(dy, dx))
        if ang > 90 or ang < -90:
            ang += 180
            a2, b2 = b2, a2
            nx, ny = -nx, -ny
        self._arrow(a2, (ux, uy), "dim")
        self._arrow(b2, (-ux, -uy), "dim")
        mid = ((a2[0] + b2[0]) / 2, (a2[1] + b2[1]) / 2)
        tp = (mid[0] + nx * 1.1, mid[1] + ny * 1.1)
        self.sheet.text(tp, val, size, "middle", ang, False, "#000", True)

    def dim_chain_h(self, xs, y, off=8.0, size=2.8, dec=0, step=None):
        for i in range(len(xs) - 1):
            o = off if step is None else off + i * 0
            self.dim_h(xs[i], xs[i + 1], y, o, size=size, dec=dec)

    def dim_chain_v(self, ys, x, off=8.0, size=2.8, dec=0):
        for i in range(len(ys) - 1):
            self.dim_v(ys[i], ys[i + 1], x, off, size=size, dec=dec)

    def dim_angle(self, vertex, p1, p2, r=16.0, text=None, size=3.0):
        v = self.p(vertex)
        a1 = math.degrees(math.atan2(p1[1] - vertex[1], p1[0] - vertex[0]))
        a2 = math.degrees(math.atan2(p2[1] - vertex[1], p2[0] - vertex[0]))
        self.sheet.arc(v, r, a1, a2, "dim")
        mid = math.radians((a1 + a2) / 2)
        tp = (v[0] + (r + 2.5) * math.cos(mid), v[1] + (r + 2.5) * math.sin(mid))
        val = text if text else "%d°" % round(abs(a2 - a1))
        self.sheet.text(tp, val, size, "middle", 0, False, "#000", True)

    def radius(self, c, r, angle=45.0, text=None, size=3.0, prefix="R"):
        cc = self.p(c)
        rp = r * self.s
        a = math.radians(angle)
        tip = (cc[0] + rp * math.cos(a), cc[1] + rp * math.sin(a))
        out = (cc[0] + (rp + 8) * math.cos(a), cc[1] + (rp + 8) * math.sin(a))
        self.sheet.line(cc, out, "dim")
        self._arrow(tip, (-math.cos(a), -math.sin(a)), "dim", flip=True)
        val = text if text is not None else "%s%d" % (prefix, round(r))
        self.sheet.text((out[0] + 1.0, out[1] + 1.0), val, size, "start", 0, False, "#000", True)

    def diameter(self, c, r, angle=45.0, text=None, size=3.0):
        self.radius(c, r, angle, text=(text or "⌀%d" % round(2 * r)), size=size, prefix="")

    def leader(self, target, lines, size=2.8, side="right", shelf=14.0, bend=8.0):
        t = self.p(target)
        if isinstance(lines, str):
            lines = [lines]
        sgn = 1 if side == "right" else -1
        elbow = (t[0] + sgn * bend, t[1] + bend)
        end = (elbow[0] + sgn * shelf, elbow[1])
        self.sheet.line(t, elbow, "thin")
        self.sheet.line(elbow, end, "thin")
        self._arrow(t, (t[0] - elbow[0], t[1] - elbow[1]), "thin", flip=True)
        anchor = "start" if sgn > 0 else "end"
        tx = end[0] + sgn * 1.0
        for i, ln in enumerate(lines):
            self.sheet.text((tx, end[1] + 1.2 + i * (size + 1.0)), ln, size, anchor, 0,
                            False, "#000", True)

    def label(self, target, text, size=3.0, side="right", shelf=12.0, bold=False):
        t = self.p(target)
        sgn = 1 if side == "right" else -1
        end = (t[0] + sgn * shelf, t[1] + 6)
        self.sheet.line(t, end, "thin")
        self.sheet.text((end[0] + sgn * 1.5, end[1] + 1.0), text, size,
                        "start" if sgn > 0 else "end", 0, bold, "#000", True)

    # ---------------- стрелки ----------------
    def _arrow(self, tip, direction, style="dim", flip=False, L=3.0, W=0.9):
        dx, dy = direction
        n = math.hypot(dx, dy) or 1.0
        dx, dy = dx / n, dy / n
        if flip:
            dx, dy = -dx, -dy
        bx, by = tip[0] + dx * L, tip[1] + dy * L
        px, py = -dy, dx
        self.sheet.polygon([tip, (bx + px * W, by + py * W), (bx - px * W, by - py * W)],
                           style=dict(w=0.1), fill="#000", color="#000")

    def _arrows_h(self, a, b, val, size, mode, off):
        L = abs(b[0] - a[0])
        if mode == "auto":
            inside = L > 14
        else:
            inside = mode == "inside"
        if inside:
            self._arrow(a, (a[0] - b[0], 0))
            self._arrow(b, (b[0] - a[0], 0))
            mid = ((a[0] + b[0]) / 2, a[1])
            self.sheet.text((mid[0], mid[1] + 1.1), val, size, "middle", 0, False, "#000", True)
        else:
            sgn = 1 if off >= 0 else -1
            self._arrow((a[0], a[1]), (-1, 0))
            self._arrow((b[0], b[1]), (1, 0))
            self.sheet.line((a[0] - 9, a[1]), (a[0] - 3.4, a[1]), "dim")
            self.sheet.line((b[0] + 3.4, b[1]), (b[0] + 9, b[1]), "dim")
            self.sheet.text(((a[0] + b[0]) / 2, a[1] + sgn * 1.2), val, size, "middle", 0,
                            False, "#000", True)

    def _arrows_v(self, a, b, val, size, mode, off):
        L = abs(b[1] - a[1])
        inside = (L > 14) if mode == "auto" else (mode == "inside")
        if inside:
            self._arrow(a, (0, a[1] - b[1]))
            self._arrow(b, (0, b[1] - a[1]))
            mid = ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)
            self.sheet.text((mid[0] - 1.2, mid[1]), val, size, "middle", 90, False, "#000", True)
        else:
            self._arrow((a[0], a[1]), (0, -1))
            self._arrow((b[0], b[1]), (0, 1))
            self.sheet.text((a[0] - 1.2, (a[1] + b[1]) / 2), val, size, "middle", 90,
                            False, "#000", True)


def _dist(p1, p2):
    return math.hypot(p2[0] - p1[0], p2[1] - p1[1])


def _fmt(v, dec=0):
    if dec == 0:
        return "%d" % round(v)
    return ("%." + str(dec) + "f") % v
