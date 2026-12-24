# -*- coding: utf-8 -*-
"""Общие графические элементы: колёса, амортизаторы, двигатель, сиденье."""
import math
import spec as S


def rrect_pts(cx, cy, w, h, r, seg=8):
    """Прямоугольник со скруглёнными углами (список точек)."""
    r = min(r, w / 2, h / 2)
    pts = []
    corners = [(cx + w / 2 - r, cy + h / 2 - r, 0),
               (cx - w / 2 + r, cy + h / 2 - r, 90),
               (cx - w / 2 + r, cy - h / 2 + r, 180),
               (cx + w / 2 - r, cy - h / 2 + r, 270)]
    for ccx, ccy, a0 in corners:
        for i in range(seg + 1):
            a = math.radians(a0 + 90.0 * i / seg)
            pts.append((ccx + r * math.cos(a), ccy + r * math.sin(a)))
    return pts


def wheel_side(v, c, r=S.TIRE_R, rim=S.RIM_D / 2, hub=48.0, ticks=26, style="main"):
    v.circle(c, r, style)
    v.circle(c, rim, "main")
    v.circle(c, hub, style)
    v.circle(c, rim * 0.55, "thin")
    for i in range(ticks or 0):
        a = 2 * math.pi * i / max(ticks, 1)
        p1 = (c[0] + (r - 14) * math.cos(a), c[1] + (r - 14) * math.sin(a))
        p2 = (c[0] + r * math.cos(a), c[1] + r * math.sin(a))
        v.line(p1, p2, "thin")
    for i in range(5):
        a = 2 * math.pi * i / 5 + 0.3
        v.line(c, (c[0] + (hub + 6) * math.cos(a), c[1] + (hub + 6) * math.sin(a)), "thin")


def wheel_plan(v, c, w=S.TIRE_WR, l=S.TIRE_D, rim_w=S.RIM_D, style="main"):
    v.polygon(rrect_pts(c[0], c[1], l, w, 40.0), style=style)
    v.polygon(rrect_pts(c[0], c[1], rim_w, w * 0.72, 20.0), style="thin")
    v.line((c[0] - l / 2, c[1]), (c[0] + l / 2, c[1]), "axis")


def wheel_front(v, c, w=S.TIRE_WF, r=S.TIRE_R, style="main"):
    v.polygon(rrect_pts(c[0], c[1], w, 2 * r, 55.0), style=style)
    v.polygon(rrect_pts(c[0], c[1], w * 0.72, S.RIM_D, 22.0), style="thin")
    v.line((c[0] - w / 2, c[1]), (c[0] + w / 2, c[1]), "axis")


def shock(v, p1, p2, body=(0.30, 0.97), spring=(0.10, 0.86), coils=7, amp=30.0,
          bw=46.0, eye=15.0, style="main"):
    a, b = p1, p2
    L = math.hypot(b[0] - a[0], b[1] - a[1])
    ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
    nx, ny = -uy, ux

    def pt(t, off=0.0):
        return (a[0] + ux * L * t + nx * off, a[1] + uy * L * t + ny * off)

    # корпус
    b0, b1 = pt(body[0], bw / 2), pt(body[0], -bw / 2)
    b2, b3 = pt(body[1], -bw / 2), pt(body[1], bw / 2)
    v.polygon([b0, b1, b2, b3], style=style)
    # шток
    v.line(pt(body[0]), pt(body[1] + 0.03), "main")
    v.line(pt(body[0], bw * 0.22), pt(body[1], bw * 0.22), "main")
    v.line(pt(body[0], -bw * 0.22), pt(body[1], -bw * 0.22), "main")
    # проушины
    v.circle(a, eye, style)
    v.circle(b, eye, style)
    # пружина
    n = coils * 2
    pts = []
    for i in range(n + 1):
        t = spring[0] + (spring[1] - spring[0]) * i / n
        off = amp * (1 if i % 2 else -1)
        if i == 0 or i == n:
            off = 0
        pts.append(pt(t, off))
    v.polyline(pts, "main")


def spring(v, p1, p2, coils=7, amp=30.0, style="main"):
    a, b = p1, p2
    L = math.hypot(b[0] - a[0], b[1] - a[1])
    ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
    nx, ny = -uy, ux
    n = coils * 2
    pts = []
    for i in range(n + 1):
        t = 0.04 + 0.92 * i / n
        off = amp * (1 if i % 2 else -1)
        if i in (0, n):
            off = 0
        pts.append((a[0] + ux * L * t + nx * off, a[1] + uy * L * t + ny * off))
    v.polyline(pts, style)


def engine_block(v, box, fins=9):
    x0, x1, z0, z1 = box["x0"], box["x1"], box["z0"], box["z1"]
    v.polygon(rrect_pts((x0 + x1) / 2, (z0 + z1) / 2, x1 - x0, z1 - z0, 45.0), style="main")
    for i in range(fins):
        zz = z0 + 40 + i * (z1 - z0 - 90) / fins
        v.line((x0 + 30, zz), (x1 - 30, zz), "thin")
    # головка цилиндра
    v.rect(x0 + 60, z1, 190.0, 70.0, "main")


def seat_side(v, hip=S.HIP, back=S.SEAT_BACK_X, base=310.0, top=980.0):
    xh, _, zh = hip
    pts = [(xh - 220, base), (xh + 120, base), (xh + 130, zh + 40),
           (back + 10, zh + 90), (back + 30, top), (back - 40, top + 10),
           (back - 70, zh + 60), (xh - 190, zh + 30)]
    v.polygon(pts, style="main", fill="#e8e8e8")
    # подушка
    v.line((xh - 200, zh + 42), (xh + 110, zh + 52), "main")


def driver_side(v, hip=S.HIP, scale_note=False):
    xh, _, zh = hip
    # торс
    v.polygon([(xh - 60, zh + 40), (xh + 40, zh + 40), (xh + 110, zh + 470),
               (xh + 40, zh + 520), (xh - 70, zh + 470)], style="thin")
    # шлем
    v.circle((xh + 20, zh + 610), 118.0, "thin")
    # нога
    v.polyline([(xh - 40, zh + 60), (xh - 300, zh + 40), (xh - 380, zh - 60)], "thin")
    # руки
    v.polyline([(xh + 70, zh + 430), (xh - 190, zh + 380), (xh - 300, zh + 430)], "thin")
    # ремень
    v.line((xh + 80, zh + 470), (xh - 90, zh + 30), "thin")


def arrow_direction(v, p, ang, ln=30.0, size=3.0, label=None):
    a = math.radians(ang)
    p1 = (p[0] + ln * math.cos(a), p[1] + ln * math.sin(a))
    v.line(p, p1, "thin")
    v.sheet._arrow(v.p(p1), (math.cos(a), math.sin(a)), dict(w=0.15), flip=False)
    if label:
        v.text(p1, label, size, "middle")


def balloon(v, target, num, offset, r=3.4, size=2.9):
    """Выноска-позиция: точка на объекте -> кружок с номером."""
    t = v.p(target)
    p = (t[0] + offset[0], t[1] + offset[1])
    v.sheet.line(t, p, "thin")
    v.sheet.circle(t, 0.7, dict(w=0.1), fill="#000")
    v.sheet.circle(p, r, "thin", fill="#fff")
    v.sheet.text((p[0], p[1] - 1.0), str(num), size, "middle")


def hub_side(v, center, style="main"):
    v.circle(center, 62.0, style)
    v.circle(center, 26.0, style, fill="#fff")
