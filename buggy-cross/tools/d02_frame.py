# -*- coding: utf-8 -*-
"""Лист 2 — Рама (каркас) багги. Виды, координаты узлов, раскрой труб."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.01.00 СБ"
NAME = "Рама сварная. Каркас безопасности"
TOTAL = 8

MODE = ["side"]


def _proj(p):
    if MODE[0] == "side":
        return (p[0], p[2])
    if MODE[0] == "top":
        return (p[0], p[1])
    return (p[1], p[2])


def draw_frame(view, style="main"):
    for lab, a, b, t in S.all_tubes():
        pa, pb = _proj(a), _proj(b)
        d = S.TUBE_TYPES[t]["d"]
        if math.hypot(pb[0] - pa[0], pb[1] - pa[1]) < d * 0.6:
            view.circle(pa, d / 2, style, fill="#fff")
        else:
            view.tube(pa, pb, d, style, fill="#fff", cap=False)
    for name in S.N:
        view.circle(_proj(S.N[name]), 7.0, "thin", fill="#000")


def node_label(view, name, dx=0.0, dy=0.0, size=2.1):
    p = S.N[name] if name in S.N else S.node(name)
    v = _proj(p)
    pp = view.p(v)
    view.sheet.text((pp[0] + dx, pp[1] + dy), name, size, "start", bold=True)


def cut_rows(group):
    rows = [["Поз.", "Ø×s", "Длина, мм", "Кол."]]
    for lab, n1, n2, t, note in S.TUBES:
        if t != group:
            continue
        a, b = S.node(n1), S.node(n2)
        L = S.dist(a, b)
        qty = 2 if S.mirrored((lab, n1, n2, t)) else 1
        rows.append([lab, "%d×%.1f" % (S.TUBE_TYPES[t]["d"], S.TUBE_TYPES[t]["t"]),
                     "%d" % round(L, -1), str(qty)])
    return rows


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale="1:10", mass="62 кг", sheet=2, total=TOTAL,
                  material="Ст. 20, ГОСТ 8734")

    # ------------------------- ВИД СБОКУ -------------------------
    MODE[0] = "side"
    sv = sh.view(60, 255, 0.1)
    draw_frame(sv)
    sh.view_label((48, 403), "ВИД СБОКУ (рама)", "1:10")

    xs = [-120, 380, 1180, 1900, 2150]
    for i in range(len(xs) - 1):
        sv.dim_h(xs[i], xs[i + 1], 0 + 300, off=-9, size=2.4)
    sv.dim_v(300, 780, 1900, off=8, size=2.3, text="480")

    labels = {
        "L1": (-10, 2), "L2": (-10, 2), "L3": (-10, 2), "F2": (3, -7),
        "U1": (-4, 4), "U2": (2, 4), "D1": (-10, 2), "S1": (2, 2), "R1": (2, 4),
        "P1": (-12, -6), "P4": (2, 3), "R2": (2, -6), "R3": (2, 3),
    }
    for nm, (dx, dy) in labels.items():
        node_label(sv, nm, dx, dy)

    # ------------------------- ВИД СВЕРХУ -------------------------
    MODE[0] = "top"
    tv = sh.view(60, 170, 0.1)
    draw_frame(tv)
    sh.view_label((48, 208), "ВИД СВЕРХУ", "1:10")
    tv.dim_v(330, -330, -250, off=-7, size=2.4, text="660")
    tv.dim_v(285, -285, 500, off=8, size=2.3, text="570")
    tv.dim_v(300, -300, 1300, off=8, size=2.3, text="600")
    tv.dim_v(340, -340, 2050, off=8, size=2.3, text="680")

    # ------------------------- ВИД СПЕРЕДИ -------------------------
    MODE[0] = "front"
    fv = sh.view(330, 255, 0.1)
    draw_frame(fv)
    sh.view_label((297, 403), "ВИД СПЕРЕДИ", "1:10")
    fv.dim_v(300, 1400, 470, off=8, size=2.3)
    fv.dim_v(300, 760, -330, off=-12, size=2.2, text="460")
    fv.dim_h(-330, 330, 300, off=-9, size=2.3, text="660")

    # ------------------------- СВОДНАЯ ТАБЛИЦА ТРУБ -------------------------
    groups = {}
    for lab, a, b, t in S.all_tubes():
        g = groups.setdefault(t, dict(n=0, L=0.0))
        g["n"] += 1
        g["L"] += S.dist(a, b)
    rows = [["Тип", "Назначение", "Труба Ø×s", "Кол-во", "Длина, м", "Масса, кг"]]
    names = {"A": "основной каркас", "B": "вспомогательный", "C": "раскосы",
             "D": "связи"}
    tot_n, tot_L, tot_M = 0, 0.0, 0.0
    for key in ["A", "B", "C", "D"]:
        d = S.TUBE_TYPES[key]
        g = groups.get(key, dict(n=0, L=0.0))
        Lm = g["L"] / 1000.0
        area = math.pi * (d["d"] - d["t"]) * d["t"]
        mass = area * 1e-6 * Lm * 7850
        tot_n += g["n"]; tot_L += Lm; tot_M += mass
        rows.append([key, names[key], "%d×%.1f" % (d["d"], d["t"]), str(g["n"]),
                     "%.1f" % Lm, "%.1f" % mass])
    rows.append(["", "ИТОГО", "", str(tot_n), "%.1f" % tot_L, "%.1f" % tot_M])
    sh.table(390, 412, [12, 52, 30, 22, 26, 26], rows, size=2.3, row_h=4.4,
             align=["center", "start", "center", "center", "center", "center"])

    # ------------------------- УКАЗАНИЯ -------------------------
    sh.notes(390, 374, [
        "Материал труб — ст. 20 ГОСТ 8734; допускается 25CrMo4 с термообработкой.",
        "Стыки — врезка «в ус», зазор ≤1 мм; сварка TIG/MIG, катет 3…4 мм.",
        "Координаты узлов — табл. 1; правый борт зеркален левому.",
        "Порядок сварки и стапель — см. «Технология сборки», разд. 2.",
        "Масса рамы без кронштейнов 62 кг, допуск ±4 %.",
    ], size=2.2, line_h=3.8, title="Указания к раме")

    # ------------------------- КООРДИНАТЫ УЗЛОВ -------------------------
    names = ["L1", "F2", "L2", "L3", "U1", "U2", "D1", "S1", "R1",
             "P1", "P2", "P3", "P4", "R2", "R3", "HB1"]
    rows = [["Узел", "X", "Y", "Z", "Узел", "X", "Y", "Z"]]
    half = (len(names) + 1) // 2
    for i in range(half):
        row = []
        for j in (i, i + half):
            if j < len(names):
                nm = names[j]
                x, y, z = S.N[nm]
                row += [nm, "%d" % x, "%d" % y, "%d" % z]
            else:
                row += ["", "", "", ""]
        rows.append(row)
    sh.text((390, 345), "Таблица 1. Координаты узлов рамы, мм", 2.4, bold=True)
    sh.table(390, 340, [13, 15, 13, 13, 13, 15, 13, 13], rows, size=2.2, row_h=4.0,
             align=["center"] * 8)

    # ------------------------- ТРЕБОВАНИЯ К КАРКАСУ -------------------------
    sh.notes(390, 300, [
        "Высота каркаса над сиденьем ≥ 900 мм, над шлемом ≥ 50 мм.",
        "Главная дуга — неразрезная, без усилений в зоне изгиба.",
        "Боковой брус A13 — на высоте 760 мм от земли, обе стороны.",
        "Диагональ двери B2 — обязательна с обеих сторон.",
        "Поперечина ремней B18 — 880 мм, на уровне плеч пилота.",
    ], size=2.2, line_h=3.8, title="Требования к каркасу")

    # ------------------------- РАСКРОЙ ГРУППЫ A -------------------------
    sh.text((390, 272), "Таблица 2. Раскрой основного каркаса (гр. A)", 2.4, bold=True)
    sh.table(390, 267, [16, 26, 34, 18], cut_rows("A"), size=2.2, row_h=4.0,
             align=["center", "center", "center", "center"])

    # ------------------------- ВЫНОСКИ -------------------------
    C.balloon(sv, (900, 300), "A", (-26, -16), r=3.2, size=2.4)
    C.balloon(sv, (760, 1385), "B", (10, 14), r=3.2, size=2.4)

    return sh


if __name__ == "__main__":
    pass
