# -*- coding: utf-8 -*-
"""Лист 1 — Общий вид багги «Кросс-1»."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.00.00 ВО"
NAME = "Багги кросс одноместный «Кросс-1». Общий вид"
TOTAL = 8
SCALE = "1:10"

MODE = ["side"]


def _proj(p):
    if MODE[0] == "side":
        return (p[0], p[2])
    if MODE[0] == "top":
        return (p[0], p[1])
    return (p[1], p[2])


def frame(view, style="thin", fill=None):
    for lab, a, b, t in S.all_tubes():
        pa, pb = _proj(a), _proj(b)
        d = S.TUBE_TYPES[t]["d"]
        if math.hypot(pb[0] - pa[0], pb[1] - pa[1]) < d * 0.6:
            view.circle(pa, d / 2, style, fill=fill)
        else:
            view.tube(pa, pb, d, style, fill=fill, cap=False)


def susp_side(v, sus, wc_x):
    lo, up = sus["lower_out"], sus["upper_out"]
    v.line((lo[0], lo[2]), (up[0], up[2]), "main")          # поворотный кулак
    v.line((sus["lower_in"][0], sus["lower_in"][2]), (lo[0], lo[2]), "thin")
    v.line((sus["lower_in2"][0], sus["lower_in2"][2]), (lo[0], lo[2]), "thin")
    v.line((sus["upper_in"][0], sus["upper_in"][2]), (up[0], up[2]), "thin")
    v.line((sus["upper_in2"][0], sus["upper_in2"][2]), (up[0], up[2]), "thin")


def susp_front_view(v, sus, side=1):
    wc = (side * sus["wc"][1], sus["wc"][2])
    lo = (side * sus["lower_out"][1], sus["lower_out"][2])
    up = (side * sus["upper_out"][1], sus["upper_out"][2])
    v.line(lo, up, "main")
    v.line((side * sus["lower_in"][1], sus["lower_in"][2]), lo, "thin")
    v.line((side * sus["lower_in2"][1], sus["lower_in2"][2]), lo, "thin")
    v.line((side * sus["upper_in"][1], sus["upper_in"][2]), up, "thin")
    v.line((side * sus["upper_in2"][1], sus["upper_in2"][2]), up, "thin")
    v.line(up, (side * sus["upper_in"][1], sus["upper_in"][2]), "thin")
    v.circle(wc, 45.0, "main")


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale=SCALE, mass="340 кг", sheet=1, total=TOTAL,
                  material="Пространственная рама, ст. 20")

    # ======================= ВИД СБОКУ =======================
    MODE[0] = "side"
    sv = sh.view(90, 255, 0.1)
    sh.line((50, 255), (352, 255), "thin")
    for i in range(0, 302, 12):
        sh.line((52 + i, 254), (56 + i, 249), "thin")

    C.wheel_side(sv, (0, S.TIRE_R))
    C.wheel_side(sv, (S.WB, S.TIRE_R))
    C.hub_side(sv, (0, S.TIRE_R))
    C.hub_side(sv, (S.WB, S.TIRE_R))
    susp_side(sv, S.SUSP_F, 0)
    susp_side(sv, S.SUSP_R, S.WB)

    frame(sv)
    # радиатор
    sv.rect(S.RADIATOR["x0"], S.RADIATOR["z0"],
            S.RADIATOR["x1"] - S.RADIATOR["x0"], S.RADIATOR["z1"] - S.RADIATOR["z0"], "main")
    # двигатель
    C.engine_block(sv, S.ENGINE)
    # выпуск
    sv.polyline([(1770, 480), (1960, 470), (2080, 520), (2150, 560)], "main")
    # топливный бак
    sv.rect(S.FUEL_TANK["x0"], S.FUEL_TANK["z0"],
            S.FUEL_TANK["x1"] - S.FUEL_TANK["x0"], S.FUEL_TANK["z1"] - S.FUEL_TANK["z0"], "main")
    # сиденье, пилот
    C.seat_side(sv)
    C.driver_side(sv)
    # амортизаторы в проекции
    C.shock(sv, (S.SUSP_F["shock_low"][0], S.SUSP_F["shock_low"][2]),
            (S.SUSP_F["shock_up"][0], S.SUSP_F["shock_up"][2]),
            coils=5, amp=16.0, bw=30, eye=10)
    C.shock(sv, (S.SUSP_R["shock_low"][0], S.SUSP_R["shock_low"][2]),
            (S.SUSP_R["shock_up"][0], S.SUSP_R["shock_up"][2]),
            coils=5, amp=16.0, bw=30, eye=10)
    # рулевая колонка и руль
    sw = S.STEER_WHEEL
    sv.line((S.RACK["x"], S.RACK["z"]), (sw[0], sw[2]), "main")
    sv.polyline([(sw[0] - 30, sw[2] + 30), (sw[0] + 45, sw[2] - 5),
                 (sw[0] + 55, sw[2] + 130), (sw[0] - 22, sw[2] + 160)], "main")
    # аккумулятор
    sv.rect(1420, 620, 230, 150, "main")

    sh.view_label((60, 404), "ВИД СБОКУ", "1:10")

    # размеры сбоку
    sv.dim_h(0, S.WB, 0, off=-9, size=2.7)
    sv.dim_h(S.X_NOSE, S.X_TAIL, 0, off=-19, size=2.7)
    sv.dim_h(S.X_NOSE, 0, 0, off=-29, size=2.3)
    sv.dim_h(S.WB, S.X_TAIL, 0, off=-29, size=2.3)
    sv.dim_v(0, S.CAGE_TOP, S.X_TAIL + 170, off=8, size=2.7)
    sv.dim_v(0, S.GROUND_CLEAR, -350, off=-6, size=2.5)
    sv.leader((0, S.TIRE_R * 2 + 30), ["⌀635 — 25×8-12"], side="left", shelf=10, bend=6)
    sv.leader((S.WB, S.TIRE_R * 2 + 10), ["⌀635 — 25×10-12"], side="right", shelf=12, bend=6)

    # позиции (вид сбоку)
    C.balloon(sv, (900, 1385), 1, (-24, 12))
    C.balloon(sv, (300, 845), 3, (-26, 12))
    C.balloon(sv, (1200, 860), 5, (-14, 22))
    C.balloon(sv, (640, 830), 6, (-6, 14))
    C.balloon(sv, (1990, 700), 8, (22, 14))
    C.balloon(sv, (1540, 720), 12, (-4, 34))

    # ======================= ВИД СВЕРХУ =======================
    MODE[0] = "top"
    tv = sh.view(90, 128, 0.1)
    C.wheel_plan(tv, (0, S.HALF_T_F), w=S.TIRE_WF)
    C.wheel_plan(tv, (0, -S.HALF_T_F), w=S.TIRE_WF)
    C.wheel_plan(tv, (S.WB, S.HALF_T_R), w=S.TIRE_WR)
    C.wheel_plan(tv, (S.WB, -S.HALF_T_R), w=S.TIRE_WR)
    frame(tv)
    e = S.ENGINE
    tv.rect(e["x0"], e["y0"], e["x1"] - e["x0"], e["y1"] - e["y0"], "main")
    tv.rect(S.FUEL_TANK["x0"], S.FUEL_TANK["y0"],
            S.FUEL_TANK["x1"] - S.FUEL_TANK["x0"], S.FUEL_TANK["y1"] - S.FUEL_TANK["y0"], "main")
    tv.rect(S.RADIATOR["x0"], S.RADIATOR["y0"],
            S.RADIATOR["x1"] - S.RADIATOR["x0"], S.RADIATOR["y1"] - S.RADIATOR["y0"], "main")
    tv.polygon([(950, 230), (1260, 250), (1260, -250), (950, -230)], "main")
    # цепь
    tv.line((S.SPROCKET_ENG[0], S.SPROCKET_ENG[1]), (S.SPROCKET_DIFF[0], S.SPROCKET_DIFF[1]),
            "hidden")
    # полуоси
    tv.line((S.DIFF[0], 90), (S.WB, S.HALF_T_R - 60), "main")
    tv.line((S.DIFF[0], -90), (S.WB, -(S.HALF_T_R - 60)), "main")

    sh.view_label((60, 28), "ВИД СВЕРХУ", "1:10")
    tv.dim_v(S.HALF_T_F, -S.HALF_T_F, -360, off=-7, size=2.5, text="1520")
    tv.dim_v(S.HALF_T_R, -S.HALF_T_R, S.X_TAIL + 60, off=7, size=2.5, text="1500")
    tv.dim_v(S.HALF_T_R + S.TIRE_WR / 2, -(S.HALF_T_R + S.TIRE_WR / 2),
             S.X_TAIL + 60, off=18, size=2.5, text="1754")
    # позиции (вид сверху)
    C.balloon(tv, (1555, 0), 2, (0, 48))
    C.balloon(tv, (1480, -120), 4, (-6, -33))
    C.balloon(tv, (200, 660), 7, (-10, -26))
    C.balloon(tv, (2030, 90), 9, (0, -52))
    C.balloon(tv, (1700, -195), 10, (-8, -46))
    C.balloon(tv, (2100, 420), 11, (16, 14))

    # ======================= ВИД СПЕРЕДИ =======================
    MODE[0] = "front"
    fv = sh.view(442, 262, 0.05)
    C.wheel_front(fv, (S.HALF_T_F, S.TIRE_R))
    C.wheel_front(fv, (-S.HALF_T_F, S.TIRE_R))
    susp_front_view(fv, S.SUSP_F, 1)
    susp_front_view(fv, S.SUSP_F, -1)
    frame(fv)
    sh.view_label((392, 342), "ВИД СПЕРЕДИ", "1:20")
    fv.dim_h(-S.HALF_T_F, S.HALF_T_F, 0, off=-8, size=2.3, text="1520")
    fv.dim_v(0, S.CAGE_TOP, S.HALF_T_F + 210, off=10, size=2.3, text="1400")

    # =================== ТАБЛИЦА СОСТАВНЫХ ЧАСТЕЙ ===================
    parts = [
        ["Поз.", "Наименование", "Кол."],
        ["1", "Каркас (рама) сварной", "1"],
        ["2", "Двигатель 250 см³ с КПП", "1"],
        ["3", "Радиатор с вентилятором", "1"],
        ["4", "Топливный бак 12 л", "1"],
        ["5", "Сиденье с 4-точ. ремнями", "1"],
        ["6", "Рулевая колонка с валом", "1"],
        ["7", "Передняя подвеска (2 рычага)", "2"],
        ["8", "Задняя подвеска (2 рычага)", "2"],
        ["9", "Редуктор с дифференциалом", "1"],
        ["10", "Цепная передача 520", "1"],
        ["11", "Полуоси со ШРУСами", "2"],
        ["12", "Аккумулятор 12 В, 14 А·ч", "1"],
    ]
    sh.table(392, 246, [10, 148, 12], parts, size=2.4, row_h=4.1,
             align=["center", "start", "center"])

    # ======================= ТТХ =======================
    rows = [
        ["Параметр", "Значение"],
        ["Габариты (Д×Ш×В)", "2700×1754×1400"],
        ["База / колея", "2050 / 1520–1500"],
        ["Дорожный просвет", "300 мм"],
        ["Масса сухая / полная", "340 / 430 кг"],
        ["Двигатель", "249 см³, 4Т, ~28 л.с."],
        ["Привод", "цепь + редуктор, RWD"],
        ["Ход подвески П/З", "300 / 350 мм"],
        ["Колёса", "25×8-12 / 25×10-12"],
    ]
    sh.table(392, 189, [62, 108], rows, size=2.4, row_h=4.1)

    # ======================= ПРИМЕЧАНИЯ =======================
    sh.notes(392, 140, [
        "Размеры в мм; база — ось передних колёс.",
        "Позиции 1…12 — см. таблицу состава.",
        "Рабочие размеры узлов — листы 2…8.",
    ], size=2.3, line_h=3.6, title="Указания")

    return sh


if __name__ == "__main__":
    pass
