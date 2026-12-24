# -*- coding: utf-8 -*-
"""Лист 4 — Задняя подвеска: 2-рычажная независимая, полуоси со ШРУСами."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.03.00 СБ"
NAME = "Подвеска задняя. Независимая, полуоси со ШРУСами"
TOTAL = 8
R = S.SUSP_R


def ball(v, p, r=15.0):
    v.circle(p, r, "main", fill="#fff")
    v.circle(p, r * 0.4, "main", fill="#000")


def bush(v, p, r=22.0):
    v.circle(p, r, "main", fill="#fff")
    v.circle(p, r * 0.45, "main", fill="#000")


def corner_rear_view(v, side=1):
    lo_in = (side * R["lower_in"][1], R["lower_in"][2])
    lo_out = (side * R["lower_out"][1], R["lower_out"][2])
    up_in = (side * R["upper_in"][1], R["upper_in"][2])
    up_out = (side * R["upper_out"][1], R["upper_out"][2])
    v.tube(lo_in, lo_out, 36.0, "main", fill="#fff", cap=False)
    v.tube(up_in, up_out, 32.0, "main", fill="#fff", cap=False)
    v.tube(lo_out, up_out, 36.0, "main", fill="#fff", cap=False)
    hub = (side * R["wc"][1], R["wc"][2])
    v.tube(lo_out, hub, 42.0, "main", fill="#fff", cap=False)
    bush(v, lo_in, 20.0); bush(v, up_in, 18.0)
    ball(v, lo_out); ball(v, up_out)
    v.circle(hub, 58.0, "main", fill="#fff")
    v.circle(hub, 24.0, "main", fill="#fff")
    C.shock(v, (side * R["shock_low"][1], R["shock_low"][2]),
            (side * R["shock_up"][1], R["shock_up"][2]),
            coils=6, amp=22.0, bw=34, eye=12)


def plan_half(v):
    """План правого борта задней подвески."""
    lo1 = (R["lower_in"][0], R["lower_in"][1])
    lo2 = (R["lower_in2"][0], R["lower_in2"][1])
    lo_out = (R["lower_out"][0], R["lower_out"][1])
    up1 = (R["upper_in"][0], R["upper_in"][1])
    up2 = (R["upper_in2"][0], R["upper_in2"][1])
    up_out = (R["upper_out"][0], R["upper_out"][1])
    # рычаги
    v.tube(lo1, lo_out, 36.0, "main", fill="#fff", cap=False)
    v.tube(lo2, lo_out, 36.0, "main", fill="#fff", cap=False)
    v.tube(up1, up_out, 32.0, "main", fill="#fff", cap=False)
    v.tube(up2, up_out, 32.0, "main", fill="#fff", cap=False)
    bush(v, lo1); bush(v, lo2); bush(v, up1); bush(v, up2)
    ball(v, lo_out); ball(v, up_out)
    # полуось
    d0 = (S.DIFF[0], S.DIFF[1] + 95)
    d1 = (S.DIFF[0], S.DIFF[1] + 150)
    v.line(d0, d1, "thick")
    v.circle(d0, 34.0, "main", fill="#fff")
    v.circle(d1, 30.0, "main", fill="#fff")
    v.tube(d1, (R["wc"][0], R["wc"][1] - 60), 46.0, "main", fill="#fff", cap=False)
    v.circle((R["wc"][0], R["wc"][1] - 60), 36.0, "main", fill="#fff")
    # редуктор
    v.rect(S.DIFF[0] - 110, S.DIFF[1] - 95, 220, 190, "main", fill="#fff")
    v.circle((S.DIFF[0], S.DIFF[1]), 30.0, "thin")
    # колесо
    C.wheel_plan(v, (R["wc"][0], R["wc"][1]), w=S.TIRE_WR, style="phantom")
    v.line((R["wc"][0] - 340, R["wc"][1]), (R["wc"][0] + 340, R["wc"][1]), "axis")
    C.shock(v, (R["shock_low"][0], R["shock_low"][1]),
            (R["shock_up"][0], R["shock_up"][1]), coils=6, amp=22.0, bw=34, eye=12)


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale="1:10", mass="58 кг", sheet=4, total=TOTAL,
                  material="Ст. 20, 40Х (полуоси)")

    # ------------------------- ВИД СЗАДИ (1:10) -------------------------
    rv = sh.view(115, 320, 0.1)
    sh.line((20, 320), (210, 320), "thin")
    for i in range(0, 188, 8):
        sh.line((22 + i, 319), (25 + i, 315), "thin")
    C.wheel_front(rv, (S.HALF_T_R, S.TIRE_R), w=S.TIRE_WR, style="hidden")
    C.wheel_front(rv, (-S.HALF_T_R, S.TIRE_R), w=S.TIRE_WR, style="hidden")
    corner_rear_view(rv, 1)
    corner_rear_view(rv, -1)
    sh.view_label((22, 411), "ВИД СЗАДИ", "1:10", size=4.2)
    rv.dim_h(-S.HALF_T_R, S.HALF_T_R, 0, off=-10, size=2.6)
    rv.dim_h(-R["lower_out"][1], R["lower_out"][1], 0, off=-20, size=2.4, text="1360")
    rv.dim_v(0, 860, S.HALF_T_R + 260, off=8, size=2.3, text="860")

    # ------------------------- ПЛАН (1:5) -------------------------
    pv = sh.view(-205, 60, 0.2)
    plan_half(pv)
    sh.view_label((35, 240), "ПЛАН (правый борт)", "1:5", size=4.2)
    pv.dim_h(1950, 2140, 900, off=8, size=2.3, text="190")
    pv.dim_v(200, 680, 1870, off=-8, size=2.3, text="480")
    pv.leader((2050, 480), ["полуось со ШРУСами", "L = 570 мм"], side="right",
              shelf=14, bend=7)

    # ------------------------- ТАБЛИЦА 1 -------------------------
    pts = [
        ["Точка крепления", "X", "Y", "Z"],
        ["Нижний рычаг, внутр. 1", "1950", "200", "300"],
        ["Нижний рычаг, внутр. 2", "2140", "200", "300"],
        ["Нижний шаровой шарнир", "2050", "680", "300"],
        ["Верхний рычаг, внутр. 1", "1960", "230", "560"],
        ["Верхний рычаг, внутр. 2", "2150", "230", "560"],
        ["Верхний шаровой шарнир", "2050", "650", "560"],
        ["Нижнее крепл. амортизатора", "2080", "540", "310"],
        ["Верхнее крепл. амортизатора", "1850", "460", "860"],
        ["Центр редуктора", "2030", "0", "340"],
        ["Ступица колеса", "2050", "680", "318"],
    ]
    sh.text((392, 412), "Таблица 1. Точки крепления, мм (правый борт)", 2.5, bold=True)
    sh.table(392, 407, [64, 18, 18, 18], pts, size=2.2, row_h=4.1,
             align=["start", "center", "center", "center"])

    # ------------------------- ТАБЛИЦА 2 -------------------------
    par = [
        ["Параметр", "Значение"],
        ["Ход колеса", "350 мм (сжатие 210 / отбой 140)"],
        ["Развал (camber)", "0°30′"],
        ["Кастор / KPI", "0° (ведущая ось)"],
        ["Амортизатор", "600 мм, ход 170 мм"],
        ["Пружина", "350 lb/in (61 Н/мм)"],
        ["Полуось", "Ø30, ШРУСы от квадроцикла"],
        ["Редуктор", "конический, i = 3,9, дифф."],
        ["Шины", "25×10-12, 0,7 бар"],
        ["Ступица / подшипники", "4×110, 6206/6207"],
    ]
    sh.text((392, 351), "Таблица 2. Параметры подвески", 2.5, bold=True)
    sh.table(392, 346, [58, 120], par, size=2.2, row_h=4.1)

    sh.notes(392, 262, [
        "Рычаги — сварные, труба Ø36×2 и Ø32×2; проушины под сайлентблоки.",
        "ШРУСы — наружные и внутренние от квадроцикла 500 см³, пыльники.",
        "Осевой люфт полуоси — не более 0,3 мм, фиксация стопорным кольцом.",
        "Сход-развал задней оси не регулируется, проверяется геометрия рычагов.",
        "Момент затяжки гайки ступицы — 120 Н·м, болтов рычагов — 70 Н·м.",
    ], size=2.2, line_h=3.9, title="Указания к сборке")

    sh.notes(392, 200, [
        "Полная масса неподрессоренных частей — 2×24 кг.",
        "Ход ограничен отбойниками на раме (лист 2).",
        "Пружины подобраны под полную массу 430 кг.",
    ], size=2.2, line_h=3.9, title="Примечания")

    return sh


if __name__ == "__main__":
    pass
