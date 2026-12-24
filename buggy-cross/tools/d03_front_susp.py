# -*- coding: utf-8 -*-
"""Лист 3 — Передняя подвеска: 2-рычажная, независимая."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.02.00 СБ"
NAME = "Подвеска передняя. Двойные A-рычаги"
TOTAL = 8
F = S.SUSP_F


def ball(v, p, r=15.0):
    v.circle(p, r, "main", fill="#fff")
    v.circle(p, r * 0.4, "main", fill="#000")


def bush(v, p, r=22.0):
    v.circle(p, r, "main", fill="#fff")
    v.circle(p, r * 0.45, "main", fill="#000")


def corner_front(v, side=1):
    lo_in = (side * F["lower_in"][1], F["lower_in"][2])
    lo_out = (side * F["lower_out"][1], F["lower_out"][2])
    up_in = (side * F["upper_in"][1], F["upper_in"][2])
    up_out = (side * F["upper_out"][1], F["upper_out"][2])
    v.tube(lo_in, lo_out, 34.0, "main", fill="#fff", cap=False)
    v.tube(up_in, up_out, 30.0, "main", fill="#fff", cap=False)
    v.tube(lo_out, up_out, 34.0, "main", fill="#fff", cap=False)
    hub = (side * F["wc"][1], F["wc"][2])
    v.tube(lo_out, hub, 40.0, "main", fill="#fff", cap=False)
    bush(v, lo_in, 20.0)
    bush(v, up_in, 18.0)
    ball(v, lo_out)
    ball(v, up_out)
    v.circle(hub, 54.0, "main", fill="#fff")
    v.circle(hub, 22.0, "main", fill="#fff")
    C.shock(v, (side * F["shock_low"][1], F["shock_low"][2]),
            (side * F["shock_up"][1], F["shock_up"][2]),
            coils=6, amp=20.0, bw=30, eye=11)
    v.line((side * S.RACK["inner_y"], S.RACK["z"]),
           (side * S.STEER_ARM[1], S.STEER_ARM[2]), "main")
    v.circle((side * S.RACK["inner_y"], S.RACK["z"]), 11.0, "main", fill="#fff")


def corner_side(v):
    lo1 = (F["lower_in"][0], F["lower_in"][2])
    lo2 = (F["lower_in2"][0], F["lower_in2"][2])
    lo_out = (F["lower_out"][0], F["lower_out"][2])
    up1 = (F["upper_in"][0], F["upper_in"][2])
    up2 = (F["upper_in2"][0], F["upper_in2"][2])
    up_out = (F["upper_out"][0], F["upper_out"][2])
    v.tube(lo1, lo_out, 34.0, "main", fill="#fff", cap=False)
    v.tube(lo2, lo_out, 34.0, "main", fill="#fff", cap=False)
    v.tube(up1, up_out, 30.0, "main", fill="#fff", cap=False)
    v.tube(up2, up_out, 30.0, "main", fill="#fff", cap=False)
    v.tube(lo_out, up_out, 34.0, "main", fill="#fff", cap=False)
    bush(v, lo1); bush(v, lo2); bush(v, up1); bush(v, up2)
    ball(v, lo_out); ball(v, up_out)
    C.wheel_side(v, (0, S.TIRE_R), style="phantom", ticks=0)
    v.circle((0, S.TIRE_R), S.RIM_D / 2, "phantom")
    v.circle((0, S.TIRE_R), 40.0, "main", fill="#fff")
    v.line((-70, S.TIRE_R), (120, S.TIRE_R), "axis")
    C.shock(v, (F["shock_low"][0], F["shock_low"][2]),
            (F["shock_up"][0], F["shock_up"][2]), coils=6, amp=20.0, bw=30, eye=11)
    # сошка и тяга
    arm_end = (S.STEER_ARM[0], S.STEER_ARM[2])
    v.tube((lo_out[0] + 10, lo_out[1] + 40), arm_end, 22.0, "main", fill="#fff", cap=False)
    v.line((S.RACK["x"], S.RACK["z"]), arm_end, "main")
    v.circle((S.RACK["x"], S.RACK["z"]), 12.0, "main", fill="#fff")
    # ось шкворня
    v.line(lo_out, (up_out[0], up_out[1] + 150), "axis")


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale="1:5", mass="34 кг", sheet=3, total=TOTAL,
                  material="Ст. 20, 30ХГСА (кулак)")

    # ------------------------- ВИД СПЕРЕДИ (1:5) -------------------------
    fv = sh.view(205, 250, 0.2)
    sh.line((30, 250), (380, 250), "thin")
    for i in range(0, 350, 10):
        sh.line((32 + i, 249), (36 + i, 244), "thin")
    C.wheel_front(fv, (S.HALF_T_F, S.TIRE_R), style="hidden")
    C.wheel_front(fv, (-S.HALF_T_F, S.TIRE_R), style="hidden")
    corner_front(fv, 1)
    corner_front(fv, -1)
    sh.view_label((33, 405), "ВИД СПЕРЕДИ", "1:5", size=4.2)

    fv.dim_h(-S.HALF_T_F, S.HALF_T_F, 0, off=-11, size=2.8)
    fv.dim_h(-F["lower_out"][1], F["lower_out"][1], 0, off=-21, size=2.5, text="1320")

    # ------------------------- ВИД СБОКУ (1:5) -------------------------
    sv = sh.view(150, 78, 0.2)
    sh.line((40, 78), (300, 78), "thin")
    for i in range(0, 258, 10):
        sh.line((42 + i, 77), (46 + i, 72), "thin")
    corner_side(sv)
    sh.view_label((33, 64), "ВИД СБОКУ", "1:5", size=4.2)

    sv.dim_h(F["lower_in"][0], F["lower_in2"][0], 330, off=-8, size=2.3, text="190")
    sv.dim_angle((F["upper_out"][0], F["upper_out"][2]),
                 (F["upper_out"][0], F["upper_out"][2] - 220),
                 (F["lower_out"][0], F["lower_out"][2]), r=16, text="7°")
    sv.label((F["shock_up"][0], F["shock_up"][2]), "амортизатор 480 мм",
             size=2.5, side="right", shelf=12)

    # ------------------------- ТАБЛИЦА 1 -------------------------
    pts = [
        ["Точка крепления", "X", "Y", "Z"],
        ["Нижний рычаг, внутр. 1", "60", "200", "300"],
        ["Нижний рычаг, внутр. 2", "250", "200", "300"],
        ["Нижний шаровой шарнир", "15", "660", "240"],
        ["Верхний рычаг, внутр. 1", "80", "230", "560"],
        ["Верхний рычаг, внутр. 2", "280", "230", "560"],
        ["Верхний шаровой шарнир", "55", "625", "560"],
        ["Нижнее крепл. амортизатора", "120", "560", "250"],
        ["Верхнее крепл. амортизатора", "140", "470", "720"],
        ["Тяга рулевая, внутр.", "430", "200", "560"],
        ["Тяга рулевая, наружн.", "150", "640", "500"],
    ]
    sh.text((392, 412), "Таблица 1. Точки крепления, мм (левый борт)", 2.5, bold=True)
    sh.table(392, 407, [64, 18, 18, 18], pts, size=2.2, row_h=4.1,
             align=["start", "center", "center", "center"])

    # ------------------------- ТАБЛИЦА 2 -------------------------
    par = [
        ["Параметр", "Значение"],
        ["Ход колеса", "300 мм (сжатие 180 / отбой 120)"],
        ["Развал (camber)", "1°00′"],
        ["Кастор (caster)", "7°00′"],
        ["Поперечный наклон (KPI)", "7°00′"],
        ["Плечо обкатки", "70 мм"],
        ["Амортизатор", "480 мм, ход 140 мм"],
        ["Пружина", "400 lb/in (70 Н/мм)"],
        ["Шины", "25×8-12, 0,8 бар"],
        ["Ступица / подшипники", "4×110, 6205/6206"],
    ]
    sh.text((392, 351), "Таблица 2. Параметры подвески", 2.5, bold=True)
    sh.table(392, 346, [58, 120], par, size=2.2, row_h=4.1)

    sh.notes(392, 268, [
        "Рычаги — сварные из труб Ø30×2 и Ø25×1,5; сайлентблоки полиуретановые.",
        "Шаровые опоры — от квадроцикла M14×1,5, момент затяжки 45 Н·м.",
        "Развал и схождение регулировать после сборки (лист 5).",
        "Проверить полный ход 300 мм без касаний рычагов о раму.",
        "Колесо на виде сбоку показано условно (тонкой линией).",
        "Болты M12 — 70 Н·м, M10 — 45 Н·м, контровка шплинтами.",
    ], size=2.2, line_h=3.9, title="Указания к сборке")

    return sh


if __name__ == "__main__":
    pass
