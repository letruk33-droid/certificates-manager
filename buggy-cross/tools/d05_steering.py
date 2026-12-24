# -*- coding: utf-8 -*-
"""Лист 5 — Рулевое управление: рейка, тяги, колонка, геометрия поворота."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.04.00 СБ"
NAME = "Управление рулевое. Рейка, тяги, колонка"
TOTAL = 8
F = S.SUSP_F
LOCK = 32.0


def rot(p, pivot, ang_deg):
    a = math.radians(ang_deg)
    dx, dy = p[0] - pivot[0], p[1] - pivot[1]
    return (pivot[0] + dx * math.cos(a) - dy * math.sin(a),
            pivot[1] + dx * math.sin(a) + dy * math.cos(a))


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale="1:5", mass="9 кг", sheet=5, total=TOTAL,
                  material="Ст. 20, 40Х (рейка)")

    # ==================== ПЛАН, ПРАВЫЙ БОРТ (1:5) ====================
    pv = sh.view(100, 145, 0.2)
    # колесо прямое и на полном повороте
    C.wheel_plan(pv, (0, S.HALF_T_F), w=S.TIRE_WF, style="hidden")
    center = (0, S.HALF_T_F)
    pivot = (0, 660)
    pts = C.rrect_pts(center[0], center[1], S.TIRE_D, S.TIRE_WF, 40.0)
    pv.polygon([rot(p, pivot, LOCK) for p in pts], style="phantom")
    pv.line((0, S.HALF_T_F - 120), (0, S.HALF_T_F + 120), "axis")

    # кулак, сошка, тяга
    lo = (F["lower_out"][0], F["lower_out"][1])
    up = (F["upper_out"][0], F["upper_out"][1])
    arm = (S.STEER_ARM[0], S.STEER_ARM[1])
    pv.tube(lo, up, 36.0, "main", fill="#fff", cap=False)
    pv.tube(lo, arm, 26.0, "main", fill="#fff", cap=False)
    pv.circle(arm, 15.0, "main", fill="#fff")
    pv.tube((S.RACK["x"], S.RACK["inner_y"]), arm, 24.0, "main", fill="#fff", cap=False)
    pv.circle((S.RACK["x"], S.RACK["inner_y"]), 15.0, "main", fill="#fff")
    # амортизатор условно
    pv.circle((F["shock_low"][1], 0), 1.0, "thin")

    # рейка (половина)
    pv.rect(S.RACK["x"] - 40, 0, 80, S.RACK["inner_y"] + 30, "main", fill="#fff")
    pv.line((S.RACK["x"], 0), (S.RACK["x"], S.RACK["inner_y"]), "axis")
    # ось симметрии
    pv.line((-380, 0), (560, 0), "axis")

    sh.view_label((28, 340), "ПЛАН. Правый борт (колесо прямо и на повороте)", "1:5",
                  size=4.0)
    pv.dim_v(0, S.HALF_T_F, -300, off=-8, size=2.4, text="760")
    pv.dim_h(S.RACK["x"], S.STEER_ARM[0], S.RACK["inner_y"], off=0, size=2.3, text="430")
    pv.dim_v(S.RACK["inner_y"], 660, S.RACK["x"] + 130, off=8, size=2.3, text="460")
    pv.leader((S.RACK["x"] - 30, 120), ["рейка 400 мм", "ход 120 мм"],
              side="left", shelf=12, bend=7)
    pv.leader((260, 420), ["тяга рулевая", "L = 525 мм"], side="right", shelf=10, bend=7)
    pv.dim_angle((0, 660), (0, 900), (150, 660), r=20, text="32°")

    # ==================== КОЛОНКА (1:10) ====================
    cv = sh.view(255, 90, 0.1)
    sh.line((248, 90), (392, 90), "thin")
    for i in range(0, 140, 8):
        sh.line((250 + i, 89), (253 + i, 85), "thin")
    cv.polyline([(-120, 300), (1350, 300)], "main")
    cv.polyline([(-120, 300), (-120, 560), (380, 560)], "main")
    cv.polyline([(380, 300), (380, 760), (380, 300)], "main")
    cv.rect(S.RACK["x"] - 35, S.RACK["z"] - 30, 70, 60, "main", fill="#fff")
    sw = S.STEER_WHEEL
    cv.tube((S.RACK["x"], S.RACK["z"]), (sw[0], sw[2]), 34.0, "main", fill="#fff")
    cv.polyline([(sw[0] - 40, sw[2] + 40), (sw[0] + 55, sw[2] - 35),
                 (sw[0] + 85, sw[2] + 80), (sw[0] - 12, sw[2] + 150)], "main")
    C.seat_side(cv)
    sh.view_label((250, 206), "КОЛОНКА И ПОСАДКА", "1:10", size=4.0)
    cv.dim_angle((S.RACK["x"], S.RACK["z"]), (S.RACK["x"] + 300, S.RACK["z"]),
                 (sw[0], sw[2]), r=20, text="52°")

    # ==================== ТАБЛИЦА 1 ====================
    pts = [
        ["Элемент", "X", "Y", "Z"],
        ["Рейка, центр / шарнир", "430", "200", "560"],
        ["Тяга, наружный шарнир", "150", "640", "500"],
        ["Ось поворота, низ", "15", "660", "240"],
        ["Сошка (наружн. шарнир)", "150", "640", "500"],
        ["Ось поворота, верх", "55", "625", "560"],
        ["Руль, центр", "640", "0", "830"],
        ["Педаль газа", "610", "130", "320"],
    ]
    sh.text((392, 412), "Таблица 1. Точки рулевого управления, мм", 2.5, bold=True)
    sh.table(392, 407, [70, 18, 18, 18], pts, size=2.2, row_h=4.1,
             align=["start", "center", "center", "center"])

    # ==================== ТАБЛИЦА 2 ====================
    par = [
        ["Параметр", "Значение"],
        ["Тип", "реечный, короткая рейка"],
        ["Ход рейки", "120 мм (±60)"],
        ["Передаточное число", "1,6 об/мин на 1 об. руля"],
        ["Угол внутр. колеса", "32°"],
        ["Угол внешн. колеса", "23,5° (Аккерман ~90 %)"],
        ["Радиус поворота", "4,2 м по внешнему колесу"],
        ["Схождение", "2 мм на колесо"],
        ["Руль", "⌀340, 3 спицы"],
        ["Тяги", "труба Ø24×2, шарниры M14"],
    ]
    sh.text((392, 351), "Таблица 2. Параметры рулевого", 2.5, bold=True)
    sh.table(392, 346, [56, 122], par, size=2.2, row_h=4.1)

    sh.notes(392, 262, [
        "Рейка крепится к поперечине торпедо (узел C4), 4 болта M10 — 45 Н·м.",
        "Тяги регулируемые, резьба M14×1,5 (левая/правая), контргайки.",
        "Схождение выставлять на снаряжённой машине: 2 ±0,5 мм на колесо.",
        "Люфт рейки — не более 2 мм по ободу руля.",
        "После регулировки — законтрить, проверить полный ход колёс.",
    ], size=2.2, line_h=3.9, title="Указания по сборке")

    sh.notes(392, 195, [
        "Колёса показаны: сплошной — прямо, штрих-пунктиром — на полном повороте.",
        "Аккерман: оси колёс пересекаются на линии задней оси.",
        "Ход рейки 120 мм соответствует углам 32°/23,5°.",
    ], size=2.2, line_h=3.8, title="Примечания")

    return sh


if __name__ == "__main__":
    pass
