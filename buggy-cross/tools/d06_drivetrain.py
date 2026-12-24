# -*- coding: utf-8 -*-
"""Лист 6 — Привод и тормозная система."""
import math
import cad
import spec as S
import common as C

DESIG = "КБ-01.05.00 СБ"
NAME = "Привод цепной и тормоза гидравлические"
TOTAL = 8
SPR_E = 36.0     # 14T, шаг 520
SPR_D = 106.0    # 42T


def tangent_chain(v, c1, r1, c2, r2, style="main"):
    """Внешние касательные двух окружностей — ветви цепи."""
    dx, dy = c2[0] - c1[0], c2[1] - c1[1]
    d = math.hypot(dx, dy)
    ux, uy = dx / d, dy / d
    for sgn in (1, -1):
        a = math.asin((r2 - r1) / d) * sgn
        # нормаль
        nx, ny = -uy * math.cos(a) - ux * math.sin(a), ux * math.cos(a) - uy * math.sin(a)
        p1 = (c1[0] + nx * r1, c1[1] + ny * r1)
        p2 = (c2[0] + nx * r2, c2[1] + ny * r2)
        v.line(p1, p2, style)
    v.circle(c1, r1, "main")
    v.circle(c2, r2, "main")
    v.circle(c1, r1 * 0.35, "thin")
    v.circle(c2, r2 * 0.35, "thin")


def chain_plan(v, c1, c2, w1=24.0, w2=26.0):
    """Цепь в плане: шкивы как полосы, ветви — линии."""
    v.line((c1[0], c1[1] - w1 / 2), (c2[0], c2[1] - w2 / 2), "main")
    v.line((c1[0], c1[1] + w1 / 2), (c2[0], c2[1] + w2 / 2), "main")
    v.line((c1[0] - 8, c1[1] - w1 / 2), (c1[0] + 8, c1[1] - w1 / 2), "main")
    v.line((c1[0] - 8, c1[1] + w1 / 2), (c1[0] + 8, c1[1] + w1 / 2), "main")
    v.line((c2[0] - 10, c2[1] - w2 / 2), (c2[0] + 10, c2[1] - w2 / 2), "main")
    v.line((c2[0] - 10, c2[1] + w2 / 2), (c2[0] + 10, c2[1] + w2 / 2), "main")


def disc(v, c, r=120.0, w=24.0):
    v.rect(c[0] - w / 2, c[1] - r, w, 2 * r, "main", fill="#fff")


def build():
    sh = cad.Sheet(*cad.A2)
    sh.titleblock(DESIG, NAME, scale="1:10", mass="—", sheet=6, total=TOTAL,
                  material="Сборочная единица")

    # ==================== ВИД СБОКУ (1:10) ====================
    sv = sh.view(45, 322, 0.1)
    sh.line((150, 322), (300, 322), "thin")
    for i in range(0, 144, 8):
        sh.line((152 + i, 321), (155 + i, 317), "thin")
    C.wheel_side(sv, (S.WB, S.TIRE_R), style="hidden", ticks=0)
    # двигатель
    C.engine_block(sv, S.ENGINE, fins=7)
    # цепь
    tangent_chain(sv, (S.SPROCKET_ENG[0], S.SPROCKET_ENG[2]), SPR_E,
                  (S.SPROCKET_DIFF[0], S.SPROCKET_DIFF[2]), SPR_D)
    # редуктор
    sv.circle((S.DIFF[0], S.DIFF[2]), 95.0, "main", fill="#fff")
    sv.circle((S.WB, S.TIRE_R), 95.0, "main", fill="#fff")
    # полуось (в проекции — линия)
    sv.line((S.DIFF[0], S.DIFF[2]), (S.WB, S.TIRE_R), "main")
    # тормозной диск задний
    sv.circle((S.WB, S.TIRE_R), 120.0, "main")
    # натяжитель
    sv.circle((1780, 372), 26.0, "main", fill="#fff")
    sh.view_label((40, 400), "ВИД СБОКУ (привод)", "1:10", size=4.0)
    sv.dim_h(S.SPROCKET_ENG[0], S.SPROCKET_DIFF[0], 250, off=0, size=2.4, text="510")
    sv.dim_v(0, S.SPROCKET_ENG[2], 1290, off=-10, size=2.3, text="390")

    # ==================== ПЛАН (1:10) ====================
    pv = sh.view(-75, 150, 0.1)
    pv.line((1150, 0), (2450, 0), "axis")
    # двигатель в плане
    e = S.ENGINE
    pv.rect(e["x0"], e["y0"], e["x1"] - e["x0"], e["y1"] - e["y0"], "main", fill="#fff")
    # цепь
    chain_plan(pv, (S.SPROCKET_ENG[0], S.SPROCKET_ENG[1]),
               (S.SPROCKET_DIFF[0], S.SPROCKET_DIFF[1]))
    # редуктор
    pv.rect(S.DIFF[0] - 110, -95, 220, 190, "main", fill="#fff")
    # полуоси
    for s in (1, -1):
        pv.tube((S.DIFF[0], s * 95), (S.WB, s * 600), 40.0, "main", fill="#fff", cap=False)
        pv.circle((S.WB, s * 620), 34.0, "main", fill="#fff")
        # колесо и диск
        C.wheel_plan(pv, (S.WB, s * S.HALF_T_R), w=S.TIRE_WR, style="hidden")
        disc(pv, (S.WB, s * S.HALF_T_R), 120.0)
        # суппорт
        pv.rect(S.WB - 150, s * (S.HALF_T_R - 150), 60, 60, "main", fill="#fff")
    sh.view_label((40, 252), "ПЛАН (моторный отсек)", "1:10", size=4.0)
    pv.dim_h(1520, 2030, 200, off=0, size=2.3, text="510")
    pv.dim_v(-195, -750, 2260, off=8, size=2.3, text="555")

    # ==================== СХЕМА ТОРМОЗОВ ====================
    bx = 210
    by = 72
    # педаль
    sh.line((bx, by + 10), (bx, by + 46), "main")
    sh.circle((bx, by + 10), 2.2, "main", fill="#fff")
    sh.line((bx, by + 40), (bx + 16, by + 52), "main")
    sh.text((bx - 2, by), "педаль тормоза", 2.4, "start")
    # балансир
    sh.line((bx + 16, by + 40), (bx + 16, by + 70), "main")
    sh.circle((bx + 16, by + 55), 2.4, "main", fill="#fff")
    sh.text((bx + 20, by + 76), "балансир", 2.4)
    # ГТЦ
    for i, (dy, lbl) in enumerate([(30, "ГТЦ ⌀19 — перед"), (-8, "ГТЦ ⌀16 — зад")]):
        y = by + 55 + dy
        sh.rect(bx + 26, y - 5, 26, 10, "main", fill="#fff")
        sh.text((bx + 56, y - 1.5), lbl, 2.4)
    # контуры
    sh.line((bx + 16, by + 85), (bx + 130, by + 85), "main")
    sh.line((bx + 130, by + 85), (bx + 130, by + 55), "main")
    sh.line((bx + 16, by + 47), (bx + 140, by + 47), "main")
    sh.line((bx + 140, by + 47), (bx + 140, by + 30), "main")
    for yy, lbl in [(by + 55, "суппорты передние (2)"), (by + 30, "суппорты задние (2)")]:
        sh.rect(bx + 126, yy - 4, 9, 8, "main", fill="#fff")
        sh.text((bx + 140, yy - 1.5), lbl, 2.4)
    sh.text((bx, by + 108), "Схема тормозной системы (принципиальная)", 2.8, bold=True)

    # ==================== ТАБЛИЦА 1 ====================
    drv = [
        ["Параметр", "Значение"],
        ["Двигатель", "249 см³, 4Т, ~28 л.с."],
        ["КПП", "6-ступ., секвентальная"],
        ["Главная передача", "цепь 520, 14/42 T, i = 3,0"],
        ["Редуктор", "конический, i = 3,9, дифф."],
        ["Общее передаточное", "i = 11,7 (6-я передача)"],
        ["Макс. скорость", "≈ 85 км/ч при 9 000 об/мин"],
        ["Цепь", "520, 132 звена, натяжитель"],
        ["Смазка цепи", "цепное масло, каждые 200 км"],
    ]
    sh.text((392, 412), "Таблица 1. Привод", 2.5, bold=True)
    sh.table(392, 407, [56, 122], drv, size=2.2, row_h=4.1)

    brk = [
        ["Параметр", "Значение"],
        ["Тормоза", "гидравлические, 2 контура"],
        ["Диски передние", "⌀240×4, вентилируемые"],
        ["Диски задние", "⌀240×4, вентилируемые"],
        ["Суппорты", "2-поршневые, плавающие"],
        ["ГТЦ", "⌀19 перед / ⌀16 зад"],
        ["Балансир", "регулируемый, 60/40"],
        ["Жидкость", "DOT 4, 0,35 л"],
        ["Ход педали / усилие", "80 мм / 250 Н"],
    ]
    sh.text((392, 355), "Таблица 2. Тормоза", 2.5, bold=True)
    sh.table(392, 350, [56, 122], brk, size=2.2, row_h=4.1)

    sh.notes(392, 288, [
        "Цепь натягивать 15…20 мм свободного хода на середине ветви.",
        "Стопорение гайки ведущей звёздочки — резьбовой фиксатор + шайба.",
        "Тормозную систему прокачать, проверить отсутствие подтёков.",
        "Свободный ход педали — 5…10 мм, иначе перегрев дисков.",
        "После 50 км — протяжка креплений привода и проверка цепи.",
    ], size=2.2, line_h=3.9, title="Указания по сборке")

    return sh


if __name__ == "__main__":
    pass
