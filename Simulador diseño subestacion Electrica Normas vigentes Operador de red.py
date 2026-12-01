# -*- coding: utf-8 -*-
"""
SIMULADOR DE INGENIERÍA ELÉCTRICA - EPM / IEEE / NEC / RETIE  (versión mejorada)
Requisitos:  pip install pandas openpyxl matplotlib PyMuPDF Pillow ezdxf
DWG: requiere ODA File Converter (gratuito) o LibreDWG (dwg2dxf); DXF se abre directo.
La impedancia de la red se puede cambiar y verificasr de acuerdo al operador de red
"""
"""
MOTOR NORMATIVO DEL SIMULADOR EPM (sin interfaz gráfica)
Fuentes usadas (archivos del proyecto):
  - EPM RA8-006  : Fusibles tipo K y barrajes secundarios trafos 13200-208Y/120 V
  - EPM RA8-028  : Medida en activos de conexión (monousuario 15 < Pn <= 150 kVA), postes
  - EPM RA8-060 (2010) y NC-RA8-060 Rev B : Equipos subestaciones 44 kV
  - IEEE Std 80  : Malla de puesta a tierra (hoja "Cálculo de Malla de Puesta a Tierra IEEE 80")
  - IEEE Std 141 : Corriente de falla por unidad (hoja "Cálculos de Corriente de Falla")
  - NEC Tabla 310.16, 240.6(A), 240.4, 250.122, 450.3(A) (hoja "Cálculos de Ampacidad")
  - Tiene instalado software puesta a tierra con simulador 3D ( se debe tener informacion de terreno ) o simularlo de acuerdo
    a datos ficticios te mostrará que debes cambiar si no cumple
  - Este simulador te calcula todos los equoipos de una subestacion, desde el principal hasta la cantidad de equipos que depende de estos,
    sus componentes y las protecciones de cada uno, el poste segun carga de trafos y si es subestacion subterranea,
    no muestra equipos ni referencias, solo se enfoca calculos matematicos y normas vigentes de operador de red ,
    muestra error si en alguna de los pasos se presenta inconsistencia en la norma y cuando se cumple 100% te da el
    dictamen.
"""
import math
import bisect

SQ3 = math.sqrt(3)
SB_MVA = 100.0  # potencia base (hoja de falla IEEE 141)

# ----------------------------------------------------------------------------
# NEC Tabla 310.16 - Cobre (A) columnas 60 °C / 75 °C / 90 °C
# Z (ohm/1000 ft, 75 °C, 600 V, 3 conductores Cu en ducto magnético) - IEEE 141
# (12 y 10 AWG: NEC Cap. 9 Tabla 9, conduit de acero)
# ----------------------------------------------------------------------------
CU_TABLE = [
    # calibre,     A60, A75, A90,  Z ohm/kft, área mm2
    ("12 AWG",      20,  25,  30,  2.000,   3.31),
    ("10 AWG",      30,  35,  40,  1.200,   5.26),
    ("8 AWG",       40,  50,  55,  0.814,   8.37),
    ("6 AWG",       55,  65,  75,  0.515,  13.30),
    ("4 AWG",       70,  85,  95,  0.327,  21.15),
    ("2 AWG",       95, 115, 130,  0.210,  33.62),
    ("1 AWG",      110, 130, 145,  0.170,  42.41),
    ("1/0 AWG",    125, 150, 170,  0.139,  53.48),
    ("2/0 AWG",    145, 175, 195,  0.115,  67.43),
    ("3/0 AWG",    165, 200, 225,  0.0958, 85.01),
    ("4/0 AWG",    195, 230, 260,  0.081, 107.2),
    ("250 kcmil",  215, 255, 290,  0.0742, 126.7),
    ("350 kcmil",  260, 310, 350,  0.0617, 177.3),
    ("400 kcmil",  280, 335, 380,  0.0606, 202.7),
    ("500 kcmil",  320, 380, 430,  0.0551, 253.4),
    ("600 kcmil",  350, 420, 475,  0.0530, 304.0),
    ("750 kcmil",  400, 475, 535,  0.0495, 380.0),
]
IDX_1_0 = 7  # NEC 310.10(H): paralelos desde 1/0 AWG

# NEC 310.15(B)(2)(a) factores de corrección por temperatura ambiente (base 30 °C)
TEMP_FACT = [  # (T máx del rango, f75, f90)
    (25, 1.05, 1.04), (30, 1.00, 1.00), (35, 0.94, 0.96), (40, 0.88, 0.91),
    (45, 0.82, 0.87), (50, 0.75, 0.82), (55, 0.67, 0.76), (60, 0.58, 0.71),
]

# NEC 240.6(A) valores normalizados de interruptores (A)
NEC_BREAKERS = [15, 20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 90, 100, 110, 125, 150, 175,
                200, 225, 250, 300, 350, 400, 450, 500, 600, 700, 800, 1000, 1200, 1600,
                2000, 2500, 3000, 4000, 5000, 6000]
ICU_STD_KA = [10, 14, 18, 22, 25, 35, 42, 50, 65, 85, 100, 150, 200]

# NEC 250.122 conductor de puesta a tierra de equipos (Cu) según dispositivo (A)
NEC_250_122 = [(15, "14 AWG"), (20, "12 AWG"), (60, "10 AWG"), (100, "8 AWG"), (200, "6 AWG"),
               (300, "4 AWG"), (400, "3 AWG"), (500, "2 AWG"), (600, "1 AWG"), (800, "1/0 AWG"),
               (1000, "2/0 AWG"), (1200, "3/0 AWG"), (1600, "4/0 AWG"), (2000, "250 kcmil"),
               (2500, "350 kcmil"), (3000, "400 kcmil"), (4000, "500 kcmil"),
               (5000, "700 kcmil"), (6000, "800 kcmil")]

# IEC 60282-1 (serie R10) corrientes asignadas de fusibles limitadores MT (A)
FUS_LIMITADOR = [6.3, 10, 16, 20, 25, 31.5, 40, 50, 63, 80, 100, 125, 160, 200]

# ----------------------------------------------------------------------------
# EPM RA8-006 (13200 - 208Y/120 V) - tabla de fusibles y barrajes
# ----------------------------------------------------------------------------
RA8_006 = {
    30:    dict(fusible="2.0 K",  aire="1xN°4 / N:1xN°6",     ducto="1xN°2 / N:1xN°4",
                canastilla="---",                   bajante='2"'),
    45:    dict(fusible="3.0 K",  aire="1xN°2 / N:1xN°4",     ducto="1xN°2/0 / N:1xN°1/0",
                canastilla="---",                   bajante='3"'),
    75:    dict(fusible="5.0 K",  aire="1xN°2/0 / N:1xN°1/0", ducto="2xN°2/0 / N:2xN°1/0",
                canastilla="---",                   bajante='3"'),
    112.5: dict(fusible="7.0 K",  aire="2xN°1/0 / N:2xN°2",   ducto="2xN°4/0 / N:2xN°2/0",
                canastilla="2xN°2/0 / N:2xN°1/0",   bajante='4"'),
    150:   dict(fusible="10.0 K", aire="2xN°2/0 / N:2xN°1/0", ducto="3xN°4/0 / N:3xN°2/0",
                canastilla="2xN°4/0 / N:2xN°2/0",   bajante='Dos bajantes 3" y 4"'),
}

# EPM RA8-028 Tabla 1 - trifásico 13.2 kV, FC = 1.2  (kVA: Ipc, RT recomendada)
RA8_028_T1 = {30: (1.31, "1/5 o 1/1"), 45: (1.97, "2.5/5"), 75: (3.28, "3/5"),
              112.5: (4.92, "5/5"), 150: (6.56, "6/5")}

# RETIE Art. 15 (Tabla 15.4) valores de referencia de resistencia de puesta a tierra
RETIE_RG = {"Subestación de media tensión (≤57.5 kV)": 10.0,
            "Subestación de alta / extra alta tensión": 1.0,
            "Protección contra rayos": 10.0,
            "Neutro de acometida en BT": 25.0}

# Conductores de malla (área mm2)
MALLA_COND = {"2 AWG": 33.62, "1/0 AWG": 53.48, "2/0 AWG": 67.43, "3/0 AWG": 85.01,
              "4/0 AWG": 107.2, "250 kcmil": 126.7, "500 kcmil": 253.4}
# IEEE 80 Tabla 1 / Tm según tipo de unión (°C)
UNION_TM = {"Soldadura exotérmica (1083 °C)": 1083, "Unión brazed (450 °C)": 450,
            "Conector pernado (250 °C)": 250}

NORMAS_INFO = [
    ("RA8-006", "Fusibles y barras secundarias trafos 13200-208Y/120 V"),
    ("RA8-028", "Medida en activos de conexión - trafos monousuario"),
    ("RA8-030", "Selección y conexión de sistemas de medición"),
    ("RA8-060", "Diseño y selección de equipos subestaciones 44 kV"),
    ("NC-RA8-060", "Requisitos conexiones subestaciones 44 kV (Rev B)"),
    ("RA8-014", "Medida instalaciones > 150 kVA"),
    ("IEEE 80", "Malla de puesta a tierra"),
    ("IEEE 141", "Cálculo de corriente de falla"),
    ("NEC 310.16", "Ampacidad de conductores"),
]


def next_std(value, series):
    """Menor valor normalizado >= value (None si excede la serie)."""
    i = bisect.bisect_left(series, value - 1e-9)
    return series[i] if i < len(series) else None


def factor_temp(t_amb, col=90):
    for tmax, f75, f90 in TEMP_FACT:
        if t_amb <= tmax:
            return f90 if col == 90 else f75
    return 0.0


def factor_agrupamiento(n_cond):
    """NEC 310.15(C)(1): conductores portadores de corriente en un mismo ducto."""
    if n_cond <= 3: return 1.0
    if n_cond <= 6: return 0.80
    if n_cond <= 9: return 0.70
    if n_cond <= 20: return 0.50
    if n_cond <= 30: return 0.45
    if n_cond <= 40: return 0.40
    return 0.35


def tierra_250_122(breaker_a):
    for lim, cal in NEC_250_122:
        if breaker_a <= lim:
            return cal
    return "> 800 kcmil"


# ----------------------------------------------------------------------------
# CORTOCIRCUITO - método por unidad IEEE 141 (igual a la hoja del proyecto)
# ----------------------------------------------------------------------------
def icc_ieee141(scc_red_mva, trafos, v_punto_kv, z_cable_ohm=0.0):
    """
    trafos: lista de (S_kVA, Z%) en serie desde la red hasta el punto.
    Devuelve (Icc_kA, Z_total_pu).
    """
    if v_punto_kv <= 0:
        return 0.0, 0.0
    z = SB_MVA / scc_red_mva if scc_red_mva > 0 else 0.0
    for s_kva, z_pct in trafos:
        if s_kva > 0:
            z += (z_pct / 100.0) * SB_MVA / (s_kva / 1000.0)
    zb = v_punto_kv ** 2 / SB_MVA
    z += z_cable_ohm / zb
    ib_ka = SB_MVA / (SQ3 * v_punto_kv)
    return (ib_ka / z if z > 0 else 0.0), z


# ----------------------------------------------------------------------------
# CONDUCTORES BT - NEC 310.16 + 240.4 + 110.14(C) + regulación ΔV
# ----------------------------------------------------------------------------
def regulacion_pct(i_a, z_ohm_kft, n_par, l_m, v_ll_v):
    l_kft = l_m * 3.28084 / 1000.0
    dv = SQ3 * i_a * (z_ohm_kft / n_par) * l_kft
    return dv / v_ll_v * 100.0 if v_ll_v > 0 else 0.0


def seleccionar_conductor_bt(i_a, l_m, v_ll_v, t_amb=30, n_cond_ducto=3, dv_max=3.0):
    """
    Criterios:  n·A75 >= 1.25·I (terminales 75 °C, carga continua)
                n·A90·Ft·Fa >= I  (aislamiento THHN/THWN-2 90 °C corregido)
                Interruptor normalizado >= 1.25·I protege al conductor (240.4(B)/(D))
                ΔV <= dv_max %
    """
    i_d = 1.25 * i_a
    brk = next_std(i_d, NEC_BREAKERS)
    if brk is None:
        brk = math.ceil(i_d / 100.0) * 100
    ft = factor_temp(t_amb, 90)
    fa = factor_agrupamiento(n_cond_ducto)
    mejor_dv = None
    for n in range(1, 16):
        for k, (cal, a60, a75, a90, z, area) in enumerate(CU_TABLE):
            if n > 1 and k < IDX_1_0:
                continue
            if cal == "12 AWG" and brk > 20: continue      # 240.4(D)
            if cal == "10 AWG" and brk > 30: continue
            amp_eff = n * min(a75, a90 * ft * fa)
            if n * a75 < i_d or n * a90 * ft * fa < i_a:
                continue
            if brk > 800 and amp_eff < brk:
                continue
            if brk <= 800 and next_std(amp_eff, NEC_BREAKERS) is not None and \
                    next_std(amp_eff, NEC_BREAKERS) < brk and amp_eff < brk:
                continue
            dv = regulacion_pct(i_a, z, n, l_m, v_ll_v)
            cand = dict(calibre=cal, n=n, ampacidad=amp_eff, z_kft=z, dv=dv, breaker=brk,
                        i_diseno=i_d, ft=ft, fa=fa, tierra=tierra_250_122(brk),
                        cumple_dv=dv <= dv_max)
            if dv <= dv_max:
                return cand
            if mejor_dv is None:
                mejor_dv = cand
    return mejor_dv  # no cumple ΔV con ningún calibre: devuelve el primero por ampacidad


def calibre_mt(i_a, v_kv):
    """Conductor aéreo MT (criterio original del simulador) + mínimos EPM."""
    if i_a <= 50: cal = "2 AWG ACSR"
    elif i_a <= 100: cal = "1/0 AWG ACSR"
    elif i_a <= 150: cal = "2/0 AWG ACSR"
    elif i_a <= 200: cal = "4/0 AWG ACSR"
    else: cal = "336 MCM ACSR"
    if v_kv >= 34 and cal == "2 AWG ACSR":
        cal = "1/0 AWG ACSR"        # RA8-060 num. 2: alimentador 44 kV mínimo 1/0 AWG
    return cal


# ----------------------------------------------------------------------------
# NORMAS EPM
# ----------------------------------------------------------------------------
def ra8_006(kva):
    """Fila aplicable de RA8-006 (13.2 kV). >150 kVA: limitador y no aérea."""
    if kva > 150:
        return dict(fila=None, exacta=False, fusible="Limitador", aire="N/A", ducto="N/A",
                    canastilla="N/A", bajante="N/A (no aérea)", en_poste=False)
    for k in sorted(RA8_006):
        if kva <= k:
            d = dict(RA8_006[k])
            d.update(fila=k, exacta=abs(kva - k) < 1e-6, en_poste=True)
            return d


def fusible_limitador(ipn):
    """Fusible limitador MT: 1.25·Ipn <= In <= 300 %·Ipn (NEC 450.3(A), Z<=6 %)."""
    f = next_std(1.25 * ipn, FUS_LIMITADOR)
    ok = f is not None and f <= 3.0 * ipn
    return f, ok


def tc_comercial(ipc):
    """Corriente primaria comercial (IEC 61869-2) más cercana a Ipc."""
    serie = sorted({round(b * 10 ** e, 3) for e in range(-1, 4)
                    for b in (10, 12.5, 15, 20, 25, 30, 40, 50, 60, 75)})
    return min(serie, key=lambda x: abs(x - ipc))


def fmt_num(x):
    return f"{x:g}"


def ra8_028_rt(kva, v_kv):
    """Relación TC para medida en AT de trafo monousuario (RA8-028 Tabla 1)."""
    ipc = kva / (SQ3 * v_kv)
    if abs(v_kv - 13.2) < 0.05 and kva in RA8_028_T1:
        return RA8_028_T1[kva][1], ipc, "Tabla 1"
    return f"{fmt_num(tc_comercial(ipc))}/5", ipc, "criterio Ipn≈Ipc"


def poste_ra8_028(medida_en_poste, disposicion="Cruceta al centro", trifasico=True):
    """RA8-028 6.2.1: 12 m mono, 14 m trifásico, 16 m especiales (bandera); >= 750 kgf."""
    if not medida_en_poste:
        return None
    if not trifasico:
        return "12 m - 750 kgf (monofásico, RA8-028)"
    if disposicion.lower().startswith("bandera"):
        return "16 m - 750 kgf (trifásico bandera, RA8-028)"
    return "14 m - 750 kgf (trifásico, RA8-028)"


def nec_450_3a_max(z_pct, lado, v_kv, dispositivo):
    """% máximo del dispositivo de protección del trafo (NEC 450.3(A), cualquier ubicación)."""
    if lado == "pri":
        if z_pct <= 6: return 600 if dispositivo == "int" else 300
        return 400 if dispositivo == "int" else 300
    if v_kv <= 1.0:
        return 125
    if z_pct <= 6: return 300 if dispositivo == "int" else 250
    return 250 if dispositivo == "int" else 225


def bahia_44kv(ipn_a, icc_ka):
    """Equipos de bahía 44 kV (RA8-060 2010 + NC-RA8-060 Rev B)."""
    i_d = 1.25 * ipn_a
    inter = next_std(i_d, [400, 630, 800])
    tc = "100-200/1-1-1 A" if i_d <= 200 else "300-600/1-1-1 A"
    return dict(
        interruptor=f"Interruptor SF6 52 kV, In {inter} A, BIL 250 kV (RA8-060 3.8)" if inter else
        "Interruptor > 800 A (fuera de RA8-060 3.8)",
        seccionador="Seccionador tripolar rotación central 52 kV / 250 kV / 1250 A / 20 kA "
                    "con cuchilla PAT (NC-RA8-060 4.3)",
        dps="DPS ZnO tipo estación: Ur 60 kV, MCOV 48 kV, 10 kA (RA8-060 3.3) / "
            "ET-SE-EP4-001 72.5 kV (NC-RA8-060 4.1)",
        tc=f"TC {tc}: 1 núcleo 0.2S 2.5 VA + 2 núcleos 5P20 20 VA (NC-RA8-060 4.5)",
        tp="TP 52 kV exterior, 1 núcleo medida 0.2 + 2 protección, 5 VA/núcleo (NC-RA8-060 4.2)",
        conductor="Hawk 477 ACSR en bahía (NC-RA8-060 4.3c); alimentador ≥ 1/0 AWG (RA8-060)",
        ith_ok=icc_ka <= 20.0, i_d=i_d)


# ----------------------------------------------------------------------------
# MALLA DE PUESTA A TIERRA - IEEE Std 80
# ----------------------------------------------------------------------------
def malla_ieee80(rho, rho_s, hs, lx, ly, d_esp, h, n_rods, l_rod, tf, i3i0_a,
                 xr=10.0, sf=1.0, cp=1.0, peso=70, area_cond_mm2=67.43, tm=1083,
                 ta=40.0, rg_lim=10.0):
    r = {}
    area = lx * ly
    nx = int(round(ly / d_esp)) + 1 if d_esp > 0 else 0   # conductores paralelos a X
    ny = int(round(lx / d_esp)) + 1 if d_esp > 0 else 0   # conductores paralelos a Y
    lc = nx * lx + ny * ly
    lr = n_rods * l_rod
    lt = lc + lr
    lp = 2 * (lx + ly)
    r.update(area=area, nx=nx, ny=ny, lc=lc, lr=lr, lt=lt, lp=lp)
    if area <= 0 or lt <= 0:
        r["valido"] = False
        return r
    r["valido"] = True
    # Resistencia de malla (Sverak, ec. 52)
    rg = rho * (1 / lt + 1 / math.sqrt(20 * area) * (1 + 1 / (1 + h * math.sqrt(20 / area))))
    # Corriente de malla IG = Cp·Df·Sf·3I0  (ec. 64, 79)
    w = 2 * math.pi * 60
    t_a = xr / w if xr > 0 else 0
    df = math.sqrt(1 + (t_a / tf) * (1 - math.exp(-2 * tf / t_a))) if t_a > 0 else 1.0
    ig = cp * df * sf * i3i0_a
    gpr = ig * rg
    # Capa superficial (ec. 27)
    if rho_s > 0 and hs > 0:
        cs = 1 - 0.09 * (1 - rho / rho_s) / (2 * hs + 0.09)
        k_refl = (rho - rho_s) / (rho + rho_s)
    else:
        cs, rho_s, k_refl = 1.0, rho, 0.0
    k = 0.157 if peso >= 70 else 0.116
    e_touch = (1000 + 1.5 * cs * rho_s) * k / math.sqrt(tf)
    e_step = (1000 + 6.0 * cs * rho_s) * k / math.sqrt(tf)
    # Conductor (ec. 37)
    tcap, alfa, rho_r, k0 = 3.42, 0.00393, 1.72, 234.0
    a_min = (i3i0_a / 1000.0) / math.sqrt((tcap * 1e-4 / (tf * alfa * rho_r)) *
                                          math.log((k0 + tm) / (k0 + ta)))
    d = math.sqrt(4 * area_cond_mm2 / math.pi) / 1000.0   # m
    # Tensión de malla Em (ec. 80-94)
    na = 2 * lc / lp
    nb = math.sqrt(lp / (4 * math.sqrt(area)))
    nc = (lx * ly / area) ** (0.7 * area / (lx * ly))
    dm = math.hypot(lx, ly)
    nd = 1.0  # malla cuadrada o rectangular (IEEE 80 ec. 87)
    n = na * nb * nc * nd
    kh = math.sqrt(1 + h / 1.0)
    kii = 1.0 if n_rods > 0 else 1 / (2 * n) ** (2 / n)
    km = (1 / (2 * math.pi)) * (math.log(d_esp ** 2 / (16 * h * d) + (d_esp + 2 * h) ** 2 /
                                         (8 * d_esp * d) - h / (4 * d)) +
                                (kii / kh) * math.log(8 / (math.pi * (2 * n - 1))))
    ki = 0.644 + 0.148 * n
    if n_rods > 0:
        lm = lc + (1.55 + 1.22 * (l_rod / dm)) * lr
    else:
        lm = lc + lr
    em = rho * km * ki * ig / lm
    ks = (1 / math.pi) * (1 / (2 * h) + 1 / (d_esp + h) + (1 / d_esp) * (1 - 0.5 ** (n - 2)))
    ls = 0.75 * lc + 0.85 * lr
    es = rho * ks * ki * ig / ls
    r.update(rg=rg, df=df, ig=ig, gpr=gpr, cs=cs, k_refl=k_refl, e_touch=e_touch,
             e_step=e_step, a_min=a_min, area_cond=area_cond_mm2, d=d, n=n, km=km, ki=ki,
             ks=ks, lm=lm, ls=ls, em=em, es=es, rg_lim=rg_lim,
             ok_touch=em <= e_touch, ok_step=es <= e_step, ok_rg=rg <= rg_lim,
             ok_cond=area_cond_mm2 >= a_min, gpr_menor_touch=gpr <= e_touch)
    r["cumple"] = r["ok_touch"] and r["ok_step"] and r["ok_cond"]
    return r


# ============================================================================
# INTERFAZ GRÁFICA
# ============================================================================
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import io
import re
import json
import shutil
import subprocess
import tempfile
import pandas as pd

try:
    import matplotlib
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    import fitz  # PyMuPDF
    HAS_PDF = HAS_PIL
except ImportError:
    HAS_PDF = False

try:
    import ezdxf
    from ezdxf import recover
    from ezdxf.addons.drawing import RenderContext, Frontend
    from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
    HAS_EZDXF = HAS_MATPLOTLIB and HAS_PIL
except ImportError:
    HAS_EZDXF = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LIB_FILE = os.path.join(BASE_DIR, "biblioteca_normas_epm.json")
MAX_PIX = 36e6  # límite de píxeles al hacer zoom (memoria)

# Proyecto base original del simulador (150 kVA 13.2 kV / 208 V, cargas en BT)
PRESET_BASE = dict(
    sub=dict(cap_sub=150, v_pri=13.2, v_sec=0.208, zcc=5.5, scc=54.57, t_amb=30,
             n_ducto=3, dv_max=3.0),
    loads=[(5, 0.9, 15), (10, 0.9, 20), (7.5, 0.99, 10), (12.5, 0.9, 25), (8, 0.9, 30),
           (5, 0.9, 15), (7, 0.99, 20), (10, 0.9, 10), (10, 0.9, 25)],
    vbt=[208] * 9, zt=[5.75] * 9,
    malla=dict(rho=150, gx=20, gy=20, spacing=5, n_rods=8, l_rod=2.4, rho_s=2500, hs=0.15,
               h=0.6, tf=0.3, i3i0=2386.8, xr=3.85, sf=1.0, cp=1.0))

# Proyecto 4000 kVA 44/13.2 kV (datos de: subestacion_4000kva_epm.pptx, Trafo 44.pdf,
# Transformadores.pdf, Cálculo de Malla IEEE 80.pdf). Distancias BT: no informadas -> se
# conservan las del proyecto base y deben confirmarse.
PRESET_4000 = dict(
    sub=dict(cap_sub=4000, v_pri=44, v_sec=13.2, zcc=5.75, scc=262, t_amb=30,
             n_ducto=3, dv_max=3.0),
    loads=[(75, 0.85, 15), (112.5, 0.81, 20), (500, 0.82, 10), (1000, 0.81, 25),
           (112.5, 0.82, 30), (750, 0.86, 15), (500, 0.84, 20), (75, 0.84, 10),
           (75, 0.85, 25)],
    vbt=[225, 226, 228, 460, 214, 228, 228, 228, 254], zt=[5.75] * 9,
    malla=dict(rho=150, gx=30, gy=30, spacing=3, n_rods=8, l_rod=2.4, rho_s=2500, hs=0.15,
               h=0.5, tf=0.3, i3i0=2386.8, xr=3.85, sf=1.0, cp=1.0))


class ElectricalSimulator(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SIMULADOR DE INGENIERÍA ELÉCTRICA - EPM / IEEE / NEC / RETIE")
        self.geometry("1300x800")
        try:
            self.state('zoomed')
        except Exception:
            pass

        style = ttk.Style(self)
        style.theme_use('clam')
        style.configure('TNotebook.Tab', padding=[10, 5], font=('Arial', 10, 'bold'))
        style.configure('Header.TLabel', font=('Arial', 14, 'bold'), background="#17365d", foreground="white")
        style.configure('Treeview', font=('Arial', 9))
        style.configure('Treeview.Heading', font=('Arial', 10, 'bold'))

        header = ttk.Label(self, text=" SIMULADOR DE INGENIERÍA ELÉCTRICA \n Evaluación de subestación multiusuario · EPM · IEEE · NEC · RETIE", style='Header.TLabel', padding=10)
        header.pack(side=tk.TOP, fill='x')

        self.status_label = tk.Label(self, text="Estado: PENDIENTE DE CÁLCULO", font=('Arial', 10, 'bold'), fg="#b42318", anchor="w")
        self.status_label.pack(side=tk.TOP, fill='x', padx=10, pady=5)

        btn_frame = tk.Frame(self, bg="#e0e0e0", bd=2, relief=tk.RAISED)
        btn_frame.pack(side=tk.TOP, fill='x', pady=5, padx=10)
        tk.Button(btn_frame, text="⚡ CALCULAR PROYECTO COMPLETO ⚡", command=self.calculate_all, bg="#18794e", fg="white", font=("Arial", 12, "bold"), padx=20, pady=5).pack(side=tk.LEFT, padx=10, pady=5)
        tk.Button(btn_frame, text="📥 EXPORTAR EXCEL", command=self.export_excel, bg="#205f2c", fg="white", font=("Arial", 12, "bold"), padx=20, pady=5).pack(side=tk.LEFT, padx=10, pady=5)
        tk.Button(btn_frame, text="Proyecto base 150 kVA", command=lambda: self.load_preset(PRESET_BASE), bg="#17365d", fg="white", font=("Arial", 10, "bold"), padx=10).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Proyecto 4000 kVA 44/13.2 kV", command=lambda: self.load_preset(PRESET_4000), bg="#17365d", fg="white", font=("Arial", 10, "bold"), padx=10).pack(side=tk.LEFT, padx=5)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side=tk.TOP, fill='both', expand=True, padx=10, pady=5)

        self.tabs = {}
        tab_names = ["Demanda y Trafo", "Resultados y Cables", "Diagrama Unifilar", "Malla a Tierra y 3D",
                     "Planos y Normas EPM", "Diagnóstico Técnico"]
        for name in tab_names:
            frame = ttk.Frame(self.notebook)
            self.notebook.add(frame, text=name)
            self.tabs[name] = frame

        self.vars = {}
        self.load_rows = []
        self.results_df = None
        self.malla_df = None
        self.res = None
        self.malla_res = None

        # Visor de planos / normas
        self.pdf_doc = None
        self.doc_kind = None
        self.base_img = None
        self.view_zoom = 1.0
        self.current_page = 0
        self.tk_img = None
        self.dxf_doc = None
        self.search_hits = []
        self.search_idx = 0
        self.library = []

        self.build_demanda_tab()
        self.build_resultados_tab()
        self.build_unifilar_tab()
        self.build_malla_tab()
        self.build_pdf_tab()
        self.build_diagnostico_tab()

    def add_var(self, key, val):
        self.vars[key] = tk.StringVar(value=str(val))
        return self.vars[key]

    # ------------------------------------------------------------------ DEMANDA
    def build_demanda_tab(self):
        tab = self.tabs["Demanda y Trafo"]

        base_frame = tk.LabelFrame(tab, text="Datos de la Subestación", font=("Arial", 10, "bold"))
        base_frame.pack(fill='x', padx=10, pady=5)

        campos = [("Capacidad (kVA):", 'cap_sub', 150), ("V. Primario (kV):", 'v_pri', 13.2),
                  ("V. Secundario (kV):", 'v_sec', 0.208), ("Impedancia Zcc (%):", 'zcc', 5.5)]
        for c, (txt, key, val) in enumerate(campos):
            tk.Label(base_frame, text=txt).grid(row=0, column=2 * c, padx=5, pady=5, sticky='e')
            tk.Entry(base_frame, textvariable=self.add_var(key, val), width=12).grid(row=0, column=2 * c + 1, padx=5, pady=5)

        campos2 = [("Scc red primario (MVA):", 'scc', 54.57), ("T. ambiente (°C):", 't_amb', 30),
                   ("Cond. por ducto:", 'n_ducto', 3), ("ΔV máx BT (%):", 'dv_max', 3.0)]
        for c, (txt, key, val) in enumerate(campos2):
            tk.Label(base_frame, text=txt).grid(row=1, column=2 * c, padx=5, pady=5, sticky='e')
            tk.Entry(base_frame, textvariable=self.add_var(key, val), width=12).grid(row=1, column=2 * c + 1, padx=5, pady=5)

        tk.Label(base_frame, text="Montaje cruceta:").grid(row=2, column=0, padx=5, pady=5, sticky='e')
        self.vars['cruceta'] = tk.StringVar(value="Cruceta al centro")
        ttk.Combobox(base_frame, textvariable=self.vars['cruceta'], state="readonly", width=18,
                     values=["Cruceta al centro", "Bandera o volada"]).grid(row=2, column=1, padx=5)
        tk.Label(base_frame, text="Modo automático: V. secundario ≤ 1 kV → empresas en BT del trafo común; "
                                  "> 1 kV → cada empresa con trafo dedicado (Z%, V BT por fila).",
                 fg="#17365d", font=("Arial", 9, "italic")).grid(row=2, column=2, columnspan=6, sticky='w')

        emp_frame = tk.LabelFrame(tab, text="Empresas a Conectar (9 Cargas)", font=("Arial", 10, "bold"))
        emp_frame.pack(fill='both', expand=True, padx=10, pady=5)

        heads = [("Empresa / Carga", 15), ("Potencia (kVA)", 13), ("FP (0-1)", 9), ("Distancia BT (m)", 14),
                 ("V BT (V)", 10), ("Z% trafo emp.", 12)]
        for c, (t, w) in enumerate(heads):
            tk.Label(emp_frame, text=t, width=w).grid(row=0, column=c)

        default_loads = PRESET_BASE["loads"]
        for i in range(9):
            tk.Label(emp_frame, text=f"Empresa {i+1}").grid(row=i+1, column=0, pady=2)
            v_kva = tk.StringVar(value=str(default_loads[i][0]))
            v_fp = tk.StringVar(value=str(default_loads[i][1]))
            v_dist = tk.StringVar(value=str(default_loads[i][2]))
            v_vbt = tk.StringVar(value=str(PRESET_BASE["vbt"][i]))
            v_zt = tk.StringVar(value=str(PRESET_BASE["zt"][i]))
            for c, (v, w) in enumerate([(v_kva, 13), (v_fp, 9), (v_dist, 14), (v_vbt, 10), (v_zt, 12)], start=1):
                tk.Entry(emp_frame, textvariable=v, width=w).grid(row=i+1, column=c)
            self.load_rows.append((v_kva, v_fp, v_dist, v_vbt, v_zt))

        self.chart_frame = tk.Frame(emp_frame)
        self.chart_frame.grid(row=1, column=6, rowspan=10, padx=20)

    def load_preset(self, p):
        for k, v in p["sub"].items():
            self.vars[k].set(str(v))
        for k, v in p["malla"].items():
            self.vars[k].set(str(v))
        for i, row in enumerate(self.load_rows):
            kva, fp, dist = p["loads"][i]
            row[0].set(str(kva)); row[1].set(str(fp)); row[2].set(str(dist))
            row[3].set(str(p["vbt"][i])); row[4].set(str(p["zt"][i]))
        self.status_label.config(text="Estado: DATOS CARGADOS - PENDIENTE DE CÁLCULO", fg="#b42318")

    # --------------------------------------------------------------- RESULTADOS
    COLUMNS = (
        "Empresa", "Potencia", "Distancia M", "Calibre Pri", "Calibre Sec", "Z cable Ω/kft", "%R",
        "Corriente Sec (A)", "ICC Sec (kA)", "Termomagnético BT", "Tubería",
        "Corriente Pri (A)", "ICC Pri (kA)", "Fusible (RA8-006)", "Seccionador MT",
        "RT RA8-028", "Prot Pri", "Prot Sec", "Punto Medicion", "Tipo Medida", "Tipo Subestacion / Poste",
        "V BT (V)", "Ampacidad (A)", "ICC Tablero (kA)", "Icu BT", "Tierra NEC 250.122",
        "Barraje RA8-006 (ducto)", "Cumple")

    def build_resultados_tab(self):
        tab = self.tabs["Resultados y Cables"]
        tk.Label(tab, text="Resultados de Cortocircuito, Cables y Protecciones (EPM RA8-006 / RA8-028 / RA8-060 / NEC / IEEE 141)", font=("Arial", 12, "bold")).pack(pady=10)

        self.tree = ttk.Treeview(tab, columns=self.COLUMNS, show='headings')
        for col in self.COLUMNS:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150 if col in ("Tipo Subestacion / Poste", "Seccionador MT", "Barraje RA8-006 (ducto)", "Calibre Sec", "Tipo Medida") else 115, anchor=tk.CENTER)
        self.tree.tag_configure('falla', background="#fde2e1")
        self.tree.tag_configure('ok', background="#e6f4ea")

        vsb = ttk.Scrollbar(tab, orient="vertical", command=self.tree.yview)
        vsb.pack(side='right', fill='y')
        hsb = ttk.Scrollbar(tab, orient="horizontal", command=self.tree.xview)
        hsb.pack(side='bottom', fill='x')
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.pack(fill='both', expand=True, padx=10, pady=10)

        self.txt_sub = tk.Text(tab, height=9, font=("Consolas", 10), bg="#f4f4f4")
        self.txt_sub.pack(fill='x', padx=10, pady=5)

    # ----------------------------------------------------------------- UNIFILAR
    def build_unifilar_tab(self):
        tab = self.tabs["Diagrama Unifilar"]
        ctrl = tk.Frame(tab)
        ctrl.pack(fill='x', pady=5)
        tk.Label(ctrl, text="DIAGRAMA UNIFILAR CALCULADO (arrastre para mover, rueda para zoom)", font=("Arial", 11, "bold"), fg="#17365d").pack(side=tk.LEFT, padx=10)
        tk.Button(ctrl, text="+ Zoom", width=8, command=lambda: self.zoom_unifilar(1.2)).pack(side=tk.LEFT, padx=3)
        tk.Button(ctrl, text="- Zoom", width=8, command=lambda: self.zoom_unifilar(1 / 1.2)).pack(side=tk.LEFT, padx=3)
        tk.Button(ctrl, text="Exportar PostScript", command=self.export_unifilar).pack(side=tk.LEFT, padx=3)
        self.cv_uni = tk.Canvas(tab, bg="white", highlightthickness=2, highlightbackground="#17365d")
        self.cv_uni.pack(fill='both', expand=True, padx=10, pady=5)
        self.cv_uni.bind("<ButtonPress-1>", lambda e: self.cv_uni.scan_mark(e.x, e.y))
        self.cv_uni.bind("<B1-Motion>", lambda e: self.cv_uni.scan_dragto(e.x, e.y, gain=1))
        self.cv_uni.bind("<MouseWheel>", lambda e: self.zoom_unifilar(1.1 if e.delta > 0 else 1 / 1.1, e))
        self.cv_uni.bind("<Button-4>", lambda e: self.zoom_unifilar(1.1, e))
        self.cv_uni.bind("<Button-5>", lambda e: self.zoom_unifilar(1 / 1.1, e))

    def zoom_unifilar(self, f, event=None):
        x = self.cv_uni.canvasx(event.x) if event else 0
        y = self.cv_uni.canvasy(event.y) if event else 0
        self.cv_uni.scale("all", x, y, f, f)

    def export_unifilar(self):
        path = filedialog.asksaveasfilename(defaultextension=".ps", initialfile="Unifilar_EPM.ps",
                                            filetypes=[("PostScript", "*.ps")])
        if path:
            self.cv_uni.postscript(file=path, colormode='color')
            messagebox.showinfo("Exportado", f"Unifilar guardado en:\n{path}")

    def draw_unifilar(self):
        cv = self.cv_uni
        cv.delete("all")
        r = self.res
        if not r:
            return
        x0, y = 620, 30
        f_t = ("Arial", 9, "bold")
        f_n = ("Arial", 8)

        def caja(y, txt, sub="", color="#17365d"):
            cv.create_rectangle(x0 - 18, y, x0 + 18, y + 26, outline=color, width=2)
            cv.create_text(x0 + 28, y + 6, text=txt, anchor='w', font=f_t, fill=color)
            if sub:
                cv.create_text(x0 + 28, y + 20, text=sub, anchor='w', font=f_n)
            cv.create_line(x0, y + 26, x0, y + 50, width=2)
            return y + 50

        cv.create_text(x0, y, text=f"RED EPM {r['v_pri']:g} kV  |  Scc = {r['scc']:g} MVA  |  Icc = {r['icc_pri']:.2f} kA",
                       font=("Arial", 10, "bold"), fill="#b42318")
        cv.create_line(x0, y + 10, x0, y + 40, width=3)
        y += 40
        for txt, sub in r['equipos_pri']:
            y = caja(y, txt, sub)
        # Transformador principal (dos círculos)
        cv.create_oval(x0 - 22, y, x0 + 22, y + 44, width=2)
        cv.create_oval(x0 - 22, y + 28, x0 + 22, y + 72, width=2)
        cv.create_text(x0 + 32, y + 22, anchor='w', font=f_t,
                       text=f"TRAFO PRINCIPAL {r['cap_sub']:g} kVA  {r['v_pri']:g}/{r['v_sec']:g} kV  Z={r['zcc']:g}%")
        cv.create_text(x0 + 32, y + 40, anchor='w', font=f_n,
                       text=f"Ipn pri {r['ipn_pri']:.2f} A | Ipn sec {r['ipn_sec']:.2f} A | Cargabilidad {r['cargabilidad']:.1f}%")
        y += 72
        cv.create_line(x0, y, x0, y + 25, width=2)
        cv.create_text(x0 + 10, y + 12, anchor='w', font=f_n, text=r['prot_sec_main'])
        y += 25
        n = len(r['filas'])
        dx = 140
        xs = [x0 - dx * (n - 1) / 2 + i * dx for i in range(n)]
        cv.create_line(xs[0] - 30, y, xs[-1] + 30, y, width=5, fill="#b42318")
        cv.create_text(xs[0] - 35, y, anchor='e', font=f_t,
                       text=f"BARRAJE {r['v_sec']:g} kV\nIcc {r['icc_bus']:.2f} kA")
        for xi, f in zip(xs, r['filas']):
            yy = y
            color = "#18794e" if f['cumple'] else "#b42318"
            cv.create_line(xi, yy, xi, yy + 20, width=2)
            yy += 20
            if r['modo'] == "MT":
                cv.create_rectangle(xi - 10, yy, xi + 10, yy + 22, outline=color, width=2)
                cv.create_text(xi, yy + 30, text=f['fusible'], font=f_n)
                cv.create_line(xi, yy + 22, xi, yy + 40, width=2)
                yy += 40
                cv.create_oval(xi - 14, yy, xi + 14, yy + 28, width=2)
                cv.create_oval(xi - 14, yy + 18, xi + 14, yy + 46, width=2)
                cv.create_text(xi, yy + 56, text=f"{f['kva']:g} kVA  {f['vbt']:g} V", font=f_t)
                cv.create_text(xi, yy + 68, text=f"Med. {f['tipo_medida'][:12]} {f['rt']}", font=f_n)
                yy += 78
            cv.create_line(xi, yy, xi, yy + 15, width=2)
            yy += 15
            cv.create_rectangle(xi - 8, yy, xi + 8, yy + 18, outline=color, width=2, fill="#ffffff")
            cv.create_text(xi, yy + 26, text=f"{f['breaker']} A  Icu {f['icu']}", font=f_n)
            cv.create_line(xi, yy + 18, xi, yy + 40, width=2)
            yy += 40
            cv.create_text(xi, yy + 6, text=f"{f['n']}x{f['calibre']}", font=f_n)
            cv.create_text(xi, yy + 18, text=f"{f['dist']:g} m  ΔV {f['dv']:.2f}%", font=f_n)
            cv.create_line(xi, yy + 26, xi, yy + 40, width=2)
            cv.create_rectangle(xi - 50, yy + 40, xi + 50, yy + 62, outline=color, width=2)
            cv.create_text(xi, yy + 51, text=f"EMPRESA {f['idx']}", font=f_t, fill=color)
        cv.create_text(20, 20, anchor='nw', font=f_n, fill="#555555",
                       text="Verde: cumple · Rojo: revisar (ver Diagnóstico)\n"
                            "Simbología simplificada, no reemplaza el plano firmado.")

    # -------------------------------------------------------------------- MALLA
    def build_malla_tab(self):
        tab = self.tabs["Malla a Tierra y 3D"]

        left_frame = tk.Frame(tab, width=380)
        left_frame.pack(side=tk.LEFT, fill='y', padx=10, pady=5)

        right_frame = tk.Frame(tab)
        right_frame.pack(side=tk.RIGHT, fill='both', expand=True, padx=10, pady=5)

        f1 = tk.LabelFrame(left_frame, text="Parámetros de Malla (IEEE 80)", font=("Arial", 10, "bold"))
        f1.pack(fill='x', pady=5)

        campos = [("Resistividad ρ (Ohm·m):", 'rho', 150), ("Largo X (m):", 'gx', 20), ("Ancho Y (m):", 'gy', 20),
                  ("Separación (m):", 'spacing', 5), ("Cant. Varillas:", 'n_rods', 8), ("Tamaño Varilla (m):", 'l_rod', 2.4),
                  ("ρs capa superficial (Ω·m):", 'rho_s', 2500), ("hs capa (m):", 'hs', 0.15),
                  ("Profundidad h (m):", 'h', 0.6), ("Duración falla tf (s):", 'tf', 0.3),
                  ("3I0 falla a tierra (A):", 'i3i0', 2386.8), ("Relación X/R:", 'xr', 3.85),
                  ("Factor división Sf:", 'sf', 1.0), ("Factor crecimiento Cp:", 'cp', 1.0)]
        for r_, (txt, key, val) in enumerate(campos):
            tk.Label(f1, text=txt).grid(row=r_, column=0, sticky='e', pady=1)
            tk.Entry(f1, textvariable=self.add_var(key, val), width=10).grid(row=r_, column=1)
        r_ = len(campos)
        combos = [("Conductor malla:", 'cond_malla', "2/0 AWG", list(MALLA_COND)),
                  ("Tipo de unión:", 'union', list(UNION_TM)[0], list(UNION_TM)),
                  ("Peso persona (kg):", 'peso', "70", ["50", "70"]),
                  ("Referencia Rg RETIE:", 'rg_cat', list(RETIE_RG)[0], list(RETIE_RG))]
        for txt, key, val, vals in combos:
            tk.Label(f1, text=txt).grid(row=r_, column=0, sticky='e', pady=1)
            self.vars[key] = tk.StringVar(value=val)
            ttk.Combobox(f1, textvariable=self.vars[key], values=vals, state="readonly", width=24).grid(row=r_, column=1)
            r_ += 1

        self.txt_malla = tk.Text(left_frame, font=("Consolas", 9), bg="#f4f4f4", width=52)
        self.txt_malla.pack(fill='both', expand=True, pady=10)

        tk.Label(right_frame, text="ISOMETRÍA 3D DE LA MALLA ENTERRADA", font=("Arial", 12, "bold")).pack(pady=5)
        tk.Label(right_frame, text="Rojo: Conductores X | Azul: Conductores Y | Verde: Varillas a Tierra (Arrastre para mover)", fg="#17365d", font=("Arial", 10, "bold")).pack()

        ctrl_frame = tk.Frame(right_frame)
        ctrl_frame.pack(fill='x', pady=5)
        tk.Button(ctrl_frame, text="+ Zoom", command=self.zoom_in, width=10).pack(side=tk.LEFT, padx=5)
        tk.Button(ctrl_frame, text="- Zoom", command=self.zoom_out, width=10).pack(side=tk.LEFT, padx=5)

        self.canvas3d = tk.Canvas(right_frame, bg="#ffffff", highlightthickness=2, highlightbackground="#17365d")
        self.canvas3d.pack(fill='both', expand=True, pady=10)

        self.scale_3d = 14
        self.offset_x = 300
        self.offset_y = 200
        self.last_x = 0
        self.last_y = 0

        self.canvas3d.bind("<ButtonPress-1>", self.on_press_3d)
        self.canvas3d.bind("<B1-Motion>", self.on_drag_3d)

    # ------------------------------------------------------ PLANOS Y NORMAS EPM
    def build_pdf_tab(self):
        tab = self.tabs["Planos y Normas EPM"]
        left_frame = tk.Frame(tab, width=330)
        left_frame.pack(side=tk.LEFT, fill='y', padx=10, pady=5)

        right_frame = tk.Frame(tab)
        right_frame.pack(side=tk.RIGHT, fill='both', expand=True, padx=10, pady=5)

        tk.Label(left_frame, text="Librería de Normas EPM", font=("Arial", 12, "bold")).pack(pady=(5, 2))
        lb_frame = tk.Frame(left_frame)
        lb_frame.pack(fill='both', expand=False)
        self.lb_normas = tk.Listbox(lb_frame, width=46, height=12, font=("Arial", 9))
        sb = ttk.Scrollbar(lb_frame, orient="vertical", command=self.lb_normas.yview)
        self.lb_normas.configure(yscrollcommand=sb.set)
        self.lb_normas.pack(side=tk.LEFT, fill='both', expand=True)
        sb.pack(side=tk.LEFT, fill='y')
        self.lb_normas.bind("<Double-Button-1>", self.open_from_library)
        self.lb_normas.bind("<<ListboxSelect>>", self.show_norma_summary)

        bf = tk.Frame(left_frame)
        bf.pack(fill='x', pady=4)
        tk.Button(bf, text="Cargar norma(s) PDF", command=self.add_normas, bg="#17365d", fg="white").pack(side=tk.LEFT, padx=2)
        tk.Button(bf, text="Cargar carpeta", command=self.add_normas_folder, bg="#17365d", fg="white").pack(side=tk.LEFT, padx=2)
        tk.Button(bf, text="Quitar", command=self.remove_norma).pack(side=tk.LEFT, padx=2)

        tk.Button(left_frame, text="Abrir Plano: PDF / DWG / DXF / Imagen", command=self.open_pdf, bg="#18794e", fg="white", font=("Arial", 10, "bold"), pady=5).pack(fill='x', pady=6)

        ctrl_pdf = tk.Frame(left_frame)
        ctrl_pdf.pack(fill='x', pady=2)
        tk.Button(ctrl_pdf, text="◄ Anterior", command=self.prev_page).pack(side=tk.LEFT, padx=2)
        tk.Button(ctrl_pdf, text="Siguiente ►", command=self.next_page).pack(side=tk.LEFT, padx=2)
        self.page_var = tk.StringVar(value="1")
        e = tk.Entry(ctrl_pdf, textvariable=self.page_var, width=4)
        e.pack(side=tk.LEFT, padx=2)
        e.bind("<Return>", self.goto_page)
        self.lbl_page = tk.Label(ctrl_pdf, text="Página: 0/0")
        self.lbl_page.pack(side=tk.LEFT, padx=2)

        ctrl_zoom = tk.Frame(left_frame)
        ctrl_zoom.pack(fill='x', pady=2)
        tk.Button(ctrl_zoom, text="+ Zoom", command=lambda: self.set_zoom(self.view_zoom * 1.25)).pack(side=tk.LEFT, padx=2)
        tk.Button(ctrl_zoom, text="- Zoom", command=lambda: self.set_zoom(self.view_zoom / 1.25)).pack(side=tk.LEFT, padx=2)
        tk.Button(ctrl_zoom, text="Ajustar", command=self.fit_view).pack(side=tk.LEFT, padx=2)
        tk.Button(ctrl_zoom, text="Vista CAD", command=self.open_cad_vector).pack(side=tk.LEFT, padx=2)

        ctrl_s = tk.Frame(left_frame)
        ctrl_s.pack(fill='x', pady=2)
        self.search_var = tk.StringVar()
        es = tk.Entry(ctrl_s, textvariable=self.search_var, width=18)
        es.pack(side=tk.LEFT, padx=2)
        es.bind("<Return>", lambda e: self.search_pdf())
        tk.Button(ctrl_s, text="Buscar", command=self.search_pdf).pack(side=tk.LEFT, padx=2)
        tk.Button(ctrl_s, text="Sig.", command=self.next_hit).pack(side=tk.LEFT, padx=2)

        lay = tk.Frame(left_frame)
        lay.pack(fill='x', pady=2)
        tk.Label(lay, text="Layout DWG/DXF:").pack(side=tk.LEFT)
        self.layout_var = tk.StringVar(value="Model")
        self.cb_layout = ttk.Combobox(lay, textvariable=self.layout_var, state="readonly", width=18, values=["Model"])
        self.cb_layout.pack(side=tk.LEFT, padx=2)
        self.cb_layout.bind("<<ComboboxSelected>>", lambda e: self.render_dxf())

        self.txt_norma = tk.Text(left_frame, height=14, width=46, font=("Consolas", 8), bg="#f4f4f4", wrap='word')
        self.txt_norma.pack(fill='both', expand=True, pady=4)

        deps = []
        if not HAS_PDF: deps.append("PyMuPDF Pillow")
        if not HAS_EZDXF: deps.append("ezdxf")
        if deps:
            tk.Label(left_frame, text="Instale: pip install " + " ".join(deps), fg="#b42318").pack()

        self.canvas_pdf = tk.Canvas(right_frame, bg="gray", highlightthickness=2, highlightbackground="#bdc3c7")
        self.canvas_pdf.pack(fill='both', expand=True, pady=10)

        self.canvas_pdf.bind("<ButtonPress-1>", self.on_press_pdf)
        self.canvas_pdf.bind("<B1-Motion>", self.on_drag_pdf)
        self.canvas_pdf.bind("<MouseWheel>", lambda e: self.set_zoom(self.view_zoom * (1.1 if e.delta > 0 else 1 / 1.1)))
        self.canvas_pdf.bind("<Button-4>", lambda e: self.set_zoom(self.view_zoom * 1.1))
        self.canvas_pdf.bind("<Button-5>", lambda e: self.set_zoom(self.view_zoom / 1.1))

        self.pdf_x = 0
        self.pdf_y = 0
        self.load_library()

    # --- biblioteca de normas
    def load_library(self):
        self.library = []
        try:
            if os.path.exists(LIB_FILE):
                with open(LIB_FILE, "r", encoding="utf-8") as fh:
                    self.library = [d for d in json.load(fh) if os.path.exists(d.get("path", ""))]
        except Exception as ex:
            print("No se pudo leer la biblioteca:", ex)
        self.refresh_library()

    def save_library(self):
        try:
            with open(LIB_FILE, "w", encoding="utf-8") as fh:
                json.dump(self.library, fh, ensure_ascii=False, indent=1)
        except Exception as ex:
            messagebox.showwarning("Biblioteca", f"No se pudo guardar la biblioteca:\n{ex}")

    def refresh_library(self):
        self.lb_normas.delete(0, tk.END)
        self.lib_view = []
        cargadas = {d["code"] for d in self.library}
        for code, desc in NORMAS_INFO:
            mark = "📄" if code in cargadas else "  "
            self.lb_normas.insert(tk.END, f"{mark} {code}: {desc}")
            self.lib_view.append(("info", code))
        for d in self.library:
            self.lb_normas.insert(tk.END, f"📄 {d['code']} · {os.path.basename(d['path'])}")
            self.lib_view.append(("file", d))

    @staticmethod
    def detect_code(path):
        name = os.path.basename(path).upper().replace("_", "-").replace(" ", "-")
        m = re.search(r"(NC-)?RA(\d)-?(\d{3})", name)
        if m:
            return f"{m.group(1) or ''}RA{m.group(2)}-{m.group(3)}"
        if "IEEE" in name and "80" in name:
            return "IEEE 80"
        return os.path.splitext(os.path.basename(path))[0][:30]

    def _add_paths(self, paths):
        nuevos = 0
        existentes = {d["path"] for d in self.library}
        for p in paths:
            if p not in existentes:
                self.library.append(dict(code=self.detect_code(p), path=p))
                nuevos += 1
        self.save_library()
        self.refresh_library()
        return nuevos

    def add_normas(self):
        paths = filedialog.askopenfilenames(title="Seleccione normas EPM (PDF)",
                                            filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")])
        if paths:
            n = self._add_paths(list(paths))
            messagebox.showinfo("Biblioteca", f"{n} norma(s) agregada(s).")

    def add_normas_folder(self):
        folder = filedialog.askdirectory(title="Carpeta con normas EPM")
        if folder:
            paths = []
            for root, _, files in os.walk(folder):
                for f in files:
                    if f.lower().endswith(".pdf"):
                        paths.append(os.path.join(root, f))
            n = self._add_paths(paths)
            messagebox.showinfo("Biblioteca", f"{n} PDF agregado(s) desde la carpeta.")

    def remove_norma(self):
        sel = self.lb_normas.curselection()
        if sel and self.lib_view[sel[0]][0] == "file":
            self.library.remove(self.lib_view[sel[0]][1])
            self.save_library()
            self.refresh_library()

    def open_from_library(self, event=None):
        sel = self.lb_normas.curselection()
        if not sel:
            return
        kind, item = self.lib_view[sel[0]]
        if kind == "info":
            files = [d for d in self.library if d["code"] == item]
            if not files:
                messagebox.showinfo("Norma", f"{item} no está cargada.\nUse 'Cargar norma(s) PDF'.")
                return
            item = files[0]
        self.open_file(item["path"])

    def show_norma_summary(self, event=None):
        sel = self.lb_normas.curselection()
        if not sel:
            return
        kind, item = self.lib_view[sel[0]]
        code = item if kind == "info" else item["code"]
        self.txt_norma.delete(1.0, tk.END)
        self.txt_norma.insert(tk.END, self.resumen_norma(code))

    @staticmethod
    def resumen_norma(code):
        c = code.upper()
        if "RA8-006" in c:
            t = "RA8-006 (13200-208Y/120 V) - criterios usados en el cálculo\n"
            t += "kVA   Fusible K  Barraje ducto (F / N)     Bajante\n"
            for k, d in RA8_006.items():
                t += f"{k:<6g}{d['fusible']:<11}{d['ducto']:<26}{d['bajante']}\n"
            t += "> 150 kVA: fusible limitador y subestación NO aérea en poste.\n"
            return t
        if "RA8-028" in c:
            t = "RA8-028 - Activos de conexión monousuario (15 < Pn ≤ 150 kVA)\n"
            t += "• Pn > 15 kVA monousuario: medida en lado AT (CREG 038 art. 19).\n"
            t += "• Pn ≤ 15 kVA: activo de uso (medida BT).\n"
            t += "• Poste: 12 m mono, 14 m trifásico, 16 m especiales (bandera); ≥ 750 kgf.\n"
            t += "• Señales: IMC ≥ 1\", Cu ≥ 12 AWG sin empalmes. Tablero IP44 / IK05, visor a 2.0 m.\n"
            t += "• Protección BT principal en la edificación, nunca en el poste.\n"
            t += "Tabla 1 trifásica 13.2 kV (FC 1.2):\n"
            for k, (ipc, rt) in RA8_028_T1.items():
                t += f"  {k:g} kVA  Ipc {ipc} A  RT {rt}\n"
            return t
        if "RA8-060" in c:
            return ("RA8-060 / NC-RA8-060 Rev B - Bahía 44 kV\n"
                    "• Um 52 kV, BIL 250 kV, 95 kV f.i., Ith 20 kA 1 s, Ip 50 kA.\n"
                    "• Seccionador tripolar rotación central 52 kV 1250 A 20 kA con PAT.\n"
                    "• Interruptor SF6 52 kV, 400 / 630 / 800 A, E2.\n"
                    "• DPS ZnO 60 kV, MCOV 48 kV, 10 kA (ET-SE-EP4-001 72.5 kV).\n"
                    "• TC 100-200/1-1-1 A o 300-600/1-1-1 A: 0.2S + 2x5P20.\n"
                    "• TP 52 kV, 0.2, 5 VA por núcleo.\n"
                    "• Alimentador ≥ 1/0 AWG; bahía Hawk 477 ACSR; DPS/TP a tierra 4/0 Cu.\n"
                    "• Foso de aceite 100 % volumen, trampa sifón, piedra 2\"-3\".\n"
                    "• Malla: IEEE 80 / IEEE 81 / RETIE Art. 15.")
        if "IEEE 80" in c:
            return ("IEEE 80 - ecuaciones implementadas\n"
                    "Rg = ρ[1/Lt + 1/√(20A)·(1+1/(1+h√(20/A)))]\n"
                    "Cs = 1 - 0.09(1-ρ/ρs)/(2hs+0.09)\n"
                    "Et = (1000+1.5Csρs)·k/√ts ; Es = (1000+6Csρs)·k/√ts (k=0.116/0.157)\n"
                    "Em = ρ·Km·Ki·IG/LM ; Es = ρ·Ks·Ki·IG/LS ; IG = Cp·Df·Sf·3I0\n"
                    "A[mm²] = I/√[(TCAP·1e-4/(tc·αr·ρr))·ln((K0+Tm)/(K0+Ta))]")
        if "IEEE 141" in c:
            return ("IEEE 141 - Falla por unidad (Sb = 100 MVA)\n"
                    "Zred = Sb/Scc ; Ztrafo = Z%/100·Sb/St ; Zcable = R/Zb\n"
                    "Icc = Ib/(Zred + ΣZtrafo + Zcable), Ib = Sb/(√3·V)")
        if "NEC" in c:
            return ("NEC 310.16 Cu (60/75/90 °C)\n" + "\n".join(
                f"{cal:<10} {a60:>4} {a75:>4} {a90:>4}   Z={z} Ω/kft" for cal, a60, a75, a90, z, _ in CU_TABLE))
        return f"{code}: norma de referencia. Cárguela en PDF para consultarla en el visor."

    # --- apertura de archivos
    def open_pdf(self):
        filepath = filedialog.askopenfilename(
            title="Seleccione Plano, Norma PDF, DWG/DXF o Imagen",
            filetypes=[("Planos y normas", "*.pdf *.dwg *.dxf *.png *.jpg *.jpeg *.bmp *.tif *.tiff"),
                       ("PDF", "*.pdf"), ("AutoCAD", "*.dwg *.dxf"), ("Imágenes", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff")])
        if filepath:
            self.open_file(filepath)

    def open_file(self, filepath):
        ext = os.path.splitext(filepath)[1].lower()
        try:
            self.search_hits = []
            self.pdf_x = max(self.canvas_pdf.winfo_width(), 400) / 2
            self.pdf_y = max(self.canvas_pdf.winfo_height(), 300) / 2
            if ext == ".pdf":
                if not HAS_PDF:
                    messagebox.showerror("Falta Dependencia", "No se detectó PyMuPDF (fitz) o Pillow.\nInstale usando: pip install PyMuPDF Pillow")
                    return
                self.pdf_doc = fitz.open(filepath)
                self.doc_kind = "pdf"
                self.current_page = 0
                self.view_zoom = 1.0
                self.fit_view()
            elif ext in (".dwg", ".dxf"):
                if not HAS_EZDXF:
                    messagebox.showerror("Falta Dependencia", "Para planos AutoCAD instale:\npip install ezdxf matplotlib Pillow")
                    return
                self.load_cad(filepath)
            else:
                if not HAS_PIL:
                    messagebox.showerror("Falta Dependencia", "Instale Pillow: pip install Pillow")
                    return
                self.pdf_doc = None
                self.doc_kind = "image"
                self.base_img = Image.open(filepath).convert("RGB")
                self.lbl_page.config(text="Imagen Cargada")
                self.fit_view()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo cargar: {e}")

    def dwg_to_dxf(self, path):
        """DWG → DXF con ODA File Converter (vía ezdxf.odafc) o LibreDWG (dwg2dxf)."""
        try:
            from ezdxf.addons import odafc
            return odafc.readfile(path)
        except Exception as ex:
            print("ODA File Converter no disponible:", ex)
        exe = shutil.which("dwg2dxf")
        if exe:
            out = os.path.join(tempfile.gettempdir(), os.path.splitext(os.path.basename(path))[0] + "_conv.dxf")
            subprocess.run([exe, "-y", "-o", out, path], check=True, capture_output=True, timeout=120)
            doc, _ = recover.readfile(out)
            return doc
        raise RuntimeError("Para abrir DWG instale el conversor gratuito 'ODA File Converter' "
                           "(opendesign.com) o LibreDWG (dwg2dxf).\n"
                           "Alternativa: en AutoCAD use GUARDAR COMO → DXF y abra el DXF.")

    def load_cad(self, path):
        self.config(cursor="watch"); self.update_idletasks()
        try:
            if path.lower().endswith(".dwg"):
                self.dxf_doc = self.dwg_to_dxf(path)
            else:
                self.dxf_doc, auditor = recover.readfile(path)
            names = ["Model"]
            try:
                names = list(self.dxf_doc.layout_names_in_taborder())
            except Exception:
                pass
            self.cb_layout.configure(values=names)
            self.layout_var.set(names[0] if names else "Model")
            self.pdf_doc = None
            self.doc_kind = "dxf"
            self.render_dxf()
        finally:
            self.config(cursor="")

    def _draw_dxf_on_axes(self, ax, layout_name):
        layout = self.dxf_doc.modelspace() if layout_name in ("Model", "") else self.dxf_doc.layouts.get(layout_name)
        ctx = RenderContext(self.dxf_doc)
        out = MatplotlibBackend(ax)
        try:
            from ezdxf.addons.drawing.config import Configuration, BackgroundPolicy
            Frontend(ctx, out, config=Configuration(background_policy=BackgroundPolicy.WHITE)).draw_layout(layout, finalize=True)
        except Exception:
            Frontend(ctx, out).draw_layout(layout, finalize=True)

    def render_dxf(self):
        if not self.dxf_doc:
            return
        self.config(cursor="watch"); self.update_idletasks()
        try:
            fig = Figure(figsize=(16, 10), dpi=150)
            FigureCanvasAgg(fig)
            ax = fig.add_axes([0, 0, 1, 1])
            self._draw_dxf_on_axes(ax, self.layout_var.get())
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=150)
            buf.seek(0)
            self.base_img = Image.open(buf).convert("RGB")
            self.lbl_page.config(text=f"CAD: {self.layout_var.get()}")
            self.fit_view()
        except Exception as ex:
            messagebox.showerror("DXF", f"No se pudo dibujar el plano: {ex}")
        finally:
            self.config(cursor="")

    def open_cad_vector(self):
        """Ventana vectorial con zoom/pan nativo de matplotlib (precisión CAD)."""
        if self.doc_kind != "dxf" or not self.dxf_doc:
            messagebox.showinfo("Vista CAD", "Abra primero un plano DWG o DXF.")
            return
        win = tk.Toplevel(self)
        win.title(f"Vista CAD vectorial - {self.layout_var.get()}")
        win.geometry("1200x800")
        fig = Figure(figsize=(12, 8), dpi=100)
        ax = fig.add_axes([0, 0, 1, 1])
        self._draw_dxf_on_axes(ax, self.layout_var.get())
        cv = FigureCanvasTkAgg(fig, master=win)
        NavigationToolbar2Tk(cv, win).update()
        cv.get_tk_widget().pack(fill='both', expand=True)
        cv.draw()

    # --- render común con zoom
    def render_pdf_page(self):
        if self.doc_kind == "pdf" and self.pdf_doc:
            try:
                page = self.pdf_doc.load_page(self.current_page)
                zmax = math.sqrt(MAX_PIX / max(page.rect.width * page.rect.height, 1))
                self.view_zoom = min(self.view_zoom, zmax)
                mat = fitz.Matrix(self.view_zoom, self.view_zoom)
                pix = page.get_pixmap(matrix=mat, alpha=False)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                self._show_image(img)
                self.lbl_page.config(text=f"Página: {self.current_page + 1}/{len(self.pdf_doc)}")
                self.page_var.set(str(self.current_page + 1))
                for (pg, rect) in self.search_hits:
                    if pg == self.current_page:
                        x0 = self.pdf_x - img.width / 2
                        y0 = self.pdf_y - img.height / 2
                        z = self.view_zoom
                        self.canvas_pdf.create_rectangle(x0 + rect.x0 * z, y0 + rect.y0 * z, x0 + rect.x1 * z,
                                                         y0 + rect.y1 * z, outline="red", width=2, tags="hit")
            except Exception as e:
                print(e)
        elif self.doc_kind in ("image", "dxf") and self.base_img is not None:
            zmax = math.sqrt(MAX_PIX / (self.base_img.width * self.base_img.height))
            self.view_zoom = min(self.view_zoom, zmax)
            w = max(1, int(self.base_img.width * self.view_zoom))
            h = max(1, int(self.base_img.height * self.view_zoom))
            self._show_image(self.base_img.resize((w, h), Image.LANCZOS))

    def _show_image(self, img):
        self.tk_img = ImageTk.PhotoImage(img)
        self.canvas_pdf.delete("all")
        self.canvas_pdf.create_image(self.pdf_x, self.pdf_y, image=self.tk_img, tags="img")

    def set_zoom(self, z):
        self.view_zoom = min(max(z, 0.05), 8.0)
        self.render_pdf_page()

    def fit_view(self):
        cw = max(self.canvas_pdf.winfo_width(), 600)
        ch = max(self.canvas_pdf.winfo_height(), 400)
        self.pdf_x, self.pdf_y = cw / 2, ch / 2
        if self.doc_kind == "pdf" and self.pdf_doc:
            r = self.pdf_doc.load_page(self.current_page).rect
            self.view_zoom = min(cw / r.width, ch / r.height) * 0.95
        elif self.base_img is not None:
            self.view_zoom = min(cw / self.base_img.width, ch / self.base_img.height) * 0.95
        self.render_pdf_page()

    def goto_page(self, event=None):
        try:
            p = int(self.page_var.get()) - 1
            if self.pdf_doc and 0 <= p < len(self.pdf_doc):
                self.current_page = p
                self.render_pdf_page()
        except ValueError:
            pass

    def search_pdf(self):
        txt = self.search_var.get().strip()
        if not (self.doc_kind == "pdf" and self.pdf_doc and txt):
            return
        self.search_hits = []
        for pno in range(len(self.pdf_doc)):
            for rect in self.pdf_doc.load_page(pno).search_for(txt):
                self.search_hits.append((pno, rect))
        self.search_idx = 0
        if self.search_hits:
            self.current_page = self.search_hits[0][0]
            self.render_pdf_page()
            self.lbl_page.config(text=f"{len(self.search_hits)} coincidencias · Pág {self.current_page + 1}")
        else:
            messagebox.showinfo("Buscar", f"'{txt}' no se encontró en el documento.")

    def next_hit(self):
        if self.search_hits:
            self.search_idx = (self.search_idx + 1) % len(self.search_hits)
            self.current_page = self.search_hits[self.search_idx][0]
            self.render_pdf_page()

    def next_page(self):
        if self.pdf_doc and self.current_page < len(self.pdf_doc) - 1:
            self.current_page += 1
            self.render_pdf_page()

    def prev_page(self):
        if self.pdf_doc and self.current_page > 0:
            self.current_page -= 1
            self.render_pdf_page()

    def on_press_pdf(self, event):
        self.last_plane_x = event.x
        self.last_plane_y = event.y

    def on_drag_pdf(self, event):
        dx = event.x - self.last_plane_x
        dy = event.y - self.last_plane_y
        self.pdf_x += dx
        self.pdf_y += dy
        self.last_plane_x = event.x
        self.last_plane_y = event.y
        self.canvas_pdf.move("all", dx, dy)

    # Controles Malla
    def on_press_3d(self, event):
        self.last_x = event.x
        self.last_y = event.y

    def on_drag_3d(self, event):
        dx = event.x - self.last_x
        dy = event.y - self.last_y
        self.offset_x += dx
        self.offset_y += dy
        self.last_x = event.x
        self.last_y = event.y
        self.redraw_3d()

    def zoom_in(self):
        self.scale_3d *= 1.2
        self.redraw_3d()

    def zoom_out(self):
        self.scale_3d /= 1.2
        self.redraw_3d()

    def redraw_3d(self):
        try:
            gx = self.get_val('gx')
            gy = self.get_val('gy')
            spacing = self.get_val('spacing')
            n_rods = int(self.get_val('n_rods'))
            l_rod = self.get_val('l_rod')
            if spacing > 0:
                self.draw_3d(gx, gy, spacing, n_rods, l_rod)
        except Exception:
            pass

    def build_diagnostico_tab(self):
        tab = self.tabs["Diagnóstico Técnico"]
        self.txt_diag = tk.Text(tab, font=("Consolas", 10), bg="#ffffff")
        sb = ttk.Scrollbar(tab, orient="vertical", command=self.txt_diag.yview)
        self.txt_diag.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.txt_diag.pack(fill='both', expand=True, padx=10, pady=10)
        self.txt_diag.tag_configure("ok", foreground="#18794e")
        self.txt_diag.tag_configure("x", foreground="#b42318")
        self.txt_diag.tag_configure("h", font=("Consolas", 11, "bold"), foreground="#17365d")

        self.img_frame = tk.Frame(tab, bg="#ffffff")
        self.img_frame.pack(fill='x', padx=10, pady=5)
        self.lbl_img_table = tk.Label(self.img_frame, bg="#ffffff")
        self.lbl_img_table.pack(side=tk.LEFT, padx=5)

    def get_val(self, key):
        try: return float(str(self.vars[key].get()).replace(",", "."))
        except Exception: return 0.0

    def draw_3d(self, X, Y, spacing, n_rods, l_rod):
        self.canvas3d.delete("all")

        def project(x, y, z):
            iso_x = (x - y) * math.cos(math.pi/6)
            iso_y = (x + y) * math.sin(math.pi/6) - z
            return self.offset_x + iso_x * self.scale_3d, self.offset_y + iso_y * self.scale_3d

        nx = int(round(X/spacing)) + 1
        ny = int(round(Y/spacing)) + 1

        for i in range(nx):
            px = min(i * spacing, X)
            x1, y1 = project(px, 0, 0)
            x2, y2 = project(px, Y, 0)
            self.canvas3d.create_line(x1, y1, x2, y2, fill="#e74c3c", width=2)

        for j in range(ny):
            py = min(j * spacing, Y)
            x1, y1 = project(0, py, 0)
            x2, y2 = project(X, py, 0)
            self.canvas3d.create_line(x1, y1, x2, y2, fill="#2980b9", width=2)

        if n_rods > 0:
            perimeter = 2 * (X + Y)
            for k in range(n_rods):
                dist = k * (perimeter / n_rods)
                if dist <= X:
                    px, py = dist, 0
                elif dist <= X + Y:
                    px, py = X, dist - X
                elif dist <= 2 * X + Y:
                    px, py = X - (dist - X - Y), Y
                else:
                    px, py = 0, Y - (dist - 2 * X - Y)
                xt1, yt1 = project(px, py, 0)
                xt2, yt2 = project(px, py, -l_rod)
                self.canvas3d.create_line(xt1, yt1, xt2, yt2, fill="#27ae60", width=4)
                self.canvas3d.create_oval(xt1-4, yt1-4, xt1+4, yt1+4, fill="black")
        x1, y1 = project(X, 0, 0)
        self.canvas3d.create_text(x1 + 10, y1, anchor='w', text=f"X = {X:g} m", font=("Arial", 9, "bold"))
        x1, y1 = project(0, Y, 0)
        self.canvas3d.create_text(x1 - 10, y1, anchor='e', text=f"Y = {Y:g} m", font=("Arial", 9, "bold"))

    # Se conserva la función original (usada para el lado primario MT)
    def calcular_calibre(self, corriente, tipo="Secundario", v_kv=13.2):
        if tipo == "Secundario":
            sel = seleccionar_conductor_bt(corriente, 0, 208)
            return f"{sel['n']} x {sel['calibre']} Cu" if sel else "Revisar"
        return calibre_mt(corriente, v_kv)

    # ------------------------------------------------------------ NORMAS EPM
    def aplicar_normas_epm(self, modo, cap_sub, kva, v_pri, v_sec, i_pri, i_sec_bt):
        """Devuelve dict con fusible, tubería, RT, medida, punto, poste, seccionador, barraje."""
        cruceta = self.vars['cruceta'].get()
        d = {}
        if modo == "MT":
            # Cada empresa tiene trafo dedicado alimentado a v_sec (p.ej. 13.2 kV)
            es_132 = abs(v_sec - 13.2) < 0.05
            r6 = ra8_006(kva)
            if kva <= 150 and es_132:
                d['fusible'] = r6['fusible'] + ("" if r6['exacta'] else f" (fila {r6['fila']:g} kVA)")
            else:
                f, ok = fusible_limitador(i_pri)
                d['fusible'] = f"Limitador {f:g} A" + ("" if ok else " (>300% revisar)") if f else "Limitador (revisar)"
            d['tuberia'] = r6['bajante'] if r6['en_poste'] else "N/A (no aérea)"
            d['barraje'] = r6['ducto'] if r6['en_poste'] else "Barraje subestación (diseño)"
            d['seccionador'] = "Cortacircuitos 15 kV" if kva <= 150 else "Seccionador bajo carga 15 kV"
            if kva <= 15:
                d.update(medida="Directa (activo de uso)", punto="Lado BT", rt="NO APLICA")
            else:
                rt, ipc, crit = ra8_028_rt(kva, v_sec)
                d.update(medida="Indirecta AT (activo de conexión)", punto=f"Lado AT {v_sec:g} kV",
                         rt=f"{rt} ({crit})")
            if kva <= 150:
                d['poste'] = poste_ra8_028(kva > 15, cruceta) or "Poste 12 m - 750 kgf"
            else:
                d['poste'] = "Subestación interna / pedestal (RA8-006); medida RA8-014"
        else:
            # Empresas como usuarios BT del trafo común (multiusuario = activo de uso)
            r6 = ra8_006(cap_sub)
            if abs(v_pri - 13.2) < 0.05 and cap_sub <= 150:
                d['fusible'] = r6['fusible'] + ("" if r6['exacta'] else f" (fila {r6['fila']:g} kVA)")
            elif v_pri >= 34:
                d['fusible'] = "N/A - Interruptor 44 kV (RA8-060)"
            else:
                f, ok = fusible_limitador(kva_to_i(cap_sub, v_pri))
                d['fusible'] = f"Limitador {f:g} A" if f else "Limitador (revisar)"
            d['tuberia'] = r6['bajante'] if r6['en_poste'] else "N/A (no aérea)"
            d['barraje'] = r6['ducto'] if r6['en_poste'] else "Barraje subestación (diseño)"
            d['seccionador'] = "Tripolar 52 kV/1250 A (NC-RA8-060)" if v_pri >= 34 else "Cortacircuitos 15 kV"
            if kva > 15:
                ipn = tc_comercial(i_sec_bt)
                d.update(medida="Semidirecta BT (validar RA8-030)", punto="Lado BT (usuario)",
                         rt=f"TC BT {fmt_num(ipn)}/5 A")
            else:
                d.update(medida="Directa", punto="Lado BT (usuario)", rt="NO APLICA")
            if cap_sub > 150:
                d['poste'] = "Subestación Interna / Pedestal (RA8-006)"
            else:
                base = "12m 750kgf" if cap_sub <= 75 else "14m 750kgf"
                d['poste'] = base + " (sin medida en poste)"
        return d

    # ------------------------------------------------------------- CÁLCULO
    def calculate_all(self):
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)

            cap_sub = self.get_val('cap_sub')
            v_pri = self.get_val('v_pri')
            v_sec = self.get_val('v_sec')
            zcc = self.get_val('zcc')
            scc = self.get_val('scc')
            t_amb = self.get_val('t_amb') or 30
            n_ducto = int(self.get_val('n_ducto') or 3)
            dv_max = self.get_val('dv_max') or 3.0
            if cap_sub <= 0 or v_pri <= 0 or v_sec <= 0 or zcc <= 0:
                raise ValueError("Capacidad, tensiones y Zcc deben ser mayores que cero.")
            modo = "MT" if v_sec > 1.0 else "BT"

            ipn_pri = cap_sub / (SQ3 * v_pri)
            ipn_sec = cap_sub / (SQ3 * v_sec)
            icc_pri = scc / (SQ3 * v_pri) if scc > 0 else 0.0
            icc_bus, _ = icc_ieee141(scc, [(cap_sub, zcc)], v_sec)

            sum_w, sum_var = 0.0, 0.0
            table_data, filas, alertas = [], [], []

            for i, (vk, vf, vd, vv, vz) in enumerate(self.load_rows):
                kva_carga = float(vk.get().replace(",", "."))
                fp = float(vf.get().replace(",", "."))
                dist = float(vd.get().replace(",", "."))
                vbt_v = float(vv.get().replace(",", ".")) if modo == "MT" else v_sec * 1000
                zt = float(vz.get().replace(",", "."))
                fp = min(max(fp, 0.01), 1.0)

                w = kva_carga * fp
                var = kva_carga * math.sin(math.acos(fp))
                sum_w += w
                sum_var += var

                vbt_kv = vbt_v / 1000.0
                i_sec = kva_carga / (SQ3 * vbt_kv) if vbt_kv > 0 else 0
                if modo == "MT":
                    i_pri = kva_carga / (SQ3 * v_sec)
                    icc_pri_emp = icc_bus
                    cadena = [(cap_sub, zcc), (kva_carga, zt)]
                else:
                    i_pri = kva_carga / (SQ3 * v_pri)
                    icc_pri_emp = icc_pri
                    cadena = [(cap_sub, zcc)]
                icc_sec, _ = icc_ieee141(scc, cadena, vbt_kv)

                sel = seleccionar_conductor_bt(i_sec, dist, vbt_v, t_amb, n_ducto, dv_max)
                z_cable_ohm = sel['z_kft'] / sel['n'] * dist * 3.28084 / 1000
                icc_tab, _ = icc_ieee141(scc, cadena, vbt_kv, z_cable_ohm)
                icu = next_std(icc_sec, ICU_STD_KA)
                prot_pri = i_pri * 1.25
                prot_sec = i_sec * 1.25
                cal_pri = calibre_mt(i_pri, v_sec if modo == "MT" else v_pri)
                cal_sec = f"{sel['n']} x {sel['calibre']} Cu THHN"

                nrm = self.aplicar_normas_epm(modo, cap_sub, kva_carga, v_pri, v_sec, i_pri, i_sec)
                cumple = sel['cumple_dv'] and icu is not None
                if not sel['cumple_dv']:
                    alertas.append(f"Empresa {i+1}: ΔV = {sel['dv']:.2f}% > {dv_max:g}% aun con {cal_sec}.")
                if icu is None:
                    alertas.append(f"Empresa {i+1}: Icc {icc_sec:.1f} kA excede la serie de Icu.")

                row_data = (
                    f"Empresa {i+1}", f"{kva_carga:.1f}", f"{dist:.1f}", cal_pri, cal_sec, f"{sel['z_kft']}",
                    f"{sel['dv']:.2f}%", f"{i_sec:.1f}", f"{icc_sec:.2f}", f"{sel['breaker']} A",
                    nrm['tuberia'], f"{i_pri:.2f}", f"{icc_pri_emp:.2f}", nrm['fusible'], nrm['seccionador'],
                    nrm['rt'], f"{prot_pri:.1f} A", f"{prot_sec:.1f} A", nrm['punto'], nrm['medida'], nrm['poste'],
                    f"{vbt_v:g}", f"{sel['ampacidad']:.0f}", f"{icc_tab:.2f}",
                    f"{icu} kA" if icu else "> 200 kA", sel['tierra'], nrm['barraje'],
                    "SÍ" if cumple else "NO")
                self.tree.insert("", "end", values=row_data, tags=('ok' if cumple else 'falla',))
                table_data.append(row_data)
                filas.append(dict(idx=i + 1, kva=kva_carga, vbt=vbt_v, fusible=nrm['fusible'].split(" (")[0],
                                  tipo_medida=nrm['medida'], rt=nrm['rt'].split(" (")[0], breaker=sel['breaker'],
                                  icu=f"{icu} kA" if icu else ">200 kA", n=sel['n'], calibre=sel['calibre'],
                                  dist=dist, dv=sel['dv'], cumple=cumple, i_sec=i_sec, icc_sec=icc_sec,
                                  icc_tab=icc_tab, sel=sel, p=w, q=var, fp=fp, i_pri=i_pri))

            self.results_df = pd.DataFrame(table_data, columns=list(self.COLUMNS))

            sum_va = math.sqrt(sum_w**2 + sum_var**2)
            cargabilidad = (sum_va / cap_sub) * 100 if cap_sub > 0 else 100
            reserva = cap_sub - sum_va
            fp_global = sum_w / sum_va if sum_va > 0 else 1.0

            # Protecciones del transformador principal
            equipos_pri = []
            if v_pri >= 34:
                b = bahia_44kv(ipn_pri, icc_pri)
                equipos_pri = [("SECCIONADOR 52 kV 1250 A 20 kA + PAT", "NC-RA8-060 4.3"),
                               ("DPS ZnO 60 kV / 10 kA", "RA8-060 3.3"),
                               ("TC 100-200/1-1-1 A" if b['i_d'] <= 200 else "TC 300-600/1-1-1 A", "0.2S + 2x5P20"),
                               ("TP 52 kV cl. 0.2", "5 VA/núcleo"),
                               (", ".join(b['interruptor'].split(", ")[:2]), f"Id = 1.25·Ipn = {b['i_d']:.1f} A")]
                prot_pri_main = b['interruptor']
                if not b['ith_ok']:
                    alertas.append(f"Icc 44 kV = {icc_pri:.2f} kA supera Ith 20 kA (NC-RA8-060 Tabla 1).")
            else:
                b = None
                r6 = ra8_006(cap_sub)
                if abs(v_pri - 13.2) < 0.05 and cap_sub <= 150:
                    prot_pri_main = f"Cortacircuitos 15 kV + fusible {r6['fusible']} (RA8-006)"
                else:
                    f, ok = fusible_limitador(ipn_pri)
                    prot_pri_main = f"Fusible limitador {f:g} A (1.25-3.0·Ipn, NEC 450.3(A))" if f else "Revisar"
                equipos_pri = [("CORTACIRCUITOS / PROTECCIÓN MT", prot_pri_main), ("DPS distribución", "")]
            pct_sec = nec_450_3a_max(zcc, "sec", v_sec, "int")
            if v_sec <= 1.0:
                brk_main = next_std(1.25 * ipn_sec, NEC_BREAKERS)
                icu_main = next_std(icc_bus, ICU_STD_KA)
                prot_sec_main = f"Totalizador BT {brk_main} A, Icu ≥ {icu_main} kA (NEC 450.3(A) 125%)"
            else:
                prot_sec_main = (f"Interruptor MT {v_sec:g} kV: ajuste 1.25·Is = {1.25*ipn_sec:.1f} A "
                                 f"(máx {pct_sec}% = {pct_sec/100*ipn_sec:.1f} A, NEC 450.3(A))")
            if cargabilidad > 100:
                alertas.append(f"Cargabilidad {cargabilidad:.1f}% > 100% del transformador principal.")
            if modo == "BT" and cap_sub > 150 and abs(v_pri - 13.2) < 0.05:
                alertas.append("Trafo > 150 kVA: RA8-006 exige subestación diferente a poste y fusible limitador.")

            for widget in self.chart_frame.winfo_children():
                widget.destroy()
            if HAS_MATPLOTLIB:
                fig = Figure(figsize=(4.2, 3.2), dpi=90)
                ax = fig.add_subplot(121)
                ax.pie([sum_va, reserva if reserva > 0 else 0], labels=['Uso', 'Reserva'], autopct='%1.1f%%', colors=['#8E44AD', '#3498DB'])
                ax.set_title("Cargabilidad", fontsize=9)
                ax2 = fig.add_subplot(122)
                ax2.barh([f"E{f['idx']}" for f in filas], [f['kva'] for f in filas], color="#17365d")
                ax2.set_title("kVA por empresa", fontsize=9)
                ax2.tick_params(labelsize=7)
                fig.tight_layout()
                canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
                canvas.get_tk_widget().pack()
                canvas.draw()

            # Resumen de subestación
            self.txt_sub.delete(1.0, tk.END)
            s = (f"MODO: {'Trafos dedicados por empresa (MT)' if modo == 'MT' else 'Empresas en BT del trafo común'}\n"
                 f"Trafo principal {cap_sub:g} kVA {v_pri:g}/{v_sec:g} kV Z={zcc:g}% | Ipn pri {ipn_pri:.2f} A | Ipn sec {ipn_sec:.2f} A\n"
                 f"Icc red {v_pri:g} kV = {icc_pri:.2f} kA | Icc barraje {v_sec:g} kV = {icc_bus:.2f} kA (IEEE 141, Sb 100 MVA)\n"
                 f"Protección primaria: {prot_pri_main}\nProtección secundaria: {prot_sec_main}\n")
            if b:
                s += f"{b['seccionador']}\n{b['dps']}\n{b['tc']}\n{b['tp']}\n{b['conductor']}\n"
            self.txt_sub.insert(tk.END, s)

            # Malla
            self.calc_malla()
            malla_cumple = bool(self.malla_res and self.malla_res.get("cumple"))
            if not malla_cumple:
                alertas.append("Malla de puesta a tierra NO cumple IEEE 80 (ver pestaña Malla).")

            self.res = dict(modo=modo, cap_sub=cap_sub, v_pri=v_pri, v_sec=v_sec, zcc=zcc, scc=scc,
                            icc_pri=icc_pri, icc_bus=icc_bus, ipn_pri=ipn_pri, ipn_sec=ipn_sec,
                            cargabilidad=cargabilidad, equipos_pri=equipos_pri, prot_sec_main=prot_sec_main,
                            prot_pri_main=prot_pri_main, filas=filas, sum_w=sum_w, sum_var=sum_var,
                            sum_va=sum_va, fp_global=fp_global, reserva=reserva, alertas=alertas, bahia=b)
            self.draw_unifilar()

            todo_ok = cargabilidad <= 100 and malla_cumple and not alertas
            estado_gral = "APROBADO - CUMPLE NORMATIVA" if todo_ok else "CON OBSERVACIONES / NO CONFORMIDADES"
            self.status_label.config(text=f"Estado General: {estado_gral} | Cargabilidad: {cargabilidad:.1f}% | FP global: {fp_global:.3f}",
                                     fg="#18794e" if todo_ok else "#b42318")
            self.write_diagnostico(estado_gral, malla_cumple)

            self.notebook.select(self.tabs["Resultados y Cables"])
            messagebox.showinfo("Cálculo Exitoso", "El proyecto se calculó correctamente.\n"
                                + (f"{len(alertas)} observación(es): ver Diagnóstico Técnico." if alertas else "Sin observaciones."))

        except Exception as e:
            import traceback
            traceback.print_exc()
            messagebox.showerror("Error en Cálculo", f"Verifique los datos ingresados.\nDetalle: {e}")

    def calc_malla(self):
        self.txt_malla.delete(1.0, tk.END)
        g = self.get_val
        rg_lim = RETIE_RG.get(self.vars['rg_cat'].get(), 10.0)
        r = malla_ieee80(g('rho'), g('rho_s'), g('hs'), g('gx'), g('gy'), g('spacing'), g('h') or 0.5,
                         int(g('n_rods')), g('l_rod'), g('tf') or 0.5, g('i3i0'), g('xr'), g('sf') or 1.0,
                         g('cp') or 1.0, int(g('peso') or 70), MALLA_COND[self.vars['cond_malla'].get()],
                         UNION_TM[self.vars['union'].get()], 40.0, rg_lim)
        self.malla_res = r
        if not r.get("valido"):
            self.txt_malla.insert(tk.END, "Geometría de malla inválida.")
            return

        def ck(b):
            return "CUMPLE" if b else "NO CUMPLE"
        t = "CÁLCULO MALLA TIERRA (IEEE 80)\n" + "=" * 46 + "\n"
        t += f"Área A = {r['area']:.2f} m²   Lc = {r['lc']:.2f} m   LR = {r['lr']:.2f} m\n"
        t += f"Lt = {r['lt']:.2f} m   LM = {r['lm']:.2f} m   LS = {r['ls']:.2f} m\n"
        t += f"Conductores: {r['nx']} en X, {r['ny']} en Y   n = {r['n']:.2f}\n"
        t += f"Km = {r['km']:.4f}  Ki = {r['ki']:.3f}  Ks = {r['ks']:.4f}\n\n"
        t += f">>> RESISTENCIA (Rg): {r['rg']:.3f} Ohms (ref. RETIE {r['rg_lim']:g} Ω: {ck(r['ok_rg'])})\n\n"
        t += f"Df = {r['df']:.3f}  IG = Cp·Df·Sf·3I0 = {r['ig']/1000:.3f} kA\n"
        t += f"GPR = IG·Rg = {r['gpr']:.1f} V\n"
        t += f"Cs = {r['cs']:.3f}   K = {r['k_refl']:.3f}\n"
        t += f"E toque tolerable = {r['e_touch']:.1f} V\n"
        t += f"E paso tolerable  = {r['e_step']:.1f} V\n"
        t += f"Em (malla)  = {r['em']:.1f} V  → {ck(r['ok_touch'])}\n"
        t += f"Es (paso)   = {r['es']:.1f} V  → {ck(r['ok_step'])}\n"
        t += f"A mín conductor = {r['a_min']:.2f} mm² ; diseño {r['area_cond']:.2f} mm² → {ck(r['ok_cond'])}\n"
        if r['gpr_menor_touch']:
            t += "GPR < E toque: diseño seguro sin análisis adicional.\n"
        t += "\nESTADO: " + ("CUMPLE IEEE 80 (toque, paso y conductor).\n" if r['cumple'] else "NO CUMPLE IEEE 80 - rediseñar.\n")
        self.txt_malla.insert(tk.END, t)
        self.malla_df = pd.DataFrame([(k, v) for k, v in r.items()], columns=["Parámetro", "Valor"])

        gx, gy = self.get_val('gx'), self.get_val('gy')
        self.offset_x = 350
        self.offset_y = 250
        self.scale_3d = min(500 / (gx + gy + 5), 400 / (gx + gy + 5)) * 14
        self.redraw_3d()

    def write_diagnostico(self, estado_gral, malla_cumple):
        r = self.res
        T = self.txt_diag
        T.delete(1.0, tk.END)

        def line(ok, txt):
            T.insert(tk.END, "[✓] " if ok else "[X] ", "ok" if ok else "x")
            T.insert(tk.END, txt + "\n")

        T.insert(tk.END, "CERTIFICADO DE DIAGNÓSTICO TÉCNICO DE INGENIERÍA\n" + "=" * 78 + "\n\n", "h")
        T.insert(tk.END, "RESULTADOS DEL ANÁLISIS ENERGÉTICO:\n", "h")
        T.insert(tk.END, f" - Potencia Activa Total:   {r['sum_w']:.2f} kW\n")
        T.insert(tk.END, f" - Potencia Reactiva Total: {r['sum_var']:.2f} kVAR\n")
        T.insert(tk.END, f" - Potencia Aparente Total: {r['sum_va']:.2f} kVA (suma vectorial)\n")
        T.insert(tk.END, f" - Factor de potencia:      {r['fp_global']:.4f}\n")
        T.insert(tk.END, f" - Cargabilidad Global:     {r['cargabilidad']:.2f} %  | Reserva {r['reserva']:.2f} kVA\n\n")

        T.insert(tk.END, "EVALUACIÓN NORMATIVA:\n", "h")
        line(r['cargabilidad'] <= 100, f"Cargabilidad trafo principal {r['cargabilidad']:.1f}% ≤ 100%.")
        q_ok = r['sum_var'] <= 0.5 * r['sum_w']
        line(q_ok, f"Reactiva Q = {r['sum_var']:.1f} kVAR {'≤' if q_ok else '>'} 50% de P (umbral de cobro CREG 015-2018).")
        if r['fp_global'] < 0.95:
            qc = r['sum_w'] * (math.tan(math.acos(r['fp_global'])) - math.tan(math.acos(0.95)))
            T.insert(tk.END, f"     Compensación para FP 0.95: Qc = P(tanφ1 - tanφ2) = {qc:.1f} kVAR\n")
        dv_ok = all(f['sel']['cumple_dv'] for f in r['filas'])
        line(dv_ok, f"Regulación BT ≤ {self.get_val('dv_max'):g}% en todas las acometidas (NTC 2050 215-2).")
        line(True, "Conductores BT por ampacidad NEC 310.16 (75 °C terminales, 125% carga continua, Ft/Fa).")
        icu_ok = all(f['icu'] != ">200 kA" for f in r['filas'])
        line(icu_ok, "Capacidad de interrupción Icu ≥ Icc (IEEE 141) en cada tablero.")
        if r['modo'] == "MT":
            line(True, "Fusibles trafos ≤150 kVA según RA8-006; >150 kVA limitador (1.25–3.0·Ipn, NEC 450.3(A)).")
            line(True, "Trafos monousuario >15 kVA: medida indirecta en AT (RA8-028 6.1.c, CREG 038 art. 19).")
            grandes = [f"E{f['idx']}" for f in r['filas'] if f['kva'] > 150]
            if grandes:
                T.insert(tk.END, f"     {', '.join(grandes)}: >150 kVA → subestación no aérea (RA8-006), medida RA8-014.\n")
        else:
            line(r['cap_sub'] <= 150 or abs(r['v_pri'] - 13.2) >= 0.05,
                 f"Trafo {r['cap_sub']:g} kVA {'≤' if r['cap_sub'] <= 150 else '>'} 150 kVA: "
                 f"{'instalable en poste' if r['cap_sub'] <= 150 else 'requiere subestación no aérea'} (RA8-006).")
            T.insert(tk.END, "     Medida de usuarios en BT: umbral directa/semidirecta pendiente de validar con RA8-030.\n")
        if r['bahia']:
            line(r['bahia']['ith_ok'], f"Icc 44 kV = {r['icc_pri']:.2f} kA ≤ Ith 20 kA / 1 s (NC-RA8-060 Tabla 1).")
            line(True, "Bahía 44 kV: seccionador 52 kV 1250 A 20 kA, interruptor SF6, DPS 60 kV, TC/TP (NC-RA8-060).")
        m = self.malla_res or {}
        if m.get("valido"):
            line(m['ok_touch'], f"Tensión de toque Em = {m['em']:.1f} V ≤ {m['e_touch']:.1f} V (IEEE 80).")
            line(m['ok_step'], f"Tensión de paso Es = {m['es']:.1f} V ≤ {m['e_step']:.1f} V (IEEE 80).")
            line(m['ok_cond'], f"Conductor malla {m['area_cond']:.2f} mm² ≥ {m['a_min']:.2f} mm² (IEEE 80 ec. 37).")
            line(m['ok_rg'], f"Rg = {m['rg']:.3f} Ω ≤ {m['rg_lim']:g} Ω (referencia RETIE Art. 15).")

        if r['alertas']:
            T.insert(tk.END, "\nOBSERVACIONES:\n", "h")
            for a in r['alertas']:
                T.insert(tk.END, f" • {a}\n", "x")

        T.insert(tk.END, f"\nDICTAMEN FINAL: {estado_gral}\n\n", "h")

        T.insert(tk.END, "MEMORIA DE CÁLCULO (paso a paso)\n", "h")
        T.insert(tk.END, f"1) Ipn pri = S/(√3·V) = {r['cap_sub']:g}/(1.732·{r['v_pri']:g}) = {r['ipn_pri']:.2f} A ; "
                         f"Ipn sec = {r['ipn_sec']:.2f} A\n")
        zu = SB_MVA / r['scc'] if r['scc'] > 0 else 0
        zt = r['zcc'] / 100 * SB_MVA / (r['cap_sub'] / 1000)
        T.insert(tk.END, f"2) Zred = 100/{r['scc']:g} = {zu:.4f} pu ; Ztrafo = {r['zcc']/100:.4f}·100/{r['cap_sub']/1000:g} = {zt:.4f} pu\n"
                         f"   Icc barraje = Ib/(Zred+Zt) = {SB_MVA/(SQ3*r['v_sec']):.3f}/{zu+zt:.4f} = {r['icc_bus']:.2f} kA\n")
        T.insert(tk.END, "3) Por empresa: I = S/(√3·V) ; Id = 1.25·I ; conductor n·A75 ≥ Id ; ΔV% = √3·I·Z·L/V·100\n")
        for f in r['filas']:
            s = f['sel']
            T.insert(tk.END, f"   E{f['idx']}: I={f['i_sec']:.1f} A Id={s['i_diseno']:.1f} A → {s['n']}x{s['calibre']} "
                             f"({s['ampacidad']:.0f} A) | Int. {s['breaker']} A | ΔV={s['dv']:.2f}% | "
                             f"Icc trafo={f['icc_sec']:.2f} kA, tablero={f['icc_tab']:.2f} kA\n")

        T.insert(tk.END, "\nTABLA EPM RA8-006 - BARRAS Y FUSIBLES\n", "h")
        T.insert(tk.END, "--------------------------------------\n")
        T.insert(tk.END, self.resumen_norma("RA8-006"))

        # Imagen opcional de tabla (si existe junto al programa)
        img_path = os.path.join(BASE_DIR, "image_8a0cb6.png")
        if HAS_PIL and os.path.exists(img_path):
            try:
                img = Image.open(img_path)
                img.thumbnail((700, 700))
                self.diag_img = ImageTk.PhotoImage(img)
                T.image_create(tk.END, image=self.diag_img)
            except Exception as ex:
                print("No se pudo cargar image_8a0cb6.png:", ex)

    def export_excel(self):
        if self.results_df is not None:
            path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Cuadro_Cargas_EPM.xlsx",
                                                filetypes=[("Excel", "*.xlsx")])
            if not path:
                return
            try:
                with pd.ExcelWriter(path) as xw:
                    self.results_df.to_excel(xw, sheet_name="Resultados", index=False)
                    if self.malla_df is not None:
                        self.malla_df.to_excel(xw, sheet_name="Malla IEEE80", index=False)
                    pd.DataFrame({"Subestación": self.txt_sub.get(1.0, tk.END).splitlines()}).to_excel(
                        xw, sheet_name="Subestación", index=False)
                    pd.DataFrame({"Diagnóstico": self.txt_diag.get(1.0, tk.END).splitlines()}).to_excel(
                        xw, sheet_name="Diagnóstico", index=False)
                messagebox.showinfo("Exportado", f"Archivo guardado en:\n{path}")
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo exportar: {e}")
        else:
            messagebox.showwarning("Aviso", "Primero debe calcular el proyecto.")


def kva_to_i(kva, v_kv):
    return kva / (SQ3 * v_kv) if v_kv > 0 else 0.0


if __name__ == "__main__":
    app = ElectricalSimulator()
    app.mainloop()
