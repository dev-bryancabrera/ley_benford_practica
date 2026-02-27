"""
=============================================================================
ANÁLISIS DE LA LEY DE BENFORD — Script completo
=============================================================================
Funcionalidades:
  - Análisis de datos financieros simulados (distribución log-normal)
  - Modo de datos alterados para simular fraude (--modo fraude)
  - Exportación de gráficos como PNG
  - Exportación de resultados a Excel (.xlsx) con gráficos incrustados
  - Exportación de datos brutos a CSV

Uso:
  python benford_analysis_v2.py                  # Datos normales
  python benford_analysis_v2.py --modo fraude    # Datos alterados/fraudulentos
=============================================================================
"""

import argparse
import json
import os
import io

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    GradientFill,
    PatternFill,
    Side,
    numbers,
)
from openpyxl.utils import get_column_letter

# ── Paleta de colores ──────────────────────────────────────────────────────────
COLOR_AZUL = "#2563EB"
COLOR_ROJO = "#DC2626"
COLOR_VERDE = "#16A34A"
COLOR_NARANJA = "#F59E0B"
COLOR_GRIS = "#6B7280"

# Equivalentes openpyxl (sin '#')
OPX_AZUL_OSC = "1E3A8A"
OPX_AZUL = "2563EB"
OPX_AZUL_CLARO = "DBEAFE"
OPX_ROJO = "DC2626"
OPX_ROJO_CLARO = "FEE2E2"
OPX_VERDE = "15803D"
OPX_VERDE_CLARO = "DCFCE7"
OPX_GRIS_OSC = "374151"
OPX_GRIS_CLARO = "F3F4F6"
OPX_BLANCO = "FFFFFF"
OPX_NARANJA = "F59E0B"


# =============================================================================
# 1. GENERACIÓN DE DATOS
# =============================================================================


def generar_datos_normales(semilla: int = 42) -> np.ndarray:
    """
    Simulamos 1,000 registros financieros con distribución log-normal.
    Combina cuatro categorías de datos: ingresos, gastos, transacciones, activos.
    """
    np.random.seed(semilla)
    ingresos = np.random.lognormal(mean=10, sigma=2.5, size=300)  # ventas
    gastos = np.random.lognormal(mean=9, sigma=2.0, size=250)  # gastos operativos
    transacciones = np.random.lognormal(
        mean=7, sigma=1.8, size=300
    )  # pagos individuales
    activos = np.random.lognormal(mean=12, sigma=3.0, size=150)  # valoración de activos
    return np.concatenate([ingresos, gastos, transacciones, activos])


def generar_datos_alterados(semilla: int = 42) -> np.ndarray:
    """
    Simulamos datos financieros CON manipulación deliberada, similar a un fraude contable.
    Técnicas de alteración aplicadas:
      1. Redondeo masivo a cifras 'convenientes' (e.g., 5000, 9800, 7500)
      2. Concentración artificial en dígitos 5, 6 y 7 (dígitos 'medios' que la mente elige al inventar)
      3. Escasez del dígito 1 (el más natural pero que parece 'demasiado bajo')
      4. Exceso de valores que empiezan por 9 (inflación de cifras hacia umbrales altos)
    El resultado genera desviaciones visibles respecto a Benford.
    """
    np.random.seed(semilla)

    # Base log-normal legítima
    base = np.random.lognormal(mean=9, sigma=1.5, size=400)

    # Bloque 1: números inventados con sesgo humano hacia dígitos 5-7
    # Las personas tienden a elegir números que 'no parecen sospechosos'
    inventados_5 = np.random.uniform(50_000, 59_999, size=100)
    inventados_6 = np.random.uniform(60_000, 69_999, size=90)
    inventados_7 = np.random.uniform(70_000, 79_999, size=80)

    # Bloque 2: valores redondeados para ocultar trazabilidad
    redondeados = np.round(np.random.uniform(10_000, 90_000, size=100) / 1000) * 1000

    # Bloque 3: inflación de cifras hacia el 9 (inflar activos / subdeclarar pasivos)
    inflados_9 = np.random.uniform(90_000, 99_999, size=80)

    # Bloque 4: escasez de 1 — pocas transacciones pequeñas (para reducir la huella del dígito 1)
    escasos_1 = np.random.lognormal(
        mean=4, sigma=0.3, size=50
    )  # valores < 1000 solo 50 obs.

    # Bloque 5: gastos duplicados ligeramente modificados para evadir detección
    gastos_base = np.random.lognormal(mean=8, sigma=0.8, size=100)
    duplicados = gastos_base * np.random.uniform(
        0.97, 1.03, size=100
    )  # ±3% de variación

    datos = np.concatenate(
        [
            base,
            inventados_5,
            inventados_6,
            inventados_7,
            redondeados,
            inflados_9,
            escasos_1,
            duplicados,
        ]
    )
    return datos[datos > 0]


# =============================================================================
# 2. EXTRACCIÓN Y CÁLCULO DE FRECUENCIAS
# =============================================================================


def primer_digito(x: float) -> int:
    """Extrae el primer dígito significativo de un número usando notación científica."""
    s = f"{abs(x):.10e}"
    return int(s[0])


def calcular_frecuencias(valores: np.ndarray) -> dict:
    """
    Calculamos las frecuencias observadas de primer dígito y las comparamos con Benford.
    Retorna diccionario con todos los resultados del análisis.
    """
    primeros_digitos = np.array([primer_digito(v) for v in valores])
    total = len(primeros_digitos)

    # Frecuencias observadas
    frec_obs = {d: int(np.sum(primeros_digitos == d)) for d in range(1, 10)}
    pct_obs = {d: frec_obs[d] / total * 100 for d in range(1, 10)}

    # Frecuencias esperadas según Benford: P(d) = log10(1 + 1/d)
    pct_ben = {d: np.log10(1 + 1 / d) * 100 for d in range(1, 10)}

    # Estadístico Chi-cuadrado de bondad de ajuste
    chi2 = sum(
        (frec_obs[d] - total * pct_ben[d] / 100) ** 2 / (total * pct_ben[d] / 100)
        for d in range(1, 10)
    )
    # Valor crítico al 5% con 8 grados de libertad = 15.507
    conforme = chi2 < 15.507

    return {
        "valores": valores,
        "primeros_digitos": primeros_digitos,
        "total": total,
        "frec_obs": frec_obs,
        "pct_obs": pct_obs,
        "pct_ben": pct_ben,
        "chi2": round(chi2, 4),
        "conforme": conforme,
    }


# =============================================================================
# 3. GRÁFICOS MATPLOTLIB (PNG)
# =============================================================================


def graficar_comparacion(res: dict, modo: str, carpeta: str) -> tuple[str, str]:
    """
    Genera dos figuras PNG:
      Fig 1: Barras agrupadas + curvas de línea (observado vs Benford)
      Fig 2: Desviaciones en pp + composición del dataset (pie chart)
    Retorna las rutas de los archivos guardados.
    """
    digitos = list(range(1, 10))
    obs_vals = [res["pct_obs"][d] for d in digitos]
    ben_vals = [res["pct_ben"][d] for d in digitos]

    titulo_modo = (
        "Datos con Alteración (Fraude Simulado)"
        if modo == "fraude"
        else "Datos Financieros Normales"
    )

    # ── Figura 1 ──────────────────────────────────────────────────────────────
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))
    fig.suptitle(
        f"Análisis de la Ley de Benford — {titulo_modo}",
        fontsize=14,
        fontweight="bold",
        y=1.01,
    )

    # Panel izquierdo: barras agrupadas
    ax = axes[0]
    x, w = np.arange(len(digitos)), 0.38
    bars1 = ax.bar(
        x - w / 2,
        obs_vals,
        w,
        color=COLOR_AZUL,
        alpha=0.85,
        label="Observado",
        zorder=3,
    )
    bars2 = ax.bar(
        x + w / 2,
        ben_vals,
        w,
        color=COLOR_ROJO,
        alpha=0.70,
        label="Benford Esperado",
        zorder=3,
    )
    ax.set_xticks(x)
    ax.set_xticklabels(digitos)
    ax.set_xlabel("Primer Dígito", fontsize=12)
    ax.set_ylabel("Frecuencia (%)", fontsize=12)
    ax.set_title("Frecuencias Observadas vs. Esperadas", fontsize=12)
    ax.legend(fontsize=11)
    ax.grid(axis="y", alpha=0.4, zorder=0)
    ax.set_ylim(0, max(max(obs_vals), max(ben_vals)) * 1.25)
    for bar in bars1:
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 0.3,
            f"{bar.get_height():.1f}%",
            ha="center",
            va="bottom",
            fontsize=8,
            color=COLOR_AZUL,
        )
    for bar in bars2:
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 0.3,
            f"{bar.get_height():.1f}%",
            ha="center",
            va="bottom",
            fontsize=8,
            color=COLOR_ROJO,
        )

    # Panel derecho: curvas de línea
    ax2 = axes[1]
    ax2.plot(
        digitos,
        obs_vals,
        "o-",
        color=COLOR_AZUL,
        linewidth=2.2,
        markersize=8,
        label="Observado",
    )
    ax2.plot(
        digitos,
        ben_vals,
        "s--",
        color=COLOR_ROJO,
        linewidth=2.2,
        markersize=8,
        label="Benford Esperado",
    )
    ax2.fill_between(
        digitos,
        obs_vals,
        ben_vals,
        alpha=0.15,
        color="purple",
        label="Área de desviación",
    )
    ax2.set_xlabel("Primer Dígito", fontsize=12)
    ax2.set_ylabel("Frecuencia (%)", fontsize=12)
    ax2.set_title("Curva de Distribución — Comparativa", fontsize=12)
    ax2.legend(fontsize=11)
    ax2.grid(alpha=0.4)
    ax2.set_xticks(digitos)
    ax2.set_ylim(0, max(max(obs_vals), max(ben_vals)) * 1.25)
    plt.tight_layout()

    ruta_fig1 = os.path.join(carpeta, f"benford_fig1_{modo}.png")
    plt.savefig(ruta_fig1, dpi=150, bbox_inches="tight")
    plt.close()

    # ── Figura 2 ──────────────────────────────────────────────────────────────
    fig2, axes2 = plt.subplots(1, 2, figsize=(14, 5))
    fig2.suptitle(
        f"Diagnóstico de Conformidad con Benford — {titulo_modo}",
        fontsize=13,
        fontweight="bold",
    )

    # Panel izquierdo: barras de desviación
    ax3 = axes2[0]
    diffs = [res["pct_obs"][d] - res["pct_ben"][d] for d in digitos]
    colors = [COLOR_AZUL if v >= 0 else COLOR_ROJO for v in diffs]
    ax3.bar(digitos, diffs, color=colors, alpha=0.8, zorder=3)
    ax3.axhline(0, color="black", linewidth=1.2)
    ax3.axhline(
        2, color="gray", linestyle="--", linewidth=1, alpha=0.7, label="±2 pp umbral"
    )
    ax3.axhline(-2, color="gray", linestyle="--", linewidth=1, alpha=0.7)
    # Sombrear zona de alerta si hay desviaciones > 2pp
    if any(abs(d) > 2 for d in diffs):
        ax3.axhspan(2, max(diffs) * 1.2, alpha=0.05, color=COLOR_ROJO)
        ax3.axhspan(min(diffs) * 1.2, -2, alpha=0.05, color=COLOR_ROJO)
    ax3.set_xlabel("Primer Dígito", fontsize=12)
    ax3.set_ylabel("Desviación (puntos porcentuales)", fontsize=12)
    ax3.set_title("Desviación respecto a Benford", fontsize=11)
    ax3.legend(fontsize=10)
    ax3.grid(axis="y", alpha=0.4, zorder=0)
    ax3.set_xticks(digitos)
    for i, (d, v) in enumerate(zip(digitos, diffs)):
        ax3.text(
            d,
            v + (0.2 if v >= 0 else -0.4),
            f"{v:+.2f}",
            ha="center",
            fontsize=9,
            color=colors[i],
            fontweight="bold",
        )

    # Añadir texto de diagnóstico
    estado = "✓ CONFORME" if res["conforme"] else "✗ ANOMALÍA DETECTADA"
    color_estado = COLOR_VERDE if res["conforme"] else COLOR_ROJO
    ax3.text(
        0.98,
        0.98,
        f"χ² = {res['chi2']}\n{estado}",
        transform=ax3.transAxes,
        ha="right",
        va="top",
        fontsize=11,
        fontweight="bold",
        color=color_estado,
        bbox=dict(
            boxstyle="round,pad=0.4",
            facecolor="white",
            edgecolor=color_estado,
            linewidth=1.5,
        ),
    )

    # Panel derecho: composición del dataset (pie chart)
    ax4 = axes2[1]
    # Inferir composición aproximada (por segmentos del array original)
    total = res["total"]
    aprox_ingresos = int(total * 0.30)
    aprox_gastos = int(total * 0.25)
    aprox_transacc = int(total * 0.30)
    aprox_activos = total - aprox_ingresos - aprox_gastos - aprox_transacc
    etiquetas = [
        f"Ingresos\n({aprox_ingresos})",
        f"Gastos\n({aprox_gastos})",
        f"Transacciones\n({aprox_transacc})",
        f"Activos\n({aprox_activos})",
    ]
    tamanos = [aprox_ingresos, aprox_gastos, aprox_transacc, aprox_activos]
    clrs = ["#3B82F6", "#F59E0B", "#10B981", "#8B5CF6"]
    ax4.pie(
        tamanos,
        explode=(0.04,) * 4,
        labels=etiquetas,
        colors=clrs,
        autopct="%1.1f%%",
        shadow=True,
        startangle=140,
        textprops={"fontsize": 10},
    )
    ax4.set_title(f"Composición del Dataset\n(N = {total} registros)", fontsize=12)

    plt.tight_layout()
    ruta_fig2 = os.path.join(carpeta, f"benford_fig2_{modo}.png")
    plt.savefig(ruta_fig2, dpi=150, bbox_inches="tight")
    plt.close()

    print(f"  [OK] Gráficos guardados: {ruta_fig2}")
    return ruta_fig1, ruta_fig2


# =============================================================================
# 4. EXPORTACIÓN A CSV
# =============================================================================


def exportar_csv(res: dict, modo: str, carpeta: str) -> str:
    """
    Exporta dos archivos CSV:
      1. datos_brutos_<modo>.csv  — todos los valores simulados con su primer dígito
      2. resumen_benford_<modo>.csv — tabla comparativa por dígito
    """
    # CSV 1: datos brutos
    df_bruto = pd.DataFrame(
        {
            "valor": np.round(res["valores"], 4),
            "primer_digito": res["primeros_digitos"],
        }
    )
    df_bruto["categoria"] = pd.cut(
        np.arange(len(df_bruto)),
        bins=[
            0,
            len(df_bruto) * 0.30,
            len(df_bruto) * 0.55,
            len(df_bruto) * 0.85,
            len(df_bruto),
        ],
        labels=["Ingresos", "Gastos", "Transacciones", "Activos"],
        include_lowest=True,
    )
    ruta_bruto = os.path.join(carpeta, f"datos_brutos_{modo}.csv")
    df_bruto.to_csv(ruta_bruto, index=False, encoding="utf-8-sig")

    # CSV 2: tabla resumen Benford
    digitos = list(range(1, 10))
    df_res = pd.DataFrame(
        {
            "digito": digitos,
            "frecuencia_abs": [res["frec_obs"][d] for d in digitos],
            "pct_observado": [round(res["pct_obs"][d], 2) for d in digitos],
            "pct_benford": [round(res["pct_ben"][d], 2) for d in digitos],
            "desviacion_pp": [
                round(res["pct_obs"][d] - res["pct_ben"][d], 2) for d in digitos
            ],
            "conformidad": [
                "Excelente"
                if abs(res["pct_obs"][d] - res["pct_ben"][d]) < 1
                else (
                    "Buena"
                    if abs(res["pct_obs"][d] - res["pct_ben"][d]) < 2
                    else "REVISAR"
                )
                for d in digitos
            ],
        }
    )
    ruta_res = os.path.join(carpeta, f"resumen_benford_{modo}.csv")
    df_res.to_csv(ruta_res, index=False, encoding="utf-8-sig")

    print(f"  [OK] CSV guardados: {ruta_bruto} | {ruta_res}")
    return ruta_bruto, ruta_res


# =============================================================================
# 5. EXPORTACIÓN A EXCEL (.xlsx) CON GRÁFICOS
# =============================================================================


def _estilo_encabezado(
    celda,
    bg: str = OPX_AZUL_OSC,
    fg: str = OPX_BLANCO,
    negrita: bool = True,
    tam: int = 11,
    centrado: bool = True,
):
    """Aplica estilo de encabezado a una celda openpyxl."""
    celda.font = Font(name="Arial", bold=negrita, size=tam, color=fg)
    celda.fill = PatternFill("solid", fgColor=bg)
    celda.alignment = Alignment(
        horizontal="center" if centrado else "left", vertical="center", wrap_text=True
    )


def _borde_fino():
    lado = Side(style="thin", color="CCCCCC")
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def _borde_medio():
    lado = Side(style="medium", color=OPX_AZUL_OSC)
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def exportar_excel(
    res: dict, modo: str, carpeta: str, ruta_fig1: str, ruta_fig2: str
) -> str:
    """
    Genera un archivo Excel con cuatro hojas:
      1. Resumen      — tabla comparativa con formato profesional y KPIs
      2. Datos Brutos — todos los valores con su primer dígito
      3. Gráficos     — imágenes PNG incrustadas (Fig 1 y Fig 2)
      4. Metodología  — descripción del análisis y la ley de Benford
    """
    ruta_xlsx = os.path.join(carpeta, f"analisis_benford_{modo}.xlsx")
    wb = Workbook()
    digitos = list(range(1, 10))

    # ── HOJA 1: RESUMEN ────────────────────────────────────────────────────────
    ws_res = wb.active
    ws_res.title = "Resumen"
    ws_res.sheet_view.showGridLines = False
    ws_res.column_dimensions["A"].width = 14
    ws_res.column_dimensions["B"].width = 16
    ws_res.column_dimensions["C"].width = 18
    ws_res.column_dimensions["D"].width = 18
    ws_res.column_dimensions["E"].width = 18
    ws_res.column_dimensions["F"].width = 16
    ws_res.column_dimensions["G"].width = 22

    # Título
    titulo = "Análisis Ley de Benford — " + (
        "Datos con Alteración (Fraude Simulado)"
        if modo == "fraude"
        else "Datos Financieros Normales"
    )
    ws_res.merge_cells("A1:G1")
    c = ws_res["A1"]
    c.value = titulo
    c.font = Font(name="Arial", bold=True, size=14, color=OPX_BLANCO)
    c.fill = PatternFill("solid", fgColor=OPX_AZUL_OSC)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_res.row_dimensions[1].height = 30

    # KPIs en fila 3
    ws_res.merge_cells("A3:B3")
    ws_res.merge_cells("C3:D3")
    ws_res.merge_cells("E3:F3")
    estado_texto = "CONFORME ✓" if res["conforme"] else "ANOMALÍA ✗"
    estado_color = OPX_VERDE_CLARO if res["conforme"] else OPX_ROJO_CLARO
    estado_fuente = OPX_VERDE if res["conforme"] else OPX_ROJO

    kpis = [
        ("A3", f"N = {res['total']:,}", "Total Registros", OPX_AZUL_CLARO, OPX_AZUL),
        (
            "C3",
            f"χ² = {res['chi2']}",
            "Estadístico Chi²  (umbral 15.507)",
            OPX_AZUL_CLARO,
            OPX_AZUL,
        ),
        ("E3", estado_texto, "Diagnóstico Benford", estado_color, estado_fuente),
    ]
    for celda_id, valor, subtitulo, bg, fg in kpis:
        c = ws_res[celda_id]
        c.value = valor
        c.font = Font(name="Arial", bold=True, size=13, color=fg)
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws_res.row_dimensions[3].height = 24
        # Subtítulo en fila 4
        fila4_id = celda_id[0] + "4"
        c4 = ws_res[fila4_id]
        c4.value = subtitulo
        c4.font = Font(name="Arial", size=9, italic=True, color=OPX_GRIS_OSC)
        c4.fill = PatternFill("solid", fgColor=bg)
        c4.alignment = Alignment(horizontal="center", vertical="center")

    ws_res.row_dimensions[4].height = 16

    # Encabezados de tabla (fila 6)
    encabezados = [
        "Dígito",
        "Frecuencia",
        "Observado (%)",
        "Benford (%)",
        "Desviación (pp)",
        "Conformidad",
        "Interpretación",
    ]
    for col, enc in enumerate(encabezados, start=1):
        c = ws_res.cell(row=6, column=col, value=enc)
        _estilo_encabezado(c)
        c.border = _borde_medio()
    ws_res.row_dimensions[6].height = 22

    # Filas de datos (filas 7-15)
    interpretaciones = {
        1: "Dígito más frecuente — base de la ley",
        2: "Segunda frecuencia más alta",
        3: "Frecuencia moderada-alta",
        4: "Frecuencia moderada",
        5: "Punto de inflexión",
        6: "Frecuencia moderada-baja",
        7: "Frecuencia baja",
        8: "Frecuencia muy baja",
        9: "Dígito menos frecuente",
    }
    for i, d in enumerate(digitos):
        fila = 7 + i
        obs = res["pct_obs"][d]
        ben = res["pct_ben"][d]
        diff = obs - ben
        conf = (
            "Excelente"
            if abs(diff) < 1
            else ("Buena" if abs(diff) < 2 else "⚠ REVISAR")
        )

        # Color de fila alternado
        bg_fila = OPX_AZUL_CLARO if i % 2 == 0 else OPX_BLANCO

        datos_fila = [d, res["frec_obs"][d], obs, ben, diff, conf, interpretaciones[d]]
        for col, val in enumerate(datos_fila, start=1):
            c = ws_res.cell(row=fila, column=col, value=val)
            c.font = Font(name="Arial", size=10)
            c.fill = PatternFill("solid", fgColor=bg_fila)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = _borde_fino()

            # Formato de porcentaje en columnas C, D, E
            if col in (3, 4):
                c.number_format = '0.00"%"'
            elif col == 5:
                # Color condicional manual para desviación
                if abs(val) < 1:
                    c.font = Font(name="Arial", size=10, color=OPX_VERDE, bold=True)
                elif abs(val) < 2:
                    c.font = Font(name="Arial", size=10, color=OPX_NARANJA, bold=True)
                else:
                    c.font = Font(name="Arial", size=10, color=OPX_ROJO, bold=True)
                c.number_format = "+0.00;-0.00;0.00"
            elif col == 6:
                if "REVISAR" in str(val):
                    c.font = Font(name="Arial", size=10, bold=True, color=OPX_ROJO)
                    c.fill = PatternFill("solid", fgColor=OPX_ROJO_CLARO)
                elif val == "Excelente":
                    c.font = Font(name="Arial", size=10, color=OPX_VERDE)
            elif col == 7:
                c.alignment = Alignment(horizontal="left", vertical="center")

        ws_res.row_dimensions[fila].height = 18

    # Fila de totales / nota chi2
    fila_nota = 17
    ws_res.merge_cells(f"A{fila_nota}:G{fila_nota}")
    umbral_color = OPX_VERDE_CLARO if res["conforme"] else OPX_ROJO_CLARO
    nota_texto = f"χ² calculado = {res['chi2']} | Umbral α=5%, gl=8: 15.507 | " + (
        "No se rechaza H₀: los datos son conformes con Benford."
        if res["conforme"]
        else "SE RECHAZA H₀: desviación significativa — posible manipulación de datos."
    )
    c = ws_res[f"A{fila_nota}"]
    c.value = nota_texto
    c.font = Font(
        name="Arial",
        size=10,
        italic=True,
        bold=True,
        color=OPX_VERDE if res["conforme"] else OPX_ROJO,
    )
    c.fill = PatternFill("solid", fgColor=umbral_color)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_res.row_dimensions[fila_nota].height = 30

    # ── HOJA 2: DATOS BRUTOS ──────────────────────────────────────────────────
    ws_datos = wb.create_sheet("Datos Brutos")
    ws_datos.sheet_view.showGridLines = False
    ws_datos.column_dimensions["A"].width = 8
    ws_datos.column_dimensions["B"].width = 18
    ws_datos.column_dimensions["C"].width = 16
    ws_datos.column_dimensions["D"].width = 16

    ws_datos.merge_cells("A1:D1")
    c = ws_datos["A1"]
    c.value = "Datos Brutos — Valores Primer Dígito"
    c.font = Font(name="Arial", bold=True, size=13, color=OPX_BLANCO)
    c.fill = PatternFill("solid", fgColor=OPX_AZUL_OSC)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_datos.row_dimensions[1].height = 26

    for col, enc in enumerate(["#", "Valor", "Primer Dígito", "Categoría"], start=1):
        c = ws_datos.cell(row=2, column=col, value=enc)
        _estilo_encabezado(c, bg=OPX_AZUL)
        c.border = _borde_fino()

    total = res["total"]
    categorias = (
        ["Ingresos"] * int(total * 0.30)
        + ["Gastos"] * int(total * 0.25)
        + ["Transacciones"] * int(total * 0.30)
        + ["Activos"]
        * (total - int(total * 0.30) - int(total * 0.25) - int(total * 0.30))
    )

    for i, (val, dig) in enumerate(zip(res["valores"], res["primeros_digitos"])):
        fila = 3 + i
        cat = categorias[i] if i < len(categorias) else "N/A"
        bg = OPX_AZUL_CLARO if i % 2 == 0 else OPX_BLANCO
        for col, dato in enumerate(
            [i + 1, round(float(val), 2), int(dig), cat], start=1
        ):
            c = ws_datos.cell(row=fila, column=col, value=dato)
            c.font = Font(name="Arial", size=9)
            c.fill = PatternFill("solid", fgColor=bg)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = _borde_fino()
            if col == 2:
                c.number_format = "#,##0.00"

    # ── HOJA 3: GRÁFICOS ──────────────────────────────────────────────────────
    ws_graf = wb.create_sheet("Gráficos")
    ws_graf.sheet_view.showGridLines = False
    ws_graf.column_dimensions["A"].width = 3

    ws_graf.merge_cells("A1:M1")
    c = ws_graf["A1"]
    c.value = "Visualizaciones — Análisis de la Ley de Benford"
    c.font = Font(name="Arial", bold=True, size=14, color=OPX_BLANCO)
    c.fill = PatternFill("solid", fgColor=OPX_AZUL_OSC)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_graf.row_dimensions[1].height = 28

    # Insertar Figura 1
    ws_graf["A3"] = "Figura 1: Frecuencias Observadas vs. Benford"
    ws_graf["A3"].font = Font(name="Arial", bold=True, size=11, color=OPX_AZUL_OSC)
    img1 = XLImage(ruta_fig1)
    img1.anchor = "A4"
    ws_graf.add_image(img1)

    # Insertar Figura 2 (debajo, aproximadamente en fila 35)
    ws_graf["A36"] = "Figura 2: Diagnóstico de Conformidad y Composición del Dataset"
    ws_graf["A36"].font = Font(name="Arial", bold=True, size=11, color=OPX_AZUL_OSC)
    img2 = XLImage(ruta_fig2)
    img2.anchor = "A37"
    ws_graf.add_image(img2)

    # ── HOJA 4: METODOLOGÍA ───────────────────────────────────────────────────
    ws_met = wb.create_sheet("Metodología")
    ws_met.sheet_view.showGridLines = False
    ws_met.column_dimensions["A"].width = 3
    ws_met.column_dimensions["B"].width = 90

    ws_met.merge_cells("A1:B1")
    c = ws_met["A1"]
    c.value = "Metodología y Marco Teórico"
    c.font = Font(name="Arial", bold=True, size=14, color=OPX_BLANCO)
    c.fill = PatternFill("solid", fgColor=OPX_AZUL_OSC)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws_met.row_dimensions[1].height = 28

    contenido = [
        ("QUÉ ES LA LEY DE BENFORD", True, OPX_AZUL_OSC),
        (
            "La Ley de Benford (1938) establece que en conjuntos de datos naturales que abarcan varios órdenes de "
            "magnitud, el primer dígito significativo d sigue la distribución: P(d) = log₁₀(1 + 1/d).",
            False,
            None,
        ),
        (
            "Esto implica que el 1 aparece como primer dígito ~30.1% de las veces, mientras que el 9 lo hace solo ~4.6%.",
            False,
            None,
        ),
        ("", False, None),
        ("CONDICIONES DE APLICABILIDAD", True, OPX_AZUL_OSC),
        (
            "• Los datos deben abarcar varios órdenes de magnitud (mínimo 2-3 décadas).",
            False,
            None,
        ),
        (
            "• Se requiere un tamaño muestral suficiente (recomendado: N ≥ 500).",
            False,
            None,
        ),
        (
            "• No aplica a datos acotados artificialmente (ej. rangos fijos, precios escalonados).",
            False,
            None,
        ),
        (
            "• La mezcla de múltiples distribuciones heterogéneas favorece la conformidad (Teorema de Hill, 1996).",
            False,
            None,
        ),
        ("", False, None),
        ("GENERACIÓN DE DATOS EN ESTE ANÁLISIS", True, OPX_AZUL_OSC),
        (
            "Modo Normal: 1,000 registros financieros simulados con distribuciones log-normales (semilla=42).",
            False,
            None,
        ),
        ("  - 300 ingresos: LogNormal(μ=10, σ=2.5)", False, None),
        ("  - 250 gastos:   LogNormal(μ=9,  σ=2.0)", False, None),
        ("  - 300 transacc: LogNormal(μ=7,  σ=1.8)", False, None),
        ("  - 150 activos:  LogNormal(μ=12, σ=3.0)", False, None),
        ("", False, None),
        (
            "Modo Fraude: datos alterados deliberadamente para simular manipulación contable:",
            False,
            None,
        ),
        (
            "  - Concentración artificial en dígitos 5, 6, 7 (sesgo cognitivo al inventar números).",
            False,
            None,
        ),
        ("  - Valores redondeados masivamente (ocultar trazabilidad).", False, None),
        ("  - Exceso de cifras que inician con 9 (inflación de activos).", False, None),
        (
            "  - Escasez del dígito 1 (supresión de transacciones pequeñas).",
            False,
            None,
        ),
        ("  - Duplicados con variación mínima (±3%).", False, None),
        ("", False, None),
        ("PRUEBA ESTADÍSTICA", True, OPX_AZUL_OSC),
        ("Se utiliza el estadístico Chi-cuadrado de bondad de ajuste:", False, None),
        ("  χ² = Σ (Oᵢ - Eᵢ)² / Eᵢ   con 8 grados de libertad", False, None),
        ("  Valor crítico α=5%: 15.507 | α=1%: 20.090", False, None),
        (
            "  Si χ² < 15.507 → No se rechaza H₀ → Datos conformes con Benford",
            False,
            None,
        ),
        (
            "  Si χ² ≥ 15.507 → Se rechaza H₀ → Posible anomalía o manipulación",
            False,
            None,
        ),
        ("", False, None),
        ("LIMITACIONES", True, OPX_AZUL_OSC),
        ("• La conformidad con Benford NO descarta fraude por sí sola.", False, None),
        (
            "• La no-conformidad NO confirma fraude — puede haber causas legítimas.",
            False,
            None,
        ),
        (
            "• El análisis de Benford es un filtro de primera línea, no una conclusión forense.",
            False,
            None,
        ),
        ("", False, None),
        ("REFERENCIAS", True, OPX_AZUL_OSC),
        (
            "Benford, F. (1938). The law of anomalous numbers. Proc. American Philosophical Society, 78(4).",
            False,
            None,
        ),
        (
            "Hill, T. P. (1996). The first digit phenomenon. American Scientist, 86, 358-363.",
            False,
            None,
        ),
        (
            "Nigrini, M. J. (2012). Benford's Law: Applications for forensic accounting, auditing, and fraud detection.",
            False,
            None,
        ),
    ]

    for fila_idx, (texto, es_titulo, color_titulo) in enumerate(contenido, start=3):
        c = ws_met.cell(row=fila_idx, column=2, value=texto)
        if es_titulo:
            c.font = Font(name="Arial", bold=True, size=11, color=color_titulo)
            c.fill = PatternFill("solid", fgColor=OPX_AZUL_CLARO)
            ws_met.row_dimensions[fila_idx].height = 20
        else:
            c.font = Font(name="Arial", size=10)
            ws_met.row_dimensions[fila_idx].height = 16
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    wb.save(ruta_xlsx)
    print(f"  [OK] Excel guardado: {ruta_xlsx}")
    return ruta_xlsx


# =============================================================================
# 6. IMPRESIÓN DE RESULTADOS EN CONSOLA
# =============================================================================


def imprimir_resultados(res: dict, modo: str):
    """Imprime tabla de resultados y diagnóstico en la consola."""
    print()
    print("=" * 65)
    print(
        f"  ANÁLISIS LEY DE BENFORD — {'FRAUDE SIMULADO' if modo == 'fraude' else 'DATOS NORMALES'}"
    )
    print("=" * 65)
    print(
        f"  {'Dígito':^7} {'Frecuencia':^11} {'Observado %':^13} {'Benford %':^12} {'Desv. pp':^11} {'Estado':^10}"
    )
    print("-" * 65)
    for d in range(1, 10):
        obs = res["pct_obs"][d]
        ben = res["pct_ben"][d]
        diff = obs - ben
        estado = "OK" if abs(diff) < 1 else ("~OK" if abs(diff) < 2 else "ALERTA")
        print(
            f"  {d:^7} {res['frec_obs'][d]:^11} {obs:^13.2f} {ben:^12.2f} {diff:^+11.2f} {estado:^10}"
        )
    print("=" * 65)
    print(f"  Total registros : {res['total']:,}")
    print(f"  Chi-cuadrado    : {res['chi2']}  (umbral 5%: 15.507)")
    conclusion = (
        "NO se rechaza H₀ — Datos CONFORMES con Benford"
        if res["conforme"]
        else "SE RECHAZA H₀ — ANOMALÍA DETECTADA (posible manipulación)"
    )
    print(f"  Conclusión      : {conclusion}")
    print("=" * 65)


# =============================================================================
# 7. FUNCIÓN PRINCIPAL
# =============================================================================


def main():
    parser = argparse.ArgumentParser(
        description="Análisis de la Ley de Benford con exportación a PNG, Excel y CSV."
    )
    parser.add_argument(
        "--modo",
        choices=["normal", "fraude", "ambos"],
        default="ambos",
        help="Tipo de datos a analizar: normal, fraude, o ambos (por defecto: ambos)",
    )
    parser.add_argument(
        "--salida",
        default="resultados_benford",
        help="Carpeta de salida para los archivos (por defecto: resultados_benford)",
    )
    args = parser.parse_args()

    # Crear carpeta de salida
    os.makedirs(args.salida, exist_ok=True)
    print(f"\n[INFO] Carpeta de salida: {args.salida}/")

    modos = ["normal", "fraude"] if args.modo == "ambos" else [args.modo]

    for modo in modos:
        print(f"\n{'─' * 50}")
        print(f"  Procesando modo: {modo.upper()}")
        print(f"{'─' * 50}")

        # 1. Generar datos
        print("  [1/4] Generando datos...")
        if modo == "fraude":
            valores = generar_datos_alterados()
        else:
            valores = generar_datos_normales()

        # 2. Calcular frecuencias
        print("  [2/4] Calculando frecuencias...")
        res = calcular_frecuencias(valores)
        imprimir_resultados(res, modo)

        # 3. Gráficos PNG
        print("  [3/4] Generando gráficos PNG...")
        ruta_fig1, ruta_fig2 = graficar_comparacion(res, modo, args.salida)

        # 4. CSV
        print("  [4/4] Exportando CSV y Excel...")
        exportar_csv(res, modo, args.salida)
        exportar_excel(res, modo, args.salida, ruta_fig1, ruta_fig2)

    print(f"\n{'=' * 50}")
    print(f"  [COMPLETADO] Todos los archivos en: {args.salida}/")
    print(f"{'=' * 50}\n")


if __name__ == "__main__":
    main()
