"""Gráficas compactas de consumo para las cartas de regularización."""

from __future__ import annotations

import math
from dataclasses import dataclass
from pathlib import Path
from collections.abc import Iterable, Sequence


FIVE_BAND_LABELS = ("Muy bajo", "Bajo", "Medio", "Alto", "Muy alto")
_NICE_FACTORS = (1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10)

_PRIMARY = "#2E6F95"
_SOFT = "#DDE8F3"
_HISTORY = "#A9C9DB"
_TITLE = "#183B56"
_MUTED = "#52606D"
_FAINT = "#7B8794"
_GRID = "#EEF2F5"
_AVERAGE = "#C0392B"


def consumption_band(consumption: float, *, step: float = 10, maximum: float | None = None) -> tuple[tuple[float, float], int]:
    """Devuelve la franja [n·step, (n+1)·step) que contiene el consumo."""
    if step <= 0:
        raise ValueError("step debe ser positivo")
    value = max(float(consumption or 0), 0.0)
    index = int(math.floor(value / step))
    upper = (index + 1) * step
    if maximum is not None and upper > maximum:
        upper = float(maximum)
    return (float(index * step), float(upper)), index


def consumption_bands(consumptions: Iterable[float], *, step: float = 10) -> tuple[tuple[float, float], ...]:
    """Devuelve cinco franjas de ancho ``step``; la última queda abierta."""
    if step <= 0:
        raise ValueError("step debe ser positivo")
    return tuple(
        (float(index * step), float((index + 1) * step))
        for index in range(4)
    ) + ((float(4 * step), float("inf")),)


def _nice_ceil(value: float) -> float:
    """Redondea hacia arriba a 1; 1,5; 2; 2,5; 3; 4; 5; 6 u 8 × 10ⁿ."""
    if value <= 0:
        return 1.0
    magnitude = 10 ** math.floor(math.log10(value))
    for factor in _NICE_FACTORS:
        if factor * magnitude >= value - 1e-9:
            return float(factor * magnitude)
    return float(10 * magnitude)


def adaptive_step(consumptions: Iterable[float]) -> float:
    """Ancho de franja para que los vecinos se repartan en las cinco franjas.

    Con un ancho fijo, comunidades de consumo alto acababan con casi todas las
    viviendas en «Muy alto». Se usa el percentil 95 para que un contador
    anómalo no aplaste el resto de la escala.
    """
    values = sorted(
        float(value) for value in consumptions
        if value is not None and math.isfinite(float(value)) and float(value) >= 0
    )
    if not values or values[-1] <= 0:
        return 10.0
    p95 = values[min(len(values) - 1, int(round(0.95 * (len(values) - 1))))]
    return _nice_ceil(max(p95, values[-1] * 0.5) / 5)


def _fmt(value: float) -> str:
    if abs(value) >= 100:
        return f"{value:,.0f}".replace(",", ".")
    text = f"{value:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return text[:-2] if text.endswith(",0") else text


def _fmt_edge(value: float) -> str:
    return _fmt(value) if value % 1 else f"{int(value):,}".replace(",", ".")


BAND_LABELS = ("Bajo", "Medio", "Alto")
BAND_COLORS = ("#A3B9D2", "#698CB5", "#003C81")


@dataclass(frozen=True)
class HouseholdBands:
    limits: tuple[float, float]
    counts: tuple[int, int, int]
    owner: float | None
    owner_index: int | None
    average: float | None

    def owner_label(self, unit: str) -> str:
        if self.owner is None:
            return "Sin lectura propia"
        if self.owner_index is None:
            return f"Su consumo: {_fmt(self.owner)} {unit} · Sin referencia comunitaria"
        return f"Su vivienda: {BAND_LABELS[self.owner_index]} ({_fmt(self.owner)} {unit})"

    def legend_rows(self, unit: str) -> list[tuple[str, str, str]]:
        total = sum(self.counts)
        if not total:
            return []
        low, high = (f"{v:.12g}".replace(".", ",") for v in self.limits)
        ranges = (f"< {low}", f"{low} a < {high}", f"≥ {high}")
        return [(label, f"{_fmt(100 * count / total)} %", f"{interval} {unit}")
                for label, count, interval in zip(BAND_LABELS, self.counts, ranges)]

    def legend(self, unit: str) -> str:
        return "   ·   ".join(f"{name}: {percentage} ({interval})"
                             for name, percentage, interval in self.legend_rows(unit)) or "Sin lecturas comparables en este periodo."


def household_bands(owner: float | None, neighbors: Sequence[float], *, step: float | None = None) -> HouseholdBands:
    """Agrupa las cinco franjas existentes en 2+1+2 sobre el mismo censo en todas las cartas."""
    values = [float(v) for v in neighbors if v is not None and math.isfinite(v) and v >= 0]
    width = adaptive_step(values) if step is None else step
    if not math.isfinite(width) or width <= 0:
        raise ValueError("step debe ser positivo y finito")
    limits = (2 * width, 3 * width)

    def band(value: float) -> int:
        return int(value >= limits[0]) + int(value >= limits[1])

    counts = [0, 0, 0]
    for value in values:
        counts[band(value)] += 1
    own = float(owner) if owner is not None and math.isfinite(owner) and owner >= 0 else None
    index = band(own) if own is not None and values else None
    return HouseholdBands(limits, tuple(counts), own, index, sum(values) / len(values) if values else None)


def render_consumption_charts(
    output_path: str | Path,
    *,
    owner_consumption: float | None,
    neighbor_consumptions: Sequence[float],
    history: Sequence[tuple[str, float]] = (),
    unit: str = "m³",
    step: float | None = None,
    title: str | None = None,
    comparison: HouseholdBands | None = None,
    current_label: str | None = None,
    panel: str = "both",
) -> Path | None:
    """Genera una imagen de dos paneles: vecinos por franjas e histórico propio.

    ``history`` contiene ejercicios anteriores; si se indica ``current_label``
    el periodo actual se añade al final, resaltado, para que la comparación
    con años anteriores sea inmediata.
    """
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        return None
    comparison = comparison or household_bands(owner_consumption, neighbor_consumptions, step=step)
    has_owner = comparison.owner is not None
    owner_value = comparison.owner if has_owner else 0.0
    average = comparison.average
    series = [(str(label), float(value)) for label, value in history
              if value is not None and math.isfinite(value) and value >= 0]
    highlight = None
    if current_label and has_owner:
        series.append((str(current_label), owner_value))
        highlight = len(series) - 1
    series = series[-5:]
    if highlight is not None:
        highlight = len(series) - 1
    if panel not in ("both", "pie", "history"):
        raise ValueError(f"Panel de consumo desconocido: {panel}")
    total = sum(comparison.counts)
    if (panel == "history" and len(series) < 2) or (panel == "pie" and not total):
        return None
    if panel == "both":
        fig, (pie_axis, history_axis) = plt.subplots(1, 2, figsize=(7.2, 1.95), dpi=180,
                                                    gridspec_kw={"width_ratios": (1.3, 1)})
    elif panel == "pie":
        fig, pie_axis = plt.subplots(figsize=(1.8, 1.8), dpi=180)
        history_axis = None
    else:
        fig, history_axis = plt.subplots(figsize=(6.1, 1.35), dpi=180)
        pie_axis = None
    fig.patch.set_facecolor("#FFFFFF")
    if title:
        fig.suptitle(title, x=0.01, ha="left", fontsize=9, color=_TITLE, fontweight="bold")
    if pie_axis is not None:
        ax = pie_axis
        if total:
            nonempty = [i for i, count in enumerate(comparison.counts) if count]
            colors = ["#E41B26" if i == comparison.owner_index else color for i, color in enumerate(BAND_COLORS)]
            wedges, _ = ax.pie(
                [comparison.counts[i] for i in nonempty], colors=[colors[i] for i in nonempty],
                explode=[0.035 if i == comparison.owner_index else 0 for i in nonempty],
                startangle=90, counterclock=False,
                wedgeprops={"edgecolor": "white", "linewidth": 1.0},
            )
            for i, wedge in zip(nonempty, wedges):
                if i == comparison.owner_index:
                    wedge.set_edgecolor("#FFFFFF")
                    wedge.set_linewidth(2.3)
            if panel == "both":
                from matplotlib.patches import Patch
                handles = [Patch(facecolor=color) for color in colors]
                labels = [label + ("  ◀ Su vivienda" if i == comparison.owner_index else "")
                          for i, label in enumerate(BAND_LABELS)]
                ax.legend(handles, labels, loc="center left", bbox_to_anchor=(0.61, 0.50),
                          frameon=False, handlelength=0.9, fontsize=8, labelspacing=0.7)
                ax.set_xlim(-1.15, 2.45)
        else:
            ax.text(0.5, 0.5, "Sin datos comparables", ha="center", va="center", transform=ax.transAxes)
        ax.set_axis_off()
        if panel == "both":
            caption = f"{total} vivienda{'s' if total != 1 else ''} con lectura"
            ax.set_title(f"Viviendas por franja de consumo\n{caption}", fontsize=8, color=_TITLE, loc="left")
    if history_axis is not None:
        ax = history_axis
        if series:
            labels = [label for label, _ in series]
            values = [value for _, value in series]
            colors = [_PRIMARY if index == highlight else _HISTORY for index in range(len(series))]
            bars = ax.bar(range(len(labels)), values, color=colors, width=0.6)
            ax.set_xticks(range(len(labels)), labels, fontsize=6.2)
            top = max(values + ([average] if average else [])) or 1
            ax.set_ylim(0, top * 1.22)
            for bar, value in zip(bars, values):
                ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + top * 0.02, _fmt(value),
                        ha="center", va="bottom", fontsize=6, color=_MUTED)
            if average is not None and highlight is not None:
                ax.axhline(average, color=_AVERAGE, linewidth=0.8, linestyle=(0, (4, 3)))
                ax.text(len(labels) - 0.5, average, " media\n comunidad", fontsize=5.5, color=_AVERAGE,
                        va="center", ha="left", clip_on=False)
        else:
            ax.text(0.5, 0.5, "Sin histórico disponible", ha="center", va="center",
                    transform=ax.transAxes, fontsize=7.5, color=_FAINT)
            ax.set_xticks([])
        ax.set_title("Su consumo por ejercicio\n ", fontsize=7.5, loc="left", color=_TITLE, pad=6,
                     fontweight="bold", linespacing=1.5)
        ax.set_ylabel(unit, fontsize=6.5, color=_MUTED)
        ax.grid(axis="y", color=_GRID, linewidth=0.7)
        ax.set_axisbelow(True)
        ax.spines[:].set_visible(False)
        ax.tick_params(axis="y", labelsize=6, colors=_FAINT)
        ax.tick_params(axis="x", length=0)
    fig.tight_layout(pad=0.05 if panel == "pie" else 0.6, w_pad=2.0)
    destination = Path(output_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(destination, facecolor=fig.get_facecolor(), bbox_inches="tight")
    plt.close(fig)
    return destination
