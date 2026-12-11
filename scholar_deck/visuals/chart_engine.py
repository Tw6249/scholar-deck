"""Publication-grade Matplotlib chart generator with ThemeTokens injection and CJK Windows font support."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from ..models import ThemeTokens, VisualAsset


def _hex(c: str) -> str:
    s = c.strip().lstrip("#")
    return f"#{s}" if len(s) == 6 else "#1020B8"


def _configure_style(theme: ThemeTokens) -> None:
    plt.rcParams.update(
        {
            "font.sans-serif": ["DengXian", "Microsoft YaHei", "Segoe UI", "DejaVu Sans"],
            "mathtext.fontset": "stix",
            "axes.unicode_minus": False,
            "figure.facecolor": "none",
            "axes.facecolor": "none",
            "axes.edgecolor": _hex(theme.muted if not theme.dark_mode else theme.border),
            "axes.linewidth": 0.9,
            "axes.labelcolor": _hex(theme.fg),
            "text.color": _hex(theme.fg),
            "xtick.color": _hex(theme.muted),
            "ytick.color": _hex(theme.muted),
            "grid.color": _hex(theme.border),
            "grid.alpha": 0.65,
            "grid.linewidth": 0.6,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "legend.frameon": False,
            "savefig.bbox": "tight",
            "savefig.pad_inches": 0.10,
        }
    )


class MatplotlibChartGenerator:
    """Port 2 implementation: data-driven scientific charts (bar, grouped_bar, line, scatter_pareto, heatmap, ablation_delta)."""

    engine_id = "matplotlib"
    capabilities = {"chart", "bar", "grouped_bar", "horizontal_bar", "line", "scatter_pareto", "heatmap", "ablation_delta"}

    def render(self, spec: dict[str, Any], theme: ThemeTokens, out_dir: Path) -> VisualAsset:
        out_dir.mkdir(parents=True, exist_ok=True)
        _configure_style(theme)

        chart_type = str(spec.get("chart_type") or "bar").lower()
        title = str(spec.get("title") or "")
        x_label = str(spec.get("x_label") or "")
        y_label = str(spec.get("y_label") or "")
        categories = [str(c) for c in (spec.get("categories") or [])]
        series = spec.get("series") or []
        highlight = set(str(h) for h in (spec.get("highlight_series") or []))
        annotations = spec.get("annotations") or []
        figsize = spec.get("figsize") or [6.8, 4.1]
        dpi = int(spec.get("dpi") or 260)

        palette = [_hex(c) for c in theme.chart_palette]
        muted_bar = "#94A3B8" if not theme.dark_mode else "#475569"
        accent_hex = _hex(theme.accent)
        primary_hex = _hex(theme.primary)

        fig, ax = plt.subplots(figsize=(float(figsize[0]), float(figsize[1])), dpi=dpi)

        if chart_type in {"bar", "grouped_bar"}:
            if not series and spec.get("values"):
                series = [{"name": y_label or "Value", "values": spec["values"]}]
            n_cat = len(categories)
            n_ser = max(1, len(series))
            x = np.arange(n_cat)
            width = min(0.68 / n_ser, 0.34) if n_ser > 1 else 0.52

            for idx, s in enumerate(series):
                sname = str(s.get("name") or f"Series {idx + 1}")
                vals = [float(v) for v in (s.get("values") or [])]
                errs = s.get("errors")
                offset = (idx - (n_ser - 1) / 2.0) * width
                if n_ser == 1:
                    bar_colors = [
                        accent_hex if (c in highlight or "ours" in c.lower()) else (primary_hex if not highlight else muted_bar)
                        for c in categories
                    ]
                else:
                    is_hi = sname in highlight or "ours" in sname.lower()
                    bar_colors = accent_hex if is_hi else (primary_hex if idx == 0 else palette[idx % len(palette)])
                bars = ax.bar(
                    x + offset,
                    vals,
                    width=width * 0.92,
                    label=sname if n_ser > 1 else None,
                    color=bar_colors,
                    yerr=errs,
                    capsize=3 if errs else 0,
                    edgecolor="none",
                    zorder=3,
                )
                for b in bars:
                    h = b.get_height()
                    ax.text(
                        b.get_x() + b.get_width() / 2.0,
                        h,
                        f"{h:.1f}" if abs(h) < 100 and h % 1 else f"{h:g}",
                        ha="center",
                        va="bottom",
                        fontsize=8.5,
                        fontweight="bold" if (n_ser > 1 and (sname in highlight or "ours" in sname.lower())) else "normal",
                        color=_hex(theme.fg),
                    )
            ax.set_xticks(x)
            ax.set_xticklabels(categories, fontsize=9.5, rotation=15 if n_cat > 6 else 0, ha="right" if n_cat > 6 else "center")
            ax.yaxis.grid(True, linestyle="--", zorder=0)
            ax.set_axisbelow(True)
            if n_ser > 1:
                ax.legend(loc="upper right", fontsize=8.5, ncol=min(3, n_ser))

        elif chart_type == "horizontal_bar":
            vals = [float(v) for v in (spec.get("values") or (series[0]["values"] if series else []))]
            y = np.arange(len(categories))
            colors = [
                accent_hex if (c in highlight or "ours" in c.lower()) else (muted_bar if highlight else primary_hex)
                for c in categories
            ]
            bars = ax.barh(y, vals, height=0.58, color=colors, zorder=3)
            ax.set_yticks(y)
            ax.set_yticklabels(categories, fontsize=9.5)
            ax.invert_yaxis()
            ax.xaxis.grid(True, linestyle="--", zorder=0)
            for b in bars:
                w = b.get_width()
                ax.text(w, b.get_y() + b.get_height() / 2.0, f"  {w:g}", va="center", ha="left", fontsize=8.8, color=_hex(theme.fg))

        elif chart_type == "ablation_delta":
            vals = [float(v) for v in (spec.get("values") or (series[0]["values"] if series else []))]
            y = np.arange(len(categories))
            colors = [_hex(theme.ok) if v >= 0 else _hex(theme.danger) for v in vals]
            bars = ax.barh(y, vals, height=0.55, color=colors, zorder=3)
            ax.axvline(0, color=_hex(theme.fg), linewidth=1.0, zorder=4)
            ax.set_yticks(y)
            ax.set_yticklabels(categories, fontsize=9.5)
            ax.invert_yaxis()
            ax.xaxis.grid(True, linestyle="--", zorder=0)
            for b in bars:
                w = b.get_width()
                ax.text(
                    w,
                    b.get_y() + b.get_height() / 2.0,
                    f" {w:+.2f}" if w >= 0 else f"{w:+.2f} ",
                    va="center",
                    ha="left" if w >= 0 else "right",
                    fontsize=8.8,
                    fontweight="bold",
                    color=_hex(theme.fg),
                )

        elif chart_type == "line":
            xs = spec.get("x") or list(range(len(categories)))
            for idx, s in enumerate(series):
                sname = str(s.get("name") or f"Series {idx + 1}")
                ys = [float(v) for v in (s.get("values") or [])]
                is_hi = sname in highlight or "ours" in sname.lower()
                col = accent_hex if is_hi else (primary_hex if idx == 0 else palette[idx % len(palette)])
                lw = 2.6 if is_hi else 1.7
                ax.plot(xs[: len(ys)], ys, label=sname, color=col, linewidth=lw, marker="o" if len(ys) <= 12 else None, markersize=5 if is_hi else 4, zorder=4 if is_hi else 3)
                std = s.get("std")
                ci_low = s.get("ci_low")
                ci_high = s.get("ci_high")
                if ci_low and ci_high and len(ci_low) == len(ys) and len(ci_high) == len(ys):
                    ax.fill_between(
                        xs[: len(ys)],
                        [float(v) for v in ci_low],
                        [float(v) for v in ci_high],
                        color=col,
                        alpha=0.14,
                        zorder=2,
                    )
                elif std and len(std) == len(ys):
                    arr_y = np.array(ys)
                    arr_s = np.array([float(v) for v in std])
                    ax.fill_between(xs[: len(ys)], arr_y - arr_s, arr_y + arr_s, color=col, alpha=0.14, zorder=2)
            if categories:
                ax.set_xticks(xs[: len(categories)])
                ax.set_xticklabels(categories, fontsize=9)
            ax.grid(True, linestyle="--", zorder=0)
            ax.legend(loc="best", fontsize=8.5)

        elif chart_type == "scatter_pareto":
            points = spec.get("points") or []
            coords_all: list[tuple[float, float]] = []
            for idx, pt in enumerate(points):
                px, py = float(pt["x"]), float(pt["y"])
                coords_all.append((px, py))
                lbl = str(pt.get("label") or f"P{idx + 1}")
                is_hi = lbl in highlight or pt.get("highlight") or "ours" in lbl.lower()
                col = accent_hex if is_hi else muted_bar
                marker = "*" if is_hi else "o"
                size = 220 if is_hi else 68
                ax.scatter([px], [py], s=size, color=col, marker=marker, edgecolors=_hex(theme.fg) if is_hi else "none", linewidths=0.8, zorder=5 if is_hi else 3)
                ax.annotate(
                    lbl,
                    (px, py),
                    xytext=(6, 5),
                    textcoords="offset points",
                    fontsize=9 if is_hi else 8.2,
                    fontweight="bold" if is_hi else "normal",
                    color=accent_hex if is_hi else _hex(theme.muted),
                )
            # Optional Pareto frontier envelope (academic trade-off visualization)
            if spec.get("show_pareto_front", True) and len(coords_all) >= 3:
                minimize_x = bool(spec.get("minimize_x", True))
                maximize_y = bool(spec.get("maximize_y", True))
                ordered = sorted(coords_all, key=lambda t: t[0] if minimize_x else -t[0])
                frontier: list[tuple[float, float]] = []
                best_y = float("-inf") if maximize_y else float("inf")
                for px, py in ordered:
                    if (maximize_y and py >= best_y) or (not maximize_y and py <= best_y):
                        frontier.append((px, py))
                        best_y = py
                if len(frontier) >= 2:
                    ax.plot(
                        [p[0] for p in frontier],
                        [p[1] for p in frontier],
                        color=primary_hex,
                        lw=1.25,
                        ls="--",
                        alpha=0.75,
                        zorder=2,
                        label="Pareto frontier",
                    )
            ax.grid(True, linestyle="--", zorder=0)

        elif chart_type == "heatmap":
            matrix = np.array(spec.get("matrix") or [[1.0]], dtype=float)
            x_labels = [str(x) for x in (spec.get("x_labels") or categories)]
            y_labels = [str(y) for y in (spec.get("y_labels") or categories)]
            cmap = "cividis" if theme.dark_mode else "Blues"
            im = ax.imshow(matrix, cmap=cmap, aspect="auto")
            ax.set_xticks(np.arange(len(x_labels)))
            ax.set_xticklabels(x_labels, fontsize=8.8, rotation=20, ha="right")
            ax.set_yticks(np.arange(len(y_labels)))
            ax.set_yticklabels(y_labels, fontsize=8.8)
            mid = float(np.nanmedian(matrix))
            for r in range(matrix.shape[0]):
                for c in range(matrix.shape[1]):
                    v = matrix[r, c]
                    ax.text(
                        c,
                        r,
                        f"{v:.2f}",
                        ha="center",
                        va="center",
                        fontsize=8.2,
                        color="#FFFFFF" if v > mid else _hex(theme.fg),
                    )
            fig.colorbar(im, ax=ax, fraction=0.045, pad=0.04)

        if title:
            ax.set_title(title, fontsize=11.5, fontweight="bold", pad=10, loc="left", color=_hex(theme.fg))
        if x_label:
            ax.set_xlabel(x_label, fontsize=9.8, labelpad=6)
        if y_label:
            ax.set_ylabel(y_label, fontsize=9.8, labelpad=6)

        for ann in annotations:
            if isinstance(ann, dict) and "x" in ann and "y" in ann and "text" in ann:
                ax.annotate(
                    str(ann["text"]),
                    xy=(float(ann["x"]), float(ann["y"])),
                    xytext=(float(ann.get("dx", 14)), float(ann.get("dy", 14))),
                    textcoords="offset points",
                    fontsize=8.5,
                    fontweight="bold",
                    color=accent_hex,
                    arrowprops={"arrowstyle": "->", "color": accent_hex, "lw": 1.2},
                )

        # Optional scientific log scales and reference threshold lines
        if spec.get("x_scale") in {"log", "symlog"}:
            ax.set_xscale(str(spec["x_scale"]))
        if spec.get("y_scale") in {"log", "symlog"}:
            ax.set_yscale(str(spec["y_scale"]))
        for hl in spec.get("hlines") or []:
            if isinstance(hl, dict) and "y" in hl:
                ax.axhline(float(hl["y"]), color=_hex(str(hl.get("color") or theme.fg)), lw=1.2, ls="--", alpha=0.8)
        for vl in spec.get("vlines") or []:
            if isinstance(vl, dict) and "x" in vl:
                ax.axvline(float(vl["x"]), color=_hex(str(vl.get("color") or theme.fg)), lw=1.2, ls="--", alpha=0.8)

        fig.tight_layout()
        sig = hashlib.sha1(json.dumps(spec, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:10]
        asset_id = str(spec.get("asset_id") or f"chart_{chart_type}_{sig}")
        png_path = out_dir / f"{asset_id}.png"
        svg_path = out_dir / f"{asset_id}.svg"
        fig.savefig(png_path, dpi=dpi, transparent=True)
        fig.savefig(svg_path, transparent=True)
        w_px = int(round(fig.get_figwidth() * dpi))
        h_px = int(round(fig.get_figheight() * dpi))
        plt.close(fig)

        return VisualAsset(
            asset_id=asset_id,
            engine=self.engine_id,
            png_path=str(png_path),
            svg_path=str(svg_path),
            width_px=w_px,
            height_px=h_px,
            caption=str(spec.get("caption") or title),
            metadata={"chart_type": chart_type},
        )
