"""Editorial layered architecture & pipeline vector diagram generator (clean rounded nodes, muted palette, native $...$ mathtext, zero visual clutter)."""
from __future__ import annotations

import hashlib
import html
import json
from collections import defaultdict
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt

from ..models import ThemeTokens, VisualAsset


def _hex(c: str) -> str:
    s = c.strip().lstrip("#")
    return f"#{s}" if len(s) == 6 else "#1B3A70"


def _role_style(role: str, theme: ThemeTokens) -> tuple[str, str, str]:
    """Returns restrained editorial (fill_hex, stroke_hex, title_hex) for semantic diagram nodes."""
    r = (role or "core").lower()
    if r in {"ours", "highlight", "accent"}:
        return _hex(theme.accent_soft), _hex(theme.accent), _hex(theme.accent)
    if r in {"primary", "core", "model"}:
        return _hex(theme.primary_soft), _hex(theme.primary), _hex(theme.primary)
    if r in {"ok", "output", "result"}:
        return ("#EAF5F1" if not theme.dark_mode else "#102D24"), _hex(theme.ok), _hex(theme.ok)
    if r in {"muted", "baseline"}:
        return _hex(theme.surface), _hex(theme.border), _hex(theme.muted)
    return _hex(theme.bg), _hex(theme.border), _hex(theme.fg)


def _assign_layers(nodes: list[dict[str, Any]], edges: list[dict[str, Any]]) -> dict[str, int]:
    explicit = {str(n["id"]): int(n["layer"]) for n in nodes if "layer" in n and n["layer"] is not None}
    if len(explicit) == len(nodes):
        return explicit
    ids = [str(n["id"]) for n in nodes]
    incoming: dict[str, list[str]] = defaultdict(list)
    for e in edges:
        s, d = str(e.get("src", "")), str(e.get("dst", ""))
        if s in ids and d in ids and s != d and e.get("style") != "feedback":
            incoming[d].append(s)
    memo: dict[str, int] = dict(explicit)
    visiting: set[str] = set()

    def _depth(nid: str) -> int:
        if nid in memo:
            return memo[nid]
        if nid in visiting:
            return 0
        visiting.add(nid)
        preds = incoming.get(nid, [])
        lv = 0 if not preds else max(_depth(p) + 1 for p in preds)
        visiting.remove(nid)
        memo[nid] = lv
        return lv

    for nid in ids:
        _depth(nid)
    return memo


class VectorDiagramGenerator:
    """Port 2 implementation: Editorial architecture/pipeline/DAG diagram engine emitting crisp SVG + 300-DPI PNG with $...$ mathtext."""

    engine_id = "diagram"
    capabilities = {"diagram", "architecture", "pipeline", "flowchart", "dag"}

    def render(self, spec: dict[str, Any], theme: ThemeTokens, out_dir: Path) -> VisualAsset:
        out_dir.mkdir(parents=True, exist_ok=True)
        nodes: list[dict[str, Any]] = list(spec.get("nodes") or [])
        edges: list[dict[str, Any]] = list(spec.get("edges") or [])
        groups: list[dict[str, Any]] = list(spec.get("groups") or [])
        direction = str(spec.get("direction") or "LR").upper()
        title = str(spec.get("title") or "")
        dpi = int(spec.get("dpi") or 280)

        if not nodes:
            nodes = [
                {"id": "n1", "label": "Input"},
                {"id": "n2", "label": "Core Method", "role": "ours"},
                {"id": "n3", "label": "Output", "role": "output"},
            ]
            edges = [{"src": "n1", "dst": "n2"}, {"src": "n2", "dst": "n3"}]

        layers = _assign_layers(nodes, edges)
        by_layer: dict[int, list[dict[str, Any]]] = defaultdict(list)
        for n in nodes:
            by_layer[layers.get(str(n["id"]), 0)].append(n)

        sorted_layers = sorted(by_layer.keys())
        n_layers = max(1, len(sorted_layers))
        max_stack = max(len(v) for v in by_layer.values())

        has_feedback = any(str(e.get("style", "")).lower() == "feedback" for e in edges)
        has_groups = bool(groups)
        box_w = 2.28 if direction == "LR" else 2.45
        box_h = 0.84 if direction == "LR" else 0.78
        gap_x = 1.24 if direction == "LR" else 0.56
        gap_y = 0.46 if direction == "LR" else 0.68
        pad_x = 0.36
        pad_top = (0.58 if title else 0.24) + (0.38 if has_groups else 0.0)
        pad_bot = 0.78 if has_feedback else 0.34

        if direction == "LR":
            canvas_w = pad_x * 2 + n_layers * box_w + (n_layers - 1) * gap_x
            canvas_h = pad_top + pad_bot + max_stack * box_h + (max_stack - 1) * gap_y
        else:
            canvas_w = pad_x * 2 + max_stack * box_w + (max_stack - 1) * gap_x
            canvas_h = pad_top + pad_bot + n_layers * box_h + (n_layers - 1) * gap_y

        canvas_w = max(canvas_w, 6.8)
        canvas_h = max(canvas_h, 2.9)

        pos: dict[str, tuple[float, float, float, float]] = {}
        for l_idx, lv in enumerate(sorted_layers):
            col_nodes = by_layer[lv]
            count = len(col_nodes)
            if direction == "LR":
                x = pad_x + l_idx * (box_w + gap_x)
                total_h = count * box_h + (count - 1) * gap_y
                y_start = pad_top + (canvas_h - pad_top - pad_bot - total_h) / 2.0
                for j, nd in enumerate(col_nodes):
                    pos[str(nd["id"])] = (x, y_start + j * (box_h + gap_y), box_w, box_h)
            else:
                y = pad_top + l_idx * (box_h + gap_y)
                total_w = count * box_w + (count - 1) * gap_x
                x_start = (canvas_w - total_w) / 2.0
                for j, nd in enumerate(col_nodes):
                    pos[str(nd["id"])] = (x_start + j * (box_w + gap_x), y, box_w, box_h)

        # ---- 1. Clean standalone editorial SVG ----
        scale = 100.0
        vw, vh = int(round(canvas_w * scale)), int(round(canvas_h * scale))
        svg_parts = [
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {vw} {vh}" width="{vw}" height="{vh}">',
            "<defs>",
            f'<marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6.5" markerHeight="6.5" orient="auto-start-reverse">'
            f'<path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="{_hex(theme.subtle)}"/></marker>',
            f'<marker id="arrow-accent" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6.5" markerHeight="6.5" orient="auto-start-reverse">'
            f'<path d="M 0 1.5 L 10 5 L 0 8.5 z" fill="{_hex(theme.accent)}"/></marker>',
            "</defs>",
            f'<rect x="0" y="0" width="{vw}" height="{vh}" fill="{_hex(theme.bg)}"/>',
        ]
        if title:
            svg_parts.append(
                f'<text x="{int(pad_x * scale)}" y="{int(0.40 * scale)}" font-family="{html.escape(theme.heading_font)}, serif" '
                f'font-size="19" font-weight="700" fill="{_hex(theme.fg)}">{html.escape(title)}</text>'
            )

        # Stage header bands (open editorial top-rule headers instead of clunky dashed enclosures!)
        stage_headers: list[tuple[float, float, float, str]] = []  # (x0, x1, y_top, label)
        for g in groups:
            g_ids = [str(i) for i in (g.get("node_ids") or []) if str(i) in pos]
            if not g_ids:
                continue
            gx0 = min(pos[i][0] for i in g_ids)
            gx1 = max(pos[i][0] + pos[i][2] for i in g_ids)
            gy_hdr = (0.58 if title else 0.18)
            g_lbl = str(g.get("label") or "")
            stage_headers.append((gx0, gx1, gy_hdr, g_lbl))
            svg_parts.append(
                f'<line x1="{gx0*scale:.1f}" y1="{(gy_hdr+0.24)*scale:.1f}" x2="{gx1*scale:.1f}" y2="{(gy_hdr+0.24)*scale:.1f}" '
                f'stroke="{_hex(theme.border)}" stroke-width="1.5"/>'
            )
            if g_lbl:
                svg_parts.append(
                    f'<text x="{((gx0+gx1)/2)*scale:.1f}" y="{(gy_hdr+0.14)*scale:.1f}" text-anchor="middle" '
                    f'font-family="{html.escape(theme.body_font)}, sans-serif" font-size="12" font-weight="600" fill="{_hex(theme.subtle)}">{html.escape(g_lbl)}</text>'
                )

        # Helper: detect if a straight LR edge crosses any intermediate node box
        def _lr_obstacle_channel(s_id: str, d_id: str, p1x: float, p1y: float, p2x: float, p2y: float) -> float | None:
            if p2x <= p1x + 0.1:
                return None
            hits: list[tuple[float, float]] = []
            for nid, (nx, ny, nw, nh) in pos.items():
                if nid in {s_id, d_id}:
                    continue
                if nx + nw < p1x + 0.05 or nx > p2x - 0.05:
                    continue
                # Check y along segment at node x center
                t = max(0.0, min(1.0, ((nx + nw * 0.5) - p1x) / max(1e-6, p2x - p1x)))
                seg_y = p1y + t * (p2y - p1y)
                if ny - 0.10 <= seg_y <= ny + nh + 0.10:
                    hits.append((ny, ny + nh))
            if not hits:
                return None
            top_cand = min(h[0] for h in hits) - 0.26
            bot_cand = max(h[1] for h in hits) + 0.26
            mid_y = (p1y + p2y) * 0.5
            return top_cand if abs(top_cand - mid_y) <= abs(bot_cand - mid_y) else bot_cand

        # SVG Edges
        low_y_all = max(pos[k][1] + pos[k][3] for k in pos) + 0.36
        for e in edges:
            s, d = str(e.get("src", "")), str(e.get("dst", ""))
            if s not in pos or d not in pos:
                continue
            sx, sy, sw, sh = pos[s]
            dx, dy, dw, dh = pos[d]
            style = str(e.get("style") or "solid").lower()
            is_fb = style == "feedback"
            stroke = _hex(theme.accent) if is_fb else _hex(theme.subtle)
            marker = "url(#arrow-accent)" if is_fb else "url(#arrow)"
            dash = ' stroke-dasharray="5,4"' if style in {"dashed", "feedback"} else ""
            if is_fb:
                p1x, p1y = (sx + sw / 2) * scale, (sy + sh) * scale
                p2x, p2y = (dx + dw / 2) * scale, (dy + dh) * scale
                mid_y = low_y_all * scale
                svg_parts.append(
                    f'<path d="M {p1x:.1f} {p1y:.1f} L {p1x:.1f} {mid_y:.1f} L {p2x:.1f} {mid_y:.1f} L {p2x:.1f} {p2y:.1f}" '
                    f'fill="none" stroke="{stroke}" stroke-width="1.8"{dash} marker-end="{marker}"/>'
                )
            elif direction == "LR":
                chan_y = _lr_obstacle_channel(s, d, sx + sw, sy + sh / 2, dx, dy + dh / 2)
                if chan_y is not None:
                    p1x, p1y = (sx + sw) * scale, (sy + sh * 0.28) * scale
                    p2x, p2y = dx * scale, (dy + dh * 0.68) * scale
                    t1x = (sx + sw + 0.30) * scale
                    t2x = (dx - 0.30) * scale
                    cy_px = chan_y * scale
                    svg_parts.append(
                        f'<path d="M {p1x:.1f} {p1y:.1f} L {t1x:.1f} {p1y:.1f} L {t1x:.1f} {cy_px:.1f} L {t2x:.1f} {cy_px:.1f} L {t2x:.1f} {p2y:.1f} L {p2x:.1f} {p2y:.1f}" '
                        f'fill="none" stroke="{stroke}" stroke-width="1.5"{dash} marker-end="{marker}"/>'
                    )
                else:
                    p1x, p1y = (sx + sw) * scale, (sy + sh / 2) * scale
                    p2x, p2y = dx * scale, (dy + dh / 2) * scale
                    mx = (p1x + p2x) / 2
                    svg_parts.append(
                        f'<path d="M {p1x:.1f} {p1y:.1f} C {mx:.1f} {p1y:.1f}, {mx:.1f} {p2y:.1f}, {p2x:.1f} {p2y:.1f}" '
                        f'fill="none" stroke="{stroke}" stroke-width="1.6"{dash} marker-end="{marker}"/>'
                    )
            else:
                p1x, p1y = (sx + sw / 2) * scale, (sy + sh) * scale
                p2x, p2y = (dx + dw / 2) * scale, dy * scale
                my = (p1y + p2y) / 2
                svg_parts.append(
                    f'<path d="M {p1x:.1f} {p1y:.1f} C {p1x:.1f} {my:.1f}, {p2x:.1f} {my:.1f}, {p2x:.1f} {p2y:.1f}" '
                    f'fill="none" stroke="{stroke}" stroke-width="1.6"{dash} marker-end="{marker}"/>'
                )

        # SVG Nodes (subtle editorial rx=8 rounded cards with restrained stroke)
        exported_shapes: list[dict[str, Any]] = []
        for nd in nodes:
            nid = str(nd["id"])
            x, y, w, h = pos[nid]
            fill, stroke, title_c = _role_style(str(nd.get("role") or "core"), theme)
            label = str(nd.get("label") or nid)
            sublabel = str(nd.get("sublabel") or "")
            sw_px = "2.0" if str(nd.get("role", "")).lower() in {"ours", "highlight", "accent"} else "1.2"
            svg_parts.append(
                f'<rect x="{x*scale:.1f}" y="{y*scale:.1f}" width="{w*scale:.1f}" height="{h*scale:.1f}" rx="8" ry="8" '
                f'fill="{fill}" stroke="{stroke}" stroke-width="{sw_px}"/>'
            )
            cx = (x + w / 2) * scale
            if sublabel:
                svg_parts.append(
                    f'<text x="{cx:.1f}" y="{(y + h*0.42)*scale:.1f}" text-anchor="middle" font-family="{html.escape(theme.body_font)}, sans-serif" '
                    f'font-size="15.5" font-weight="700" fill="{title_c}">{html.escape(label)}</text>'
                )
                svg_parts.append(
                    f'<text x="{cx:.1f}" y="{(y + h*0.74)*scale:.1f}" text-anchor="middle" font-family="{html.escape(theme.body_font)}, sans-serif" '
                    f'font-size="12" fill="{_hex(theme.muted)}">{html.escape(sublabel)}</text>'
                )
            else:
                svg_parts.append(
                    f'<text x="{cx:.1f}" y="{(y + h*0.56)*scale:.1f}" text-anchor="middle" font-family="{html.escape(theme.body_font)}, sans-serif" '
                    f'font-size="15.5" font-weight="700" fill="{title_c}">{html.escape(label)}</text>'
                )
            exported_shapes.append(
                {
                    "id": nid,
                    "label": label,
                    "sublabel": sublabel,
                    "role": str(nd.get("role") or "core"),
                    "nx": round(x / canvas_w, 4),
                    "ny": round(y / canvas_h, 4),
                    "nw": round(w / canvas_w, 4),
                    "nh": round(h / canvas_h, 4),
                    "fill": fill.lstrip("#"),
                    "stroke": stroke.lstrip("#"),
                }
            )
        svg_parts.append("</svg>")
        svg_text = "\n".join(svg_parts)

        # ---- 2. Crisp 280-DPI Editorial PNG via Matplotlib (supports native $...$ mathtext!) ----
        plt.rcParams.update(
            {
                "font.sans-serif": ["Noto Sans SC", "Microsoft YaHei", "Segoe UI", "DejaVu Sans"],
                "mathtext.fontset": "stix",
                "axes.unicode_minus": False,
            }
        )
        fig, ax = plt.subplots(figsize=(canvas_w, canvas_h), dpi=dpi)
        fig.patch.set_facecolor("none")
        ax.set_facecolor("none")
        ax.set_xlim(0, canvas_w)
        ax.set_ylim(canvas_h, 0)
        ax.axis("off")

        if title:
            ax.text(pad_x, 0.26, title, fontsize=12.5, fontweight="bold", color=_hex(theme.fg), va="center")

        # Editorial open top-rule stage headers (ZERO clutter around arrows!)
        for gx0, gx1, gy_hdr, glbl in stage_headers:
            ax.plot([gx0, gx1], [gy_hdr + 0.22, gy_hdr + 0.22], color=_hex(theme.border), lw=1.1, zorder=2)
            if glbl:
                ax.text((gx0 + gx1) / 2, gy_hdr + 0.08, glbl, fontsize=8.4, fontweight="bold", color=_hex(theme.subtle), ha="center", va="center", zorder=2)

        for e in edges:
            s, d = str(e.get("src", "")), str(e.get("dst", ""))
            if s not in pos or d not in pos:
                continue
            sx, sy, sw, sh = pos[s]
            dx, dy, dw, dh = pos[d]
            style = str(e.get("style") or "solid").lower()
            is_fb = style == "feedback"
            col = _hex(theme.accent) if is_fb else _hex(theme.subtle)
            ls = "--" if style in {"dashed", "feedback"} else "-"
            chan_y: float | None = None
            if is_fb:
                p1x, p1y = sx + sw / 2, sy + sh
                p2x, p2y = dx + dw / 2, dy + dh
                ax.plot([p1x, p1x, p2x], [p1y + 0.03, low_y_all, low_y_all], color=col, lw=1.5, ls=ls, zorder=3)
                ax.annotate(
                    "",
                    xy=(p2x, p2y + 0.03),
                    xytext=(p2x, low_y_all),
                    arrowprops={"arrowstyle": "-|>", "color": col, "lw": 1.5, "ls": ls},
                    zorder=3,
                )
            elif direction == "LR":
                chan_y = _lr_obstacle_channel(s, d, sx + sw, sy + sh / 2, dx, dy + dh / 2)
                if chan_y is not None:
                    # Clean orthogonal bypass around intermediate layer box (zero collision!)
                    y_start = sy + sh * 0.28
                    y_end = dy + dh * 0.68
                    t1x = sx + sw + 0.30
                    t2x = dx - 0.30
                    ax.plot([sx + sw + 0.03, t1x, t1x, t2x, t2x], [y_start, y_start, chan_y, chan_y, y_end], color=col, lw=1.35, ls=ls, zorder=3)
                    ax.annotate(
                        "",
                        xy=(dx - 0.03, y_end),
                        xytext=(t2x, y_end),
                        arrowprops={"arrowstyle": "-|>", "color": col, "lw": 1.35, "ls": ls},
                        zorder=3,
                    )
                else:
                    ax.annotate(
                        "",
                        xy=(dx - 0.03, dy + dh / 2),
                        xytext=(sx + sw + 0.03, sy + sh / 2),
                        arrowprops={"arrowstyle": "-|>", "color": col, "lw": 1.45, "ls": ls, "connectionstyle": "arc3,rad=0.0"},
                        zorder=3,
                    )
            else:
                ax.annotate(
                    "",
                    xy=(dx + dw / 2, dy - 0.03),
                    xytext=(sx + sw / 2, sy + sh + 0.03),
                    arrowprops={"arrowstyle": "-|>", "color": col, "lw": 1.45, "ls": ls, "connectionstyle": "arc3,rad=0.0"},
                    zorder=3,
                )
            elbl = str(e.get("label") or "")
            if elbl:
                if is_fb:
                    mx = ((sx + sw / 2) + (dx + dw / 2)) / 2
                    my = low_y_all + 0.20
                elif chan_y is not None:
                    mx = (sx + sw + dx) / 2
                    my = chan_y - 0.14
                else:
                    mx = ((sx + sw) + dx) / 2 if direction == "LR" else ((sx + sw / 2) + (dx + dw / 2)) / 2
                    my = ((sy + sh / 2) + (dy + dh / 2)) / 2 - 0.14
                ax.text(
                    mx,
                    my,
                    elbl,
                    fontsize=8.2,
                    color=col,
                    ha="center",
                    va="center",
                    bbox={"facecolor": _hex(theme.bg), "edgecolor": "none", "pad": 1.4, "alpha": 0.92},
                    zorder=6,
                )

        for nd in nodes:
            nid = str(nd["id"])
            x, y, w, h = pos[nid]
            fill, stroke, title_c = _role_style(str(nd.get("role") or "core"), theme)
            is_hi = str(nd.get("role", "")).lower() in {"ours", "highlight", "accent"}
            lw = 1.75 if is_hi else 1.05
            ax.add_patch(
                mpatches.FancyBboxPatch(
                    (x + 0.03, y + 0.03),
                    w - 0.06,
                    h - 0.06,
                    boxstyle="round,pad=0.03,rounding_size=0.09",
                    facecolor=fill,
                    edgecolor=stroke,
                    linewidth=lw,
                    zorder=4,
                )
            )
            label = str(nd.get("label") or nid)
            sublabel = str(nd.get("sublabel") or "")
            if sublabel:
                ax.text(x + w / 2, y + h * 0.37, label, fontsize=10.2, fontweight="bold", color=title_c, ha="center", va="center", zorder=5)
                ax.text(x + w / 2, y + h * 0.72, sublabel, fontsize=8.6, color=_hex(theme.muted), ha="center", va="center", zorder=5)
            else:
                ax.text(x + w / 2, y + h * 0.50, label, fontsize=10.4, fontweight="bold", color=title_c, ha="center", va="center", zorder=5)

        plt.subplots_adjust(left=0, right=1, top=1, bottom=0)
        sig = hashlib.sha1(json.dumps(spec, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:10]
        asset_id = str(spec.get("asset_id") or f"diagram_{sig}")
        svg_path = out_dir / f"{asset_id}.svg"
        png_path = out_dir / f"{asset_id}.png"
        svg_path.write_text(svg_text, encoding="utf-8")
        fig.savefig(png_path, dpi=dpi, transparent=True)
        plt.close(fig)

        return VisualAsset(
            asset_id=asset_id,
            engine=self.engine_id,
            png_path=str(png_path),
            svg_path=str(svg_path),
            width_px=int(round(canvas_w * dpi)),
            height_px=int(round(canvas_h * dpi)),
            caption=str(spec.get("caption") or title),
            metadata={"direction": direction, "shapes": exported_shapes, "edges": edges},
        )
