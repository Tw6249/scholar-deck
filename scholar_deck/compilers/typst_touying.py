"""Dual-Engine #2 (v0.2 Editorial Precision): Zero-Box Native Typst + Touying Academic Compiler.

Mirrors the exact editorial aesthetic of PptxNativeCompiler v0.2:
- Universal inline & display native Typst math ($...$) in titles, bullets, tables, callouts, metrics, and captions;
- Installed Serif Display (Source Han Serif SC + Georgia) × Clean Sans Body (Source Han Sans CN + Segoe UI);
- Box-free editorial layout (open hairline formula bands, left-rule pull notes, Tufte hairline metrics, calm architectural cover/dividers);
- Persistent top narrative stepper + guiding question_hook + forward transition_cue + aspect-ratio-aware wide visual routing.
"""
from __future__ import annotations

import re
from pathlib import Path

import pymupdf as fitz
from PIL import Image

from .pptx_native import _em_width
from .typst_runtime import compile_typst_file

from ..models import BuildArtifact, ContentBlock, PresentationIR, PresentationUnit, ThemePack, ThemeTokens
from ..visuals import MathFormulaGenerator, MatplotlibChartGenerator, VectorDiagramGenerator
from ..visuals.math_engine import ensure_math_wrapped, parse_rich_math_segments


def _typ_escape(text: str) -> str:
    s = str(text or "")
    for ch in ("\\", "#", "$", "@", "<", ">", "*", "_", "`", "[", "]"):
        s = s.replace(ch, "\\" + ch)
    return s


def _typ_str(text: str) -> str:
    return str(text or "").replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n")


def _replace_cmd_1arg(s: str, cmd: str, fmt: str) -> str:
    """Replaces both braced `\\cmd{arg}` and single-token unbraced `\\cmd\\alpha` / `\\cmd x` forms."""
    # First normalize unbraced single-token accent/command forms like `\hat\lambda`, `\dot W`, `\bar p`
    unbraced_re = re.compile(r"\\" + re.escape(cmd) + r"(?![A-Za-z])\s*(\\[A-Za-z]+|[A-Za-z0-9])")
    s = unbraced_re.sub(lambda m: "\\" + cmd + "{" + m.group(1) + "}", s)
    needle = "\\" + cmd + "{"
    out: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        pos = s.find(needle, i)
        if pos == -1:
            out.append(s[i:])
            break
        out.append(s[i:pos])
        j = pos + len(needle)
        depth = 1
        while j < n and depth > 0:
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
            j += 1
        if depth == 0:
            arg = s[pos + len(needle) : j - 1]
            out.append(" " + fmt.format(arg) + " ")
            i = j
        else:
            out.append(needle)
            i = pos + len(needle)
    return "".join(out)


def _replace_frac(s: str) -> str:
    needle = r"\frac{"
    while True:
        pos = s.find(needle)
        if pos == -1:
            return s
        i = pos + len(needle)
        depth = 1
        while i < len(s) and depth > 0:
            if s[i] == "{":
                depth += 1
            elif s[i] == "}":
                depth -= 1
            i += 1
        if depth != 0:
            return s
        num = s[pos + len(needle) : i - 1]
        k = i
        while k < len(s) and s[k].isspace():
            k += 1
        if k >= len(s) or s[k] != "{":
            return s
        j = k + 1
        depth = 1
        while j < len(s) and depth > 0:
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
            j += 1
        if depth != 0:
            return s
        den = s[k + 1 : j - 1]
        s = s[:pos] + f" ({num})/({den}) " + s[j:]


def _replace_brace_scripts(s: str) -> str:
    for op in ("^", "_"):
        needle = op + "{"
        while True:
            pos = s.find(needle)
            if pos == -1:
                break
            j = pos + 2
            depth = 1
            while j < len(s) and depth > 0:
                if s[j] == "{":
                    depth += 1
                elif s[j] == "}":
                    depth -= 1
                j += 1
            if depth != 0:
                break
            inner = s[pos + 2 : j - 1]
            s = s[:pos] + f"{op}({inner})" + s[j:]
    return s


_TYPST_MATH_WORDS = frozenset(
    {
        "sum", "product", "integral", "infinity", "partial", "nabla", "dot", "double", "tilde", "hat",
        "macron", "arrow", "bold", "upright", "cal", "bb", "sans", "frak", "op", "sqrt", "norm", "sin", "cos", "tan", "log",
        "ln", "exp", "min", "max", "lim", "inf", "sup", "arg", "det", "dim", "ker", "quad", "wide",
        "thin", "med", "in", "not", "subset", "eq", "forall", "exists", "approx", "equiv", "prop", "times",
        "circle", "plus", "minus", "gt", "lt", "dots", "limits", "true", "false", "alt",
        "dagger", "ddagger", "succ", "prec", "perp", "top", "bot", "compose", "union", "inter",
        "without", "emptyset", "angle", "parallel", "mid", "chevron", "floor", "ceil", "underline",
        "overline", "underbrace", "overbrace", "star", "ast", "bullet", "and", "or", "not",
        "alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta",
        "iota", "kappa", "lambda", "mu", "nu", "xi", "pi", "rho", "sigma", "tau", "upsilon", "phi",
        "chi", "psi", "omega", "Gamma", "Delta", "Theta", "Lambda", "Xi", "Pi", "Sigma",
        "Phi", "Psi", "Omega", "ell", "hbar", "Re", "Im", "abs",
    }
)


def _split_unknown_math_idents(s: str) -> str:
    out: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        if s[i] == '"':
            j = i + 1
            while j < n and s[j] != '"':
                if s[j] == "\\" and j + 1 < n:
                    j += 2
                else:
                    j += 1
            out.append(s[i : min(n, j + 1)])
            i = j + 1
            continue
        if s[i].isalpha():
            j = i
            while j < n and (s[j].isalpha() or s[j].isdigit()):
                j += 1
            word = s[i:j]
            if len(word) >= 2 and word not in _TYPST_MATH_WORDS:
                if any(ch.isdigit() for ch in word):
                    # Alphanumeric labels like O8, H6, B1, E4, SO2 become upright strings so Typst never treats them as unknown variables
                    out.append(f'"{word}"')
                elif (len(word) <= 3 and word.islower() and word not in {"ave", "max", "min"}) or (len(word) == 2 and word.isupper()):
                    out.append(" ".join(word))
                else:
                    out.append(f'"{word}"')
            else:
                out.append(word)
            i = j
            continue
        out.append(s[i])
        i += 1
    return "".join(out)


def _clean_roman_math_arg(inner: str) -> str:
    """Clean LaTeX unit/roman text inside \\mathrm{...} or \\text{...} so Typst quotes never leak \\/ or dot.op."""
    t = inner.replace("\uE001", "/")
    t = t.replace(r"\cdot", "·").replace(r"\times", "×").replace(r"\,", " ").replace(r"\;", " ").replace(r"\ ", " ")
    t = t.replace("^{-2}", "⁻²").replace("^{-1}", "⁻¹").replace("^2", "²").replace("^3", "³")
    t = re.sub(r"\s*·\s*", "·", t)
    t = re.sub(r"\s+", " ", t).strip()
    return f'"{t}"'


def _replace_roman_cmd(s: str, cmd: str) -> str:
    needle = f"\\{cmd}{{"
    out: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        pos = s.find(needle, i)
        if pos == -1:
            out.append(s[i:])
            break
        out.append(s[i:pos])
        j = pos + len(needle)
        depth = 1
        while j < n and depth > 0:
            if s[j] == "{":
                depth += 1
            elif s[j] == "}":
                depth -= 1
            j += 1
        if depth == 0:
            arg = s[pos + len(needle) : j - 1]
            out.append(" " + _clean_roman_math_arg(arg) + " ")
            i = j
        else:
            out.append(needle)
            i = pos + len(needle)
    return "".join(out)


def _restore_slashes_outside_quotes(s: str) -> str:
    """Restore sentinel \\uE001 as '/' inside Typst string literals and '\\/' in math mode."""
    out: list[str] = []
    in_quote = False
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == '"' and (i == 0 or s[i - 1] != "\\"):
            in_quote = not in_quote
            out.append(ch)
        elif ch == "\uE001":
            out.append("/" if in_quote else r"\/")
        else:
            out.append(ch)
        i += 1
    return "".join(out)


def _visible_table_len(text: str) -> float:
    clean = re.sub(r"\\[A-Za-z]+", "x", str(text).replace("$", ""))
    return sum(1.75 if ord(c) > 127 else 0.92 for c in clean)


def latex_to_typst_math(latex: str) -> str:
    """Balanced-brace LaTeX -> Typst math translator covering control theory, ML, and physics equations."""
    s = latex.strip().strip("$").strip()
    # Use non-alphabetic Unicode PUA sentinels so _split_unknown_math_idents never quotes them!
    s = s.replace("/", "\uE001")
    s = re.sub(r"\\color\{red\}\{((?:[^{}]|\{[^{}]*\})+)\}", lambda m: f"\uE002{m.group(1)}\uE003", s)
    s = re.sub(r"\\textcolor\{red\}\{((?:[^{}]|\{[^{}]*\})+)\}", lambda m: f"\uE002{m.group(1)}\uE003", s)
    s = re.sub(r"\\(?:left|right|bigl|bigr|Bigl|Bigr|biggl|biggr)\s*([(\[|{|)\]}])", r"\1", s)
    s = re.sub(r"\\\|([^|]+?)\\\|", r" norm(\1) ", s)
    s = s.replace(r"\|", "||").replace(r"\{", "{").replace(r"\}", "}")

    for _ in range(3):
        s = _replace_frac(s)
        s = _replace_roman_cmd(s, "mathrm")
        s = _replace_roman_cmd(s, "text")
        for cmd, fmt in (
            ("sqrt", "sqrt({0})"),
            ("dot", "dot({0})"),
            ("ddot", "dot.double({0})"),
            ("tilde", "tilde({0})"),
            ("widetilde", "tilde({0})"),
            ("hat", "hat({0})"),
            ("widehat", "hat({0})"),
            ("bar", "macron({0})"),
            ("overline", "overline({0})"),
            ("underline", "underline({0})"),
            ("vec", "arrow({0})"),
            ("mathbb", "bb({0})"),
            ("mathcal", "cal({0})"),
            ("mathbf", "bold({0})"),
            ("boldsymbol", "bold({0})"),
            ("bm", "bold({0})"),
            ("mathsf", "sans({0})"),
            ("mathfrak", "frak({0})"),
            ("operatorname", 'op("{0}")'),
        ):
            s = _replace_cmd_1arg(s, cmd, fmt)

    replacements = {
        r"\Longleftrightarrow": " <=> ",
        r"\Longrightarrow": " ==> ",
        r"\Longleftarrow": " <== ",
        r"\longmapsto": " |--> ",
        r"\Leftrightarrow": " <=> ",
        r"\iff": " <=> ",
        r"\implies": " ==> ",
        r"\impliedby": " <== ",
        r"\mapsto": " |-> ",
        r"\downarrow": " arrow.b ",
        r"\uparrow": " arrow.t ",
        r"\hookrightarrow": " arrow.r.hook ",
        r"\ddagger": " dagger.double ",
        r"\dagger": " dagger ",
        r"\succeq": " succ.eq ",
        r"\preceq": " prec.eq ",
        r"\succ": " succ ",
        r"\prec": " prec ",
        r"\perp": " perp ",
        r"\top": " top ",
        r"\bot": " bot ",
        r"\circ": " compose ",
        r"\cup": " union ",
        r"\cap": " inter ",
        r"\setminus": " without ",
        r"\emptyset": " emptyset ",
        r"\cong": " tilde.equiv ",
        r"\simeq": " tilde.eq ",
        r"\angle": " angle ",
        r"\parallel": " parallel ",
        r"\langle": " chevron.l ",
        r"\rangle": " chevron.r ",
        r"\lfloor": " floor.l ",
        r"\rfloor": " floor.r ",
        r"\lceil": " ceil.l ",
        r"\rceil": " ceil.r ",
        r"\star": " star ",
        r"\ast": " ast ",
        r"\bullet": " bullet ",
        r"\mid": " mid(|) ",
        r"\sum": " sum ",
        r"\prod": " product ",
        r"\int": " integral ",
        r"\infty": " infinity ",
        r"\partial": " partial ",
        r"\varepsilon": " epsilon.alt ",
        r"\varphi": " phi.alt ",
        r"\vartheta": " theta.alt ",
        r"\varrho": " rho.alt ",
        r"\nabla": " nabla ",
        r"\cdot": " dot.op ",
        r"\times": " times ",
        r"\otimes": " times.circle ",
        r"\oplus": " plus.circle ",
        r"\leq": " <= ",
        r"\le": " <= ",
        r"\geq": " >= ",
        r"\ge": " >= ",
        r"\gg": " gt.double ",
        r"\ll": " lt.double ",
        r"\pm": " plus.minus ",
        r"\mp": " minus.plus ",
        r"\cdots": " dots.c ",
        r"\ldots": " dots.h ",
        r"\dots": " dots.h ",
        r"\neq": " != ",
        r"\approx": " approx ",
        r"\equiv": " equiv ",
        r"\sim": " tilde.op ",
        r"\propto": " prop ",
        r"\to": " -> ",
        r"\rightarrow": " -> ",
        r"\Rightarrow": " => ",
        r"\leftarrow": " <- ",
        r"\in": " in ",
        r"\notin": " in.not ",
        r"\subset": " subset ",
        r"\subseteq": " subset.eq ",
        r"\forall": " forall ",
        r"\exists": " exists ",
        r"\arg\min": ' op("arg min", limits: true) ',
        r"\argmin": ' op("arg min", limits: true) ',
        r"\arg\max": ' op("arg max", limits: true) ',
        r"\argmax": ' op("arg max", limits: true) ',
        r"\min": " min ",
        r"\max": " max ",
        r"\log": " log ",
        r"\ln": " ln ",
        r"\exp": " exp ",
        r"\sin": " sin ",
        r"\cos": " cos ",
        r"\qquad": " wide ",
        r"\quad": " quad ",
        r"\;": " ",
        r"\:": " ",
        r"\,": " thin ",
        r"\!": " ",
        r"\ ": " med ",
    }
    # Sort longest LaTeX command first so e.g. \leftarrow NEVER collides with \le, \subseteq never collides with \subset!
    for k, v in sorted(replacements.items(), key=lambda kv: -len(kv[0])):
        s = s.replace(k, v)
    s = re.sub(r"\\([A-Za-z]+)", r" \1 ", s)
    s = _replace_brace_scripts(s)
    # In Typst math, `y^i(t)` parses `i(t)` as a function call inside the superscript; insert a separating space!
    s = re.sub(r"([_^](?:[A-Za-z0-9]|\([^)]+\)))\(", r"\1 (", s)
    s = _split_unknown_math_idents(s)
    # Remove spurious gap between upright group names like "O" / "SO" and "(2)" -> "O"(2), "SO"(2)
    s = re.sub(r'"([A-Z]{1,6})"\s+\(', r'"\1"(', s)
    # Tighten spaces inside accent/wrapper calls and around sub/superscripts
    s = re.sub(r"\(\s+", "(", s)
    s = re.sub(r"\s+\)", ")", s)
    # Center accents over bold single-letter vectors so italic slant never shifts dot/bar onto adjacent parens!
    s = re.sub(r"macron\(bold\(([A-Za-z])\)\)", r"overline(bold(\1))", s)
    s = re.sub(r"dot\(bold\(([a-z])\)\)", r"dot(upright(bold(\1)))", s)
    s = re.sub(r"(dot|overline|macron)\(([^()]+|\([^()]*\)|\([^()]*\([^()]*\)[^()]*\))\)\s+\(", r"\1(\2)(", s)
    s = re.sub(r"\s+([_^])", r"\1", s)
    s = re.sub(r"([_^])\s+", r"\1", s)
    s = re.sub(r"([_^](?:[A-Za-z0-9.]+|\([^)]+\)))\(", r"\1 (", s)
    s = _restore_slashes_outside_quotes(s)
    s = re.sub(r"\uE002(.*?)\uE003", lambda m: f'#text(fill: sd-accent)[$ {m.group(1).strip()} $]', s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _typ_rich(text: str) -> str:
    """Converts mixed prose + inline $...$ LaTeX into native Typst content markup."""
    parts: list[str] = []
    for kind, val in parse_rich_math_segments(text):
        if kind == "math":
            tm = latex_to_typst_math(val)
            # Short formulas are kept on one line (a box cannot break); long ones may still break at relations.
            glyphs = len(re.sub(r"\\[A-Za-z]+|[{}_^\s]", "", val))
            # The trailing ";" ends the embedded expression, so a following "(" or "." is not read as a call or field.
            parts.append(f"#box[${tm}$];" if glyphs <= 28 else f"${tm}$")
        elif val:
            parts.append(_typ_escape(val))
    return "".join(parts)


def _bundled_touying_lib(tokens: ThemeTokens, aspect_ratio: str, chrome_style: str = "editorial") -> str:
    page_size = "presentation-4-3" if aspect_ratio == "4:3" else "presentation-16-9"
    # Typst renders OpenType Variable Fonts natively at full 400/700 weights, so prefer Noto Serif/Sans SC ahead of static fallbacks!
    head_fonts = f'("{tokens.latin_heading_font}", "Noto Sans SC", "{tokens.heading_font}", "Source Han Sans CN", "Microsoft YaHei")' if chrome_style == "university_header" else f'("{tokens.latin_heading_font}", "Noto Serif SC", "{tokens.heading_font}", "Source Han Serif SC", "STZhongsong", "Georgia")'
    body_fonts = f'("{tokens.latin_body_font}", "Noto Sans SC", "{tokens.body_font}", "Source Han Sans CN", "Segoe UI", "DejaVu Sans")'
    mono_fonts = f'("{tokens.mono_font}", "Cascadia Mono", "Consolas", "{tokens.body_font}")'
    return f'''// ScholarDeck v0.2 Editorial Zero-Box Touying-Compatible Academic Slide Engine
#let sd-bg = rgb("#{tokens.bg}")
#let sd-surface = rgb("#{tokens.surface}")
#let sd-border = rgb("#{tokens.border}")
#let sd-fg = rgb("#{tokens.fg}")
#let sd-muted = rgb("#{tokens.muted}")
#let sd-subtle = rgb("#{tokens.subtle}")
#let sd-primary = rgb("#{tokens.primary}")
#let sd-primary-soft = rgb("#{tokens.primary_soft}")
#let sd-accent = rgb("#{tokens.accent}")
#let sd-accent-soft = rgb("#{tokens.accent_soft}")
#let sd-ok = rgb("#{tokens.ok}")

#let sd-head-font = {head_fonts}
#let sd-body-font = {body_fonts}
#let sd-mono-font = {mono_fonts}

#let scholar-init(body) = {{
  set page(paper: "{page_size}", margin: 0pt, fill: sd-bg)
  set text(font: sd-body-font, size: 13pt, fill: sd-fg, lang: "zh")
  set par(leading: 0.78em)
  body
}}

#let title-slide(genre: [], title: [], subtitle: [], thesis: [], meta-lines: (), sections: ()) = {{
  page(margin: 0pt, fill: sd-bg)[
    #place(top + left)[#rect(width: 100%, height: 3pt, fill: sd-primary, stroke: none)]
    #grid(
      columns: (1fr,),
      rows: (1fr, auto),
      block(width: 100%, height: 100%, inset: (x: 56pt, top: 48pt, bottom: 22pt))[
        #text(size: 9.2pt, weight: "bold", fill: sd-accent, tracking: 0.09em)[#genre]
        #v(14pt)
        #text(font: sd-head-font, size: 28pt, weight: "bold", fill: sd-fg)[#title]
        #if subtitle != [] [
          #v(10pt)
          #text(font: sd-head-font, size: 13.5pt, style: "italic", fill: sd-muted)[#subtitle]
        ]
        #if thesis != [] [
          #v(18pt)
          #box(inset: (left: 12pt, y: 2pt), stroke: (left: 2.5pt + sd-primary))[
            #text(size: 12pt, fill: sd-fg)[#thesis]
          ]
        ]
        #v(1fr)
        #line(length: 100%, stroke: 1.2pt + sd-primary)
        #v(2pt)
        #line(length: 100%, stroke: 0.45pt + sd-border)
        #v(10pt)
        #for ln in meta-lines [
          #text(size: 10.5pt, fill: sd-muted)[#ln] #linebreak()
        ]
      ],
      block(width: 100%, fill: sd-surface, stroke: (top: 0.6pt + sd-border), inset: (x: 56pt, y: 15pt))[
        #if sections.len() > 0 [
          #let sec-sz = if sections.len() >= 6 {{ 9.8pt }} else if sections.len() == 5 {{ 10.4pt }} else {{ 11pt }}
          #grid(
            columns: (1fr,) * sections.len(),
            column-gutter: 12pt,
            ..sections.enumerate().map(((i, s)) => [
              #text(font: sd-mono-font, size: 7.8pt, weight: "bold", fill: sd-primary)[PART #if i < 9 [0]#(i + 1)]
              #v(3pt)
              #text(size: sec-sz, weight: "bold", fill: sd-fg)[#s]
            ])
          )
        ]
      ],
    )
  ]
}}

#let section-slide(num: "01", title: [], subtitle: [], all-sections: (), active-idx: 0) = {{
  page(margin: 0pt, fill: sd-surface)[
    #place(top + left)[#rect(width: 100%, height: 2.8pt, fill: sd-primary, stroke: none)]
    #grid(
      columns: (1fr,),
      rows: (1fr, auto),
      block(width: 100%, height: 100%, inset: (x: 64pt, top: 62pt, bottom: 24pt))[
        #text(font: sd-mono-font, size: 8.5pt, weight: "bold", fill: sd-accent, tracking: 0.08em)[SECTION #num  /  #if all-sections.len() < 10 [0]#(all-sections.len())]
        #v(4pt)
        #text(font: sd-head-font, size: 54pt, weight: "bold", fill: sd-border)[#num]
        #v(4pt)
        #line(length: 48pt, stroke: 2.4pt + sd-accent)
        #v(12pt)
        #text(font: sd-head-font, size: 26pt, weight: "bold", fill: sd-fg)[#title]
        #if subtitle != [] [
          #v(12pt)
          #text(size: 13.5pt, fill: sd-muted)[#subtitle]
        ]
      ],
      block(width: 100%, inset: (x: 64pt, bottom: 32pt, top: 10pt))[
        #line(length: 100%, stroke: 0.6pt + sd-border)
        #v(12pt)
        #if all-sections.len() > 0 [
          #let s-sz = if all-sections.len() >= 6 {{ 10pt }} else {{ 11pt }}
          #grid(
            columns: (1fr,) * all-sections.len(),
            column-gutter: 12pt,
            ..all-sections.enumerate().map(((i, sec)) => {{
              let cur = i == active-idx
              [
                #if cur [#place(top + left, dy: -13pt)[#rect(width: 85%, height: 2.2pt, fill: sd-primary, stroke: none)]]
                #text(font: sd-mono-font, size: 8.2pt, weight: if cur {{ "bold" }} else {{ "regular" }}, fill: if cur {{ sd-primary }} else {{ sd-subtle }})[#if i < 9 [0]#(i + 1)]
                #v(3pt)
                #text(size: s-sz, weight: if cur {{ "bold" }} else {{ "regular" }}, fill: if cur {{ sd-fg }} else {{ sd-subtle }})[#sec]
              ]
            }})
          )
        ]
      ],
    )
  ]
}}

#let assertion-slide(
  nav-content: [],
  hook: [],
  assertion: [],
  footnote: [],
  right-foot: [],
  slide-num: 1,
  total-slides: 1,
  body,
) = {{
  page(margin: 0pt, fill: sd-bg)[
    #block(width: 100%, height: 100%, inset: (left: 42pt, right: 42pt, top: 16pt, bottom: 16pt))[
      #grid(
        columns: (1fr,),
        rows: (auto, 1fr, auto),
        row-gutter: 12pt,
        block(width: 100%)[
          #nav-content
          #if hook != [] [
            #v(5pt)
            #text(size: 9.6pt, fill: sd-accent)[▪  #hook]
          ]
          #v(4pt)
          #text(font: sd-head-font, size: 18.5pt, weight: "bold", fill: sd-fg)[#assertion]
          #v(7pt)
          #line(length: 100%, stroke: 0.6pt + sd-border)
        ],
        align(horizon)[#block(width: 100%)[#body]],
        block(width: 100%)[
          #line(length: 100%, stroke: 0.45pt + sd-border)
          #v(5pt)
          #grid(
            columns: (1fr, auto),
            text(size: 8pt, style: "italic", fill: sd-subtle)[#footnote],
            text(size: 8.5pt, fill: sd-muted)[#right-foot],
          )
        ],
      )
    ]
    #place(bottom + left)[
      #box(width: 100%, height: 2.2pt, fill: sd-border)[
        #box(width: calc.max(3%, 100% * slide-num / calc.max(1, total-slides)), height: 2.2pt, fill: sd-primary)
      ]
    ]
  ]
}}

#let univ-cover-slide(inst: [], title: [], subtitle: [], meta-lines: (), sections: ()) = {{
  page(margin: 0pt, fill: sd-bg)[
    #grid(
      columns: (1fr,),
      rows: (auto, 1fr, auto),
      block(width: 100%, fill: sd-primary, inset: (x: 52pt, y: 18pt))[
        #text(font: sd-head-font, size: 15pt, weight: "bold", fill: white)[CUG  |  #inst]
        #v(3pt)
        #text(size: 8.5pt, fill: rgb("#B8CFE6"), tracking: 0.06em)[CHINA UNIVERSITY OF GEOSCIENCES (WUHAN)  ·  DOCTORAL DISSERTATION DEFENSE]
      ],
      block(width: 100%, height: 100%, inset: (x: 52pt, top: 38pt, bottom: 20pt))[
        #box(inset: (left: 16pt, y: 4pt), stroke: (left: 4pt + sd-primary))[
          #text(font: sd-head-font, size: 26pt, weight: "bold", fill: sd-fg)[#title]
          #if subtitle != [] [
            #v(10pt)
            #text(size: 13pt, style: "italic", fill: sd-muted)[#subtitle]
          ]
        ]
        #v(1fr)
        #line(length: 100%, stroke: 1.2pt + sd-primary)
        #v(2pt)
        #line(length: 100%, stroke: 0.5pt + sd-border)
        #v(10pt)
        #for ln in meta-lines [
          #text(size: 12pt, fill: sd-fg)[#ln] #linebreak()
        ]
      ],
      block(width: 100%, fill: sd-surface, stroke: (top: 0.7pt + sd-border), inset: (x: 52pt, y: 14pt))[
        #if sections.len() > 0 [
          #grid(
            columns: (1fr,) * sections.len(),
            column-gutter: 12pt,
            ..sections.enumerate().map(((i, s)) => [
              #text(font: sd-mono-font, size: 9pt, weight: "bold", fill: sd-primary)[PART #if i < 9 [0]#(i + 1)]
              #v(3pt)
              #text(size: 11.4pt, weight: "bold", fill: sd-fg)[#s]
            ])
          )
        ]
      ],
    )
  ]
}}

#let univ-section-slide(inst: [], num: "01", title: [], subtitle: [], all-sections: (), active-idx: 0) = {{
  page(margin: 0pt, fill: sd-surface)[
    #grid(
      columns: (1fr,),
      rows: (auto, 1fr, auto),
      block(width: 100%, fill: sd-primary, inset: (x: 38pt, y: 12pt))[
        #text(size: 10pt, weight: "bold", fill: white)[CUG  |  #inst]
      ],
      block(width: 100%, height: 100%, inset: (x: 62pt, top: 48pt, bottom: 20pt))[
        #text(font: sd-mono-font, size: 9pt, weight: "bold", fill: sd-primary)[PART #num  /  #if all-sections.len() < 10 [0]#(all-sections.len())]
        #v(4pt)
        #text(font: sd-head-font, size: 52pt, weight: "bold", fill: rgb("#CBD5E1"))[#num]
        #v(4pt)
        #line(length: 56pt, stroke: 2.6pt + sd-primary)
        #v(12pt)
        #text(font: sd-head-font, size: 25pt, weight: "bold", fill: sd-primary)[#title]
        #if subtitle != [] [
          #v(10pt)
          #text(size: 13.5pt, fill: sd-muted)[#subtitle]
        ]
      ],
      block(width: 100%, inset: (x: 62pt, bottom: 30pt, top: 8pt))[
        #line(length: 100%, stroke: 0.6pt + sd-border)
        #v(10pt)
        #if all-sections.len() > 0 [
          #grid(
            columns: (1fr,) * all-sections.len(),
            column-gutter: 12pt,
            ..all-sections.enumerate().map(((i, sec)) => {{
              let cur = i == active-idx
              [
                #if cur [#place(top + left, dy: -11pt)[#rect(width: 85%, height: 2.4pt, fill: sd-primary, stroke: none)]]
                #text(font: sd-mono-font, size: 8.2pt, weight: if cur {{ "bold" }} else {{ "regular" }}, fill: if cur {{ sd-primary }} else {{ sd-subtle }})[#if i < 9 [0]#(i + 1)]
                #v(2pt)
                #text(size: 10pt, weight: if cur {{ "bold" }} else {{ "regular" }}, fill: if cur {{ sd-fg }} else {{ sd-subtle }})[#sec]
              ]
            }})
          )
        ]
      ],
    )
  ]
}}

#let univ-slide(
  left-badge: [],
  nav-items: (),
  active-idx: -1,
  title: [],
  takeaway: none,
  takeaway-size: 13.2pt,
  footnote: [],
  page-str: [],
  body,
) = {{
  page(margin: 0pt, fill: sd-bg)[
    #grid(
      columns: (1fr,),
      rows: (auto, 1fr),
      block(width: 100%, fill: sd-primary, inset: (x: 36pt, y: 10pt))[
        #grid(
          columns: (auto, 1fr),
          align: (left + horizon, right + horizon),
          column-gutter: 14pt,
          text(size: 10.5pt, weight: "bold", fill: white)[#left-badge],
          if nav-items.len() > 0 [
            #grid(
              columns: (1fr,) * nav-items.len(),
              column-gutter: 4pt,
              ..nav-items.enumerate().map(((i, s)) => {{
                let cur = i == active-idx
                align(center)[
                  #text(size: 9.2pt, weight: if cur {{ "bold" }} else {{ "regular" }}, fill: if cur {{ white }} else {{ rgb("#BFD3EA") }})[#if i < 9 [0]#(i + 1) #s]
                  #if cur [#v(1.5pt) #line(length: 78%, stroke: 1.8pt + white)]
                ]
              }})
            )
          ],
        )
      ],
      block(width: 100%, height: 100%, inset: (left: 36pt, right: 36pt, top: 12pt, bottom: 11pt))[
        #grid(
          columns: (1fr,),
          rows: (auto, 1fr, auto),
          row-gutter: 11pt,
          block(width: 100%)[
            #text(font: sd-head-font, size: 17.5pt, weight: "bold", fill: sd-fg)[#title]
            #v(6pt)
            // Accent stub laid over a full-measure hairline: the rule stays inside the text block (the old ltr stack ran 56pt past the margin).
            // below: 0pt so the takeaway gap is only the explicit #v() (a trailing weak spacing collapses anyway when there is no takeaway).
            #block(width: 100%, height: 1.8pt, below: 0pt)[
              #place(horizon + left)[#line(length: 100%, stroke: 0.6pt + sd-border)]
              #place(horizon + left)[#rect(width: 56pt, height: 1.8pt, fill: sd-primary, stroke: none)]
            ]
            // Takeaway line (unit subtitle): one sentence to keep from the slide, behind a thin primary bar.
            #if takeaway != none [
              #v(8pt)
              #block(width: 100%, above: 0pt, inset: (left: 9pt, y: 1.5pt), stroke: (left: 2.2pt + sd-primary))[
                #set par(leading: 0.42em)
                #text(size: takeaway-size, fill: sd-fg)[#takeaway]
              ]
            ]
          ],
          // Body starts at a fixed distance under the title on every slide (was vertically centred, so it jumped between slides).
          // Default block spacing (1.2em) would be added on top of every explicit #v() gap in the layouts below.
          align(top)[#block(width: 100%)[
            #set block(spacing: 0.7em)
            #body
          ]],
          block(width: 100%)[
            #line(length: 100%, stroke: 0.45pt + sd-border)
            #v(4pt)
            #grid(
              columns: (1fr, auto),
              text(size: 9.2pt, fill: sd-muted)[#footnote],
              text(size: 9.6pt, weight: "bold", fill: sd-muted)[#page-str],
            )
          ],
        )
      ],
    )
  ]
}}

#let editorial-pull(title: [], body-content: [], tone-color: sd-primary) = {{
  box(width: 100%, inset: (left: 12pt, y: 2pt), stroke: (left: 2.2pt + tone-color))[
    #if title != [] [
      #text(font: sd-head-font, size: 12.3pt, weight: "bold", fill: tone-color)[#title]
      #v(5pt)
    ]
    #text(size: 12.3pt, fill: sd-fg)[#body-content]
  ]
}}

// Hanging-indent bullet: continuation lines align with the text, not with the marker.
#let sd-bullet(marker-fill: sd-primary, body) = {{
  grid(columns: (auto, 1fr), column-gutter: 0.45em, text(fill: marker-fill, weight: "bold")[▪], body)
}}

// Picture fitted to the region it is laid out in: as wide as allowed, never taller than the region (times frac).
#let sd-fit-image(path, ar, frac: 1.0, align-to: center + top) = {{
  layout(sz => align(align-to, image(path, width: calc.min(sz.width, sz.height * frac * ar))))
}}

// Wide figure across the top, its accompanying block underneath; the figure gets the height the bottom block leaves.
#let sd-figure-over(path, ar, bottom, gap: 9pt, max-frac: 0.80) = {{
  layout(sz => {{
    let bot-h = measure(block(width: sz.width, bottom)).height
    let top-h = calc.max(sz.height * 0.42, calc.min(sz.width / ar, sz.height * max-frac, sz.height - bot-h - 2 * gap - 4pt))
    // A stack adds no paragraph/block spacing between its children, so the heights above add up exactly.
    stack(
      dir: ttb,
      align(center, image(path, height: top-h)),
      v(gap),
      line(length: 100%, stroke: 0.6pt + sd-border),
      v(gap),
      bottom,
    )
  }})
}}

// Two figures side by side (column widths proportional to aspect ratio, so equal heights) over a bottom block;
// the pair gets the height the bottom block leaves, so a table underneath is never squeezed into the footer.
#let sd-dual-over(p0, ar0, p1, ar1, bottom, gutter: 14pt, gap: 9pt) = {{
  layout(sz => {{
    let bot-h = measure(block(width: sz.width, bottom)).height
    let top-h = calc.max(sz.height * 0.30, calc.min((sz.width - gutter) / (ar0 + ar1), sz.height - bot-h - 2 * gap - 4pt))
    stack(
      dir: ttb,
      align(center, grid(columns: (top-h * ar0, top-h * ar1), column-gutter: gutter, align: top,
        image(p0, height: top-h), image(p1, height: top-h))),
      v(gap),
      line(length: 100%, stroke: 0.5pt + sd-border),
      v(gap),
      bottom,
    )
  }})
}}

#let metric-item(value: [], label: [], delta: [], highlight: false) = {{
  block(width: 100%)[
    #text(font: sd-head-font, size: 22pt, weight: "bold", fill: if highlight {{ sd-accent }} else {{ sd-primary }})[#value]
    #v(3pt)
    #text(size: 11.5pt, weight: "bold", fill: sd-fg)[#label]
    #if delta != [] [
      #v(2pt)
      #text(size: 9.5pt, fill: sd-subtle)[#delta]
    ]
  ]
}}

#let code-card(header: "", lang: "python", code-text: "") = {{
  block(width: 100%, fill: sd-surface, stroke: (top: 1.4pt + sd-primary, bottom: 0.6pt + sd-border))[
    #block(width: 100%, inset: (x: 10pt, y: 5pt), stroke: (bottom: 0.5pt + sd-border))[
      #text(size: 8.5pt, weight: "bold", fill: sd-primary, font: sd-mono-font)[#header]
    ]
    #block(width: 100%, inset: 10pt)[
      #text(size: 9.2pt, fill: sd-fg, font: sd-mono-font)[
        #raw(code-text, lang: lang, block: true)
      ]
    ]
  ]
}}
'''


def _img_aspect(p: Path) -> float:
    try:
        with Image.open(p) as im:
            return im.width / max(1, im.height)
    except Exception:
        return 1.6


class TypstTouyingCompiler:
    """Port 3 implementation (v0.2 Editorial Precision): Zero-Box Native Typst + Touying PDF with Universal Inline Math."""

    target_id = "typst"
    ir_min_version = "1.0"

    def __init__(self) -> None:
        self._chart_gen = MatplotlibChartGenerator()
        self._diagram_gen = VectorDiagramGenerator()
        self._math_gen = MathFormulaGenerator()

    def _rel_asset(self, img_path: Path, out_dir: Path) -> str:
        if not img_path.is_file():
            return ""
        assets_sub = out_dir / "_typst_assets"
        assets_sub.mkdir(parents=True, exist_ok=True)
        dest = assets_sub / img_path.name
        if img_path.resolve() != dest.resolve():
            dest.write_bytes(img_path.read_bytes())
        return f"_typst_assets/{img_path.name}"

    def _resolve_asset(self, block: ContentBlock, tokens: ThemeTokens, assets_dir: Path) -> Path | None:
        if block.type == "visual_ref" and block.asset_path:
            cand = Path(block.asset_path)
            if not cand.is_absolute():
                cand = assets_dir / block.asset_path
            return cand if cand.is_file() else None
        if block.type == "chart_spec":
            return Path(self._chart_gen.render(block.spec, tokens, assets_dir / "generated").png_path)
        if block.type == "diagram_spec":
            return Path(self._diagram_gen.render(block.spec, tokens, assets_dir / "generated").png_path)
        return None

    def _render_block_typ(
        self,
        block: ContentBlock,
        tokens: ThemeTokens,
        assets_dir: Path,
        out_dir: Path,
        *,
        horizontal_points: bool = False,
        narrow: bool = False,
        compact_stack: bool = False,
        img_max_h: str | None = None,
        fit_region: bool = False,
    ) -> str:
        if block.type == "key_points":
            items = block.items[:6]
            if horizontal_points and len(items) >= 2:
                cols = min(4, len(items))
                lead_sz = "12.3pt" if cols >= 4 else "12.7pt"
                det_sz = "11.4pt" if cols >= 4 else "12.3pt"
                cells = []
                for idx, it in enumerate(items[:cols]):
                    left_rule = "stroke: (left: 0.6pt + sd-border), inset: (left: 10pt)" if idx > 0 else "inset: 0pt"
                    if isinstance(it, dict):
                        lead = _typ_rich(str(it.get("claim") or it.get("title") or ""))
                        detail = _typ_rich(str(it.get("detail") or it.get("text") or ""))
                        cells.append(f'block(width: 100%, {left_rule})[#text(font: sd-head-font, size: {lead_sz}, weight: "bold", fill: sd-primary)[{lead}] #v(4pt) #text(size: {det_sz}, fill: sd-fg)[{detail}]]')
                    else:
                        cells.append(f'block(width: 100%, {left_rule})[#text(size: {det_sz})[{_typ_rich(str(it))}]]')
                return f"#grid(columns: ({', '.join(['1fr']*cols)}), column-gutter: 12pt, " + ", ".join(cells) + ")"

            parts: list[str] = []
            if block.title:
                parts.append(f'#text(font: sd-head-font, size: 12.3pt, weight: "bold", fill: sd-primary)[{_typ_rich(block.title)}]\n#v(8pt)')
            for it in items:
                if isinstance(it, dict):
                    lead = _typ_rich(str(it.get("claim") or it.get("title") or ""))
                    detail = _typ_rich(str(it.get("detail") or it.get("text") or ""))
                    sep = "：" if (lead and detail) else ""
                    parts.append(f'#block(below: 11pt)[#sd-bullet[#strong[{lead}{sep}]#text(fill: sd-muted)[{detail}]]]')
                else:
                    parts.append(f'#block(below: 11pt)[#sd-bullet[{_typ_rich(str(it))}]]')
            return "\n".join(parts)

        if block.type == "metric_callouts":
            items = [it for it in block.items if isinstance(it, dict)][:4]
            if not items:
                return ""
            if narrow:
                rows_code = []
                for idx, it in enumerate(items):
                    hi = "true" if it.get("highlight") else "false"
                    sep = '#v(6pt)\n#line(length: 100%, stroke: 0.6pt + sd-border)\n#v(8pt)\n' if idx > 0 else ""
                    rows_code.append(
                        f'{sep}#metric-item(value: [{_typ_rich(str(it.get("value", "")))}], label: [{_typ_rich(str(it.get("label", "")))}], delta: [{_typ_rich(str(it.get("delta", "")))}], highlight: {hi})'
                    )
                return "\n".join(rows_code)
            cols = len(items)
            cells = []
            for idx, it in enumerate(items):
                hi = "true" if it.get("highlight") else "false"
                left_s = "stroke: (left: 0.6pt + sd-border), inset: (left: 14pt)" if idx > 0 else "inset: 0pt"
                cells.append(
                    f'block(width: 100%, {left_s})[#metric-item(value: [{_typ_rich(str(it.get("value", "")))}], label: [{_typ_rich(str(it.get("label", "")))}], delta: [{_typ_rich(str(it.get("delta", "")))}], highlight: {hi})]'
                )
            return f"#grid(columns: ({', '.join(['1fr']*cols)}), column-gutter: 16pt, " + ", ".join(cells) + ")"

        if block.type == "table":
            headers = block.headers
            rows = block.rows[:10]
            n_cols = len(headers) if headers else (len(rows[0]) if rows else 0)
            if n_cols == 0:
                return ""
            hi_rows = set(block.highlight_rows)
            # Proportional column widths from visible text length so numeric columns like '3.68 / 11.24' never wrap prematurely!
            if n_cols >= 3:
                scores: list[float] = []
                for c_i in range(n_cols):
                    vals = ([headers[c_i]] if c_i < len(headers) else []) + [str(r[c_i]) for r in rows if c_i < len(r)]
                    mx_v = max((_visible_table_len(v) for v in vals), default=4.0)
                    scores.append(max(5.0, min(28.0, mx_v * (1.14 if c_i == 0 else 1.0))))
                col_spec = ", ".join(f"{sc:.2f}fr" for sc in scores)
            else:
                col_spec = ", ".join(["auto"] + ["1fr"] * (n_cols - 1)) if n_cols > 1 else "1fr"
            dense_tbl = compact_stack or horizontal_points or len(rows) >= 8
            roomy_tbl = not dense_tbl and not narrow and len(rows) <= 6
            # Short tables stacked with other content: still compact rows, but at a readable size.
            medium_tbl = dense_tbl and len(rows) <= 6
            if medium_tbl:
                inset_s, hdr_sz, cell_sz = "(x: 6pt, y: 4.6pt)", "11.6pt", "11.2pt"
            else:
                inset_s = "(x: 5pt, y: 3.4pt)" if dense_tbl else ("(x: 9pt, y: 8pt)" if roomy_tbl else "(x: 8pt, y: 6.5pt)")
                hdr_sz = "10.5pt" if (len(rows) >= 8 and narrow) else ("11pt" if dense_tbl else ("12.7pt" if roomy_tbl else "11.8pt"))
                cell_sz = "10.1pt" if (len(rows) >= 8 and narrow) else ("10.5pt" if dense_tbl else ("12.3pt" if roomy_tbl else "11.4pt"))
            # Prose columns (mostly CJK sentences) flush-left; numeric / short-code columns centred.
            left_cols: list[int] = [0]
            for c_i in range(1, n_cols):
                vals = [str(r[c_i]) for r in rows if c_i < len(r) and str(r[c_i]).strip()]
                cjk_heavy = sum(1 for v in vals if sum(1 for ch in v if ord(ch) > 0x2E80) >= 6)
                if vals and cjk_heavy / len(vals) >= 0.5:
                    left_cols.append(c_i)
            left_arr = "(" + ", ".join(str(c) for c in left_cols) + ("," if len(left_cols) == 1 else "") + ")"
            lines = []
            if block.title:
                t_sz = "11.8pt" if (compact_stack or horizontal_points) else "12.3pt"
                lines.append(f'#text(font: sd-head-font, size: {t_sz}, weight: "bold", fill: sd-primary)[{_typ_rich(block.title)}]\n#v(4pt)')
            lines.append("#table(")
            lines.append(f"  columns: ({col_spec}),")
            lines.append(f"  inset: {inset_s},")
            lines.append("  stroke: (x: none, y: 0.45pt + sd-border),")
            lines.append(f"  align: (col, _) => if col in {left_arr} {{ left + horizon }} else {{ center + horizon }},")
            if headers:
                lines.append("  table.hline(stroke: 1.4pt + sd-fg),")
                hdr_cells = ", ".join(f'table.cell[#strong[#text(size: {hdr_sz})[{_typ_rich(h)}]]]' for h in headers)
                lines.append(f"  table.header({hdr_cells}),")
                lines.append("  table.hline(stroke: 0.9pt + sd-fg),")
            for r_i, row in enumerate(rows):
                is_hi = r_i in hi_rows or (row and "ours" in str(row[0]).lower())
                cells = []
                for c_i in range(n_cols):
                    val = _typ_rich(str(row[c_i]) if c_i < len(row) else "")
                    if is_hi:
                        col_txt = "sd-primary" if c_i == 0 else "sd-fg"
                        cells.append(f'table.cell(fill: sd-accent-soft)[#strong[#text(size: {cell_sz}, fill: {col_txt})[{val}]]]')
                    else:
                        cells.append(f'table.cell[#text(size: {cell_sz})[{val}]]')
                lines.append("  " + ", ".join(cells) + ",")
            lines.append("  table.hline(stroke: 1.4pt + sd-fg),")
            lines.append(")")
            return "\n".join(lines)

        if block.type == "theorem":
            is_sec = block.env_kind in {"Assumption", "Remark"}
            scol = "sd-accent" if is_sec else "sd-primary"
            hdr = _typ_rich(block.env_label or block.title or block.env_kind)
            hdr_sz = "12.3pt"
            txt_sz = "12.3pt"
            prf_sz = "11.4pt"
            pad_xy = "(x: 11pt, y: 9pt)" if narrow else "(x: 13pt, y: 11pt)"
            inner: list[str] = [f'#text(font: sd-head-font, size: {hdr_sz}, weight: "bold", fill: {scol})[{hdr}]']
            if block.body:
                raw_lns = [ln.rstrip() for ln in block.body.strip("\n").split("\n") if ln.strip()]
                para_codes: list[str] = []
                in_bullet = False
                for raw in raw_lns:
                    ln = raw.strip()
                    if ln.startswith("•"):
                        in_bullet = True
                        para_codes.append(f'#text(size: {txt_sz}, fill: sd-fg)[#sd-bullet(marker-fill: {scol})[{_typ_rich(ln.lstrip("•").strip())}]]')
                    elif in_bullet and raw[:1] in {" ", "\t", "\u3000"}:
                        # Indented line under a bullet: same text edge as the bullet's text, tight to it.
                        para_codes.append(f'#v(-2pt)\n#pad(left: 1.05em)[#text(size: {txt_sz}, fill: sd-fg)[{_typ_rich(ln)}]]')
                    else:
                        in_bullet = False
                        para_codes.append(f'#text(size: {txt_sz}, fill: sd-fg)[{_typ_rich(ln)}]')
                paras_typ = "\n#v(4pt)\n".join(para_codes)
                inner.append(f'#v(5pt)\n{paras_typ}')
            if block.latex:
                tm = latex_to_typst_math(block.latex)
                if block.equation_tag:
                    tc = f'#text(font: sd-head-font, size: 8.8pt, style: "italic", fill: sd-subtle)[{_typ_escape(block.equation_tag)}]'
                    inner.append(f'#v(5pt)\n#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {tm} $], [{tc}])')
                else:
                    inner.append(f'#v(5pt)\n#align(center)[$ {tm} $]')
            if block.proof_sketch:
                qed_suffix = " #h(1fr) $square$" if block.show_qed else ""
                inner.append(
                    f'#v(5pt)\n#line(length: 100%, stroke: 0.45pt + sd-border)\n#v(4pt)\n'
                    f'#text(size: {prf_sz}, fill: sd-muted)[{_typ_rich(block.proof_sketch.rstrip(" □"))}{qed_suffix}]'
                )
            return (
                f'#block(width: 100%, inset: {pad_xy}, fill: sd-surface, '
                f'stroke: (left: 2.8pt + {scol}, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border))[\n'
                + "\n".join(inner)
                + "\n]"
            )

        if block.type == "algorithm":
            hdr = _typ_rich(block.title or "Algorithm 1")
            lines = [
                f'#block(width: 100%, inset: (y: 6pt), stroke: (top: 1.5pt + sd-fg, bottom: 1.5pt + sd-fg))[',
                f'  #text(font: sd-head-font, size: 11pt, weight: "bold", fill: sd-fg)[{hdr}]',
                '  #v(4pt)',
                '  #line(length: 100%, stroke: 0.8pt + sd-fg)',
                '  #v(4pt)',
            ]
            if block.algo_inputs:
                lines.append(f'  #text(size: 9.8pt, fill: sd-muted)[*Input:* {_typ_rich(block.algo_inputs)}] #linebreak()')
            if block.algo_outputs:
                lines.append(f'  #text(size: 9.8pt, fill: sd-muted)[*Output:* {_typ_rich(block.algo_outputs)}] #linebreak()')
            if block.algo_inputs or block.algo_outputs:
                lines.append('  #v(3pt) #line(length: 100%, stroke: 0.45pt + sd-border) #v(4pt)')
            for idx, st in enumerate(block.steps[:14], start=1):
                lines.append(
                    f'  #block(below: 4pt)[#text(font: sd-mono-font, size: 9pt, fill: sd-subtle)[{idx:2d}:] #h(6pt) #text(size: 10.2pt, fill: sd-fg)[{_typ_rich(st)}]]'
                )
            lines.append(']')
            return "\n".join(lines)

        if block.type == "formula":
            t_math = latex_to_typst_math(block.latex)
            tag_cell = f'#text(font: sd-head-font, size: 10pt, style: "italic", fill: sd-subtle)[{_typ_escape(block.equation_tag)}]' if block.equation_tag else ""
            if block.equation_tag:
                eq_inner = f'#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {t_math} $], [{tag_cell}])'
            else:
                eq_inner = f'#align(center)[$ {t_math} $]'
            parts = [
                f'#block(width: 100%, inset: (x: 16pt, y: 10pt), fill: sd-surface, stroke: (left: 2.8pt + sd-primary, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border))[{eq_inner}'
                + (f'\n#v(5pt)\n#align(center)[#text(size: 10pt, fill: sd-muted)[{_typ_rich(block.caption)}]]' if (block.caption and not block.highlight_terms) else "")
                + ']'
            ]
            if block.highlight_terms:
                terms = list(block.highlight_terms.items())[:4]
                parts.append("#v(12pt)")
                if not narrow and len(terms) >= 2:
                    cols = min(3, len(terms))
                    cells = []
                    for idx, (term, desc) in enumerate(terms[:cols]):
                        left_s = "stroke: (left: 0.6pt + sd-border), inset: (left: 12pt)" if idx > 0 else "inset: 0pt"
                        cells.append(f'block(width: 100%, {left_s})[#text(size: 11.2pt, fill: sd-accent, weight: "bold")[{_typ_rich(ensure_math_wrapped(term))}] #v(3pt) #text(size: 10.5pt, fill: sd-muted)[{_typ_rich(desc)}]]')
                    parts.append(f"#grid(columns: ({', '.join(['1fr']*cols)}), column-gutter: 16pt, " + ", ".join(cells) + ")")
                else:
                    for term, desc in terms:
                        parts.append(f'#block(below: 7pt)[#text(size: 11pt, fill: sd-accent, weight: "bold")[{_typ_rich(ensure_math_wrapped(term))}] — #text(size: 11pt, fill: sd-muted)[{_typ_rich(desc)}]]')
            return "\n".join(parts)

        if block.type == "code":
            hdr = _typ_str(block.source_ref or block.title or block.language.upper())
            lang = _typ_str(block.language or "python")
            code_clean = "\n".join((block.code or "").splitlines()[:20])
            return f'#code-card(header: "{hdr}", lang: "{lang}", code-text: "{_typ_str(code_clean)}")'

        if block.type in {"callout", "quote"}:
            tc = {"info": "sd-primary", "accent": "sd-accent", "ok": "sd-ok", "warn": "sd-accent"}.get(block.tone, "sd-primary")
            return f'#editorial-pull(title: [{_typ_rich(block.title)}], body-content: [{_typ_rich(block.body)}], tone-color: {tc})'

        if block.type in {"chart_spec", "diagram_spec", "visual_ref"}:
            img_path = self._resolve_asset(block, tokens, assets_dir)
            if not img_path or not img_path.is_file():
                return '#block(width: 100%, inset: 14pt, fill: sd-surface)[Missing visual asset]'
            # Typst PDF cannot embed MP4/MOV/WEBM video directly; display poster_frame_path or clean video card!
            is_video = block.media_type == "video" or img_path.suffix.lower() in {".mp4", ".mov", ".webm", ".avi", ".mkv"}
            if is_video:
                poster = Path(block.poster_frame_path) if block.poster_frame_path else None
                if poster and not poster.is_absolute():
                    poster = assets_dir / poster
                vid_label = f"▶  视频演示：{img_path.name}"
                raw_cap = (block.caption or "").replace("（单击可暂停）", "").strip()
                # The PDF shows the poster frame; it does not need to advertise the PPTX.
                cap_txt = raw_cap if raw_cap else f"{vid_label}（请在 PPTX 中播放）"
                if poster and poster.is_file():
                    rel = self._rel_asset(poster, out_dir)
                    cap_code = f'\n#v(3pt)\n#align(center)[#text(size: 9.6pt, fill: sd-muted)[{_typ_rich(raw_cap)}]]' if raw_cap else ""
                    if fit_region:
                        return f'#sd-fit-image("{_typ_str(rel)}", {_img_aspect(poster):.4f}, frac: {0.92 if raw_cap else 1.0}){cap_code}'
                    max_h = "38%" if compact_stack else ("58%" if horizontal_points else "84%")
                    aln = "center" if (compact_stack or horizontal_points) else "center + horizon"
                    return f'#align({aln})[#image("{_typ_str(rel)}", width: 100%, height: {max_h}, fit: "contain")]{cap_code}'
                return (
                    f'#block(width: 100%, inset: 18pt, fill: sd-surface, stroke: (left: 2.5pt + sd-accent, rest: 0.5pt + sd-border))['
                    f'#align(center)[#text(font: sd-head-font, size: 13pt, weight: "bold", fill: sd-primary)[{_typ_escape(vid_label)}]'
                    f'#v(6pt)#text(size: 10pt, fill: sd-muted)[{_typ_rich(cap_txt)}]]]'
                )
            rel = self._rel_asset(img_path, out_dir)
            cap = f'\n#v(3pt)\n#align(center)[#text(size: 9.6pt, fill: sd-muted)[{_typ_rich(block.caption)}]]' if block.caption else ""
            if fit_region:
                return f'#sd-fit-image("{_typ_str(rel)}", {_img_aspect(img_path):.4f}, frac: {0.92 if block.caption else 1.0}){cap}'
            max_h = img_max_h or ("38%" if compact_stack else ("58%" if horizontal_points else "84%"))
            aln = "center" if (compact_stack or horizontal_points or img_max_h) else "center + horizon"
            return f'#align({aln})[#image("{_typ_str(rel)}", width: 100%, height: {max_h}, fit: "contain")]{cap}'

        if block.type == "references":
            return "\n".join(
                f'#text(size: 10pt, fill: sd-muted)[\\[{idx + 1}\\] {_typ_rich(str(item))}] #v(4pt)'
                for idx, item in enumerate(block.items[:14])
            )
        return ""

    def _render_nav_typ(self, unit: PresentationUnit, ir: PresentationIR) -> str:
        if unit.role == "backup":
            return '#text(size: 8.5pt, weight: "bold", fill: sd-accent, tracking: 0.06em)[BACKUP · Q&A 补充推导]'
        secs = ir.narrative_arc.sections[:6]
        if not secs:
            return f'#text(size: 8.5pt, fill: sd-subtle)[{_typ_escape(ir.meta.title[:56])}]'
        nav_sz = "8.0pt" if len(secs) >= 6 else "8.5pt"
        chunks = []
        for idx, sec in enumerate(secs, start=1):
            cur = sec.id == unit.section_id
            col = "sd-primary" if cur else "sd-subtle"
            wt = '"bold"' if cur else '"regular"'
            chunks.append(f'#text(size: {nav_sz}, weight: {wt}, fill: {col})[{idx:02d} {_typ_escape(sec.title)}]')
        sep = f' #text(size: {nav_sz}, fill: sd-border)[  ›  ] '
        return sep.join(chunks)

    def _render_unit_typ(
        self,
        unit: PresentationUnit,
        ir: PresentationIR,
        tokens: ThemeTokens,
        slide_idx: int,
        total_slides: int,
        sec_map: dict[str, tuple[int, str]],
        assets_dir: Path,
        out_dir: Path,
    ) -> str:
        univ_mode = getattr(ir.meta, "chrome_style", "editorial") == "university_header"
        if unit.role == "cover":
            meta_lines = []
            if ir.meta.authors:
                meta_lines.append(" ｜ ".join(ir.meta.authors))
            aff_v = " ｜ ".join(x for x in (ir.meta.affiliation, ir.meta.venue_or_date) if x)
            if aff_v:
                meta_lines.append(aff_v)
            meta_arr = "(" + ", ".join(f'"{_typ_str(m)}"' for m in meta_lines) + ("," if len(meta_lines) == 1 else "") + ")"
            sec_arr = "(" + ", ".join(f'"{_typ_str(s.title)}"' for s in ir.narrative_arc.sections[:6]) + ("," if len(ir.narrative_arc.sections) == 1 else "") + ")"
            if univ_mode:
                inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip() + "博士学位论文答辩"
                return (
                    f'#univ-cover-slide(\n'
                    f'  inst: [{_typ_escape(inst)}],\n'
                    f'  title: [{_typ_rich(ir.meta.title or unit.assertion)}],\n'
                    f'  subtitle: [{_typ_rich(ir.meta.subtitle or unit.subtitle)}],\n'
                    f'  meta-lines: {meta_arr},\n'
                    f'  sections: {sec_arr},\n'
                    f')\n'
                )
            genre_label = {
                "phd-defense": "DOCTORAL DISSERTATION DEFENSE · 博士学位论文答辩",
                "paper-reading": "LITERATURE READING SEMINAR · 经典学术论文精读研讨",
                "lab-meeting": "LAB GROUP SEMINAR · 课题组学术研讨汇报",
                "conference-oral": "CONFERENCE ORAL PRESENTATION · 国际学术会议口头报告",
                "tech-rfc": "ARCHITECTURE & DESIGN REVIEW · 工程架构评审",
            }.get(ir.meta.genre, ir.meta.genre.upper())
            thesis = ir.narrative_arc.central_question or ir.narrative_arc.thesis_statement
            return (
                f'#title-slide(\n'
                f'  genre: [{_typ_escape(genre_label)}],\n'
                f'  title: [{_typ_rich(ir.meta.title or unit.assertion)}],\n'
                f'  subtitle: [{_typ_rich(ir.meta.subtitle or unit.subtitle)}],\n'
                f'  thesis: [{_typ_rich(thesis)}],\n'
                f'  meta-lines: {meta_arr},\n'
                f'  sections: {sec_arr},\n'
                f')\n'
            )

        if unit.role == "section_divider":
            s_num, s_title = sec_map.get(unit.section_id, (1, unit.assertion))
            all_secs = [s.title for s in ir.narrative_arc.sections[:6]]
            sec_arr = "(" + ", ".join(f'"{_typ_str(s)}"' for s in all_secs) + ("," if len(all_secs) == 1 else "") + ")"
            if univ_mode:
                inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip() + "博士学位论文答辩"
                return (
                    f'#univ-section-slide(\n'
                    f'  inst: [{_typ_escape(inst)}],\n'
                    f'  num: "{s_num:02d}",\n'
                    f'  title: [{_typ_rich(unit.assertion or s_title)}],\n'
                    f'  subtitle: [{_typ_rich(unit.subtitle)}],\n'
                    f'  all-sections: {sec_arr},\n'
                    f'  active-idx: {max(0, s_num - 1)},\n'
                    f')\n'
                )
            return (
                f'#section-slide(\n'
                f'  num: "{s_num:02d}",\n'
                f'  title: [{_typ_rich(s_title)}],\n'
                f'  subtitle: [{_typ_rich(unit.question_hook or unit.subtitle)}],\n'
                f'  all-sections: {sec_arr},\n'
                f'  active-idx: {max(0, s_num - 1)},\n'
                f')\n'
            )

        intent = unit.layout_intent
        if (
            not univ_mode
            and intent == "visual_dominant_split"
            and len(unit.blocks) == 2
            and unit.blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
            and unit.blocks[1].type == "key_points"
        ):
            p = self._resolve_asset(unit.blocks[0], tokens, assets_dir)
            if p and p.is_file() and _img_aspect(p) >= 1.95:
                intent = "visual_top_columns_bottom"

        def _static_img(blk: ContentBlock) -> tuple[str, float] | None:
            """(relative path, aspect) for a still picture block; None for videos / missing assets / non-visuals."""
            if blk.type not in {"visual_ref", "diagram_spec", "chart_spec"} or blk.media_type == "video":
                return None
            p = self._resolve_asset(blk, tokens, assets_dir)
            if not p or not p.is_file() or p.suffix.lower() in {".mp4", ".mov", ".webm", ".avi", ".mkv"}:
                return None
            return self._rel_asset(p, out_dir), _img_aspect(p)

        # Same rule as the PPTX engine: a wide figure (aspect >= 2) goes on top at full width, points in columns below.
        if (
            univ_mode
            and intent == "figure_left_bullets_right"
            and len(unit.blocks) == 2
            and unit.blocks[1].type == "key_points"
            and 2 <= len(unit.blocks[1].items) <= 4
            and (_static_img(unit.blocks[0]) or ("", 0.0))[1] >= 2.0
        ):
            intent = "visual_top_columns_bottom"

        col_align = "top" if univ_mode else "horizon"

        def _card_row(cells: list[str], cols: int, *, gutter: str = "11pt", inset: str = "(x: 10pt, y: 7pt)", spine: str = "2.8pt") -> str:
            """Equal-height card row: fill/stroke live on the grid cells, so every card stretches to the tallest one."""
            col_spec = ", ".join(["1fr"] * cols)
            return (
                f"#grid(columns: ({col_spec}), column-gutter: {gutter}, inset: {inset}, fill: sd-surface, align: top,\n"
                f"  stroke: (left: {spine} + sd-primary, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border),\n  "
                + ",\n  ".join(cells)
                + "\n)"
            )

        if len(unit.blocks) == 0:
            body_code = ""
        elif len(unit.blocks) == 1:
            body_code = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, fit_region=univ_mode)
        elif intent == "figure_left_bullets_right":
            left = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, fit_region=univ_mode)
            right = "\n#v(10pt)\n".join(self._render_block_typ(b, tokens, assets_dir, out_dir, narrow=True) for b in unit.blocks[1:])
            if univ_mode and unit.blocks[1].type == "theorem":
                cols = "(1.15fr, 1fr)"  # a theorem needs the width more than the (usually squarish) figure does
            else:
                cols = "(1.82fr, 1fr)" if univ_mode else "(1.78fr, 1fr)"
            body_code = f"#grid(columns: {cols}, column-gutter: 20pt, align: {col_align},\n  [{left}],\n  block(width: 100%, stroke: (left: 0.6pt + sd-border), inset: (left: 14pt))[{right}],\n)"
        elif intent == "top_banner_split":
            top_img = _static_img(unit.blocks[0]) if univ_mode else None
            is_top_vis = unit.blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
            bot_blks = unit.blocks[1:]
            both_tables = len(bot_blks) >= 2 and bot_blks[0].type == "table" and bot_blks[1].type == "table"
            single_bot_table = len(bot_blks) == 1 and bot_blks[0].type == "table"
            if len(bot_blks) == 1:
                bot = self._render_block_typ(bot_blks[0], tokens, assets_dir, out_dir, compact_stack=single_bot_table, fit_region=univ_mode)
            else:
                b0_is_vis = bot_blks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
                b0 = self._render_block_typ(
                    bot_blks[0], tokens, assets_dir, out_dir,
                    horizontal_points=(bot_blks[0].type in {"visual_ref", "table"}) and not (univ_mode and b0_is_vis),
                    compact_stack=(bot_blks[0].type == "table"),
                    fit_region=(univ_mode and b0_is_vis),
                )
                b1 = self._render_block_typ(
                    bot_blks[1], tokens, assets_dir, out_dir, narrow=(bot_blks[1].type != "table"), horizontal_points=(bot_blks[1].type == "table"), compact_stack=(bot_blks[1].type == "table")
                )
                if both_tables:
                    c0 = max(2, len(bot_blks[0].headers))
                    c1 = max(2, len(bot_blks[1].headers))
                    cols_s = f"({c0}fr, {c1}fr)"
                elif b0_is_vis:
                    cols_s = "(1.55fr, 1fr)" if univ_mode else "(1.25fr, 1fr)"
                elif bot_blks[0].type == "table":
                    cols_s = "(1.25fr, 1fr)"
                else:
                    cols_s = "(1fr, 1fr)"
                bot = f"#grid(columns: {cols_s}, column-gutter: 18pt, align: top,\n  [{b0}],\n  [{b1}],\n)"
            if top_img is not None:
                # Wide figure on top gets whatever height the bottom row leaves.
                body_code = f'#sd-figure-over("{_typ_str(top_img[0])}", {top_img[1]:.4f}, [{bot}])'
            else:
                top_img_h = "41%" if both_tables else ("59%" if single_bot_table else ("46%" if any(b.type == "table" for b in bot_blks) else None))
                top = self._render_block_typ(
                    unit.blocks[0], tokens, assets_dir, out_dir,
                    horizontal_points=is_top_vis,
                    compact_stack=(is_top_vis and (both_tables or any(b.type == "table" for b in bot_blks))),
                    img_max_h=(top_img_h if is_top_vis else None),
                )
                if univ_mode and len(bot_blks) >= 2:
                    # Banner (formula / callout) on top; the figure+points row fills the rest of the body.
                    body_code = f"{top}\n#v(8pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(8pt)\n#block(height: 1fr)[{bot}]"
                else:
                    body_code = f"{top}\n#v(6pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(6pt)\n{bot}"
        elif intent == "theorem_left_visual_right":
            left = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, narrow=True)
            r_blks = unit.blocks[1:]
            r_img = _static_img(r_blks[0]) if (univ_mode and r_blks) else None
            if len(r_blks) == 1:
                right = self._render_block_typ(r_blks[0], tokens, assets_dir, out_dir, horizontal_points=True, fit_region=univ_mode)
            elif r_img is not None:
                r1 = self._render_block_typ(r_blks[1], tokens, assets_dir, out_dir, narrow=True)
                right = f'#sd-figure-over("{_typ_str(r_img[0])}", {r_img[1]:.4f}, [{r1}], max-frac: 0.62)'
            else:
                r0 = self._render_block_typ(r_blks[0], tokens, assets_dir, out_dir, horizontal_points=True, compact_stack=True)
                r1 = self._render_block_typ(r_blks[1], tokens, assets_dir, out_dir, narrow=True)
                right = f"{r0}\n#v(8pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(8pt)\n{r1}"
            body_code = f"#grid(columns: (1.12fr, 1fr), column-gutter: 18pt, align: {col_align},\n  [{left}],\n  [{right}],\n)"
        elif intent == "dual_visuals_plus_note":
            has_note = len(unit.blocks) >= 3
            im0 = _static_img(unit.blocks[0]) if univ_mode else None
            im1 = _static_img(unit.blocks[1]) if univ_mode else None
            if im0 is not None and im1 is not None:
                # Column widths proportional to aspect ratio, so both figures come out the same height.
                top = (
                    f'#grid(columns: ({im0[1]:.4f}fr, {im1[1]:.4f}fr), column-gutter: 14pt, align: top,\n'
                    f'  image("{_typ_str(im0[0])}", width: 100%),\n  image("{_typ_str(im1[0])}", width: 100%),\n)'
                )
            else:
                v0 = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, horizontal_points=True)
                v1 = self._render_block_typ(unit.blocks[1], tokens, assets_dir, out_dir, horizontal_points=True)
                top = f"#grid(columns: (1.08fr, 1fr), column-gutter: 14pt, align: horizon,\n  [{v0}],\n  [{v1}],\n)"
            if has_note and im0 is not None and im1 is not None:
                # A table stacked under the figures uses the compact row style, as other stacked tables do.
                nt = self._render_block_typ(
                    unit.blocks[2], tokens, assets_dir, out_dir, compact_stack=(unit.blocks[2].type == "table")
                )
                body_code = (
                    f'#sd-dual-over("{_typ_str(im0[0])}", {im0[1]:.4f}, "{_typ_str(im1[0])}", {im1[1]:.4f}, [{nt}])'
                )
            elif has_note:
                nt = self._render_block_typ(unit.blocks[2], tokens, assets_dir, out_dir)
                body_code = f"{top}\n#v(10pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(8pt)\n{nt}"
            else:
                body_code = top
        elif intent == "grid_2x2":
            title_sz, body_sz = ("13.2pt", "12.3pt") if univ_mode else ("11.2pt", "10.8pt")
            cards = []
            for blk in unit.blocks[:4]:
                t_s = _typ_rich(blk.title or blk.env_label)
                b_s = _typ_rich(blk.body)
                cards.append(
                    f'[#text(font: sd-head-font, size: {title_sz}, weight: "bold", fill: sd-primary)[{t_s}]'
                    f'\n#v(6pt)\n#text(size: {body_sz}, fill: sd-fg)[{b_s}]]'
                )
            grid_code = (
                "#grid(columns: (1fr, 1fr), column-gutter: 16pt, row-gutter: 14pt, inset: (x: 14pt, y: 12pt), fill: sd-surface, align: top,\n"
                "  stroke: (left: 3pt + sd-primary, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border),\n  "
                + ",\n  ".join(cards)
                + "\n)"
            )
            body_code = f"#v(1fr)\n{grid_code}\n#v(2.2fr)" if univ_mode else grid_code
        elif intent == "table_top_summary_bottom":
            top = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, compact_stack=True)
            if len(unit.blocks) >= 2:
                bot = self._render_block_typ(unit.blocks[1], tokens, assets_dir, out_dir)
                body_code = f"{top}\n#v(8pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(6pt)\n{bot}"
            else:
                body_code = top
        elif intent == "timeline_plus_5grid":
            # Top 4-stage horizontal timeline bar + bottom 5-card literature panorama (3 top + 2 bottom)
            st_t_sz, st_d_sz = ("11.4pt", "10.5pt") if univ_mode else ("9.8pt", "8.6pt")
            br_lead_sz, br_sub_sz, br_det_sz = ("11.8pt", "9.6pt", "11pt") if univ_mode else ("10.2pt", "8.4pt", "9.5pt")
            stages = unit.blocks[0].items[:4]
            stage_fills = ('rgb("#F1F5F9")', 'rgb("#E6EFF8")', 'rgb("#D5E4F4")', 'sd-primary')
            stage_cells = []
            for idx, st in enumerate(stages):
                if idx > 0:
                    stage_cells.append('align(center + horizon)[#text(size: 13pt, weight: "bold", fill: sd-primary)[→]]')
                is_last = idx == len(stages) - 1
                fg_t = "white" if is_last else "sd-primary"
                fg_d = "white" if is_last else "sd-fg"
                if isinstance(st, dict):
                    t_s = _typ_rich(str(st.get("claim") or st.get("title") or ""))
                    d_s = _typ_rich(str(st.get("detail") or st.get("text") or ""))
                else:
                    t_s, d_s = _typ_rich(str(st)), ""
                stage_cells.append(
                    f'[#text(font: sd-head-font, size: {st_t_sz}, weight: "bold", fill: {fg_t})[{t_s}]'
                    + (f'\n#v(2pt)\n#text(size: {st_d_sz}, fill: {fg_d})[{d_s}]' if d_s else "")
                    + ']'
                )
            n_cells = len(stage_cells)
            col_tpl = ", ".join(["1fr" if i % 2 == 0 else "auto" for i in range(n_cells)])
            fills = "(" + ", ".join(stage_fills[min(i, 3)] for i in range(len(stages))) + ("," if len(stages) == 1 else "") + ")"
            last_i = n_cells - 1
            top_bar = (
                f"#grid(columns: ({col_tpl}), column-gutter: 6pt, align: (x, _) => if calc.odd(x) {{ center + horizon }} else {{ left + top }},\n"
                f"  inset: (x, _) => if calc.odd(x) {{ 0pt }} else {{ (x: 9pt, y: 7pt) }},\n"
                f"  fill: (x, _) => if calc.odd(x) {{ none }} else {{ {fills}.at(calc.quo(x, 2)) }},\n"
                f"  stroke: (x, _) => if calc.odd(x) or x == {last_i} {{ none }} else {{ 0.6pt + sd-border }},\n  "
                + ",\n  ".join(stage_cells)
                + "\n)"
            )
            branches = unit.blocks[1].items[:5] if len(unit.blocks) >= 2 else []

            def _branch_cell(it: Any) -> str:
                if isinstance(it, dict):
                    lead = _typ_rich(str(it.get("claim") or it.get("title") or ""))
                    sub = _typ_rich(str(it.get("sub") or it.get("refs") or ""))
                    det = _typ_rich(str(it.get("detail") or it.get("text") or ""))
                else:
                    lead, sub, det = _typ_rich(str(it)), "", ""
                return (
                    f'[#text(font: sd-head-font, size: {br_lead_sz}, weight: "bold", fill: sd-primary)[{lead}]'
                    + (f'\n#v(3pt)\n#text(size: {br_sub_sz}, fill: sd-muted)[{sub}]' if sub else "")
                    + (f'\n#v(4pt)\n#text(size: {br_det_sz}, fill: sd-fg)[{det}]' if det else "")
                    + ']'
                )

            row1 = _card_row([_branch_cell(it) for it in branches[:3]], 3)
            row2 = _card_row([_branch_cell(it) for it in branches[3:5]], 2) if len(branches) > 3 else ""
            bot_grid = row1 + (f"\n#v(8pt)\n{row2}" if row2 else "")
            body_code = f"{top_bar}\n#v(6pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(6pt)\n{bot_grid}"
        elif intent == "table_plus_2x2":
            # Top compact academic table + bottom 2x2 numbered scientific questions grid
            q_t_sz, q_d_sz = ("12.3pt", "11.4pt") if univ_mode else ("10.0pt", "9.4pt")
            top_tbl = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, compact_stack=True)
            q_items = unit.blocks[1].items[:4] if len(unit.blocks) >= 2 else []
            q_cells = []
            for it in q_items:
                if isinstance(it, dict):
                    qt = _typ_rich(str(it.get("claim") or it.get("title") or ""))
                    qd = _typ_rich(str(it.get("detail") or it.get("text") or ""))
                else:
                    qt, qd = "", _typ_rich(str(it))
                q_cells.append(
                    f'[#text(font: sd-head-font, size: {q_t_sz}, weight: "bold", fill: sd-primary)[{qt}]'
                    f'\n#v(4pt)\n#text(size: {q_d_sz}, fill: sd-fg)[{qd}]]'
                )
            q_grid = (
                "#grid(columns: (1fr, 1fr), column-gutter: 12pt, row-gutter: 8pt, inset: (x: 11pt, y: 7pt), fill: sd-surface, align: top,\n"
                "  stroke: (left: 2.8pt + sd-primary, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border),\n  "
                + ",\n  ".join(q_cells)
                + "\n)"
            )
            body_code = f"{top_tbl}\n#v(8pt)\n#line(length: 100%, stroke: 0.5pt + sd-border)\n#v(8pt)\n{q_grid}"
        elif intent == "visual_top_columns_bottom":
            has_bottom_table = unit.blocks[1].type == "table"
            top_img = _static_img(unit.blocks[0]) if univ_mode else None
            bot = self._render_block_typ(
                unit.blocks[1], tokens, assets_dir, out_dir, horizontal_points=True, compact_stack=has_bottom_table
            )
            if top_img is not None:
                body_code = f'#sd-figure-over("{_typ_str(top_img[0])}", {top_img[1]:.4f}, [{bot}])'
            else:
                top = self._render_block_typ(
                    unit.blocks[0], tokens, assets_dir, out_dir, horizontal_points=True, compact_stack=has_bottom_table
                )
                vgap = "4pt" if has_bottom_table else "10pt"
                body_code = f'{top}\n#v({vgap})\n#line(length: 100%, stroke: 0.6pt + sd-border)\n#v({vgap})\n{bot}'
        elif intent in {"visual_dominant_split", "table_plus_takeaways"}:
            left = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, fit_region=univ_mode)
            right = "\n#v(12pt)\n".join(self._render_block_typ(b, tokens, assets_dir, out_dir, narrow=True) for b in unit.blocks[1:])
            r_wrap = f'block(width: 100%, stroke: (left: 0.6pt + sd-border), inset: (left: 16pt))[{right}]' if intent == "table_plus_takeaways" else f'[{right}]'
            body_code = f"#grid(columns: (1.62fr, 1fr), column-gutter: 22pt, align: {col_align},\n  [{left}],\n  {r_wrap},\n)"
        elif intent in {"two_column_compare", "code_plus_architecture"}:
            left = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, narrow=True)
            right = "\n#v(12pt)\n".join(self._render_block_typ(b, tokens, assets_dir, out_dir, narrow=True) for b in unit.blocks[1:])
            grid_code = f"#grid(columns: (1fr, 1fr), column-gutter: 24pt, align: {col_align},\n  [{left}],\n  block(width: 100%, stroke: (left: 0.6pt + sd-border), inset: (left: 18pt))[{right}],\n)"
            # University mode: both columns share one top edge; the pair sits a little above the vertical centre.
            body_code = f"#v(1fr)\n{grid_code}\n#v(2.2fr)" if univ_mode else grid_code
        elif intent in {"formula_plus_intuition", "metrics_grid"}:
            is_top_visual = unit.blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
            has_thm = any(b.type == "theorem" for b in unit.blocks[1:])
            top = self._render_block_typ(
                unit.blocks[0],
                tokens,
                assets_dir,
                out_dir,
                horizontal_points=is_top_visual,
                compact_stack=(is_top_visual and has_thm),
            )
            rest = [self._render_block_typ(b, tokens, assets_dir, out_dir, narrow=(len(unit.blocks) > 2)) for b in unit.blocks[1:]]
            if len(rest) == 1:
                bottom = rest[0]
            else:
                cols = ", ".join(["1fr"] * len(rest))
                bottom = f"#grid(columns: ({cols}), column-gutter: 20pt,\n  " + ",\n  ".join(f"[{r}]" for r in rest) + "\n)"
            if is_top_visual:
                body_code = f"{top}\n#v(8pt)\n#line(length: 100%, stroke: 0.6pt + sd-border)\n#v(10pt)\n{bottom}"
            else:
                body_code = f"{top}\n#v(18pt)\n{bottom}"
        else:
            left = self._render_block_typ(unit.blocks[0], tokens, assets_dir, out_dir, narrow=True)
            right = self._render_block_typ(unit.blocks[1], tokens, assets_dir, out_dir, narrow=True)
            body_code = f"#grid(columns: (1fr, 1fr), column-gutter: 22pt, align: {col_align},\n  [{left}],\n  [{right}],\n)"

        footnote = "  ·  ".join(unit.footnote_citations[:3])
        if univ_mode:
            inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip()
            secs = ir.narrative_arc.sections[:6]
            sec_idx_map = {sec.id: i for i, sec in enumerate(secs)}
            sec_name_map = {sec.id: sec.title for sec in secs}
            if unit.role == "backup":
                left_b = f"CUG  |  {inst} · Q&A 补充材料"
                act_i = -1
                bak_idx = sum(1 for u in ir.units[:slide_idx] if u.role == "backup")
                p_str = f"B{bak_idx}  |  {slide_idx:02d} / {total_slides:02d}"
            else:
                cname = sec_name_map.get(unit.section_id, "")
                left_b = f"CUG  |  {inst}" + (f" · {cname}" if cname else "")
                act_i = sec_idx_map.get(unit.section_id, -1)
                main_tot = sum(1 for u in ir.units if u.role != "backup")
                p_str = f"{slide_idx:02d} / {main_tot:02d}"
            nav_arr = "(" + ", ".join(f'"{_typ_str(s.title[:6])}"' for s in secs) + ("," if len(secs) == 1 else "") + ")"
            takeaway = (unit.subtitle or "").strip() if unit.role in {"main", "backup"} else ""
            tk_arg = ""
            if takeaway:
                tk_size = "13.2pt" if _em_width(takeaway) <= 56.0 else "12.3pt"
                tk_arg = f'  takeaway: [{_typ_rich(takeaway)}],\n  takeaway-size: {tk_size},\n'
            return (
                f'#univ-slide(\n'
                f'  left-badge: [{_typ_escape(left_b)}],\n'
                f'  nav-items: {nav_arr},\n'
                f'  active-idx: {act_i},\n'
                f'  title: [{_typ_rich(unit.assertion)}],\n'
                f'{tk_arg}'
                f'  footnote: [{_typ_rich(footnote)}],\n'
                f'  page-str: [{_typ_escape(p_str)}],\n'
                f')[\n{body_code}\n]\n'
            )

        nav_typ = self._render_nav_typ(unit, ir)
        r_foot = f"{_typ_rich(unit.transition_cue)}   |   {slide_idx:02d} / {total_slides:02d}" if unit.transition_cue else f"{slide_idx:02d} / {total_slides:02d}"

        return (
            f'#assertion-slide(\n'
            f'  nav-content: [{nav_typ}],\n'
            f'  hook: [{_typ_rich(unit.question_hook)}],\n'
            f'  assertion: [{_typ_rich(unit.assertion)}],\n'
            f'  footnote: [{_typ_rich(footnote)}],\n'
            f'  right-foot: [{r_foot}],\n'
            f'  slide-num: {slide_idx},\n'
            f'  total-slides: {total_slides},\n'
            f')[\n{body_code}\n]\n'
        )

    def compile(
        self,
        ir: PresentationIR,
        theme: ThemePack,
        assets_dir: Path,
        out_dir: Path,
    ) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        tokens = theme.tokens
        warnings: list[str] = []

        lib_path = out_dir / "_scholar_touying.typ"
        lib_path.write_text(
            _bundled_touying_lib(tokens, ir.meta.aspect_ratio, getattr(ir.meta, "chrome_style", "editorial")),
            encoding="utf-8",
        )

        sec_map = {sec.id: (idx + 1, sec.title) for idx, sec in enumerate(ir.narrative_arc.sections)}
        total = len(ir.units)

        header_lines = [
            f"// Generated by ScholarDeck v0.2 Editorial Dual-Engine (Typst Touying) — Deck: {ir.deck_id}",
            '#import "_scholar_touying.typ": *',
            "#show: scholar-init",
            "",
        ]
        if ir.meta.touying_mode == "universe":
            header_lines.insert(1, '// Optional upstream Touying: #import "@preview/touying:0.6.1": *')

        slides_typ = [
            self._render_unit_typ(unit, ir, tokens, idx, total, sec_map, assets_dir, out_dir)
            for idx, unit in enumerate(ir.units, start=1)
        ]

        typ_path = out_dir / f"{ir.deck_id}.typ"
        pdf_path = out_dir / f"{ir.deck_id}.pdf"
        typ_source = "\n".join(header_lines + slides_typ)
        typ_path.write_text(typ_source, encoding="utf-8")

        try:
            pdf_bytes = compile_typst_file(typ_path, root=out_dir)
        except Exception as exc:
            warnings.append(f"Initial Typst compile failed ({exc}); retried with per-formula safe fallback.")
            safe_source = re.sub(r"\$([^$\n]+)\$", lambda m: f'`{m.group(1).strip()}`', typ_source)
            typ_path.write_text(safe_source, encoding="utf-8")
            pdf_bytes = compile_typst_file(typ_path, root=out_dir)

        try:
            pdf_path.write_bytes(pdf_bytes)
        except PermissionError:
            for ver in range(2, 100):
                cand = out_dir / f"{ir.deck_id}_v{ver}.pdf"
                try:
                    cand.write_bytes(pdf_bytes)
                    warnings.append(f"'{pdf_path.name}' is locked by a PDF viewer; saved to '{cand.name}'.")
                    pdf_path = cand
                    break
                except PermissionError:
                    continue
            else:
                raise

        slide_count = 0
        try:
            doc = fitz.open(str(pdf_path))
            slide_count = len(doc)
            doc.close()
        except Exception:
            slide_count = total

        return BuildArtifact(
            target="typst",
            output_path=str(pdf_path),
            source_path=str(typ_path),
            slide_count=slide_count,
            warnings=warnings,
            metadata={"touying_mode": ir.meta.touying_mode, "theme_id": theme.id},
        )
