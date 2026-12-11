"""Generate the interactive light/dark Spreadsheet GitHub profile README and SVGs."""

from __future__ import annotations

import argparse
import html
import os
from pathlib import Path
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT_DIR = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from build_profile import (  # noqa: E402
    FALLBACK_DESCRIPTIONS,
    MONO_FONT,
    PROJECTS,
    SANS_FONT,
    STACK_GROUPS,
    api_request,
    discrete_typing_values,
    fetch_github_data,
    load_icon_paths,
    render_icon,
    wrap_lines,
)

PALETTES: dict[str, dict[str, str]] = {
    "light": {
        "bg": "#ffffff",
        "title_bar": "#217346",
        "title_bar_text": "#ffffff",
        "title_bar_sub": "#d9efe2",
        "formula_bar": "#ffffff",
        "box_border": "#d0d7de",
        "header_bg": "#f3f2f1",
        "header_text": "#605e5c",
        "grid": "#e1dfdd",
        "text": "#1f2328",
        "muted": "#605e5c",
        "icon": "#1f2328",
        "accent": "#107c41",
        "accent2": "#21a366",
        "sel_fill": "#107c41",
        "sel_opacity": "0.08",
        "active_hdr_bg": "#e1f0e8",
        "active_hdr_text": "#107c41",
        "merged_bg": "#f8faf9",
        "outer_border": "#d0d7de",
        "green_val": "#107c41",
        "status_bg": "#f3f2f1",
        "status_text": "#605e5c",
        "status_accent": "#107c41",
        "btn_bg": "#107c41",
        "btn_fill_opacity": "1",
        "btn_text": "#ffffff",
        "btn_border": "#107c41",
        "demo_tab_bg": "#107c41",
        "demo_tab_text": "#ffffff",
        "demo_tab_border": "#107c41",
    },
    "dark": {
        "bg": "#0b0f0d",
        "title_bar": "#111814",
        "title_bar_text": "#e6edf3",
        "title_bar_sub": "#6b7d73",
        "formula_bar": "#0e1411",
        "box_border": "#1c2420",
        "header_bg": "#111814",
        "header_text": "#6b7d73",
        "grid": "#1c2420",
        "text": "#e6edf3",
        "muted": "#8b949e",
        "icon": "#c9d1d9",
        "accent": "#33c481",
        "accent2": "#21a366",
        "sel_fill": "#21a366",
        "sel_opacity": "0.08",
        "active_hdr_bg": "#13251b",
        "active_hdr_text": "#33c481",
        "merged_bg": "#0f1713",
        "outer_border": "#1c2420",
        "green_val": "#33c481",
        "status_bg": "#111814",
        "status_text": "#6b7d73",
        "status_accent": "#33c481",
        "btn_bg": "#21a366",
        "btn_fill_opacity": "0.15",
        "btn_text": "#33c481",
        "btn_border": "#33c481",
        "demo_tab_bg": "#13251b",
        "demo_tab_text": "#33c481",
        "demo_tab_border": "#33c481",
    },
}


def fetch_all_repos(username: str, token: str | None) -> list[dict[str, str | int]]:
    """Fetch every owned, public, non-fork repo (excluding profile repo), newest pushed first."""
    repos = api_request(
        f"https://api.github.com/users/{username}/repos?sort=pushed&per_page=100&type=owner",
        token,
    )
    assert isinstance(repos, list)
    owned = [
        r
        for r in repos
        if not r.get("fork")
        and not r.get("private")
        and r.get("name", "").lower() != username.lower()
    ]
    owned.sort(key=lambda r: r.get("pushed_at") or "", reverse=True)

    result: list[dict[str, str | int]] = []
    for r in owned:
        name = r["name"]
        raw_desc = (r.get("description") or "").strip()
        desc = " ".join((raw_desc or FALLBACK_DESCRIPTIONS.get(name, "—")).split())
        if len(desc) > 90:
            desc = desc[:89].rstrip(" ,;:-") + "…"
        pushed = (r.get("pushed_at") or "")[:10] or "—"
        result.append(
            {
                "name": name,
                "url": r["html_url"],
                "lang": r.get("language") or "—",
                "stars": int(r.get("stargazers_count", 0)),
                "pushed": pushed,
                "desc": desc,
            }
        )
    return result


def render_hero(theme: str, data: dict) -> str:
    """Render interactive ghost-user animated spreadsheet hero SVG (1000x376)."""
    p = PALETTES[theme]
    intro_formula = '=AUTOMATE("the boring stuff")'
    f_vals, f_times = discrete_typing_values(intro_formula, 7.8, padding=3.0)
    f_x_vals = ";".join(f"{132 + float(v):.1f}" for v in f_vals.split(";"))

    col_bounds = [40, 84, 252, 420, 588, 756, 924, 962, 1000]
    col_letters = ["A", "B", "C", "D", "E", "F", "G", "H"]
    row_bounds = [72, 98, 126, 160, 194, 228, 264, 332, 348]
    row_centers = [116, 147, 181, 215, 250, 302]

    stat_cells = [
        (84, "=COUNT(repos)", str(data["public_repos"]), p["text"]),
        (252, "=SUM(stars)", str(data["total_stars"]), p["text"]),
        (420, "=YEAR(joined)", data["since"], p["text"]),
    ]
    if data["commits"] is not None:
        stat_cells.append((588, "=CONTRIB(365)", str(data["commits"]), p["green_val"]))
        e6_formula = "=CONTRIB(365)"
        e6_status = f"Sum: {data['commits']}"
    else:
        stat_cells.append((588, "=FOCUS()", "AUTOMATE", p["green_val"]))
        e6_formula = "=FOCUS()"
        e6_status = "Value: AUTOMATE"
    stat_cells.append((756, "=STATUS()", "ONLINE", p["green_val"]))

    stats_svg = "".join(
        f'<text x="{sx + 12}" y="284" font-family="{MONO_FONT}" font-size="10.5" fill="{p["muted"]}">{html.escape(expr)}</text>'
        f'<text x="{sx + 12}" y="317" font-family="{SANS_FONT}" font-size="25" font-weight="700" fill="{val_col}">{html.escape(val)}</text>'
        for sx, expr, val, val_col in stat_cells
    )

    row5_cells = [
        (84, "Languages", p["muted"], "600"),
        (252, "TypeScript", p["text"], "600"),
        (420, "Python", p["text"], "600"),
        (588, "VBA / Excel", p["text"], "600"),
        (756, "Shell / JS", p["text"], "600"),
    ]
    row5_svg = "".join(
        f'<text x="{cx + 12}" y="250" font-family="{MONO_FONT}" font-size="12.5" font-weight="{fw}" fill="{fc}">{html.escape(txt)}</text>'
        for cx, txt, fc, fw in row5_cells
    )

    # 7 ghost-user steps: (ref, formula, status, sel_rect, col_hl(x,w), row_hl(y,h))
    steps = [
        ("B2:F3", '=AUTOMATE("the boring stuff")', "Ready", (84, 126, 840, 68), (84, 840), (126, 68)),
        ("B6", "=COUNT(repos)", f"Count: 1   Sum: {data['public_repos']}", (84, 264, 168, 68), (84, 168), (264, 68)),
        ("C6", "=SUM(stars)", f"Sum: {data['total_stars']}", (252, 264, 168, 68), (252, 168), (264, 68)),
        ("D6", "=YEAR(joined)", f"Value: {data['since']}", (420, 264, 168, 68), (420, 168), (264, 68)),
        ("E6", e6_formula, e6_status, (588, 264, 168, 68), (588, 168), (264, 68)),
        ("C5:F5", '={"TypeScript","Python","VBA","Shell"}', "Count: 4", (252, 228, 672, 36), (252, 672), (228, 36)),
        ("B4:F4", "=ROLE()", "Ready", (84, 194, 840, 34), (84, 840), (194, 34)),
    ]

    n = len(steps)
    kt = ";".join(f"{i / n:.4f}" for i in range(n))
    dur = "14s"
    begin = "2s"

    sel_x = ";".join(str(s[3][0]) for s in steps)
    sel_y = ";".join(str(s[3][1]) for s in steps)
    sel_w = ";".join(str(s[3][2]) for s in steps)
    sel_h = ";".join(str(s[3][3]) for s in steps)

    hnd_x = ";".join(str(s[3][0] + s[3][2] - 3) for s in steps)
    hnd_y = ";".join(str(s[3][1] + s[3][3] - 3) for s in steps)

    col_hl_x = ";".join(str(s[4][0]) for s in steps)
    col_hl_w = ";".join(str(s[4][1]) for s in steps)
    row_hl_y = ";".join(str(s[5][0]) for s in steps)
    row_hl_h = ";".join(str(s[5][1]) for s in steps)

    # Loop text elements for Name Box, Formula Bar, Status Bar
    ref_texts: list[str] = []
    fx_texts: list[str] = []
    st_texts: list[str] = []
    for idx, (ref, fx, st, _, _, _) in enumerate(steps):
        op_vals = ";".join("1" if j == idx else "0" for j in range(n))
        anim = (
            f'<animate attributeName="opacity" values="{op_vals}" keyTimes="{kt}" '
            f'calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />'
        )
        ref_texts.append(
            f'<text x="45" y="58" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" fill="{p["text"]}" opacity="0">'
            f"{html.escape(ref)}{anim}</text>"
        )
        fx_texts.append(
            f'<text x="134" y="58" font-family="{MONO_FONT}" font-size="13" fill="{p["accent"]}" opacity="0">'
            f"{html.escape(fx)}{anim}</text>"
        )
        st_texts.append(
            f'<text x="984" y="366" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p["status_accent"]}" opacity="0">'
            f"{html.escape(st)}{anim}</text>"
        )

    # Pointer positions: selection centre + (10, 6)
    positions = [(s[3][0] + s[3][2] / 2.0 + 10.0, s[3][1] + s[3][3] / 2.0 + 6.0) for s in steps]
    ptr_times: list[str] = ["0.0000"]
    ptr_vals: list[str] = [f"{positions[0][0]:.1f},{positions[0][1]:.1f}"]
    for i in range(1, n):
        ptr_times.append(f"{(i - 0.35) / n:.4f}")
        ptr_vals.append(f"{positions[i - 1][0]:.1f},{positions[i - 1][1]:.1f}")
        ptr_times.append(f"{i / n:.4f}")
        ptr_vals.append(f"{positions[i][0]:.1f},{positions[i][1]:.1f}")
    ptr_times.append(f"{(n - 0.35) / n:.4f}")
    ptr_vals.append(f"{positions[-1][0]:.1f},{positions[-1][1]:.1f}")
    ptr_times.append("1.0000")
    ptr_vals.append(f"{positions[0][0]:.1f},{positions[0][1]:.1f}")

    ripples_svg = "".join(
        f'<circle cx="{px:.1f}" cy="{py:.1f}" r="2" fill="none" stroke="{p["accent"]}" stroke-width="1.6" opacity="0">'
        f'<animate attributeName="r" values="2;16;16" keyTimes="0;0.04;1" dur="{dur}" begin="{2 + idx * 2}s" repeatCount="indefinite" />'
        f'<animate attributeName="opacity" values="0.7;0;0" keyTimes="0;0.04;1" dur="{dur}" begin="{2 + idx * 2}s" repeatCount="indefinite" />'
        f"</circle>"
        for idx, (px, py) in enumerate(positions)
    )

    grid_lines = "".join(
        f'<line x1="{cx}" y1="72" x2="{cx}" y2="348" stroke="{p["grid"]}" stroke-width="1" />'
        for cx in col_bounds
    ) + "".join(
        f'<line x1="0" y1="{ry}" x2="1000" y2="{ry}" stroke="{p["grid"]}" stroke-width="1" />'
        for ry in row_bounds
    )

    col_headers_svg = "".join(
        f'<text x="{(col_bounds[i] + col_bounds[i + 1]) / 2:.1f}" y="89" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p["header_text"]}">{letter}</text>'
        for i, letter in enumerate(col_letters)
    )
    row_headers_svg = "".join(
        f'<text x="20" y="{cy}" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="{p["header_text"]}">{idx}</text>'
        for idx, cy in enumerate(row_centers, start=1)
    )

    if theme == "light":
        title_badge = (
            '<rect x="16" y="10" width="16" height="16" rx="3" fill="#ffffff" fill-opacity="0.2" />'
            '<path d="M20 14h8v8h-8zM24 14v8M20 18h8" stroke="#ffffff" stroke-width="1.2" fill="none" />'
            f'<text x="40" y="23" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="{p["title_bar_text"]}">elansary.xlsx</text>'
        )
    else:
        title_badge = (
            f'<rect x="16" y="7" width="136" height="29" rx="6" fill="{p["bg"]}" stroke="{p["grid"]}" stroke-width="1" />'
            f'<circle cx="32" cy="21" r="4" fill="{p["accent2"]}" />'
            f'<text x="44" y="25" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="{p["title_bar_text"]}">elansary.xlsx</text>'
        )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 376" width="100%" role="img" aria-label="Mohammed Elansary — elansary.xlsx">
  <defs>
    <clipPath id="sheet-clip-{theme}">
      <rect x="1" y="1" width="998" height="374" rx="16" />
    </clipPath>
    <clipPath id="fx-type-clip-{theme}">
      <rect x="132" y="42" width="0" height="24">
        <animate attributeName="width" values="{f_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
      </rect>
    </clipPath>
  </defs>

  <g clip-path="url(#sheet-clip-{theme})">
    <rect x="1" y="1" width="998" height="374" rx="16" fill="{p['bg']}" />

    <!-- Top workbook title bar -->
    <rect x="0" y="0" width="1000" height="36" fill="{p['title_bar']}" />
    {title_badge}
    <text x="976" y="23" text-anchor="end" font-family="{MONO_FONT}" font-size="11" fill="{p['title_bar_sub']}">Auto-calculated · GitHub API</text>

    <!-- Formula bar -->
    <rect x="0" y="36" width="1000" height="36" fill="{p['formula_bar']}" />
    <line x1="0" y1="36" x2="1000" y2="36" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="72" x2="1000" y2="72" stroke="{p['grid']}" stroke-width="1" />

    <rect x="14" y="42" width="62" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <text x="45" y="58" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" fill="{p['text']}">B2:F3<set attributeName="opacity" to="0" begin="2s" fill="freeze" /></text>
    {''.join(ref_texts)}

    <rect x="84" y="42" width="32" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <text x="100" y="58" text-anchor="middle" font-family="{SANS_FONT}" font-size="13" font-style="italic" font-weight="700" fill="{p['accent']}">fx</text>

    <rect x="124" y="42" width="860" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <g>
      <set attributeName="opacity" to="0" begin="2s" fill="freeze" />
      <g clip-path="url(#fx-type-clip-{theme})">
        <text x="134" y="58" font-family="{MONO_FONT}" font-size="13" fill="{p['accent']}">{html.escape(intro_formula)}</text>
      </g>
      <rect x="132" y="46" width="2" height="16" fill="{p['accent']}">
        <animate attributeName="x" values="{f_x_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
        <animate attributeName="opacity" values="1;0;1" dur="0.9s" repeatCount="indefinite" />
      </rect>
    </g>
    {''.join(fx_texts)}

    <!-- Header backgrounds & active highlights -->
    <rect x="0" y="72" width="1000" height="26" fill="{p['header_bg']}" />
    <rect x="0" y="72" width="40" height="276" fill="{p['header_bg']}" />

    <rect x="84" y="72" width="840" height="26" fill="{p['active_hdr_bg']}">
      <animate attributeName="x" values="{col_hl_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{col_hl_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="84" y="96" width="840" height="2" fill="{p['accent']}">
      <animate attributeName="x" values="{col_hl_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{col_hl_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    <rect x="0" y="126" width="40" height="68" fill="{p['active_hdr_bg']}">
      <animate attributeName="y" values="{row_hl_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{row_hl_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="38" y="126" width="2" height="68" fill="{p['accent']}">
      <animate attributeName="y" values="{row_hl_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{row_hl_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    <!-- Merged B2:F3 background highlight -->
    <rect x="84" y="126" width="840" height="68" fill="{p['merged_bg']}" />
    {grid_lines}
    {col_headers_svg}
    {row_headers_svg}

    <!-- Populated cells -->
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.2s" fill="freeze" />
      <text x="98" y="175" font-family="{SANS_FONT}" font-size="44" font-weight="800" letter-spacing="-1.2" fill="{p['text']}">Mohammed Elansary</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.4s" fill="freeze" />
      <text x="98" y="216" font-family="{SANS_FONT}" font-size="14.5" font-weight="500" fill="{p['muted']}">Full-Stack &amp; Automation Developer  ·  I turn repetitive work into software.</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.6s" fill="freeze" />
      {row5_svg}
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.8s" fill="freeze" />
      {stats_svg}
    </g>

    <!-- Active selection rectangle + fill handle -->
    <rect x="84" y="126" width="840" height="68" fill="{p['sel_fill']}" fill-opacity="{p['sel_opacity']}" stroke="{p['accent']}" stroke-width="2">
      <animate attributeName="x" values="{sel_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="y" values="{sel_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{sel_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{sel_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="921" y="191" width="6" height="6" fill="{p['accent']}" stroke="{p['bg']}" stroke-width="1">
      <animate attributeName="x" values="{hnd_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="y" values="{hnd_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    <!-- Click ripples + animated ghost pointer -->
    {ripples_svg}
    <g opacity="0">
      <set attributeName="opacity" to="1" begin="2s" fill="freeze" />
      <g>
        <animateTransform attributeName="transform" type="translate" values="{';'.join(ptr_vals)}" keyTimes="{';'.join(ptr_times)}" calcMode="linear" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
        <path d="M 0 0 L 0 13.5 L 3.4 10.3 L 5.8 15 L 7.6 14.1 L 5.2 9.4 L 9.8 9.4 Z" fill="#ffffff" stroke="#1f2328" stroke-width="1.1" stroke-linejoin="round" />
      </g>
    </g>

    <!-- Excel status bar -->
    <rect x="0" y="348" width="1000" height="28" fill="{p['status_bg']}" />
    <line x1="0" y1="348" x2="1000" y2="348" stroke="{p['grid']}" stroke-width="1" />
    <text x="16" y="366" font-family="{MONO_FONT}" font-size="11.5" fill="{p['status_text']}">Ready</text>
    <text x="984" y="366" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p['status_accent']}">Ready<set attributeName="opacity" to="0" begin="2s" fill="freeze" /></text>
    {''.join(st_texts)}
  </g>
  <rect x="1" y="1" width="998" height="374" rx="16" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_tab(theme: str, key: str, label: str, width: int) -> str:
    """Render an Excel-style clickable sheet tab SVG (height=34)."""
    p = PALETTES[theme]
    is_active = key == "profile"
    is_demo = key == "demo"

    if is_active:
        bg = p["bg"]
        text_col = p["accent"]
        border_col = p["outer_border"]
        weight = "700"
        bottom_bar = f'<rect x="1" y="30" width="{width - 2}" height="3" fill="{p["accent"]}" />'
    elif is_demo:
        bg = p["demo_tab_bg"]
        text_col = p["demo_tab_text"]
        border_col = p["demo_tab_border"]
        weight = "700"
        bottom_bar = ""
    else:
        bg = p["header_bg"]
        text_col = p["header_text"]
        border_col = p["outer_border"]
        weight = "600"
        bottom_bar = ""

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} 34" width="{width}" height="34" role="img" aria-label="{html.escape(label)}">
  <defs>
    <clipPath id="tab-clip-{key}-{theme}">
      <path d="M 1 7 Q 1 1 7 1 L {width - 7} 1 Q {width - 1} 1 {width - 1} 7 L {width - 1} 33 L 1 33 Z" />
    </clipPath>
  </defs>
  <g clip-path="url(#tab-clip-{key}-{theme})">
    <rect x="0" y="0" width="{width}" height="34" fill="{bg}" />
    {bottom_bar}
    <text x="{width / 2:.1f}" y="21" text-anchor="middle" font-family="{MONO_FONT}" font-size="12" font-weight="{weight}" fill="{text_col}">{html.escape(label)}</text>
  </g>
  <path d="M 1 7 Q 1 1 7 1 L {width - 7} 1 Q {width - 1} 1 {width - 1} 7 L {width - 1} 33 L 1 33 Z" fill="none" stroke="{border_col}" stroke-width="1.2" />
</svg>
"""


def render_label(theme: str, tab_name: str, right_hint: str) -> str:
    """Render a section sheet-tab header SVG (1000x44)."""
    p = PALETTES[theme]
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 44" width="100%" role="img" aria-label="{html.escape(tab_name)}">
  <defs>
    <clipPath id="s-lbl-clip-{theme}">
      <rect x="1" y="1" width="998" height="42" rx="10" />
    </clipPath>
  </defs>
  <g clip-path="url(#s-lbl-clip-{theme})">
    <rect x="1" y="1" width="998" height="42" rx="10" fill="{p['header_bg']}" />
    <rect x="14" y="6" width="184" height="37" rx="6" fill="{p['bg']}" stroke="{p['grid']}" stroke-width="1" />
    <rect x="14" y="40" width="184" height="3" fill="{p['accent']}" />
    <text x="32" y="28" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="{p['accent']}">{html.escape(tab_name)}</text>
    <text x="976" y="27" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="{p['header_text']}">{html.escape(right_hint)}</text>
  </g>
  <rect x="1" y="1" width="998" height="42" rx="10" fill="none" stroke="{p['outer_border']}" stroke-width="1.1" />
</svg>
"""


def render_card(theme: str, proj: dict[str, str], index: int, stars: int) -> str:
    """Render a mini-sheet project card SVG (480x170) with an action pill."""
    p = PALETTES[theme]
    lines = wrap_lines(proj["desc"], 408, 13, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="44" y="{88 + i * 20}" font-family="{SANS_FONT}" font-size="13" fill="{p["muted"]}">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )

    is_demo = bool(proj.get("live"))
    btn_label = "Live demo ↗" if is_demo else "Open ↗"
    btn_w = 104 if is_demo else 74
    btn_x = 442 - btn_w
    btn_y = 138
    btn_h = 22
    star_x = btn_x - 12

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 170" width="100%" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="sc-clip-{index}-{theme}">
      <rect x="1" y="1" width="478" height="168" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#sc-clip-{index}-{theme})">
    <rect x="1" y="1" width="478" height="168" rx="14" fill="{p['bg']}" />
    <rect x="0" y="0" width="480" height="24" fill="{p['header_bg']}" />
    <rect x="0" y="24" width="30" height="146" fill="{p['header_bg']}" />

    <line x1="30" y1="0" x2="30" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="242" y1="128" x2="242" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="454" y1="0" x2="454" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="24" x2="480" y2="24" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="64" x2="480" y2="64" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="128" x2="480" y2="128" stroke="{p['grid']}" stroke-width="1" />

    <text x="136" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">A</text>
    <text x="348" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">B</text>
    <text x="467" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">C</text>
    <text x="15" y="49" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">1</text>
    <text x="15" y="100" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">2</text>
    <text x="15" y="153" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">3</text>

    <rect x="30" y="24" width="424" height="40" fill="{p['sel_fill']}" fill-opacity="{p['sel_opacity']}" stroke="{p['accent']}" stroke-width="1.6" />
    <rect x="451" y="61" width="5" height="5" fill="{p['accent']}" stroke="{p['bg']}" stroke-width="0.8" />
    <text x="44" y="50" font-family="{SANS_FONT}" font-size="18.5" font-weight="700" fill="{p['text']}">{html.escape(proj['name'])}</text>

    {desc_svg}

    <text x="44" y="153" font-family="{MONO_FONT}" font-size="11.5" fill="{p['header_text']}">lang</text>
    <circle cx="88" cy="149" r="3.5" fill="{proj['lang_color']}" />
    <text x="98" y="153" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="{p['text']}">{html.escape(proj['lang'])}</text>

    <text x="{star_x}" y="153" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="{p['muted']}">★ {stars}</text>
    <rect x="{btn_x}" y="{btn_y}" width="{btn_w}" height="{btn_h}" rx="6" fill="{p['btn_bg']}" fill-opacity="{p['btn_fill_opacity']}" stroke="{p['btn_border']}" stroke-width="1" />
    <text x="{btn_x + btn_w / 2:.1f}" y="153" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="700" fill="{p['btn_text']}">{html.escape(btn_label)}</text>
  </g>
  <rect x="1" y="1" width="478" height="168" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_stack(theme: str, icons: dict[str, str]) -> str:
    """Render the Spreadsheet grid stack panel (1000x240)."""
    p = PALETTES[theme]
    col_x = [38, 210, 368, 526, 684, 842]
    col_labels = ["Category", "A", "B", "C", "D", "E"]
    row_h = 48
    top_y = 32

    parts: list[str] = [
        f'<rect x="0" y="0" width="1000" height="32" fill="{p["header_bg"]}" />',
        f'<rect x="0" y="32" width="38" height="208" fill="{p["header_bg"]}" />',
    ]
    for i, cx in enumerate(col_x):
        parts.append(
            f'<line x1="{cx}" y1="0" x2="{cx}" y2="240" stroke="{p["grid"]}" stroke-width="1" />'
        )
        mid = cx + (172 if i == 0 else 158) / 2
        parts.append(
            f'<text x="{mid:.1f}" y="20" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p["header_text"]}">{col_labels[i]}</text>'
        )

    for r in range(5):
        ry = top_y + r * row_h
        parts.append(
            f'<line x1="0" y1="{ry}" x2="1000" y2="{ry}" stroke="{p["grid"]}" stroke-width="1" />'
        )

    for ri, (cat, items) in enumerate(STACK_GROUPS):
        ry = top_y + ri * row_h
        parts.append(
            f'<text x="19" y="{ry + 28}" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="{p["header_text"]}">{ri + 1}</text>'
        )
        parts.append(
            f'<text x="54" y="{ry + 28}" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="{p["accent"]}">{html.escape(cat)}</text>'
        )
        for ci, (slug, label) in enumerate(items):
            cell_x = col_x[ci + 1]
            parts.append(render_icon(icons, slug, cell_x + 14, ry + 16, 16, p["icon"]))
            parts.append(
                f'<text x="{cell_x + 38}" y="{ry + 28}" font-family="{SANS_FONT}" font-size="13" font-weight="500" fill="{p["text"]}">{html.escape(label)}</text>'
            )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 240" width="100%" role="img" aria-label="Tech Stack Sheet">
  <defs>
    <clipPath id="s-stack-clip-{theme}">
      <rect x="1" y="1" width="998" height="238" rx="16" />
    </clipPath>
  </defs>
  <g clip-path="url(#s-stack-clip-{theme})">
    <rect x="1" y="1" width="998" height="238" rx="16" fill="{p['bg']}" />
    {''.join(parts)}
  </g>
  <rect x="1" y="1" width="998" height="238" rx="16" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


TABS: list[tuple[str, str, int, str]] = [
    ("profile", "Profile", 92, "https://github.com/MohammedElansary-dev"),
    ("projects", "Projects", 96, "#user-content-projects"),
    ("stack", "Stack", 82, "#user-content-stack"),
    ("activity", "Activity", 96, "#user-content-activity"),
    ("contact", "✉ Contact", 112, "mailto:MohammedElansary@proton.me"),
    ("demo", "▶ Live demo", 122, "https://mohammedelansary-dev.github.io/format-builder/"),
]


def picture_tag(asset_base: str, alt: str, extra_attrs: str = "") -> str:
    """Return a <picture> block that adapts cleanly to GitHub dark and light mode."""
    attr_part = f" {extra_attrs}" if extra_attrs else ""
    return (
        f'<picture>'
        f'<source media="(prefers-color-scheme: dark)" srcset="./assets/sheet/{asset_base}-dark.svg">'
        f'<img src="./assets/sheet/{asset_base}-light.svg" alt="{html.escape(alt)}"{attr_part}>'
        f"</picture>"
    )


def build_readme(data: dict, all_repos: list[dict[str, str | int]]) -> str:
    """Compose the live interactive GitHub profile README.md."""
    u = data["username"]

    tabs_html = " ".join(
        f'<a href="{href}">{picture_tag(f"tab-{key}", label, "height=\"34\"")}</a>'
        for key, label, _, href in TABS
    )

    card_rows: list[str] = []
    for i in range(0, len(PROJECTS), 2):
        left = PROJECTS[i]
        right = PROJECTS[i + 1]
        row = (
            f'<p align="center">\n'
            f'  <a href="{left["url"]}">{picture_tag(f"card-{left["name"]}", left["name"], "width=\"48%\"")}</a>'
            f' <a href="{right["url"]}">{picture_tag(f"card-{right["name"]}", right["name"], "width=\"48%\"")}</a>\n'
            f"</p>"
        )
        card_rows.append(row)

    recent_lines: list[str] = []
    for item in data["recent"]:
        lang = f" `{item['lang']}`" if item["lang"] else ""
        date = f" *({item['date']})*" if item["date"] else ""
        recent_lines.append(
            f"- [**{item['name']}**]({item['url']}){lang} — {item['desc']}{date}"
        )

    table_rows = [
        "| # | Repository | Lang | ★ | Updated | What it does |",
        "| ---: | :--- | :--- | ---: | :--- | :--- |",
    ]
    for idx, r in enumerate(all_repos, start=1):
        desc_safe = str(r["desc"]).replace("|", "\\|")
        lang_safe = str(r["lang"]).replace("|", "\\|")
        table_rows.append(
            f"| {idx} | [**{r['name']}**]({r['url']}) | `{lang_safe}` | {r['stars']} | {r['pushed']} | {desc_safe} |"
        )

    return f"""<p align="center">
  <a href="https://github.com/{u}?tab=repositories">{picture_tag("hero", "Mohammed Elansary — elansary.xlsx", 'width="100%"')}</a>
</p>

<p align="left">
  {tabs_html}
</p>

<a id="projects"></a>

<p align="center">
  <a href="#user-content-projects">{picture_tag("label-projects", "Sheet: Projects", 'width="100%"')}</a>
</p>

{chr(10).join(card_rows)}

<a id="stack"></a>

<p align="center">
  <a href="#user-content-stack">{picture_tag("label-stack", "Sheet: Stack", 'width="100%"')}</a>
</p>

<p align="center">
  <a href="#user-content-stack">{picture_tag("stack", "Tech Stack", 'width="100%"')}</a>
</p>

<a id="activity"></a>

<p align="center">
  <a href="#user-content-activity">{picture_tag("label-activity", "Sheet: Activity", 'width="100%"')}</a>
</p>

{chr(10).join(recent_lines)}

<details>
<summary><b>Open full sheet</b> — all {len(all_repos)} public repositories <code>=FILTER(repos, NOT(fork))</code></summary>

{chr(10).join(table_rows)}

</details>

<p align="center"><sub>This sheet recalculates daily via GitHub Actions · <a href="mailto:MohammedElansary@proton.me">MohammedElansary@proton.me</a></sub></p>
"""


def build_preview_html(
    theme: str, data: dict, all_repos: list[dict[str, str | int]], rel_prefix: str
) -> str:
    """Render a local GitHub-like preview HTML page for visual QA."""
    if theme == "dark":
        page_bg = "#0d1117"
        box_border = "#30363d"
        text_col = "#e6edf3"
        muted_col = "#8b949e"
        link_col = "#58a6ff"
        code_bg = "rgba(110,118,129,0.4)"
        tr_alt = "#161b22"
        tbl_border = "#30363d"
    else:
        page_bg = "#ffffff"
        box_border = "#d0d7de"
        text_col = "#1f2328"
        muted_col = "#605e5c"
        link_col = "#0969da"
        code_bg = "rgba(175,184,193,0.2)"
        tr_alt = "#f6f8fa"
        tbl_border = "#d0d7de"

    tabs_html = " ".join(
        f'<a href="{href}"><img src="{rel_prefix}/tab-{key}-{theme}.svg" alt="{html.escape(label)}" height="34" /></a>'
        for key, label, _, href in TABS
    )

    card_rows_html: list[str] = []
    for i in range(0, len(PROJECTS), 2):
        left = PROJECTS[i]
        right = PROJECTS[i + 1]
        card_rows_html.append(
            f'<p class="card-row">'
            f'<a href="{left["url"]}"><img src="{rel_prefix}/card-{left["name"]}-{theme}.svg" alt="{left["name"]}" /></a> '
            f'<a href="{right["url"]}"><img src="{rel_prefix}/card-{right["name"]}-{theme}.svg" alt="{right["name"]}" /></a>'
            f"</p>"
        )

    recent_html = "\n".join(
        f'<li><a href="{html.escape(item["url"])}"><strong>{html.escape(item["name"])}</strong></a>'
        + (f' <code>{html.escape(item["lang"])}</code>' if item["lang"] else "")
        + f' — {html.escape(item["desc"])}'
        + (f' <em>({html.escape(item["date"])})</em>' if item["date"] else "")
        + "</li>"
        for item in data["recent"]
    )

    table_rows_html = "\n".join(
        f'<tr>'
        f'<td class="num">{idx}</td>'
        f'<td><a href="{html.escape(str(r["url"]))}"><strong>{html.escape(str(r["name"]))}</strong></a></td>'
        f'<td><code>{html.escape(str(r["lang"]))}</code></td>'
        f'<td class="num">{r["stars"]}</td>'
        f'<td>{html.escape(str(r["pushed"]))}</td>'
        f'<td>{html.escape(str(r["desc"]))}</td>'
        f"</tr>"
        for idx, r in enumerate(all_repos, start=1)
    )

    details_table = f"""<table>
  <thead>
    <tr><th class="num">#</th><th>Repository</th><th>Lang</th><th class="num">★</th><th>Updated</th><th>What it does</th></tr>
  </thead>
  <tbody>
    {table_rows_html}
  </tbody>
</table>"""

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>elansary.xlsx — Preview ({theme})</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      padding: 24px 16px 40px;
      background: {page_bg};
      color: {text_col};
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Noto Sans", Helvetica, Arial, sans-serif;
      font-size: 16px;
      line-height: 1.5;
    }}
    .readme-box {{
      max-width: 896px;
      margin: 0 auto;
      padding: 32px;
      border: 1px solid {box_border};
      border-radius: 6px;
      background: {page_bg};
    }}
    .readme-header {{
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 12px;
      margin-bottom: 14px;
      color: {muted_col};
    }}
    a {{ color: {link_col}; text-decoration: none; }}
    a:hover {{ text-decoration: underline; }}
    .block {{ margin: 0 0 14px; text-align: center; }}
    .block img {{ width: 100%; height: auto; display: block; }}
    .tabs {{
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin: 0 0 20px;
      align-items: center;
    }}
    .tabs img {{ height: 34px; width: auto; display: block; }}
    .card-row {{
      display: flex;
      justify-content: center;
      gap: 12px;
      margin: 0 0 12px;
    }}
    .card-row a {{ display: block; width: 48%; }}
    .card-row img {{ width: 100%; height: auto; display: block; }}
    ul {{ margin: 12px 0 18px; padding-left: 24px; }}
    li {{ margin: 6px 0; font-size: 14.5px; }}
    code {{
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 85%;
      padding: 0.15em 0.4em;
      border-radius: 6px;
      background: {code_bg};
    }}
    details {{ margin: 12px 0; font-size: 14px; }}
    summary {{ cursor: pointer; margin-bottom: 10px; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 8px; font-size: 13.5px; }}
    th, td {{ padding: 6px 10px; border: 1px solid {tbl_border}; text-align: left; }}
    tbody tr:nth-child(even) {{ background: {tr_alt}; }}
    .num {{ text-align: right; white-space: nowrap; }}
    .footer {{ text-align: center; margin-top: 22px; font-size: 12px; color: {muted_col}; }}
  </style>
</head>
<body>
  <div class="readme-box">
    <div class="readme-header">{html.escape(data["username"])} / README.md · interactive spreadsheet ({theme})</div>
    <div class="block"><a href="https://github.com/{data["username"]}?tab=repositories"><img src="{rel_prefix}/hero-{theme}.svg" alt="Hero" /></a></div>
    <div class="tabs">{tabs_html}</div>
    <div id="user-content-projects" class="block"><a href="#user-content-projects"><img src="{rel_prefix}/label-projects-{theme}.svg" alt="Projects" /></a></div>
    {''.join(card_rows_html)}
    <div id="user-content-stack" class="block" style="margin-top: 16px;"><a href="#user-content-stack"><img src="{rel_prefix}/label-stack-{theme}.svg" alt="Stack" /></a></div>
    <div class="block"><a href="#user-content-stack"><img src="{rel_prefix}/stack-{theme}.svg" alt="Stack Grid" /></a></div>
    <div id="user-content-activity" class="block"><a href="#user-content-activity"><img src="{rel_prefix}/label-activity-{theme}.svg" alt="Activity" /></a></div>
    <ul>{recent_html}</ul>
    <details>
      <summary><b>Open full sheet</b> — all {len(all_repos)} public repositories <code>=FILTER(repos, NOT(fork))</code></summary>
    </details>
    <details open>
      <summary><b>Open full sheet</b> — all {len(all_repos)} public repositories <code>=FILTER(repos, NOT(fork))</code></summary>
      {details_table}
    </details>
    <div class="footer">This sheet recalculates daily via GitHub Actions · <a href="mailto:MohammedElansary@proton.me">MohammedElansary@proton.me</a></div>
  </div>
</body>
</html>
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="Build interactive light/dark Spreadsheet profile.")
    parser.add_argument("--assets-dir", default="assets/sheet")
    parser.add_argument("--readme", default="README.md")
    parser.add_argument("--preview-dir", default="preview")
    args = parser.parse_args()

    username = os.environ.get("GITHUB_USERNAME", "MohammedElansary-dev")
    token = os.environ.get("GITHUB_TOKEN") or None

    data = fetch_github_data(username, token)
    all_repos = fetch_all_repos(username, token)
    icons = load_icon_paths()

    assets_dir = Path(args.assets_dir)
    if not assets_dir.is_absolute():
        assets_dir = ROOT_DIR / assets_dir
    assets_dir.mkdir(parents=True, exist_ok=True)

    readme_path = Path(args.readme)
    if not readme_path.is_absolute():
        readme_path = ROOT_DIR / readme_path

    for theme in ("light", "dark"):
        (assets_dir / f"hero-{theme}.svg").write_text(render_hero(theme, data), encoding="utf-8")
        for key, label, width, _ in TABS:
            (assets_dir / f"tab-{key}-{theme}.svg").write_text(
                render_tab(theme, key, label, width), encoding="utf-8"
            )
        (assets_dir / f"label-projects-{theme}.svg").write_text(
            render_label(theme, "Sheet: Projects", "A1:C3 · 6 workbooks"), encoding="utf-8"
        )
        (assets_dir / f"label-stack-{theme}.svg").write_text(
            render_label(theme, "Sheet: Stack", "4 categories · 17 tools"), encoding="utf-8"
        )
        (assets_dir / f"label-activity-{theme}.svg").write_text(
            render_label(theme, "Sheet: Activity", "SORT(pushed_at, -1)"), encoding="utf-8"
        )
        for idx, proj in enumerate(PROJECTS):
            stars = data["stars_by_name"].get(proj["name"], 0)
            (assets_dir / f"card-{proj['name']}-{theme}.svg").write_text(
                render_card(theme, proj, idx, stars), encoding="utf-8"
            )
        (assets_dir / f"stack-{theme}.svg").write_text(
            render_stack(theme, icons), encoding="utf-8"
        )

    readme_path.write_text(build_readme(data, all_repos), encoding="utf-8")

    if args.preview_dir:
        preview_dir = Path(args.preview_dir)
        if not preview_dir.is_absolute():
            preview_dir = ROOT_DIR / preview_dir
        preview_dir.mkdir(parents=True, exist_ok=True)
        rel_prefix = os.path.relpath(assets_dir, preview_dir).replace("\\", "/")
        for theme in ("light", "dark"):
            (preview_dir / f"preview-{theme}.html").write_text(
                build_preview_html(theme, data, all_repos, rel_prefix), encoding="utf-8"
            )

    print(f"Built light/dark sheet assets in {assets_dir} and updated {readme_path}.")


if __name__ == "__main__":
    main()
