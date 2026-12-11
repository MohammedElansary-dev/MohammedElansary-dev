"""Generate three original GitHub profile concepts (pipeline, spreadsheet, terminal)."""

from __future__ import annotations

import argparse
from datetime import datetime
import html
import json
import os
from pathlib import Path
import re
import urllib.request
import xml.etree.ElementTree as ET

ROOT_DIR = Path(__file__).resolve().parent.parent
ICONS_DIR = ROOT_DIR / "scripts" / "icons"

MONO_FONT = (
    "ui-monospace, 'Cascadia Code', 'JetBrains Mono', SFMono-Regular, "
    "Menlo, Consolas, 'Liberation Mono', monospace"
)
SANS_FONT = "Inter, -apple-system, 'Segoe UI', Helvetica, Arial, sans-serif"

PROJECTS: list[dict[str, str]] = [
    {
        "name": "rip-it",
        "desc": "Offline Android speech-to-text app: on-device transcripts from any video or audio link.",
        "lang": "TypeScript",
        "short_lang": "ts",
        "lang_color": "#3178c6",
        "stage": "DELIVER",
        "stage_color": "#3fb950",
        "url": "https://github.com/MohammedElansary-dev/rip-it",
    },
    {
        "name": "format-builder",
        "desc": "Visual builder for Excel custom number formats: financials, dates, KPIs.",
        "lang": "TypeScript",
        "short_lang": "ts",
        "lang_color": "#3178c6",
        "stage": "DELIVER",
        "stage_color": "#3fb950",
        "url": "https://github.com/MohammedElansary-dev/format-builder",
        "live": "https://mohammedelansary-dev.github.io/format-builder/",
    },
    {
        "name": "youtube-transcript-clusterer",
        "desc": "Harvests YouTube transcripts, extracts insights with LLMs, clusters them.",
        "lang": "Python",
        "short_lang": "py",
        "lang_color": "#3572A5",
        "stage": "PROCESS",
        "stage_color": "#a371f7",
        "url": "https://github.com/MohammedElansary-dev/youtube-transcript-clusterer",
    },
    {
        "name": "tradingview-strategy-scraper",
        "desc": "Chrome MV3 extension that extracts TradingView strategy reports into data.",
        "lang": "JavaScript",
        "short_lang": "js",
        "lang_color": "#f1e05a",
        "stage": "CAPTURE",
        "stage_color": "#39c5ff",
        "url": "https://github.com/MohammedElansary-dev/tradingview-strategy-scraper",
    },
    {
        "name": "Native_Termux",
        "desc": "One-script XFCE4 desktop on Android via Termux, with VNC, SSH and audio.",
        "lang": "Shell",
        "short_lang": "sh",
        "lang_color": "#89e051",
        "stage": "PLATFORM",
        "stage_color": "#d29922",
        "url": "https://github.com/MohammedElansary-dev/Native_Termux",
    },
    {
        "name": "ExportAsUTF8_ForOldOffice",
        "desc": "UTF-8 CSV export for Excel 2010 that keeps Arabic text intact.",
        "lang": "VBA",
        "short_lang": "vba",
        "lang_color": "#867db1",
        "stage": "DELIVER",
        "stage_color": "#3fb950",
        "url": "https://github.com/MohammedElansary-dev/ExportAsUTF8_ForOldOffice",
    },
]

STACK_GROUPS: list[tuple[str, list[tuple[str, str]]]] = [
    (
        "Languages",
        [
            ("typescript", "TypeScript"),
            ("javascript", "JavaScript"),
            ("python", "Python"),
            ("gnubash", "Bash / Shell"),
            ("microsoftexcel", "VBA / Excel"),
        ],
    ),
    (
        "Web",
        [
            ("svelte", "Svelte"),
            ("astro", "Astro"),
            ("nodedotjs", "Node.js"),
            ("tailwindcss", "Tailwind CSS"),
        ],
    ),
    (
        "Automation & AI",
        [
            ("googlechrome", "Chrome ext"),
            ("firefoxbrowser", "Firefox ext"),
            ("openai", "OpenAI"),
            ("ollama", "Ollama"),
        ],
    ),
    (
        "Systems",
        [
            ("linux", "Linux"),
            ("android", "Android"),
            ("git", "Git"),
            ("sqlite", "SQLite"),
        ],
    ),
]

FALLBACK_DESCRIPTIONS: dict[str, str] = {
    "youtube-transcript-clusterer": "Automated pipeline for batch-harvesting YouTube transcripts and LLM intelligence clustering.",
    "tradingview-strategy-scraper": "Chrome Extension (Manifest V3) for extracting and structuring TradingView strategy data.",
    "amazon-extractor-extension": "Chrome Extension (Manifest V3) extracting Amazon search results into Markdown for LLMs.",
    "fab-firefox-auto-claimer": "Firefox WebExtension (Manifest V3) automating free asset claiming on Fab.com.",
    "AutoReplace_TextWithCode_OnChange": "Excel VBA script that auto-replaces user text with standardized codes from a lookup table.",
    "SaveAsCSVWithoutOpeningit": "Excel VBA macro to export the active worksheet as a timestamped UTF-8 CSV file.",
    "TableToSheetDataBridge": "Excel VBA utility to map and copy structured Excel Table (ListObject) data across sheets.",
    "vid-clipper": "Lightweight web tool for clipping and working with video segments in the browser.",
    "DistanceFromColumnA": "Visual Basic utility for computing column-relative distances in spreadsheet workflows.",
    "disscord-themes": "Custom CSS themes and visual tweaks for Discord.",
}


def load_icon_paths() -> dict[str, str]:
    """Read Simple Icons SVG <path d> strings from scripts/icons/."""
    paths: dict[str, str] = {}
    for svg_file in sorted(ICONS_DIR.glob("*.svg")):
        tree = ET.parse(svg_file)
        root = tree.getroot()
        for elem in root.iter():
            if elem.tag.endswith("path") and "d" in elem.attrib:
                paths[svg_file.stem] = elem.attrib["d"]
                break
    return paths


def render_icon(
    icons: dict[str, str],
    slug: str,
    x: float,
    y: float,
    size: float,
    color: str,
    opacity: float = 1.0,
) -> str:
    """Render a 24x24 Simple Icon path scaled and positioned at (x, y)."""
    d = icons[slug]
    scale = size / 24.0
    op_attr = f' opacity="{opacity:.2f}"' if opacity < 1.0 else ""
    return (
        f'<g transform="translate({x:.2f},{y:.2f}) scale({scale:.4f})"{op_attr}>'
        f'<path d="{d}" fill="{color}" />'
        f"</g>"
    )


def wrap_lines(
    text: str, max_width_px: float, font_size: float, is_mono: bool = False, max_lines: int = 2
) -> list[str]:
    """Wrap text into at most max_lines based on conservative character width estimates."""
    char_factor = 0.62 if is_mono else 0.56
    usable_px = max_width_px * 0.85  # leave 15% slack
    max_chars = max(12, int(usable_px / (font_size * char_factor)))

    words = text.split()
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip()
        if len(candidate) <= max_chars:
            current = candidate
        else:
            if current:
                lines.append(current)
            current = word
            if len(lines) == max_lines:
                break
    if current and len(lines) < max_lines:
        lines.append(current)

    if len(lines) == max_lines:
        joined = " ".join(lines)
        if len(joined) < len(" ".join(words)) and len(lines[-1]) > 3:
            lines[-1] = lines[-1][: max(1, max_chars - 1)].rstrip(" ,;:-") + "…"
    return lines


def api_request(url: str, token: str | None, data: bytes | None = None) -> dict | list:
    """Make a GitHub REST or GraphQL request."""
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "MohammedElansary-profile-builder",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"
    if data is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers)
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_github_data(username: str, token: str | None) -> dict:
    """Fetch live user stats, repo stars, and recent non-fork activity once."""
    user = api_request(f"https://api.github.com/users/{username}", token)
    repos = api_request(
        f"https://api.github.com/users/{username}/repos?sort=pushed&per_page=100&type=owner",
        token,
    )
    assert isinstance(user, dict) and isinstance(repos, list)

    public_repos = int(user.get("public_repos", 0))
    total_stars = sum(int(r.get("stargazers_count", 0)) for r in repos)
    since = str(user.get("created_at", ""))[:4] or "2023"

    stars_by_name = {r["name"]: int(r.get("stargazers_count", 0)) for r in repos}

    non_fork = [
        r
        for r in repos
        if not r.get("fork") and r.get("name", "").lower() != username.lower()
    ]
    non_fork.sort(key=lambda r: r.get("pushed_at") or "", reverse=True)

    commits: int | None = None
    if token:
        try:
            gql_body = json.dumps(
                {
                    "query": (
                        "query($login:String!){user(login:$login){"
                        "contributionsCollection{contributionCalendar{totalContributions}}}}"
                    ),
                    "variables": {"login": username},
                }
            ).encode("utf-8")
            gql = api_request("https://api.github.com/graphql", token, data=gql_body)
            if isinstance(gql, dict):
                commits = int(
                    gql["data"]["user"]["contributionsCollection"][
                        "contributionCalendar"
                    ]["totalContributions"]
                )
        except Exception:
            commits = None

    recent_items: list[dict[str, str]] = []
    for r in non_fork[:5]:
        name = r["name"]
        raw_desc = (r.get("description") or "").strip()
        desc = " ".join((raw_desc or FALLBACK_DESCRIPTIONS.get(name, "Explore repository.")).split())
        if len(desc) > 140:
            desc = desc[:139].rsplit(" ", 1)[0].rstrip(" ,;:-") + "…"
        pushed = r.get("pushed_at") or ""
        month_year = ""
        if pushed:
            dt = datetime.fromisoformat(pushed.replace("Z", "+00:00"))
            month_year = dt.strftime("%b %Y")
        recent_items.append(
            {
                "name": name,
                "url": r["html_url"],
                "lang": r.get("language") or "",
                "desc": desc,
                "date": month_year,
            }
        )

    return {
        "username": username,
        "public_repos": public_repos,
        "total_stars": total_stars,
        "since": since,
        "commits": commits,
        "stars_by_name": stars_by_name,
        "recent": recent_items,
    }


def discrete_typing_values(text: str, char_width: float, padding: float = 4.0) -> tuple[str, str]:
    """Return (values_str, keyTimes_str) for discrete per-character clipPath width."""
    n = len(text)
    if n == 0:
        return "0", "0"
    vals = [f"{i * char_width + (padding if i == n else 0):.1f}" for i in range(n + 1)]
    times = [f"{i / n:.4f}" for i in range(n + 1)]
    return ";".join(vals), ";".join(times)


# ---------------------------------------------------------------------------
# Concept A: PIPELINE
# ---------------------------------------------------------------------------


def build_pipeline_hero(data: dict, icons: dict[str, str]) -> str:
    """Render the Pipeline concept hero SVG (1000x360)."""
    meta_rows = [("repos", f"{data['public_repos']} public"), ("stars", str(data["total_stars"]))]
    if data["commits"] is not None:
        meta_rows.append(("commits", f"{data['commits']} in the last year"))
    meta_rows.append(("since", data["since"]))

    meta_svg: list[str] = []
    for idx, (k, v) in enumerate(meta_rows):
        y = 72 + idx * 28
        meta_svg.append(
            f'<text x="688" y="{y}" font-family="{MONO_FONT}" font-size="12.5" fill="#8b949e">{html.escape(k)}</text>'
            f'<text x="762" y="{y}" font-family="{MONO_FONT}" font-size="12.5" font-weight="600" fill="#f0f6fc">{html.escape(v)}</text>'
        )

    stages = [
        {
            "x": 44,
            "tag": "SOURCE",
            "title": "the web",
            "sub": "pages · video · portals",
            "icons": [],
            "accent": "#3fb950",
            "pulse_begin": "0.6s",
        },
        {
            "x": 286,
            "tag": "CAPTURE",
            "title": "browser extensions",
            "sub": "MV3 · DOM · scraping",
            "icons": ["googlechrome", "firefoxbrowser"],
            "accent": "#39c5ff",
            "pulse_begin": "0.95s",
        },
        {
            "x": 528,
            "tag": "PROCESS",
            "title": "python + LLMs",
            "sub": "extract · cluster · clean",
            "icons": ["python", "openai"],
            "accent": "#a371f7",
            "pulse_begin": "1.65s",
        },
        {
            "x": 770,
            "tag": "DELIVER",
            "title": "excel · web apps",
            "sub": "tools · automation",
            "icons": ["microsoftexcel", "typescript"],
            "accent": "#3fb950",
            "pulse_begin": "2.35s",
        },
    ]

    nodes_svg: list[str] = []
    for st in stages:
        x = st["x"]
        y = 248
        w = 186
        h = 74
        stroke_anim = (
            f'<animate attributeName="stroke" values="#2a3340;{st["accent"]};#2a3340" '
            f'keyTimes="0;0.35;1" dur="1.1s" begin="{st["pulse_begin"]}" repeatCount="indefinite" />'
        )
        # Keep the pulse repeat aligned with packet loop (2.8s) using keyTimes over 2.8s
        nodes_svg.append(
            f'<g>'
            f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="12" fill="#0f141b" stroke="#2a3340" stroke-width="1.4">'
            f'<animate attributeName="stroke" values="#2a3340;#2a3340;{st["accent"]};#2a3340" '
            f'keyTimes="0;0.42;0.56;1" dur="2.8s" begin="{st["pulse_begin"]}" repeatCount="indefinite" />'
            f"</rect>"
            f'<text x="{x + 14}" y="{y + 21}" font-family="{MONO_FONT}" font-size="10.5" font-weight="700" letter-spacing="0.8" fill="{st["accent"]}">{st["tag"]}</text>'
            f'<text x="{x + 14}" y="{y + 44}" font-family="{SANS_FONT}" font-size="14" font-weight="700" fill="#f0f6fc">{html.escape(st["title"])}</text>'
            f'<text x="{x + 14}" y="{y + 62}" font-family="{MONO_FONT}" font-size="10.5" fill="#8b949e">{html.escape(st["sub"])}</text>'
        )
        for i, slug in enumerate(st["icons"]):
            ix = x + w - 16 - 14 - i * 20
            nodes_svg.append(render_icon(icons, slug, ix, y + 10, 14, "#8b949e"))
        nodes_svg.append("</g>")

    paths = [
        ("pipe-p1", "M 230 285 C 250 271, 266 299, 286 285", "#3fb950"),
        ("pipe-p2", "M 472 285 C 492 271, 508 299, 528 285", "#39c5ff"),
        ("pipe-p3", "M 714 285 C 734 271, 750 299, 770 285", "#a371f7"),
    ]
    paths_svg: list[str] = []
    for idx, (pid, d, col) in enumerate(paths):
        paths_svg.append(
            f'<path id="{pid}" d="{d}" fill="none" stroke="url(#pipe-grad)" stroke-width="1.6" stroke-opacity="0.45" />'
        )
        for p_i in range(3):
            delay = idx * 0.4 + p_i * 0.93
            paths_svg.append(
                f'<circle r="3.2" fill="{col}" filter="url(#pkt-glow)">'
                f'<animateMotion dur="2.8s" begin="{delay:.2f}s" repeatCount="indefinite">'
                f'<mpath xlink:href="#{pid}" />'
                f"</animateMotion></circle>"
            )

    box_h = 34 + len(meta_rows) * 28
    return f"""<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="0 0 1000 360" width="100%" role="img" aria-label="Mohammed Elansary — Full-Stack and Automation Developer">
  <defs>
    <linearGradient id="pipe-grad" x1="0" y1="0" x2="1" y2="0">
      <stop offset="0%" stop-color="#3fb950" />
      <stop offset="100%" stop-color="#39c5ff" />
    </linearGradient>
    <pattern id="pipe-grid" width="40" height="40" patternUnits="userSpaceOnUse">
      <path d="M 40 0 L 0 0 0 40" fill="none" stroke="#ffffff" stroke-opacity="0.03" stroke-width="1" />
    </pattern>
    <radialGradient id="pipe-glow" cx="76%" cy="24%" r="52%">
      <stop offset="0%" stop-color="#39c5ff" stop-opacity="0.09" />
      <stop offset="100%" stop-color="#0a0c10" stop-opacity="0" />
    </radialGradient>
    <filter id="pkt-glow" x="-80%" y="-80%" width="260%" height="260%">
      <feGaussianBlur stdDeviation="2.2" result="blur" />
      <feMerge>
        <feMergeNode in="blur" />
        <feMergeNode in="SourceGraphic" />
      </feMerge>
    </filter>
    <clipPath id="pipe-clip">
      <rect x="1" y="1" width="998" height="358" rx="16" />
    </clipPath>
  </defs>

  <g clip-path="url(#pipe-clip)">
    <rect x="1" y="1" width="998" height="358" rx="16" fill="#0a0c10" />
    <rect x="1" y="1" width="998" height="358" rx="16" fill="url(#pipe-grid)" />
    <rect x="1" y="1" width="998" height="358" rx="16" fill="url(#pipe-glow)" />

    <text x="44" y="48" font-family="{MONO_FONT}" font-size="13" font-weight="500" fill="#3fb950">// full-stack &amp; automation developer</text>
    <text x="42" y="112" font-family="{SANS_FONT}" font-size="60" font-weight="800" letter-spacing="-2" fill="#f0f6fc">Mohammed</text>
    <text x="42" y="170" font-family="{SANS_FONT}" font-size="60" font-weight="800" letter-spacing="-2" fill="url(#pipe-grad)">Elansary</text>
    <text x="44" y="208" font-family="{SANS_FONT}" font-size="17" font-weight="400" fill="#8b949e">I turn repetitive work into software.</text>

    <rect x="668" y="42" width="288" height="{box_h}" rx="12" fill="#0f141b" stroke="#1f2630" stroke-width="1" />
    {''.join(meta_svg)}

    <line x1="44" y1="228" x2="956" y2="228" stroke="#1f2630" stroke-width="1" />
    {''.join(paths_svg)}
    {''.join(nodes_svg)}
  </g>
  <rect x="1" y="1" width="998" height="358" rx="16" fill="none" stroke="#1f2630" stroke-width="1.2" />
</svg>
"""


def build_pipeline_label(text: str, right_hint: str) -> str:
    """Render a Pipeline section label SVG (1000x44)."""
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 44" width="100%" role="img" aria-label="{html.escape(text)}">
  <rect x="1" y="1" width="998" height="42" rx="10" fill="#0a0c10" stroke="#1f2630" stroke-width="1" />
  <circle cx="22" cy="22" r="3.5" fill="#3fb950" />
  <text x="36" y="27" font-family="{MONO_FONT}" font-size="13.5" font-weight="700" fill="#f0f6fc">{html.escape(text)}</text>
  <text x="978" y="26" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="#8b949e">{html.escape(right_hint)}</text>
</svg>
"""


def build_pipeline_card(proj: dict[str, str], index: int, stars: int) -> str:
    """Render a Pipeline project card SVG (480x170)."""
    lines = wrap_lines(proj["desc"], 432, 13.5, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="24" y="{94 + i * 20}" font-family="{SANS_FONT}" font-size="13.5" fill="#8b949e">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )
    tag = f"{proj['stage']} · {index + 1:02d}"
    footer_right = "live demo  →" if proj.get("live") else f"★ {stars}   →"

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 170" width="100%" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="card-clip-{index}">
      <rect x="1" y="1" width="478" height="168" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#card-clip-{index})">
    <rect x="1" y="1" width="478" height="168" rx="14" fill="#0f141b" />
    <rect x="1" y="1" width="478" height="3" fill="{proj['stage_color']}" />
    <text x="24" y="34" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" letter-spacing="0.8" fill="{proj['stage_color']}">{html.escape(tag)}</text>
    <text x="24" y="64" font-family="{SANS_FONT}" font-size="20.5" font-weight="700" fill="#f0f6fc">{html.escape(proj['name'])}</text>
    {desc_svg}
    <line x1="24" y1="134" x2="456" y2="134" stroke="#1f2630" stroke-width="1" />
    <circle cx="30" cy="150" r="4" fill="{proj['lang_color']}" />
    <text x="41" y="154" font-family="{MONO_FONT}" font-size="12" fill="#c9d1d9">{html.escape(proj['lang'])}</text>
    <text x="456" y="154" text-anchor="end" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="{proj['stage_color']}">{html.escape(footer_right)}</text>
  </g>
  <rect x="1" y="1" width="478" height="168" rx="14" fill="none" stroke="#1f2630" stroke-width="1.2" />
</svg>
"""


def build_pipeline_stack(icons: dict[str, str]) -> str:
    """Render the Pipeline 4-column monochrome stack panel (1000x240)."""
    col_x = [34, 276, 518, 760]
    parts: list[str] = []
    for ci, (heading, items) in enumerate(STACK_GROUPS):
        x = col_x[ci]
        if ci > 0:
            parts.append(
                f'<line x1="{x - 22}" y1="22" x2="{x - 22}" y2="218" stroke="#1f2630" stroke-width="1" />'
            )
        parts.append(
            f'<text x="{x}" y="40" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" letter-spacing="0.9" fill="#3fb950">{html.escape(heading.upper())}</text>'
        )
        for ri, (slug, label) in enumerate(items):
            ry = 68 + ri * 32
            parts.append(render_icon(icons, slug, x, ry - 13, 16, "#c9d1d9"))
            parts.append(
                f'<text x="{x + 26}" y="{ry}" font-family="{SANS_FONT}" font-size="13.5" font-weight="500" fill="#e6edf3">{html.escape(label)}</text>'
            )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 240" width="100%" role="img" aria-label="Tech Stack">
  <rect x="1" y="1" width="998" height="238" rx="16" fill="#0a0c10" stroke="#1f2630" stroke-width="1.2" />
  {''.join(parts)}
</svg>
"""


# ---------------------------------------------------------------------------
# Concept B: SPREADSHEET
# ---------------------------------------------------------------------------


def build_spreadsheet_hero(data: dict) -> str:
    """Render the Spreadsheet concept hero SVG (1000x380)."""
    formula = '=AUTOMATE("the boring stuff")'
    f_vals, f_times = discrete_typing_values(formula, 7.8, padding=3.0)
    # Caret follows the right edge of the typed formula, then pauses at the end
    f_x_vals = ";".join(f"{128 + float(v):.1f}" for v in f_vals.split(";"))

    # Column boundaries: gutter 0..40, A 40..84, B 84..252, C 252..420, D 420..588, E 588..756, F 756..924, G 924..962, H 962..1000
    col_bounds = [40, 84, 252, 420, 588, 756, 924, 962, 1000]
    col_letters = ["A", "B", "C", "D", "E", "F", "G", "H"]
    # Rows: header 72..98, r1 98..126, r2 126..160, r3 160..194, r4 194..228, r5 228..264, r6 264..332, r7 332..348
    row_bounds = [72, 98, 126, 160, 194, 228, 264, 332, 348]

    grid_lines: list[str] = []
    for cx in col_bounds:
        grid_lines.append(
            f'<line x1="{cx}" y1="72" x2="{cx}" y2="348" stroke="#1c2420" stroke-width="1" />'
        )
    for ry in row_bounds:
        grid_lines.append(
            f'<line x1="0" y1="{ry}" x2="1000" y2="{ry}" stroke="#1c2420" stroke-width="1" />'
        )

    headers_svg: list[str] = []
    for i, letter in enumerate(col_letters):
        mid = (col_bounds[i] + col_bounds[i + 1]) / 2
        headers_svg.append(
            f'<text x="{mid:.1f}" y="89" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="#6b7d73">{letter}</text>'
        )
    row_centers = [116, 147, 181, 215, 250, 302]
    for idx, cy in enumerate(row_centers, start=1):
        headers_svg.append(
            f'<text x="20" y="{cy}" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">{idx}</text>'
        )

    # Stat cells across row 6 (B6..F6)
    stat_cells = [
        ("B", 84, "=COUNT(repos)", str(data["public_repos"]), "#e6edf3"),
        ("C", 252, "=SUM(stars)", str(data["total_stars"]), "#e6edf3"),
        ("D", 420, "=YEAR(start)", data["since"], "#e6edf3"),
    ]
    if data["commits"] is not None:
        stat_cells.append(("E", 588, "=CONTRIB(1y)", str(data["commits"]), "#33c481"))
        stat_cells.append(("F", 756, "=STATUS()", "ONLINE", "#33c481"))
    else:
        stat_cells.append(("E", 588, "=FOCUS()", "AUTOMATE", "#33c481"))
        stat_cells.append(("F", 756, "=STATUS()", "ONLINE", "#33c481"))

    stats_svg: list[str] = []
    for _, sx, expr, val, val_col in stat_cells:
        stats_svg.append(
            f'<text x="{sx + 12}" y="284" font-family="{MONO_FONT}" font-size="10.5" fill="#6b7d73">{html.escape(expr)}</text>'
            f'<text x="{sx + 12}" y="317" font-family="{SANS_FONT}" font-size="25" font-weight="700" fill="{val_col}">{html.escape(val)}</text>'
        )

    row5_cells = [
        (84, "Languages", "#6b7d73", "600"),
        (252, "TypeScript", "#e6edf3", "600"),
        (420, "Python", "#e6edf3", "600"),
        (588, "VBA / Excel", "#e6edf3", "600"),
        (756, "Shell / JS", "#e6edf3", "600"),
    ]
    row5_svg = "".join(
        f'<text x="{cx + 12}" y="250" font-family="{MONO_FONT}" font-size="12.5" font-weight="{fw}" fill="{fc}">{html.escape(txt)}</text>'
        for cx, txt, fc, fw in row5_cells
    )

    # Moving green selection highlight: B2:F3 -> B4:F4 -> C5 -> D5 -> E5 -> B6 -> C6 -> E6
    sel_x = "84;84;252;420;588;84;252;588;84"
    sel_y = "126;194;228;228;228;264;264;264;126"
    sel_w = "840;840;168;168;168;168;168;168;840"
    sel_h = "68;34;36;36;36;68;68;68;68"
    sel_kt = "0;0.14;0.28;0.40;0.52;0.64;0.76;0.88;1"

    handle_x = "921;921;417;585;753;249;417;753;921"
    handle_y = "191;225;261;261;261;329;329;329;191"

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 380" width="100%" role="img" aria-label="Mohammed Elansary — elansary.xlsx">
  <defs>
    <clipPath id="sheet-clip">
      <rect x="1" y="1" width="998" height="378" rx="16" />
    </clipPath>
    <clipPath id="fx-type-clip">
      <rect x="126" y="42" width="0" height="24">
        <animate attributeName="width" values="{f_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
      </rect>
    </clipPath>
  </defs>

  <g clip-path="url(#sheet-clip)">
    <rect x="1" y="1" width="998" height="378" rx="16" fill="#0b0f0d" />

    <!-- Top workbook strip -->
    <rect x="0" y="0" width="1000" height="36" fill="#111814" />
    <rect x="16" y="7" width="136" height="29" rx="6" fill="#0b0f0d" stroke="#1c2420" stroke-width="1" />
    <circle cx="32" cy="21" r="4" fill="#21a366" />
    <text x="44" y="25" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="#e6edf3">elansary.xlsx</text>
    <text x="976" y="23" text-anchor="end" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">Auto-calculated · Live API</text>

    <!-- Formula bar -->
    <rect x="0" y="36" width="1000" height="36" fill="#0e1411" />
    <line x1="0" y1="36" x2="1000" y2="36" stroke="#1c2420" stroke-width="1" />
    <line x1="0" y1="72" x2="1000" y2="72" stroke="#1c2420" stroke-width="1" />
    <rect x="14" y="42" width="54" height="24" rx="4" fill="#0b0f0d" stroke="#1c2420" stroke-width="1" />
    <text x="41" y="58" text-anchor="middle" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="#e6edf3">B2</text>
    <rect x="76" y="42" width="34" height="24" rx="4" fill="#0b0f0d" stroke="#1c2420" stroke-width="1" />
    <text x="93" y="58" text-anchor="middle" font-family="{SANS_FONT}" font-size="13" font-style="italic" font-weight="700" fill="#33c481">fx</text>
    <rect x="118" y="42" width="866" height="24" rx="4" fill="#0b0f0d" stroke="#1c2420" stroke-width="1" />

    <g clip-path="url(#fx-type-clip)">
      <text x="128" y="58" font-family="{MONO_FONT}" font-size="13" fill="#33c481">{html.escape(formula)}</text>
    </g>
    <rect x="126" y="46" width="2" height="16" fill="#33c481">
      <animate attributeName="x" values="{f_x_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
      <animate attributeName="opacity" values="1;0;1" dur="0.9s" repeatCount="indefinite" />
    </rect>

    <!-- Header backgrounds -->
    <rect x="0" y="72" width="1000" height="26" fill="#111814" />
    <rect x="0" y="72" width="40" height="276" fill="#111814" />

    <!-- Merged B2:F3 background highlight -->
    <rect x="84" y="126" width="840" height="68" fill="#0f1713" />
    {''.join(grid_lines)}
    {''.join(headers_svg)}

    <!-- Populated cells (fade in sequentially after formula completes) -->
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.2s" fill="freeze" />
      <text x="98" y="175" font-family="{SANS_FONT}" font-size="44" font-weight="800" letter-spacing="-1.2" fill="#e6edf3">Mohammed Elansary</text>
    </g>

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.4s" fill="freeze" />
      <text x="98" y="216" font-family="{SANS_FONT}" font-size="14.5" font-weight="500" fill="#8b949e">Full-Stack &amp; Automation Developer  ·  I turn repetitive work into software.</text>
    </g>

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.6s" fill="freeze" />
      {row5_svg}
    </g>

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.8s" fill="freeze" />
      {''.join(stats_svg)}
    </g>

    <!-- Active green cell selection + fill handle -->
    <rect x="84" y="126" width="840" height="68" fill="#21a366" fill-opacity="0.06" stroke="#33c481" stroke-width="2">
      <animate attributeName="x" values="{sel_x}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
      <animate attributeName="y" values="{sel_y}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
      <animate attributeName="width" values="{sel_w}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
      <animate attributeName="height" values="{sel_h}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
    </rect>
    <rect x="921" y="191" width="6" height="6" fill="#33c481" stroke="#0b0f0d" stroke-width="1">
      <animate attributeName="x" values="{handle_x}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
      <animate attributeName="y" values="{handle_y}" keyTimes="{sel_kt}" calcMode="discrete" dur="10s" begin="2.0s" repeatCount="indefinite" />
    </rect>

    <!-- Bottom sheet tabs -->
    <rect x="0" y="348" width="1000" height="32" fill="#111814" />
    <line x1="0" y1="348" x2="1000" y2="348" stroke="#1c2420" stroke-width="1" />
    <rect x="40" y="348" width="96" height="28" fill="#0b0f0d" />
    <rect x="40" y="373" width="96" height="3" fill="#33c481" />
    <text x="88" y="367" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" fill="#33c481">Profile</text>
    <text x="178" y="367" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">Projects</text>
    <text x="260" y="367" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">Stack</text>
    <text x="342" y="367" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">Contact</text>
  </g>
  <rect x="1" y="1" width="998" height="378" rx="16" fill="none" stroke="#1c2420" stroke-width="1.2" />
</svg>
"""


def build_spreadsheet_label(tab_name: str, cell_range: str) -> str:
    """Render a Spreadsheet section bar SVG (1000x44)."""
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 44" width="100%" role="img" aria-label="{html.escape(tab_name)}">
  <defs>
    <clipPath id="s-lbl-clip">
      <rect x="1" y="1" width="998" height="42" rx="10" />
    </clipPath>
  </defs>
  <g clip-path="url(#s-lbl-clip)">
    <rect x="1" y="1" width="998" height="42" rx="10" fill="#111814" />
    <rect x="14" y="6" width="180" height="37" rx="6" fill="#0b0f0d" stroke="#1c2420" stroke-width="1" />
    <rect x="14" y="40" width="180" height="3" fill="#33c481" />
    <text x="32" y="28" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="#33c481">{html.escape(tab_name)}</text>
    <text x="976" y="27" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">{html.escape(cell_range)}</text>
  </g>
  <rect x="1" y="1" width="998" height="42" rx="10" fill="none" stroke="#1c2420" stroke-width="1" />
</svg>
"""


def build_spreadsheet_card(proj: dict[str, str], index: int, stars: int) -> str:
    """Render a Spreadsheet mini-sheet project card SVG (480x170)."""
    lines = wrap_lines(proj["desc"], 408, 13, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="44" y="{88 + i * 20}" font-family="{SANS_FONT}" font-size="13" fill="#8b949e">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )
    action = "=DEMO()" if proj.get("live") else f"=OPEN()  ★{stars}"

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 170" width="100%" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="sc-clip-{index}">
      <rect x="1" y="1" width="478" height="168" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#sc-clip-{index})">
    <rect x="1" y="1" width="478" height="168" rx="14" fill="#0b0f0d" />
    <rect x="0" y="0" width="480" height="24" fill="#111814" />
    <rect x="0" y="24" width="30" height="146" fill="#111814" />

    <!-- Grid lines -->
    <line x1="30" y1="0" x2="30" y2="170" stroke="#1c2420" stroke-width="1" />
    <line x1="255" y1="128" x2="255" y2="170" stroke="#1c2420" stroke-width="1" />
    <line x1="454" y1="0" x2="454" y2="170" stroke="#1c2420" stroke-width="1" />
    <line x1="0" y1="24" x2="480" y2="24" stroke="#1c2420" stroke-width="1" />
    <line x1="0" y1="64" x2="480" y2="64" stroke="#1c2420" stroke-width="1" />
    <line x1="0" y1="128" x2="480" y2="128" stroke="#1c2420" stroke-width="1" />

    <!-- Headers -->
    <text x="142" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">A</text>
    <text x="354" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">B</text>
    <text x="467" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">C</text>
    <text x="15" y="49" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">1</text>
    <text x="15" y="100" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">2</text>
    <text x="15" y="153" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="#6b7d73">3</text>

    <!-- Row 1 active title cell -->
    <rect x="30" y="24" width="424" height="40" fill="#21a366" fill-opacity="0.06" stroke="#33c481" stroke-width="1.6" />
    <rect x="451" y="61" width="5" height="5" fill="#33c481" />
    <text x="44" y="50" font-family="{SANS_FONT}" font-size="18.5" font-weight="700" fill="#e6edf3">{html.escape(proj['name'])}</text>

    <!-- Row 2 description -->
    {desc_svg}

    <!-- Row 3 metadata -->
    <text x="44" y="153" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">lang</text>
    <circle cx="90" cy="149" r="3.5" fill="{proj['lang_color']}" />
    <text x="100" y="153" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="#e6edf3">{html.escape(proj['lang'])}</text>
    <text x="440" y="153" text-anchor="end" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="#33c481">{html.escape(action)}</text>
  </g>
  <rect x="1" y="1" width="478" height="168" rx="14" fill="none" stroke="#1c2420" stroke-width="1.2" />
</svg>
"""


def build_spreadsheet_stack(icons: dict[str, str]) -> str:
    """Render the Spreadsheet grid stack panel (1000x240)."""
    # Row-num col 0..38, Category 38..210 (172px), 5 tool cols 210..1000 (158px each)
    col_x = [38, 210, 368, 526, 684, 842]
    col_labels = ["Category", "A", "B", "C", "D", "E"]
    row_h = 48
    top_y = 32

    parts: list[str] = [
        '<rect x="0" y="0" width="1000" height="32" fill="#111814" />',
        '<rect x="0" y="32" width="38" height="208" fill="#111814" />',
    ]
    for i, cx in enumerate(col_x):
        parts.append(
            f'<line x1="{cx}" y1="0" x2="{cx}" y2="240" stroke="#1c2420" stroke-width="1" />'
        )
        mid = cx + (172 if i == 0 else 158) / 2
        parts.append(
            f'<text x="{mid:.1f}" y="20" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="#6b7d73">{col_labels[i]}</text>'
        )

    for r in range(5):
        ry = top_y + r * row_h
        parts.append(
            f'<line x1="0" y1="{ry}" x2="1000" y2="{ry}" stroke="#1c2420" stroke-width="1" />'
        )

    for ri, (cat, items) in enumerate(STACK_GROUPS):
        ry = top_y + ri * row_h
        parts.append(
            f'<text x="19" y="{ry + 28}" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6b7d73">{ri + 1}</text>'
        )
        parts.append(
            f'<text x="54" y="{ry + 28}" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="#33c481">{html.escape(cat)}</text>'
        )
        for ci, (slug, label) in enumerate(items):
            cell_x = col_x[ci + 1]
            parts.append(render_icon(icons, slug, cell_x + 14, ry + 16, 16, "#c9d1d9"))
            parts.append(
                f'<text x="{cell_x + 38}" y="{ry + 28}" font-family="{SANS_FONT}" font-size="13" font-weight="500" fill="#e6edf3">{html.escape(label)}</text>'
            )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 240" width="100%" role="img" aria-label="Tech Stack Sheet">
  <defs>
    <clipPath id="s-stack-clip">
      <rect x="1" y="1" width="998" height="238" rx="16" />
    </clipPath>
  </defs>
  <g clip-path="url(#s-stack-clip)">
    <rect x="1" y="1" width="998" height="238" rx="16" fill="#0b0f0d" />
    {''.join(parts)}
  </g>
  <rect x="1" y="1" width="998" height="238" rx="16" fill="none" stroke="#1c2420" stroke-width="1.2" />
</svg>
"""


# ---------------------------------------------------------------------------
# Concept C: TERMINAL / RICE
# ---------------------------------------------------------------------------


def build_pixel_monogram(x0: float, y0: float) -> str:
    """Draw 5x7 bitmap pixel-art initials 'ME' as styled SVG rects."""
    m_rows = [
        "10001",
        "11011",
        "10101",
        "10001",
        "10001",
        "10001",
        "10001",
    ]
    e_rows = [
        "11111",
        "10000",
        "10000",
        "11110",
        "10000",
        "10000",
        "11111",
    ]
    row_shades = [
        "#e6be78",
        "#e0b266",
        "#d8a657",
        "#d09c4d",
        "#c59043",
        "#ba8539",
        "#ae7b31",
    ]
    step = 15
    size = 12
    rects: list[str] = []
    for r in range(7):
        col_fill = row_shades[r]
        for c in range(5):
            if m_rows[r][c] == "1":
                rects.append(
                    f'<rect x="{x0 + c * step:.1f}" y="{y0 + r * step:.1f}" width="{size}" height="{size}" rx="2" fill="{col_fill}" />'
                )
            if e_rows[r][c] == "1":
                rects.append(
                    f'<rect x="{x0 + (c + 7) * step:.1f}" y="{y0 + r * step:.1f}" width="{size}" height="{size}" rx="2" fill="{col_fill}" />'
                )
    return "".join(rects)


def build_terminal_hero(data: dict) -> str:
    """Render the Terminal / dwm rice concept hero SVG (1000x400)."""
    cmd_text = "neofetch"
    t_vals, t_times = discrete_typing_values(cmd_text, 8.2, padding=4.0)

    info_rows: list[tuple[str, str]] = [
        ("role", "Full-Stack & Automation Developer"),
        ("os", "Linux · Android/Termux · Windows"),
        ("shell", "bash, powershell"),
        ("langs", "TypeScript, Python, VBA, JavaScript"),
        ("focus", "browser extensions · llm pipelines · office automation"),
        ("repos", f"{data['public_repos']} public · {data['total_stars']} stars"),
    ]
    if data["commits"] is not None:
        info_rows.append(("commits", f"{data['commits']} last year"))
    info_rows.append(("uptime", f"since {data['since']}"))
    info_rows.append(("contact", "MohammedElansary@proton.me"))

    info_svg: list[str] = [
        f'<g opacity="0"><animate attributeName="opacity" from="0" to="1" dur="0.18s" begin="0.90s" fill="freeze" />'
        f'<text x="300" y="102" font-family="{MONO_FONT}" font-size="13.5" font-weight="700" fill="#d8a657">mohammed<tspan fill="#6c6c6c">@</tspan><tspan fill="#a9b665">elansary</tspan></text>'
        f'<text x="300" y="119" font-family="{MONO_FONT}" font-size="12" fill="#3a3a3a">-----------------</text></g>'
    ]
    for idx, (k, v) in enumerate(info_rows):
        y = 140 + idx * 21
        delay = 0.96 + idx * 0.07
        info_svg.append(
            f'<g opacity="0"><animate attributeName="opacity" from="0" to="1" dur="0.16s" begin="{delay:.2f}s" fill="freeze" />'
            f'<text x="300" y="{y}" font-family="{MONO_FONT}" font-size="13" font-weight="700" fill="#d8a657">{html.escape(k)}</text>'
            f'<text x="386" y="{y}" font-family="{MONO_FONT}" font-size="13" fill="#d4d4d4">{html.escape(v)}</text></g>'
        )

    palette_colors = [
        "#1d2021",
        "#ea6962",
        "#a9b665",
        "#d8a657",
        "#7daea3",
        "#d3869b",
        "#89b482",
        "#d4d4d4",
    ]
    palette_y = 140 + len(info_rows) * 21 + 10
    palette_delay = 0.96 + len(info_rows) * 0.07 + 0.08
    swatches = "".join(
        f'<rect x="{300 + i * 26}" y="{palette_y}" width="22" height="13" rx="2" fill="{col}" />'
        for i, col in enumerate(palette_colors)
    )

    tags_svg: list[str] = []
    for t in range(1, 6):
        tx = 12 + (t - 1) * 28
        if t == 1:
            tags_svg.append(
                f'<rect x="{tx}" y="5" width="24" height="20" rx="3" fill="#d8a657" />'
                f'<text x="{tx + 12}" y="19" text-anchor="middle" font-family="{MONO_FONT}" font-size="12" font-weight="700" fill="#0c0c0c">{t}</text>'
            )
        else:
            tags_svg.append(
                f'<text x="{tx + 12}" y="19" text-anchor="middle" font-family="{MONO_FONT}" font-size="12" fill="#6c6c6c">{t}</text>'
            )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 400" width="100%" role="img" aria-label="Mohammed Elansary — dwm terminal profile">
  <defs>
    <clipPath id="term-clip">
      <rect x="1" y="1" width="998" height="398" rx="16" />
    </clipPath>
    <clipPath id="cmd-type-clip">
      <rect x="178" y="45" width="0" height="20">
        <animate attributeName="width" values="{t_vals}" keyTimes="{t_times}" calcMode="discrete" dur="0.65s" begin="0.2s" fill="freeze" />
      </rect>
    </clipPath>
  </defs>

  <g clip-path="url(#term-clip)">
    <rect x="1" y="1" width="998" height="398" rx="16" fill="#0c0c0c" />

    <!-- dwm status bar -->
    <rect x="0" y="0" width="1000" height="30" fill="#141414" />
    <line x1="0" y1="30" x2="1000" y2="30" stroke="#262626" stroke-width="1" />
    {''.join(tags_svg)}
    <text x="164" y="19" font-family="{MONO_FONT}" font-size="12" fill="#6c6c6c">[]=</text>
    <text x="200" y="19" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="#d4d4d4">profile</text>
    <text x="980" y="19" text-anchor="end" font-family="{MONO_FONT}" font-size="12" fill="#8b949e">cpu 12% <tspan fill="#3a3a3a">│</tspan> <tspan fill="#d8a657">2026-12-11</tspan> <tspan fill="#3a3a3a">│</tspan> bat <tspan fill="#a9b665">76%</tspan></text>

    <!-- Initial command prompt -->
    <text x="28" y="60" font-family="{MONO_FONT}" font-size="13.5" font-weight="700" fill="#a9b665">ansary@arch <tspan fill="#7daea3">~</tspan> <tspan fill="#d4d4d4">$</tspan></text>
    <g clip-path="url(#cmd-type-clip)">
      <text x="178" y="60" font-family="{MONO_FONT}" font-size="13.5" fill="#d4d4d4">{cmd_text}</text>
    </g>

    <!-- Pixel-art ME monogram -->
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.25s" begin="0.90s" fill="freeze" />
      {build_pixel_monogram(58, 132)}
      <text x="146" y="266" text-anchor="middle" font-family="{MONO_FONT}" font-size="11.5" fill="#6c6c6c">arch · dwm · termux</text>
    </g>

    {''.join(info_svg)}

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.2s" begin="{palette_delay:.2f}s" fill="freeze" />
      {swatches}
    </g>

    <!-- Final ready prompt with blinking block cursor -->
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.15s" begin="{palette_delay + 0.15:.2f}s" fill="freeze" />
      <text x="28" y="378" font-family="{MONO_FONT}" font-size="13.5" font-weight="700" fill="#a9b665">ansary@arch <tspan fill="#7daea3">~</tspan> <tspan fill="#d4d4d4">$</tspan></text>
      <rect x="178" y="365" width="8.5" height="15" fill="#d8a657">
        <animate attributeName="opacity" values="1;0;1" dur="1.0s" repeatCount="indefinite" />
      </rect>
    </g>
  </g>
  <rect x="1" y="1" width="998" height="398" rx="16" fill="none" stroke="#262626" stroke-width="1.2" />
</svg>
"""


def build_terminal_label(cmd: str, hint: str) -> str:
    """Render a Terminal section header SVG (1000x44)."""
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 44" width="100%" role="img" aria-label="{html.escape(cmd)}">
  <rect x="1" y="1" width="998" height="42" rx="10" fill="#141414" stroke="#262626" stroke-width="1" />
  <text x="20" y="27" font-family="{MONO_FONT}" font-size="13" font-weight="700" fill="#a9b665">$</text>
  <text x="36" y="27" font-family="{MONO_FONT}" font-size="13" font-weight="600" fill="#d4d4d4">{html.escape(cmd)}</text>
  <text x="978" y="27" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="#6c6c6c">{html.escape(hint)}</text>
</svg>
"""


def build_terminal_card(proj: dict[str, str], index: int, stars: int) -> str:
    """Render a Terminal project card SVG (480x170)."""
    lines = wrap_lines(proj["desc"], 432, 13, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="22" y="{94 + i * 20}" font-family="{SANS_FONT}" font-size="13" fill="#a8a8a8">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )
    cmd_header = f"$ cat ~/projects/{proj['name']}/README"
    footer_left = f"[{proj['short_lang']}]  ★{stars}"
    footer_right = "live ↗" if proj.get("live") else "↗"

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 170" width="100%" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="tc-clip-{index}">
      <rect x="1" y="1" width="478" height="168" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#tc-clip-{index})">
    <rect x="1" y="1" width="478" height="168" rx="14" fill="#0c0c0c" />
    <rect x="0" y="0" width="480" height="30" fill="#141414" />
    <line x1="0" y1="30" x2="480" y2="30" stroke="#262626" stroke-width="1" />
    <text x="18" y="19" font-family="{MONO_FONT}" font-size="11" fill="#6c6c6c">{html.escape(cmd_header)}</text>
    <text x="22" y="62" font-family="{MONO_FONT}" font-size="17.5" font-weight="700" fill="#d8a657">{html.escape(proj['name'])}</text>
    {desc_svg}
    <line x1="22" y1="134" x2="458" y2="134" stroke="#1e1e1e" stroke-width="1" />
    <text x="22" y="154" font-family="{MONO_FONT}" font-size="12" fill="#a9b665">{html.escape(footer_left)}</text>
    <text x="458" y="154" text-anchor="end" font-family="{MONO_FONT}" font-size="12.5" font-weight="700" fill="#d8a657">{html.escape(footer_right)}</text>
  </g>
  <rect x="1" y="1" width="478" height="168" rx="14" fill="none" stroke="#262626" stroke-width="1.2" />
</svg>
"""


def build_terminal_stack(icons: dict[str, str]) -> str:
    """Render a 2-column `$ tree ~/stack` SVG (1000x316)."""
    left_groups = STACK_GROUPS[:2]
    right_groups = STACK_GROUPS[2:]

    def render_tree_col(groups: list[tuple[str, list[tuple[str, str]]]], x0: float, root_label: str) -> str:
        out: list[str] = [
            f'<text x="{x0}" y="40" font-family="{MONO_FONT}" font-size="13" font-weight="700" fill="#a9b665">$ <tspan fill="#d4d4d4">tree {html.escape(root_label)}</tspan></text>'
        ]
        y = 68
        for gi, (group_name, items) in enumerate(groups):
            is_last_group = gi == len(groups) - 1
            branch = "└──" if is_last_group else "├──"
            prefix = "    " if is_last_group else "│   "
            out.append(
                f'<text x="{x0}" y="{y}" font-family="{MONO_FONT}" font-size="13" fill="#6c6c6c">{branch} <tspan font-weight="700" fill="#d8a657">{html.escape(group_name.lower().replace(" & ", "-"))}/</tspan></text>'
            )
            y += 26
            for ii, (slug, label) in enumerate(items):
                sub_branch = "└──" if ii == len(items) - 1 else "├──"
                out.append(
                    f'<text x="{x0}" y="{y}" font-family="{MONO_FONT}" font-size="12.5" fill="#6c6c6c">{html.escape(prefix + sub_branch)}</text>'
                )
                out.append(render_icon(icons, slug, x0 + 90, y - 12, 15, "#d4d4d4"))
                out.append(
                    f'<text x="{x0 + 114}" y="{y}" font-family="{MONO_FONT}" font-size="12.5" fill="#d4d4d4">{html.escape(label)}</text>'
                )
                y += 24
            y += 12
        return "".join(out)

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 356" width="100%" role="img" aria-label="Tech Stack Tree">
  <rect x="1" y="1" width="998" height="354" rx="16" fill="#0c0c0c" stroke="#262626" stroke-width="1.2" />
  {render_tree_col(left_groups, 34, "~/stack/core")}
  <line x1="500" y1="24" x2="500" y2="332" stroke="#1e1e1e" stroke-width="1" />
  {render_tree_col(right_groups, 534, "~/stack/ops")}
</svg>
"""


# ---------------------------------------------------------------------------
# README & Preview HTML emitters
# ---------------------------------------------------------------------------


def build_recent_markdown(recent: list[dict[str, str]]) -> str:
    """Format the 5 most recently pushed non-fork repos as Markdown bullets."""
    lines: list[str] = []
    for item in recent:
        lang = f" `{item['lang']}`" if item["lang"] else ""
        date = f" *({item['date']})*" if item["date"] else ""
        lines.append(
            f"- [**{item['name']}**]({item['url']}){lang} — {item['desc']}{date}"
        )
    return "\n".join(lines)


def build_recent_html(recent: list[dict[str, str]]) -> str:
    """Format the recent activity list as GitHub-styled HTML."""
    items: list[str] = []
    for item in recent:
        lang = f' <code>{html.escape(item["lang"])}</code>' if item["lang"] else ""
        date = f' <em>({html.escape(item["date"])})</em>' if item["date"] else ""
        items.append(
            f'<li><a href="{html.escape(item["url"])}"><strong>{html.escape(item["name"])}</strong></a>'
            f'{lang} — {html.escape(item["desc"])}{date}</li>'
        )
    return "<ul>\n" + "\n".join(items) + "\n</ul>"


def build_readme_md(data: dict) -> str:
    """Compose the per-concept README.md using relative paths."""
    u = data["username"]
    card_rows: list[str] = []
    for i in range(0, len(PROJECTS), 2):
        left = PROJECTS[i]
        right = PROJECTS[i + 1]
        card_rows.append(
            f'<p align="center">\n'
            f'  <a href="{left["url"]}"><img src="./card-{left["name"]}.svg" alt="{left["name"]}" width="48%" /></a>'
            f' <a href="{right["url"]}"><img src="./card-{right["name"]}.svg" alt="{right["name"]}" width="48%" /></a>\n'
            f"</p>"
        )

    recent_md = build_recent_markdown(data["recent"])

    return f"""<p align="center">
  <a href="https://github.com/{u}">
    <img src="./hero.svg" alt="Mohammed Elansary — Full-Stack & Automation Developer" width="100%" />
  </a>
</p>

<p align="center">
  <a href="mailto:MohammedElansary@proton.me">MohammedElansary@proton.me</a>
  &nbsp;·&nbsp;
  <a href="https://mohammedelansary-dev.github.io/format-builder/">format-builder (live)</a>
  &nbsp;·&nbsp;
  <a href="https://github.com/{u}?tab=repositories">all repositories</a>
</p>

<p align="center">
  <img src="./label-projects.svg" alt="Selected Projects" width="100%" />
</p>

{chr(10).join(card_rows)}

<p align="center">
  <img src="./stack.svg" alt="Tech Stack" width="100%" />
</p>

<p align="center">
  <img src="./label-recent.svg" alt="Recent Activity" width="100%" />
</p>

<!-- RECENT_ACTIVITY:START -->
{recent_md}
<!-- RECENT_ACTIVITY:END -->
"""


def build_preview_html(concept: str, theme: str, data: dict) -> str:
    """Generate a local GitHub-like README preview page for dark or light mode."""
    u = data["username"]
    if theme == "dark":
        page_bg = "#0d1117"
        box_border = "#30363d"
        text_col = "#e6edf3"
        link_col = "#58a6ff"
        code_bg = "rgba(110,118,129,0.4)"
    else:
        page_bg = "#ffffff"
        box_border = "#d0d7de"
        text_col = "#1f2328"
        link_col = "#0969da"
        code_bg = "rgba(175,184,193,0.2)"

    card_rows_html: list[str] = []
    for i in range(0, len(PROJECTS), 2):
        left = PROJECTS[i]
        right = PROJECTS[i + 1]
        card_rows_html.append(
            f'<p class="card-row">'
            f'<a href="{left["url"]}"><img src="./card-{left["name"]}.svg" alt="{left["name"]}" /></a> '
            f'<a href="{right["url"]}"><img src="./card-{right["name"]}.svg" alt="{right["name"]}" /></a>'
            f"</p>"
        )

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>{html.escape(concept)} — GitHub README Preview ({theme})</title>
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
      margin-bottom: 16px;
      opacity: 0.85;
    }}
    a {{ color: {link_col}; text-decoration: none; }}
    a:hover {{ text-decoration: underline; }}
    .block {{ margin: 0 0 16px; text-align: center; }}
    .block img {{ width: 100%; height: auto; display: block; }}
    .contact {{
      text-align: center;
      margin: 8px 0 20px;
      font-size: 14px;
    }}
    .card-row {{
      display: flex;
      justify-content: center;
      gap: 12px;
      margin: 0 0 12px;
    }}
    .card-row a {{
      display: block;
      width: 48%;
    }}
    .card-row img {{
      width: 100%;
      height: auto;
      display: block;
    }}
    ul {{
      margin: 12px 0 0;
      padding-left: 24px;
    }}
    li {{
      margin: 6px 0;
      font-size: 14.5px;
    }}
    code {{
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 85%;
      padding: 0.15em 0.4em;
      border-radius: 6px;
      background: {code_bg};
    }}
  </style>
</head>
<body>
  <div class="readme-box">
    <div class="readme-header">{html.escape(u)} / README.md · concept: {html.escape(concept)}</div>
    <div class="block"><a href="https://github.com/{u}"><img src="./hero.svg" alt="Hero" /></a></div>
    <div class="contact">
      <a href="mailto:MohammedElansary@proton.me">MohammedElansary@proton.me</a>
      &nbsp;·&nbsp;
      <a href="https://mohammedelansary-dev.github.io/format-builder/">format-builder (live)</a>
      &nbsp;·&nbsp;
      <a href="https://github.com/{u}?tab=repositories">all repositories</a>
    </div>
    <div class="block"><img src="./label-projects.svg" alt="Projects" /></div>
    {''.join(card_rows_html)}
    <div class="block" style="margin-top: 16px;"><img src="./stack.svg" alt="Stack" /></div>
    <div class="block"><img src="./label-recent.svg" alt="Recent" /></div>
    {build_recent_html(data["recent"])}
  </div>
</body>
</html>
"""


def write_concept(concept: str, out_dir: Path, data: dict, icons: dict[str, str]) -> None:
    """Write all SVGs, README.md, and preview HTMLs for one concept."""
    cdir = out_dir / concept
    cdir.mkdir(parents=True, exist_ok=True)
    stars_map = data["stars_by_name"]

    if concept == "pipeline":
        (cdir / "hero.svg").write_text(build_pipeline_hero(data, icons), encoding="utf-8")
        (cdir / "label-projects.svg").write_text(
            build_pipeline_label("// selected work", "06 repositories"), encoding="utf-8"
        )
        (cdir / "label-recent.svg").write_text(
            build_pipeline_label("// recently shipped", "auto-updated via GitHub Actions"),
            encoding="utf-8",
        )
        for idx, proj in enumerate(PROJECTS):
            (cdir / f"card-{proj['name']}.svg").write_text(
                build_pipeline_card(proj, idx, stars_map.get(proj["name"], 0)),
                encoding="utf-8",
            )
        (cdir / "stack.svg").write_text(build_pipeline_stack(icons), encoding="utf-8")

    elif concept == "spreadsheet":
        (cdir / "hero.svg").write_text(build_spreadsheet_hero(data), encoding="utf-8")
        (cdir / "label-projects.svg").write_text(
            build_spreadsheet_label("Sheet: Projects", "A1:C3 · 6 workbooks"),
            encoding="utf-8",
        )
        (cdir / "label-recent.svg").write_text(
            build_spreadsheet_label("Sheet: Recent", "SORT(pushed_at, -1)"),
            encoding="utf-8",
        )
        for idx, proj in enumerate(PROJECTS):
            (cdir / f"card-{proj['name']}.svg").write_text(
                build_spreadsheet_card(proj, idx, stars_map.get(proj["name"], 0)),
                encoding="utf-8",
            )
        (cdir / "stack.svg").write_text(build_spreadsheet_stack(icons), encoding="utf-8")

    elif concept == "terminal":
        (cdir / "hero.svg").write_text(build_terminal_hero(data), encoding="utf-8")
        (cdir / "label-projects.svg").write_text(
            build_terminal_label("ls ~/projects", "6 pinned"), encoding="utf-8"
        )
        (cdir / "label-recent.svg").write_text(
            build_terminal_label("git log --recent", "top 5"), encoding="utf-8"
        )
        for idx, proj in enumerate(PROJECTS):
            (cdir / f"card-{proj['name']}.svg").write_text(
                build_terminal_card(proj, idx, stars_map.get(proj["name"], 0)),
                encoding="utf-8",
            )
        (cdir / "stack.svg").write_text(build_terminal_stack(icons), encoding="utf-8")

    else:
        raise ValueError(f"Unknown concept: {concept}")

    (cdir / "README.md").write_text(build_readme_md(data), encoding="utf-8")
    (cdir / "preview-dark.html").write_text(
        build_preview_html(concept, "dark", data), encoding="utf-8"
    )
    (cdir / "preview-light.html").write_text(
        build_preview_html(concept, "light", data), encoding="utf-8"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Build profile README concepts.")
    parser.add_argument(
        "--concept",
        choices=["pipeline", "spreadsheet", "terminal", "all"],
        default="all",
    )
    parser.add_argument("--out", default="concepts")
    args = parser.parse_args()

    username = os.environ.get("GITHUB_USERNAME", "MohammedElansary-dev")
    token = os.environ.get("GITHUB_TOKEN") or None

    data = fetch_github_data(username, token)
    icons = load_icon_paths()
    out_dir = Path(args.out)
    if not out_dir.is_absolute():
        out_dir = ROOT_DIR / out_dir

    targets = (
        ["pipeline", "spreadsheet", "terminal"]
        if args.concept == "all"
        else [args.concept]
    )
    for concept in targets:
        write_concept(concept, out_dir, data, icons)
        print(f"Generated concept '{concept}' in {out_dir / concept}")


if __name__ == "__main__":
    main()
