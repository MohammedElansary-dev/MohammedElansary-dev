"""Generate adaptive GitHub Snapshot SVGs and refresh recent activity in README.md."""

from __future__ import annotations

import collections
from datetime import datetime, timezone
import html
import json
import os
from pathlib import Path
import re
import urllib.request

ROOT_DIR = Path(__file__).resolve().parent.parent
ASSETS_DIR = ROOT_DIR / "assets"
README_PATH = ROOT_DIR / "README.md"

START_MARKER = "<!-- RECENT_ACTIVITY:START -->"
END_MARKER = "<!-- RECENT_ACTIVITY:END -->"

LANGUAGE_COLORS: dict[str, str] = {
    "TypeScript": "#3178c6",
    "Python": "#3572A5",
    "JavaScript": "#f1e05a",
    "VBA": "#867db1",
    "Shell": "#89e051",
    "HTML": "#e34c26",
    "CSS": "#563d7c",
    "C#": "#178600",
    "Visual Basic 6.0": "#2c6353",
    "Dart": "#00B4AB",
}
FALLBACK_LANG_COLOR = "#8b949e"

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

THEMES: dict[str, dict[str, str]] = {
    "dark": {
        "bg_start": "#0d1117",
        "bg_end": "#161b22",
        "border": "#30363d",
        "divider": "#21262d",
        "tile_bg": "#161b22",
        "tile_border": "#30363d",
        "title": "#f0f6fc",
        "text": "#c9d1d9",
        "muted": "#8b949e",
        "accent": "#10b981",
        "bar_bg": "#21262d",
    },
    "light": {
        "bg_start": "#ffffff",
        "bg_end": "#f6f8fa",
        "border": "#d0d7de",
        "divider": "#e5e9f0",
        "tile_bg": "#ffffff",
        "tile_border": "#d0d7de",
        "title": "#1f2328",
        "text": "#1f2328",
        "muted": "#59636e",
        "accent": "#059669",
        "bar_bg": "#eaeef2",
    },
}


def fetch_json(url: str, token: str | None) -> dict | list:
    """Fetch JSON payload from the GitHub REST API."""
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "MohammedElansary-profile-updater",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"

    request = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(request, timeout=20) as response:
        return json.loads(response.read().decode("utf-8"))


def truncate_text(text: str, max_len: int = 115) -> str:
    """Normalize whitespace and truncate text cleanly to max_len characters."""
    cleaned = " ".join(text.split())
    if len(cleaned) <= max_len:
        return cleaned
    return cleaned[: max_len - 1].rstrip(" ,;:-") + "…"


def format_month_year(iso_timestamp: str | None) -> str:
    """Convert an ISO-8601 timestamp into 'MMM YYYY' format."""
    if not iso_timestamp:
        return ""
    dt = datetime.fromisoformat(iso_timestamp.replace("Z", "+00:00"))
    return dt.strftime("%b %Y")


def compute_languages(non_fork_repos: list[dict]) -> list[tuple[str, float, str]]:
    """Return top 5 primary languages as (name, percentage, hex_color)."""
    counts = collections.Counter(
        repo["language"] for repo in non_fork_repos if repo.get("language")
    )
    total = sum(counts.values())
    if total == 0:
        return []

    top = counts.most_common(5)
    top_total = sum(count for _, count in top)
    return [
        (
            lang,
            (count / top_total) * 100.0,
            LANGUAGE_COLORS.get(lang, FALLBACK_LANG_COLOR),
        )
        for lang, count in top
    ]


def render_stats_svg(
    theme_name: str,
    public_repos: int,
    total_stars: int,
    active_since: str,
    languages: list[tuple[str, float, str]],
    updated_date: str,
) -> str:
    """Render an adaptive dark or light GitHub Snapshot SVG card."""
    t = THEMES[theme_name]
    font_family = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Helvetica, Arial, sans-serif"

    metrics = [
        ("Public Repos", str(public_repos), 28),
        ("Total Stars", str(total_stars), 146),
        ("Active Since", active_since, 264),
    ]

    metric_blocks: list[str] = []
    for label, value, x_pos in metrics:
        metric_blocks.append(
            f'<rect x="{x_pos}" y="48" width="106" height="72" rx="10" '
            f'fill="{t["tile_bg"]}" stroke="{t["tile_border"]}" stroke-width="1" />'
            f'<text x="{x_pos + 14}" y="82" font-family="{font_family}" '
            f'font-size="24" font-weight="700" fill="{t["title"]}">{html.escape(value)}</text>'
            f'<text x="{x_pos + 14}" y="104" font-family="{font_family}" '
            f'font-size="11.5" font-weight="500" fill="{t["muted"]}">{html.escape(label)}</text>'
        )

    bar_x = 406
    bar_y = 54
    bar_width = 424
    bar_height = 12

    bar_segments: list[str] = []
    cursor_x = float(bar_x)
    for index, (_, pct, color) in enumerate(languages):
        if index == len(languages) - 1:
            seg_width = max(0.0, (bar_x + bar_width) - cursor_x)
        else:
            seg_width = bar_width * (pct / 100.0)
        bar_segments.append(
            f'<rect x="{cursor_x:.2f}" y="{bar_y}" width="{seg_width:.2f}" '
            f'height="{bar_height}" fill="{color}" />'
        )
        cursor_x += seg_width

    legend_items: list[str] = []
    for index, (lang, pct, color) in enumerate(languages):
        col = index % 3
        row = index // 3
        lx = bar_x + col * 144
        ly = 90 + row * 24
        label_text = f"{lang} {pct:.0f}%"
        legend_items.append(
            f'<circle cx="{lx + 5}" cy="{ly - 4}" r="4.5" fill="{color}" />'
            f'<text x="{lx + 15}" y="{ly}" font-family="{font_family}" '
            f'font-size="12" font-weight="500" fill="{t["text"]}">{html.escape(label_text)}</text>'
        )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 860 156" width="860" height="156" role="img" aria-label="GitHub Snapshot">
  <defs>
    <linearGradient id="stats-bg-{theme_name}" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="{t['bg_start']}" />
      <stop offset="100%" stop-color="{t['bg_end']}" />
    </linearGradient>
    <clipPath id="lang-bar-clip-{theme_name}">
      <rect x="{bar_x}" y="{bar_y}" width="{bar_width}" height="{bar_height}" rx="6" />
    </clipPath>
  </defs>

  <rect x="1" y="1" width="858" height="154" rx="14" fill="url(#stats-bg-{theme_name})" stroke="{t['border']}" stroke-width="1.5" />

  <text x="28" y="33" font-family="{font_family}" font-size="13" font-weight="700" fill="{t['accent']}">GITHUB SNAPSHOT</text>
  {''.join(metric_blocks)}

  <line x1="388" y1="22" x2="388" y2="134" stroke="{t['divider']}" stroke-width="1" />

  <text x="{bar_x}" y="33" font-family="{font_family}" font-size="13" font-weight="700" fill="{t['title']}">Primary Languages</text>
  <rect x="{bar_x}" y="{bar_y}" width="{bar_width}" height="{bar_height}" rx="6" fill="{t['bar_bg']}" />
  <g clip-path="url(#lang-bar-clip-{theme_name})">
    {''.join(bar_segments)}
  </g>
  {''.join(legend_items)}

  <text x="830" y="138" text-anchor="end" font-family="{font_family}" font-size="10.5" fill="{t['muted']}">Auto-updated {html.escape(updated_date)}</text>
</svg>
"""


def build_recent_activity(non_fork_repos: list[dict]) -> str:
    """Format the 5 most recently pushed non-fork repositories as Markdown bullets."""
    lines: list[str] = []
    for repo in non_fork_repos[:5]:
        name = repo["name"]
        url = repo["html_url"]
        language = repo.get("language")
        raw_desc = (repo.get("description") or "").strip()
        desc = truncate_text(
            raw_desc or FALLBACK_DESCRIPTIONS.get(name, "Explore repository")
        )
        pushed_label = format_month_year(repo.get("pushed_at"))

        lang_part = f" `{language}`" if language else ""
        date_part = f" *({pushed_label})*" if pushed_label else ""
        lines.append(f"- [**{name}**]({url}){lang_part} — {desc}{date_part}")

    return "\n".join(lines) if lines else "- No recent public activity found."


def update_readme_section(activity_markdown: str) -> None:
    """Replace content between RECENT_ACTIVITY markers in README.md."""
    content = README_PATH.read_text(encoding="utf-8")
    pattern = re.compile(
        rf"({re.escape(START_MARKER)})(.*?)({re.escape(END_MARKER)})",
        flags=re.DOTALL,
    )
    if not pattern.search(content):
        raise ValueError(
            f"Missing {START_MARKER} / {END_MARKER} markers in {README_PATH}"
        )

    replacement = f"{START_MARKER}\n{activity_markdown}\n{END_MARKER}"
    updated = pattern.sub(replacement, content, count=1)
    README_PATH.write_text(updated, encoding="utf-8")


def main() -> None:
    """Fetch GitHub profile data, write adaptive SVGs, and update README.md."""
    username = os.environ.get("GITHUB_USERNAME", "MohammedElansary-dev")
    token = os.environ.get("GITHUB_TOKEN") or None

    user = fetch_json(f"https://api.github.com/users/{username}", token)
    repos = fetch_json(
        f"https://api.github.com/users/{username}/repos?sort=pushed&per_page=100&type=owner",
        token,
    )

    if not isinstance(user, dict) or not isinstance(repos, list):
        raise RuntimeError("Unexpected response format from GitHub API")

    public_repos = int(user.get("public_repos", 0))
    total_stars = sum(int(repo.get("stargazers_count", 0)) for repo in repos)
    active_since = str(user.get("created_at", ""))[:4] or "2023"

    non_fork_repos = [
        repo
        for repo in repos
        if not repo.get("fork")
        and repo.get("name", "").lower() != username.lower()
    ]
    non_fork_repos.sort(key=lambda r: r.get("pushed_at") or "", reverse=True)

    languages = compute_languages(non_fork_repos)
    updated_date = datetime.now(timezone.utc).strftime("%Y-%m-%d")

    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    for theme_name in ("dark", "light"):
        svg = render_stats_svg(
            theme_name=theme_name,
            public_repos=public_repos,
            total_stars=total_stars,
            active_since=active_since,
            languages=languages,
            updated_date=updated_date,
        )
        (ASSETS_DIR / f"stats-{theme_name}.svg").write_text(svg, encoding="utf-8")

    activity_md = build_recent_activity(non_fork_repos)
    update_readme_section(activity_md)
    print(f"Updated stats SVGs and recent activity for {username} ({updated_date}).")


if __name__ == "__main__":
    main()
