"""Generate the interactive light/dark Spreadsheet GitHub profile README and SVGs."""

from __future__ import annotations

import argparse
from datetime import datetime
import html
import json
import os
from pathlib import Path
import urllib.request
import xml.etree.ElementTree as ET

SCRIPT_DIR = Path(__file__).resolve().parent
ROOT_DIR = SCRIPT_DIR.parent
ICONS_DIR = SCRIPT_DIR / "icons"
META_PATH = ROOT_DIR / "data" / "profile_meta.json"
CALENDAR_CACHE_PATH = ROOT_DIR / "data" / "calendar_cache.json"

MONO_FONT = (
    "ui-monospace, 'Cascadia Code', 'JetBrains Mono', SFMono-Regular, "
    "Menlo, Consolas, 'Liberation Mono', monospace"
)
SANS_FONT = "Inter, -apple-system, 'Segoe UI', Helvetica, Arial, sans-serif"

MOBILE_PROJECT_COUNT = 3

PROJECTS: list[dict[str, str]] = [
    {
        "name": "rip-it",
        "desc": "Offline Android speech-to-text app: on-device transcripts from any video or audio link.",
        "lang": "TypeScript",
        "lang_color": "#3178c6",
        "url": "https://github.com/MohammedElansary-dev/rip-it",
    },
    {
        "name": "format-builder",
        "desc": "Visual builder for Excel custom number formats: financials, dates, KPIs.",
        "lang": "TypeScript",
        "lang_color": "#3178c6",
        "url": "https://github.com/MohammedElansary-dev/format-builder",
        "live": "https://mohammedelansary-dev.github.io/format-builder/",
    },
    {
        "name": "youtube-transcript-clusterer",
        "desc": "Harvests YouTube transcripts, extracts insights with LLMs, clusters them.",
        "lang": "Python",
        "lang_color": "#3572A5",
        "url": "https://github.com/MohammedElansary-dev/youtube-transcript-clusterer",
    },
    {
        "name": "tradingview-strategy-scraper",
        "desc": "Chrome MV3 extension that extracts TradingView strategy reports into data.",
        "lang": "JavaScript",
        "lang_color": "#f1e05a",
        "url": "https://github.com/MohammedElansary-dev/tradingview-strategy-scraper",
    },
    {
        "name": "Native_Termux",
        "desc": "One-script XFCE4 desktop on Android via Termux, with VNC, SSH and audio.",
        "lang": "Shell",
        "lang_color": "#89e051",
        "url": "https://github.com/MohammedElansary-dev/Native_Termux",
    },
    {
        "name": "ExportAsUTF8_ForOldOffice",
        "desc": "UTF-8 CSV export for Excel 2010 that keeps Arabic text intact.",
        "lang": "VBA",
        "lang_color": "#867db1",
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

HEATMAP_LEVELS: dict[str, dict[str, str]] = {
    "light": {
        "NONE": "#f3f5f4",
        "FIRST_QUARTILE": "#ccebd7",
        "SECOND_QUARTILE": "#76c893",
        "THIRD_QUARTILE": "#2e9e5b",
        "FOURTH_QUARTILE": "#107c41",
    },
    "dark": {
        "NONE": "#121915",
        "FIRST_QUARTILE": "#0e4429",
        "SECOND_QUARTILE": "#006d32",
        "THIRD_QUARTILE": "#26a641",
        "FOURTH_QUARTILE": "#33c481",
    },
}

LEVEL_ORDER = [
    "NONE",
    "FIRST_QUARTILE",
    "SECOND_QUARTILE",
    "THIRD_QUARTILE",
    "FOURTH_QUARTILE",
]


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
    usable_px = max_width_px * 0.85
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


def fetch_private_commit_counts(
    token: str, viewer_id: str, since_iso: str
) -> dict[str, int]:
    """Count viewer-authored commits across non-fork private repos since since_iso."""
    counts: dict[str, int] = {}
    private_repos: list[tuple[str, str]] = []
    repo_cursor: str | None = None

    while True:
        repo_q = json.dumps(
            {
                "query": (
                    "query($cursor:String){viewer{repositories(first:100,after:$cursor,"
                    "affiliations:[OWNER,COLLABORATOR]){nodes{name owner{login} isPrivate "
                    "isFork defaultBranchRef{name}} pageInfo{hasNextPage endCursor}}}}"
                ),
                "variables": {"cursor": repo_cursor},
            }
        ).encode("utf-8")
        res = api_request("https://api.github.com/graphql", token, data=repo_q)
        if not isinstance(res, dict):
            break
        conn = (res.get("data", {}).get("viewer") or {}).get("repositories") or {}
        for node in conn.get("nodes") or []:
            if (
                node.get("isPrivate")
                and not node.get("isFork")
                and node.get("defaultBranchRef")
            ):
                owner = (node.get("owner") or {}).get("login")
                name = node.get("name")
                if owner and name:
                    private_repos.append((owner, name))
        page = conn.get("pageInfo") or {}
        if not page.get("hasNextPage"):
            break
        repo_cursor = page.get("endCursor")

    for owner, name in private_repos:
        cursor: str | None = None
        for _ in range(20):
            hist_q = json.dumps(
                {
                    "query": (
                        "query($owner:String!,$name:String!,$cursor:String,$since:GitTimestamp!,$vid:ID!){"
                        "repository(owner:$owner,name:$name){defaultBranchRef{target{... on Commit{"
                        "history(first:100,after:$cursor,since:$since,author:{id:$vid}){"
                        "nodes{committedDate} pageInfo{hasNextPage endCursor}}}}}}}"
                    ),
                    "variables": {
                        "owner": owner,
                        "name": name,
                        "cursor": cursor,
                        "since": since_iso,
                        "vid": viewer_id,
                    },
                }
            ).encode("utf-8")
            hres = api_request("https://api.github.com/graphql", token, data=hist_q)
            if not isinstance(hres, dict):
                break
            target = (
                ((hres.get("data", {}).get("repository") or {}).get("defaultBranchRef") or {}).get(
                    "target"
                )
                or {}
            )
            hist = target.get("history") or {}
            for node in hist.get("nodes") or []:
                cdate = str(node.get("committedDate") or "")[:10]
                if len(cdate) == 10:
                    counts[cdate] = counts.get(cdate, 0) + 1
            page = hist.get("pageInfo") or {}
            if not page.get("hasNextPage"):
                break
            cursor = page.get("endCursor")

    return counts


def assign_contribution_levels(weeks: list[dict]) -> tuple[int, int, int]:
    """Recompute quartile contributionLevel values and summary stats across weeks."""
    all_days = [d for w in weeks for d in (w.get("contributionDays") or [])]
    counts = [int(d.get("contributionCount", 0)) for d in all_days]
    nz = sorted(c for c in counts if c > 0)

    if nz:
        q1 = nz[int(0.25 * (len(nz) - 1))]
        q2 = nz[int(0.50 * (len(nz) - 1))]
        q3 = nz[int(0.75 * (len(nz) - 1))]
    else:
        q1 = q2 = q3 = 0

    for d in all_days:
        c = int(d.get("contributionCount", 0))
        if c <= 0:
            d["contributionLevel"] = "NONE"
        elif c <= q1:
            d["contributionLevel"] = "FIRST_QUARTILE"
        elif c <= q2:
            d["contributionLevel"] = "SECOND_QUARTILE"
        elif c <= q3:
            d["contributionLevel"] = "THIRD_QUARTILE"
        else:
            d["contributionLevel"] = "FOURTH_QUARTILE"

    total = sum(counts)
    active_days = len(nz)
    best_day = max(counts, default=0)
    return total, active_days, best_day


def fetch_extended_data(username: str, token: str | None) -> dict:
    """Fetch public profile data plus total repo count (with metadata fallback) and 365d calendar."""
    data = fetch_github_data(username, token)

    private_repos = 0
    if META_PATH.exists():
        try:
            meta = json.loads(META_PATH.read_text(encoding="utf-8"))
            private_repos = max(0, int(meta.get("private_repos", 0)))
        except Exception:
            private_repos = 0

    is_user_token = False
    viewer_id: str | None = None
    if token:
        try:
            viewer_q = json.dumps(
                {"query": "query { viewer { id login repositories(ownerAffiliations: OWNER) { totalCount } } }"}
            ).encode("utf-8")
            viewer_res = api_request("https://api.github.com/graphql", token, data=viewer_q)
            if isinstance(viewer_res, dict):
                viewer = viewer_res.get("data", {}).get("viewer") or {}
                if str(viewer.get("login", "")).lower() == username.lower():
                    is_user_token = True
                    viewer_id = viewer.get("id")
                    total_count = int(viewer["repositories"]["totalCount"])
                    private_repos = max(0, total_count - int(data["public_repos"]))
                    META_PATH.parent.mkdir(parents=True, exist_ok=True)
                    META_PATH.write_text(
                        json.dumps({"private_repos": private_repos}, indent=2) + "\n",
                        encoding="utf-8",
                    )
        except Exception:
            pass

    data["private_repos"] = private_repos
    data["total_repos"] = int(data["public_repos"]) + private_repos

    cached_counts: dict[str, int] = {}
    if CALENDAR_CACHE_PATH.exists():
        try:
            raw_cache = json.loads(CALENDAR_CACHE_PATH.read_text(encoding="utf-8"))
            if isinstance(raw_cache, dict):
                cached_counts = {str(k): max(0, int(v)) for k, v in raw_cache.items()}
        except Exception:
            cached_counts = {}

    calendar: dict = {
        "totalContributions": 0,
        "weeks": [{"contributionDays": []} for _ in range(53)],
        "active_days": 0,
        "best_day": 0,
    }
    if token:
        try:
            cal_q = json.dumps(
                {
                    "query": (
                        "query($login:String!){user(login:$login){contributionsCollection{"
                        "restrictedContributionsCount "
                        "contributionCalendar{totalContributions weeks{contributionDays{"
                        "date contributionCount contributionLevel}}}}}}"
                    ),
                    "variables": {"login": username},
                }
            ).encode("utf-8")
            cal_res = api_request("https://api.github.com/graphql", token, data=cal_q)
            if isinstance(cal_res, dict):
                cc = (cal_res.get("data", {}).get("user", {}) or {}).get(
                    "contributionsCollection"
                ) or {}
                cal = cc.get("contributionCalendar")
                restricted_count = int(cc.get("restrictedContributionsCount") or 0)
                if cal:
                    weeks = cal.get("weeks") or []
                    all_days = [d for w in weeks for d in (w.get("contributionDays") or [])]
                    first_date = str(all_days[0].get("date") or "") if all_days else ""
                    since_iso = f"{first_date}T00:00:00Z" if first_date else ""

                    if is_user_token and viewer_id and restricted_count == 0 and since_iso:
                        priv_counts = fetch_private_commit_counts(token, viewer_id, since_iso)
                        for d in all_days:
                            dt = str(d.get("date") or "")
                            d["contributionCount"] = int(d.get("contributionCount", 0)) + priv_counts.get(dt, 0)
                        merged_cache = {
                            str(d["date"]): int(d["contributionCount"])
                            for d in all_days
                            if d.get("date") and int(d.get("contributionCount", 0)) > 0
                        }
                        CALENDAR_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
                        CALENDAR_CACHE_PATH.write_text(
                            json.dumps(dict(sorted(merged_cache.items())), indent=2) + "\n",
                            encoding="utf-8",
                        )
                    elif restricted_count > 0:
                        merged_cache = {
                            str(d["date"]): int(d["contributionCount"])
                            for d in all_days
                            if d.get("date") and int(d.get("contributionCount", 0)) > 0
                        }
                        CALENDAR_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
                        CALENDAR_CACHE_PATH.write_text(
                            json.dumps(dict(sorted(merged_cache.items())), indent=2) + "\n",
                            encoding="utf-8",
                        )
                    else:
                        for d in all_days:
                            dt = str(d.get("date") or "")
                            d["contributionCount"] = max(
                                int(d.get("contributionCount", 0)),
                                cached_counts.get(dt, 0),
                            )

                    total_contribs, active_days, best_day = assign_contribution_levels(weeks)
                    calendar = {
                        "totalContributions": total_contribs,
                        "weeks": weeks,
                        "active_days": active_days,
                        "best_day": best_day,
                    }
                    data["commits"] = total_contribs
        except Exception:
            pass

    data["calendar"] = calendar
    return data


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

    total_repos = int(data["total_repos"])
    public_repos = int(data["public_repos"])
    private_repos = int(data["private_repos"])
    b6_status = (
        f"Count: {total_repos} ({public_repos} pub · {private_repos} priv)"
        if private_repos > 0
        else f"Count: {total_repos}"
    )

    stat_cells = [
        (84, "=COUNT(repos)", str(total_repos), p["text"]),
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

    steps = [
        ("B2:F3", '=AUTOMATE("the boring stuff")', "Ready", (84, 126, 840, 68), (84, 840), (126, 68)),
        ("B6", "=COUNT(repos)", b6_status, (84, 264, 168, 68), (84, 168), (264, 68)),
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

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 376" width="1000" height="376" role="img" aria-label="Mohammed Elansary — elansary.xlsx">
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

    <rect x="0" y="0" width="1000" height="36" fill="{p['title_bar']}" />
    {title_badge}
    <text x="976" y="23" text-anchor="end" font-family="{MONO_FONT}" font-size="11" fill="{p['title_bar_sub']}">Auto-calculated · GitHub API</text>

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

    <rect x="84" y="126" width="840" height="68" fill="{p['merged_bg']}" />
    {grid_lines}
    {col_headers_svg}
    {row_headers_svg}

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.2s" fill="freeze" />
      <text x="98" y="175" font-family="{SANS_FONT}" font-size="44" font-weight="800" letter-spacing="-1.2" fill="{p['text']}">Mohammed Elansary</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.4s" fill="freeze" />
      <text x="98" y="216" font-family="{SANS_FONT}" font-size="14.5" font-weight="500" fill="{p['muted']}">Accountant · Full-Stack &amp; Automation Developer — I turn repetitive work into software.</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.6s" fill="freeze" />
      {row5_svg}
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.8s" fill="freeze" />
      {stats_svg}
    </g>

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

    {ripples_svg}
    <g opacity="0">
      <set attributeName="opacity" to="1" begin="2s" fill="freeze" />
      <g>
        <animateTransform attributeName="transform" type="translate" values="{';'.join(ptr_vals)}" keyTimes="{';'.join(ptr_times)}" calcMode="linear" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
        <path d="M 0 0 L 0 13.5 L 3.4 10.3 L 5.8 15 L 7.6 14.1 L 5.2 9.4 L 9.8 9.4 Z" fill="#ffffff" stroke="#1f2328" stroke-width="1.1" stroke-linejoin="round" />
      </g>
    </g>

    <rect x="0" y="348" width="1000" height="28" fill="{p['status_bg']}" />
    <line x1="0" y1="348" x2="1000" y2="348" stroke="{p['grid']}" stroke-width="1" />
    <text x="16" y="366" font-family="{MONO_FONT}" font-size="11.5" fill="{p['status_text']}">Ready</text>
    <text x="984" y="366" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p['status_accent']}">Ready<set attributeName="opacity" to="0" begin="2s" fill="freeze" /></text>
    {''.join(st_texts)}
  </g>
  <rect x="1" y="1" width="998" height="374" rx="16" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


TABS: list[tuple[str, str, int, str]] = [
    ("profile", "Profile", 15, "https://github.com/MohammedElansary-dev"),
    ("projects", "Projects", 16, "#user-content-projects"),
    ("stack", "Stack", 14, "#user-content-stack"),
    ("activity", "Activity", 17, "#user-content-activity"),
    ("contact", "✉ Contact", 19, "mailto:MohammedElansary@proton.me"),
    ("demo", "▶ Live demo", 19, "https://mohammedelansary-dev.github.io/format-builder/"),
]

def render_tab(theme: str, key: str, label: str, pct: int, tab_idx: int) -> str:
    """Render an Excel-style clickable sheet tab SVG sized proportionally to pct*10 x 42."""
    p = PALETTES[theme]
    total_w = pct * 10
    left_pad = 1 if tab_idx == 0 else 3
    right_pad = 1 if tab_idx == len(TABS) - 1 else 3
    x0 = left_pad
    x1 = total_w - right_pad
    box_w = x1 - x0

    is_active = key == "profile"
    is_demo = key == "demo"

    if is_active:
        bg = p["bg"]
        text_col = p["accent"]
        border_col = p["outer_border"]
        weight = "700"
        bottom_bar = f'<rect x="{x0}" y="38" width="{box_w}" height="3" fill="{p["accent"]}" />'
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

    path_d = (
        f"M {x0} 7 Q {x0} 1 {x0 + 6} 1 L {x1 - 6} 1 "
        f"Q {x1} 1 {x1} 7 L {x1} 41 L {x0} 41 Z"
    )
    center_x = (x0 + x1) / 2.0

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {total_w} 42" width="{total_w}" height="42" role="img" aria-label="{html.escape(label)}">
  <defs>
    <clipPath id="tab-clip-{key}-{theme}">
      <path d="{path_d}" />
    </clipPath>
  </defs>
  <g clip-path="url(#tab-clip-{key}-{theme})">
    <rect x="{x0}" y="0" width="{box_w}" height="42" fill="{bg}" />
    {bottom_bar}
    <text x="{center_x:.1f}" y="26" text-anchor="middle" font-family="{MONO_FONT}" font-size="15" font-weight="{weight}" fill="{text_col}">{html.escape(label)}</text>
  </g>
  <path d="{path_d}" fill="none" stroke="{border_col}" stroke-width="1.2" />
</svg>
"""


def render_label(theme: str, tab_name: str, right_hint: str) -> str:
    """Render a section sheet-tab header SVG (1000x44)."""
    p = PALETTES[theme]
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 44" width="1000" height="44" role="img" aria-label="{html.escape(tab_name)}">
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


def render_card(
    theme: str, proj: dict[str, str], index: int, stars: int, bottom_gap: int = 0
) -> str:
    """Render a flush 500x170 mini-sheet project card SVG with an 8px inner gutter."""
    p = PALETTES[theme]
    is_left = index % 2 == 0
    x0 = 1 if is_left else 8
    card_w = 491
    x1 = x0 + card_w
    svg_h = 170 + bottom_gap

    lines = wrap_lines(proj["desc"], 414, 13, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="{x0 + 44}" y="{88 + i * 20}" font-family="{SANS_FONT}" font-size="13" fill="{p["muted"]}">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )

    is_demo = bool(proj.get("live"))
    btn_label = "Live demo ↗" if is_demo else "Open ↗"
    btn_w = 104 if is_demo else 74
    btn_x = x0 + 453 - btn_w
    btn_y = 138
    btn_h = 22
    star_x = btn_x - 12

    col_a_end = x0 + 30
    col_b_split = x0 + 248
    col_c_start = x0 + 465

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 500 {svg_h}" width="500" height="{svg_h}" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="sc-clip-{index}-{theme}">
      <rect x="{x0}" y="1" width="{card_w}" height="168" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#sc-clip-{index}-{theme})">
    <rect x="{x0}" y="1" width="{card_w}" height="168" rx="14" fill="{p['bg']}" />
    <rect x="{x0}" y="0" width="{card_w}" height="24" fill="{p['header_bg']}" />
    <rect x="{x0}" y="24" width="30" height="146" fill="{p['header_bg']}" />

    <line x1="{col_a_end}" y1="0" x2="{col_a_end}" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="{col_b_split}" y1="128" x2="{col_b_split}" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="{col_c_start}" y1="0" x2="{col_c_start}" y2="170" stroke="{p['grid']}" stroke-width="1" />
    <line x1="{x0}" y1="24" x2="{x1}" y2="24" stroke="{p['grid']}" stroke-width="1" />
    <line x1="{x0}" y1="64" x2="{x1}" y2="64" stroke="{p['grid']}" stroke-width="1" />
    <line x1="{x0}" y1="128" x2="{x1}" y2="128" stroke="{p['grid']}" stroke-width="1" />

    <text x="{(col_a_end + col_b_split) / 2:.1f}" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">A</text>
    <text x="{(col_b_split + col_c_start) / 2:.1f}" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">B</text>
    <text x="{(col_c_start + x1) / 2:.1f}" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">C</text>
    <text x="{x0 + 15}" y="49" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">1</text>
    <text x="{x0 + 15}" y="100" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">2</text>
    <text x="{x0 + 15}" y="153" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">3</text>

    <rect x="{col_a_end}" y="24" width="{col_c_start - col_a_end}" height="40" fill="{p['sel_fill']}" fill-opacity="{p['sel_opacity']}" stroke="{p['accent']}" stroke-width="1.6" />
    <rect x="{col_c_start - 3}" y="61" width="5" height="5" fill="{p['accent']}" stroke="{p['bg']}" stroke-width="0.8" />
    <text x="{x0 + 44}" y="50" font-family="{SANS_FONT}" font-size="18.5" font-weight="700" fill="{p['text']}">{html.escape(proj['name'])}</text>

    {desc_svg}

    <text x="{x0 + 44}" y="153" font-family="{MONO_FONT}" font-size="11.5" fill="{p['header_text']}">lang</text>
    <circle cx="{x0 + 88}" cy="149" r="3.5" fill="{proj['lang_color']}" />
    <text x="{x0 + 98}" y="153" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="{p['text']}">{html.escape(proj['lang'])}</text>

    <text x="{star_x}" y="153" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="{p['muted']}">★ {stars}</text>
    <rect x="{btn_x}" y="{btn_y}" width="{btn_w}" height="{btn_h}" rx="6" fill="{p['btn_bg']}" fill-opacity="{p['btn_fill_opacity']}" stroke="{p['btn_border']}" stroke-width="1" />
    <text x="{btn_x + btn_w / 2:.1f}" y="153" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="700" fill="{p['btn_text']}">{html.escape(btn_label)}</text>
  </g>
  <rect x="{x0}" y="1" width="{card_w}" height="168" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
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

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 240" width="1000" height="240" role="img" aria-label="Tech Stack Sheet">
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


def render_contributions(theme: str, data: dict) -> str:
    """Render an Excel conditional-formatting 365-day contribution heatmap SVG (1000x218)."""
    p = PALETTES[theme]
    levels = HEATMAP_LEVELS[theme]
    cal = data["calendar"]
    weeks = cal.get("weeks") or []
    num_weeks = max(1, len(weeks))

    grid_x0 = 44.0
    grid_x1 = 986.0
    grid_y0 = 28.0
    row_h = 21.0
    grid_y1 = grid_y0 + 7 * row_h  # 175
    col_w = (grid_x1 - grid_x0) / num_weeks
    sq = 13.0

    gridlines: list[str] = [
        f'<line x1="0" y1="{grid_y0}" x2="1000" y2="{grid_y0}" stroke="{p["grid"]}" stroke-width="1" />',
        f'<line x1="{grid_x0}" y1="0" x2="{grid_x0}" y2="184" stroke="{p["grid"]}" stroke-width="1" />',
    ]
    for r in range(1, 8):
        ry = grid_y0 + r * row_h
        gridlines.append(
            f'<line x1="0" y1="{ry:.1f}" x2="1000" y2="{ry:.1f}" stroke="{p["grid"]}" stroke-opacity="0.55" stroke-width="1" />'
        )
    for w_idx in range(1, num_weeks):
        vx = grid_x0 + w_idx * col_w
        gridlines.append(
            f'<line x1="{vx:.2f}" y1="{grid_y0}" x2="{vx:.2f}" y2="{grid_y1:.1f}" stroke="{p["grid"]}" stroke-opacity="0.45" stroke-width="1" />'
        )

    day_labels = [(1, "Mon"), (3, "Wed"), (5, "Fri")]
    row_labels_svg = "".join(
        f'<text x="22" y="{grid_y0 + row_idx * row_h + 14.5:.1f}" text-anchor="middle" '
        f'font-family="{MONO_FONT}" font-size="10.5" fill="{p["header_text"]}">{label}</text>'
        for row_idx, label in day_labels
    )

    month_labels_svg: list[str] = []
    cells_svg: list[str] = []
    last_month = ""
    last_label_col = -99

    for w_idx, week in enumerate(weeks):
        days = week.get("contributionDays") or []
        cell_x = grid_x0 + w_idx * col_w + (col_w - sq) / 2.0
        if days:
            first_date = str(days[0].get("date") or "")
            if len(first_date) >= 7:
                ym = first_date[:7]
                if ym != last_month:
                    last_month = ym
                    if w_idx - last_label_col >= 3:
                        mon = datetime.strptime(ym, "%Y-%m").strftime("%b")
                        month_labels_svg.append(
                            f'<text x="{grid_x0 + w_idx * col_w + 2:.2f}" y="18" '
                            f'font-family="{MONO_FONT}" font-size="10.5" font-weight="600" fill="{p["header_text"]}">{mon}</text>'
                        )
                        last_label_col = w_idx

        for d in days:
            date_str = str(d.get("date") or "")
            if len(date_str) == 10:
                # Sunday = 0 .. Saturday = 6 (matches GitHub calendar rows)
                wd = (datetime.strptime(date_str, "%Y-%m-%d").weekday() + 1) % 7
            else:
                wd = days.index(d) % 7
            cell_y = grid_y0 + wd * row_h + (row_h - sq) / 2.0
            lvl = str(d.get("contributionLevel") or "NONE")
            fill = levels.get(lvl, levels["NONE"])
            cells_svg.append(
                f'<rect x="{cell_x:.2f}" y="{cell_y:.2f}" width="{sq}" height="{sq}" rx="3" fill="{fill}" />'
            )

    total_c = int(cal.get("totalContributions", 0))
    active_days = int(cal.get("active_days", 0))
    best_day = int(cal.get("best_day", 0))
    summary_text = f"  ·  {total_c} contributions  ·  {active_days} active days  ·  max {best_day}/day"

    legend_rects = "".join(
        f'<rect x="{886 + idx * 14}" y="195" width="11" height="11" rx="2.5" fill="{levels[lvl]}" />'
        for idx, lvl in enumerate(LEVEL_ORDER)
    )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 218" width="1000" height="218" role="img" aria-label="Contributions in the last year">
  <defs>
    <clipPath id="contrib-clip-{theme}">
      <rect x="1" y="1" width="998" height="216" rx="16" />
    </clipPath>
  </defs>
  <g clip-path="url(#contrib-clip-{theme})">
    <rect x="1" y="1" width="998" height="216" rx="16" fill="{p['bg']}" />
    <rect x="0" y="0" width="1000" height="28" fill="{p['header_bg']}" />
    <rect x="0" y="28" width="44" height="156" fill="{p['header_bg']}" />

    {''.join(gridlines)}
    {row_labels_svg}
    {''.join(month_labels_svg)}
    {''.join(cells_svg)}

    <rect x="0" y="184" width="1000" height="34" fill="{p['status_bg']}" />
    <line x1="0" y1="184" x2="1000" y2="184" stroke="{p['grid']}" stroke-width="1" />
    <text x="16" y="205" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" fill="{p['accent']}">=HEATMAP(contributions, 365d)<tspan font-weight="500" fill="{p['muted']}">{html.escape(summary_text)}</tspan></text>

    <text x="878" y="204" text-anchor="end" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">Less</text>
    {legend_rects}
    <text x="984" y="204" text-anchor="end" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">More</text>
  </g>
  <rect x="1" y="1" width="998" height="216" rx="16" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_hero_mobile(theme: str, data: dict) -> str:
    """Render mobile-optimized 420x344 interactive spreadsheet hero SVG."""
    p = PALETTES[theme]
    intro_formula = '=AUTOMATE("the boring stuff")'
    f_vals, f_times = discrete_typing_values(intro_formula, 7.1, padding=3.0)
    f_x_vals = ";".join(f"{114 + float(v):.1f}" for v in f_vals.split(";"))

    total_repos = int(data["total_repos"])
    public_repos = int(data["public_repos"])
    private_repos = int(data["private_repos"])
    a3_status = (
        f"{total_repos} ({public_repos}p+{private_repos}pr)"
        if private_repos > 0
        else f"Count: {total_repos}"
    )

    if data["commits"] is not None:
        a4_formula = "=CONTRIB(365)"
        a4_val = str(data["commits"])
        a4_status = f"Sum: {data['commits']}"
    else:
        a4_formula = "=FOCUS()"
        a4_val = "AUTOMATE"
        a4_status = "Value: AUTOMATE"

    steps = [
        ("A1:B1", '=AUTOMATE("the boring stuff")', "Ready", (34, 92, 386, 52), (34, 386), (92, 52)),
        ("A3", "=COUNT(repos)", a3_status, (34, 188, 193, 60), (34, 193), (188, 60)),
        ("B3", "=SUM(stars)", f"Sum: {data['total_stars']}", (227, 188, 193, 60), (227, 193), (188, 60)),
        ("A4", a4_formula, a4_status, (34, 248, 193, 60), (34, 193), (248, 60)),
        ("B4", "=YEAR(joined)", data["since"], (227, 248, 193, 60), (227, 193), (248, 60)),
        ("A2:B2", "=ROLE()", "Ready", (34, 144, 386, 44), (34, 386), (144, 44)),
    ]

    n = len(steps)
    kt = ";".join(f"{i / n:.4f}" for i in range(n))
    dur = "12s"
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
            f'<text x="38" y="55" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="700" fill="{p["text"]}" opacity="0">'
            f"{html.escape(ref)}{anim}</text>"
        )
        fx_texts.append(
            f'<text x="114" y="55" font-family="{MONO_FONT}" font-size="11.5" fill="{p["accent"]}" opacity="0">'
            f"{html.escape(fx)}{anim}</text>"
        )
        st_texts.append(
            f'<text x="408" y="332" text-anchor="end" font-family="{MONO_FONT}" font-size="11" font-weight="600" fill="{p["status_accent"]}" opacity="0">'
            f"{html.escape(st)}{anim}</text>"
        )

    positions = [(s[3][0] + s[3][2] / 2.0 + 8.0, s[3][1] + s[3][3] / 2.0 + 5.0) for s in steps]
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
        f'<circle cx="{px:.1f}" cy="{py:.1f}" r="2" fill="none" stroke="{p["accent"]}" stroke-width="1.5" opacity="0">'
        f'<animate attributeName="r" values="2;14;14" keyTimes="0;0.04;1" dur="{dur}" begin="{2 + idx * 2}s" repeatCount="indefinite" />'
        f'<animate attributeName="opacity" values="0.7;0;0" keyTimes="0;0.04;1" dur="{dur}" begin="{2 + idx * 2}s" repeatCount="indefinite" />'
        f"</circle>"
        for idx, (px, py) in enumerate(positions)
    )

    if theme == "light":
        title_badge = (
            '<rect x="12" y="9" width="16" height="16" rx="3" fill="#ffffff" fill-opacity="0.2" />'
            '<path d="M16 13h8v8h-8zM20 13v8M16 17h8" stroke="#ffffff" stroke-width="1.2" fill="none" />'
            f'<text x="35" y="21" font-family="{MONO_FONT}" font-size="12" font-weight="700" fill="{p["title_bar_text"]}">elansary.xlsx</text>'
        )
    else:
        title_badge = (
            f'<rect x="12" y="6" width="128" height="28" rx="6" fill="{p["bg"]}" stroke="{p["grid"]}" stroke-width="1" />'
            f'<circle cx="27" cy="20" r="3.5" fill="{p["accent2"]}" />'
            f'<text x="38" y="24" font-family="{MONO_FONT}" font-size="11.5" font-weight="600" fill="{p["title_bar_text"]}">elansary.xlsx</text>'
        )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 344" width="420" height="344" role="img" aria-label="Mohammed Elansary — elansary.xlsx">
  <defs>
    <clipPath id="m-sheet-clip-{theme}">
      <rect x="1" y="1" width="418" height="342" rx="14" />
    </clipPath>
    <clipPath id="m-fx-clip-{theme}">
      <rect x="114" y="40" width="0" height="22">
        <animate attributeName="width" values="{f_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
      </rect>
    </clipPath>
  </defs>

  <g clip-path="url(#m-sheet-clip-{theme})">
    <rect x="1" y="1" width="418" height="342" rx="14" fill="{p['bg']}" />

    <rect x="0" y="0" width="420" height="34" fill="{p['title_bar']}" />
    {title_badge}
    <text x="408" y="21" text-anchor="end" font-family="{MONO_FONT}" font-size="10.5" fill="{p['title_bar_sub']}">Live API</text>

    <rect x="0" y="34" width="420" height="34" fill="{p['formula_bar']}" />
    <line x1="0" y1="34" x2="420" y2="34" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="68" x2="420" y2="68" stroke="{p['grid']}" stroke-width="1" />

    <rect x="10" y="39" width="56" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <text x="38" y="55" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="700" fill="{p['text']}">A1:B1<set attributeName="opacity" to="0" begin="2s" fill="freeze" /></text>
    {''.join(ref_texts)}

    <rect x="72" y="39" width="28" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <text x="86" y="55" text-anchor="middle" font-family="{SANS_FONT}" font-size="12.5" font-style="italic" font-weight="700" fill="{p['accent']}">fx</text>

    <rect x="106" y="39" width="304" height="24" rx="4" fill="{p['bg']}" stroke="{p['box_border']}" stroke-width="1" />
    <g>
      <set attributeName="opacity" to="0" begin="2s" fill="freeze" />
      <g clip-path="url(#m-fx-clip-{theme})">
        <text x="114" y="55" font-family="{MONO_FONT}" font-size="11.5" fill="{p['accent']}">{html.escape(intro_formula)}</text>
      </g>
      <rect x="114" y="43" width="2" height="15" fill="{p['accent']}">
        <animate attributeName="x" values="{f_x_vals}" keyTimes="{f_times}" calcMode="discrete" dur="1.1s" begin="0.1s" fill="freeze" />
        <animate attributeName="opacity" values="1;0;1" dur="0.9s" repeatCount="indefinite" />
      </rect>
    </g>
    {''.join(fx_texts)}

    <rect x="0" y="68" width="420" height="24" fill="{p['header_bg']}" />
    <rect x="0" y="92" width="34" height="220" fill="{p['header_bg']}" />

    <rect x="34" y="68" width="386" height="24" fill="{p['active_hdr_bg']}">
      <animate attributeName="x" values="{col_hl_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{col_hl_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="34" y="90" width="386" height="2" fill="{p['accent']}">
      <animate attributeName="x" values="{col_hl_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{col_hl_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    <rect x="0" y="92" width="34" height="52" fill="{p['active_hdr_bg']}">
      <animate attributeName="y" values="{row_hl_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{row_hl_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="32" y="92" width="2" height="52" fill="{p['accent']}">
      <animate attributeName="y" values="{row_hl_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{row_hl_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    <rect x="34" y="92" width="386" height="52" fill="{p['merged_bg']}" />
    <line x1="34" y1="68" x2="34" y2="312" stroke="{p['grid']}" stroke-width="1" />
    <line x1="227" y1="68" x2="227" y2="92" stroke="{p['grid']}" stroke-width="1" />
    <line x1="227" y1="188" x2="227" y2="312" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="92" x2="420" y2="92" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="144" x2="420" y2="144" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="188" x2="420" y2="188" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="248" x2="420" y2="248" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="308" x2="420" y2="308" stroke="{p['grid']}" stroke-width="1" />

    <text x="130" y="84" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="600" fill="{p['header_text']}">A</text>
    <text x="323" y="84" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="600" fill="{p['header_text']}">B</text>
    <text x="17" y="122" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">1</text>
    <text x="17" y="170" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">2</text>
    <text x="17" y="222" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">3</text>
    <text x="17" y="282" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" fill="{p['header_text']}">4</text>

    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.2s" fill="freeze" />
      <text x="46" y="127" font-family="{SANS_FONT}" font-size="27" font-weight="800" letter-spacing="-0.8" fill="{p['text']}">Mohammed Elansary</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.4s" fill="freeze" />
      <text x="46" y="162" font-family="{SANS_FONT}" font-size="12" font-weight="600" fill="{p['muted']}">Accountant · Full-Stack &amp; Automation Dev</text>
      <text x="46" y="179" font-family="{SANS_FONT}" font-size="12" fill="{p['muted']}">I turn repetitive work into software.</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.6s" fill="freeze" />
      <text x="46" y="207" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">=COUNT(repos)</text>
      <text x="46" y="237" font-family="{SANS_FONT}" font-size="24" font-weight="700" fill="{p['text']}">{total_repos}</text>
      <text x="239" y="207" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">=SUM(stars)</text>
      <text x="239" y="237" font-family="{SANS_FONT}" font-size="24" font-weight="700" fill="{p['text']}">{data['total_stars']}</text>
    </g>
    <g opacity="0">
      <animate attributeName="opacity" from="0" to="1" dur="0.28s" begin="1.8s" fill="freeze" />
      <text x="46" y="267" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">{html.escape(a4_formula)}</text>
      <text x="46" y="297" font-family="{SANS_FONT}" font-size="24" font-weight="700" fill="{p['green_val']}">{html.escape(a4_val)}</text>
      <text x="239" y="267" font-family="{MONO_FONT}" font-size="10.5" fill="{p['muted']}">=YEAR(joined)</text>
      <text x="239" y="297" font-family="{SANS_FONT}" font-size="24" font-weight="700" fill="{p['text']}">{html.escape(data['since'])}</text>
    </g>

    <rect x="34" y="92" width="386" height="52" fill="{p['sel_fill']}" fill-opacity="{p['sel_opacity']}" stroke="{p['accent']}" stroke-width="2">
      <animate attributeName="x" values="{sel_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="y" values="{sel_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="width" values="{sel_w}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="height" values="{sel_h}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>
    <rect x="417" y="141" width="6" height="6" fill="{p['accent']}" stroke="{p['bg']}" stroke-width="1">
      <animate attributeName="x" values="{hnd_x}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
      <animate attributeName="y" values="{hnd_y}" keyTimes="{kt}" calcMode="discrete" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
    </rect>

    {ripples_svg}
    <g opacity="0">
      <set attributeName="opacity" to="1" begin="2s" fill="freeze" />
      <g>
        <animateTransform attributeName="transform" type="translate" values="{';'.join(ptr_vals)}" keyTimes="{';'.join(ptr_times)}" calcMode="linear" dur="{dur}" begin="{begin}" repeatCount="indefinite" />
        <path d="M 0 0 L 0 13.5 L 3.4 10.3 L 5.8 15 L 7.6 14.1 L 5.2 9.4 L 9.8 9.4 Z" fill="#ffffff" stroke="#1f2328" stroke-width="1.1" stroke-linejoin="round" />
      </g>
    </g>

    <rect x="0" y="312" width="420" height="32" fill="{p['status_bg']}" />
    <line x1="0" y1="312" x2="420" y2="312" stroke="{p['grid']}" stroke-width="1" />
    <text x="12" y="332" font-family="{MONO_FONT}" font-size="11" fill="{p['status_text']}">Ready</text>
    <text x="408" y="332" text-anchor="end" font-family="{MONO_FONT}" font-size="11" font-weight="600" fill="{p['status_accent']}">Ready<set attributeName="opacity" to="0" begin="2s" fill="freeze" /></text>
    {''.join(st_texts)}
  </g>
  <rect x="1" y="1" width="418" height="342" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_label_mobile(theme: str, tab_name: str, short_hint: str) -> str:
    """Render a mobile section sheet-tab header SVG (420x42)."""
    p = PALETTES[theme]
    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 42" width="420" height="42" role="img" aria-label="{html.escape(tab_name)}">
  <defs>
    <clipPath id="m-lbl-clip-{theme}">
      <rect x="1" y="1" width="418" height="40" rx="10" />
    </clipPath>
  </defs>
  <g clip-path="url(#m-lbl-clip-{theme})">
    <rect x="1" y="1" width="418" height="40" rx="10" fill="{p['header_bg']}" />
    <rect x="10" y="5" width="164" height="36" rx="6" fill="{p['bg']}" stroke="{p['grid']}" stroke-width="1" />
    <rect x="10" y="38" width="164" height="3" fill="{p['accent']}" />
    <text x="24" y="27" font-family="{MONO_FONT}" font-size="13" font-weight="700" fill="{p['accent']}">{html.escape(tab_name)}</text>
    <text x="408" y="26" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="{p['header_text']}">{html.escape(short_hint)}</text>
  </g>
  <rect x="1" y="1" width="418" height="40" rx="10" fill="none" stroke="{p['outer_border']}" stroke-width="1.1" />
</svg>
"""


def render_card_mobile(
    theme: str, proj: dict[str, str], index: int, stars: int, bottom_gap: int = 0
) -> str:
    """Render a mobile-readable 420x154 Excel project card SVG."""
    p = PALETTES[theme]
    svg_h = 154 + bottom_gap
    lines = wrap_lines(proj["desc"], 355, 13.5, is_mono=False, max_lines=2)
    desc_svg = "".join(
        f'<text x="40" y="{83 + i * 19}" font-family="{SANS_FONT}" font-size="13.5" fill="{p["muted"]}">{html.escape(line)}</text>'
        for i, line in enumerate(lines)
    )

    is_demo = bool(proj.get("live"))
    btn_label = "Live demo ↗" if is_demo else "Open ↗"
    btn_w = 104 if is_demo else 74
    btn_x = 406 - btn_w
    btn_y = 123
    btn_h = 22
    star_x = btn_x - 12

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 {svg_h}" width="420" height="{svg_h}" role="img" aria-label="{html.escape(proj['name'])}">
  <defs>
    <clipPath id="m-sc-clip-{index}-{theme}">
      <rect x="1" y="1" width="418" height="152" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#m-sc-clip-{index}-{theme})">
    <rect x="1" y="1" width="418" height="152" rx="14" fill="{p['bg']}" />
    <rect x="0" y="0" width="420" height="22" fill="{p['header_bg']}" />
    <rect x="0" y="22" width="28" height="132" fill="{p['header_bg']}" />

    <line x1="28" y1="0" x2="28" y2="154" stroke="{p['grid']}" stroke-width="1" />
    <line x1="224" y1="0" x2="224" y2="22" stroke="{p['grid']}" stroke-width="1" />
    <line x1="224" y1="114" x2="224" y2="154" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="22" x2="420" y2="22" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="62" x2="420" y2="62" stroke="{p['grid']}" stroke-width="1" />
    <line x1="0" y1="114" x2="420" y2="114" stroke="{p['grid']}" stroke-width="1" />

    <text x="126" y="15" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" fill="{p['header_text']}">A</text>
    <text x="322" y="15" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" fill="{p['header_text']}">B</text>
    <text x="14" y="47" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" fill="{p['header_text']}">1</text>
    <text x="14" y="92" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" fill="{p['header_text']}">2</text>
    <text x="14" y="138" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" fill="{p['header_text']}">3</text>

    <rect x="28" y="22" width="391" height="40" fill="{p['sel_fill']}" fill-opacity="{p['sel_opacity']}" stroke="{p['accent']}" stroke-width="1.6" />
    <rect x="415" y="59" width="5" height="5" fill="{p['accent']}" stroke="{p['bg']}" stroke-width="0.8" />
    <text x="40" y="48" font-family="{SANS_FONT}" font-size="17" font-weight="700" fill="{p['text']}">{html.escape(proj['name'])}</text>

    {desc_svg}

    <circle cx="44" cy="134" r="3.5" fill="{proj['lang_color']}" />
    <text x="54" y="138" font-family="{MONO_FONT}" font-size="12" font-weight="600" fill="{p['text']}">{html.escape(proj['lang'])}</text>

    <text x="{star_x}" y="138" text-anchor="end" font-family="{MONO_FONT}" font-size="11.5" fill="{p['muted']}">★ {stars}</text>
    <rect x="{btn_x}" y="{btn_y}" width="{btn_w}" height="{btn_h}" rx="6" fill="{p['btn_bg']}" fill-opacity="{p['btn_fill_opacity']}" stroke="{p['btn_border']}" stroke-width="1" />
    <text x="{btn_x + btn_w / 2:.1f}" y="138" text-anchor="middle" font-family="{MONO_FONT}" font-size="11" font-weight="700" fill="{p['btn_text']}">{html.escape(btn_label)}</text>
  </g>
  <rect x="1" y="1" width="418" height="152" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_stack_mobile(theme: str, icons: dict[str, str]) -> str:
    """Render a 2-column mobile Excel tech stack sheet SVG (420x416)."""
    p = PALETTES[theme]
    parts: list[str] = [
        f'<rect x="0" y="0" width="420" height="24" fill="{p["header_bg"]}" />',
        f'<rect x="0" y="24" width="28" height="392" fill="{p["header_bg"]}" />',
        f'<line x1="28" y1="0" x2="28" y2="416" stroke="{p["grid"]}" stroke-width="1" />',
        f'<line x1="224" y1="0" x2="224" y2="416" stroke="{p["grid"]}" stroke-width="1" />',
        f'<line x1="0" y1="24" x2="420" y2="24" stroke="{p["grid"]}" stroke-width="1" />',
        f'<text x="126" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" font-weight="600" fill="{p["header_text"]}">A</text>',
        f'<text x="322" y="16" text-anchor="middle" font-family="{MONO_FONT}" font-size="10.5" font-weight="600" fill="{p["header_text"]}">B</text>',
    ]

    y = 24
    row_num = 1
    for cat, items in STACK_GROUPS:
        parts.append(f'<rect x="28" y="{y}" width="392" height="26" fill="{p["merged_bg"]}" />')
        parts.append(
            f'<text x="14" y="{y + 17}" text-anchor="middle" font-family="{MONO_FONT}" font-size="10" fill="{p["header_text"]}">{row_num}</text>'
        )
        parts.append(
            f'<text x="40" y="{y + 17}" font-family="{MONO_FONT}" font-size="11.5" font-weight="700" fill="{p["accent"]}">{html.escape(cat)}</text>'
        )
        y += 26
        row_num += 1
        parts.append(f'<line x1="0" y1="{y}" x2="420" y2="{y}" stroke="{p["grid"]}" stroke-width="1" />')

        for i in range(0, len(items), 2):
            parts.append(
                f'<text x="14" y="{y + 20}" text-anchor="middle" font-family="{MONO_FONT}" font-size="10" fill="{p["header_text"]}">{row_num}</text>'
            )
            for col_idx in range(2):
                if i + col_idx < len(items):
                    slug, label = items[i + col_idx]
                    cx = 28 + col_idx * 196
                    parts.append(render_icon(icons, slug, cx + 12, y + 8, 16, p["icon"]))
                    parts.append(
                        f'<text x="{cx + 36}" y="{y + 21}" font-family="{SANS_FONT}" font-size="13" font-weight="500" fill="{p["text"]}">{html.escape(label)}</text>'
                    )
            y += 32
            row_num += 1
            parts.append(f'<line x1="0" y1="{y}" x2="420" y2="{y}" stroke="{p["grid"]}" stroke-width="1" />')

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 416" width="420" height="416" role="img" aria-label="Tech Stack Sheet">
  <defs>
    <clipPath id="m-stack-clip-{theme}">
      <rect x="1" y="1" width="418" height="414" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#m-stack-clip-{theme})">
    <rect x="1" y="1" width="418" height="414" rx="14" fill="{p['bg']}" />
    {''.join(parts)}
  </g>
  <rect x="1" y="1" width="418" height="414" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def render_contributions_mobile(theme: str, data: dict) -> str:
    """Render a mobile-readable 22-week Excel heatmap SVG (420x216)."""
    p = PALETTES[theme]
    levels = HEATMAP_LEVELS[theme]
    cal = data["calendar"]
    all_weeks = cal.get("weeks") or []
    weeks = all_weeks[-22:] if len(all_weeks) > 22 else all_weeks
    num_weeks = max(1, len(weeks))

    grid_x0 = 36.0
    grid_x1 = 408.0
    grid_y0 = 26.0
    row_h = 21.0
    grid_y1 = grid_y0 + 7 * row_h  # 173
    col_w = (grid_x1 - grid_x0) / num_weeks
    sq = 13.0

    gridlines: list[str] = [
        f'<line x1="0" y1="{grid_y0}" x2="420" y2="{grid_y0}" stroke="{p["grid"]}" stroke-width="1" />',
        f'<line x1="{grid_x0}" y1="0" x2="{grid_x0}" y2="176" stroke="{p["grid"]}" stroke-width="1" />',
    ]
    for r in range(1, 8):
        ry = grid_y0 + r * row_h
        gridlines.append(
            f'<line x1="0" y1="{ry:.1f}" x2="420" y2="{ry:.1f}" stroke="{p["grid"]}" stroke-opacity="0.55" stroke-width="1" />'
        )
    for w_idx in range(1, num_weeks):
        vx = grid_x0 + w_idx * col_w
        gridlines.append(
            f'<line x1="{vx:.2f}" y1="{grid_y0}" x2="{vx:.2f}" y2="{grid_y1:.1f}" stroke="{p["grid"]}" stroke-opacity="0.45" stroke-width="1" />'
        )

    day_labels = [(1, "Mon"), (3, "Wed"), (5, "Fri")]
    row_labels_svg = "".join(
        f'<text x="18" y="{grid_y0 + row_idx * row_h + 14.5:.1f}" text-anchor="middle" '
        f'font-family="{MONO_FONT}" font-size="10" fill="{p["header_text"]}">{label}</text>'
        for row_idx, label in day_labels
    )

    month_labels_svg: list[str] = []
    cells_svg: list[str] = []
    last_month = ""
    last_label_col = -99

    for w_idx, week in enumerate(weeks):
        days = week.get("contributionDays") or []
        cell_x = grid_x0 + w_idx * col_w + (col_w - sq) / 2.0
        if days:
            first_date = str(days[0].get("date") or "")
            if len(first_date) >= 7:
                ym = first_date[:7]
                if ym != last_month:
                    last_month = ym
                    if w_idx - last_label_col >= 3:
                        mon = datetime.strptime(ym, "%Y-%m").strftime("%b")
                        month_labels_svg.append(
                            f'<text x="{grid_x0 + w_idx * col_w + 2:.2f}" y="17" '
                            f'font-family="{MONO_FONT}" font-size="10.5" font-weight="600" fill="{p["header_text"]}">{mon}</text>'
                        )
                        last_label_col = w_idx

        for d in days:
            date_str = str(d.get("date") or "")
            if len(date_str) == 10:
                wd = (datetime.strptime(date_str, "%Y-%m-%d").weekday() + 1) % 7
            else:
                wd = days.index(d) % 7
            cell_y = grid_y0 + wd * row_h + (row_h - sq) / 2.0
            lvl = str(d.get("contributionLevel") or "NONE")
            fill = levels.get(lvl, levels["NONE"])
            cells_svg.append(
                f'<rect x="{cell_x:.2f}" y="{cell_y:.2f}" width="{sq}" height="{sq}" rx="3" fill="{fill}" />'
            )

    total_c = int(cal.get("totalContributions", 0))
    active_days = int(cal.get("active_days", 0))
    best_day = int(cal.get("best_day", 0))
    line1_summary = f" · {total_c} contribs · {active_days} days"
    line2_left = f"Last 22 wks · max {best_day}/day"

    legend_rects = "".join(
        f'<rect x="{324 + idx * 11}" y="200" width="9" height="9" rx="2" fill="{levels[lvl]}" />'
        for idx, lvl in enumerate(LEVEL_ORDER)
    )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 216" width="420" height="216" role="img" aria-label="Contributions in the last year">
  <defs>
    <clipPath id="m-contrib-clip-{theme}">
      <rect x="1" y="1" width="418" height="214" rx="14" />
    </clipPath>
  </defs>
  <g clip-path="url(#m-contrib-clip-{theme})">
    <rect x="1" y="1" width="418" height="214" rx="14" fill="{p['bg']}" />
    <rect x="0" y="0" width="420" height="26" fill="{p['header_bg']}" />
    <rect x="0" y="26" width="36" height="150" fill="{p['header_bg']}" />

    {''.join(gridlines)}
    {row_labels_svg}
    {''.join(month_labels_svg)}
    {''.join(cells_svg)}

    <rect x="0" y="176" width="420" height="40" fill="{p['status_bg']}" />
    <line x1="0" y1="176" x2="420" y2="176" stroke="{p['grid']}" stroke-width="1" />
    <text x="12" y="192" font-family="{MONO_FONT}" font-size="10.5" font-weight="700" fill="{p['accent']}">=HEATMAP(365d)<tspan font-weight="500" fill="{p['muted']}">{html.escape(line1_summary)}</tspan></text>
    <text x="12" y="208" font-family="{MONO_FONT}" font-size="10" fill="{p['muted']}">{html.escape(line2_left)}</text>

    <text x="319" y="208" text-anchor="end" font-family="{MONO_FONT}" font-size="9.5" fill="{p['muted']}">Less</text>
    {legend_rects}
    <text x="408" y="208" text-anchor="end" font-family="{MONO_FONT}" font-size="9.5" fill="{p['muted']}">More</text>
  </g>
  <rect x="1" y="1" width="418" height="214" rx="14" fill="none" stroke="{p['outer_border']}" stroke-width="1.2" />
</svg>
"""


def theme_picture_tag(asset_base: str, alt: str, extra_attrs: str = "") -> str:
    """Return a theme-only <picture> block for clickable navigation tabs."""
    attr_part = f" {extra_attrs}" if extra_attrs else ""
    return (
        f'<picture>'
        f'<source media="(prefers-color-scheme: dark)" srcset="./assets/sheet/{asset_base}-dark.svg">'
        f'<img src="./assets/sheet/{asset_base}-light.svg" alt="{html.escape(alt)}"{attr_part}>'
        f"</picture>"
    )


def responsive_linked_picture(
    href: str, asset_base: str, alt: str, extra_attrs: str = ""
) -> str:
    """Emit theme-fragmented links wrapping viewport-only <picture> blocks (avoids GitHub rewriting media)."""
    attr_part = f" {extra_attrs}" if extra_attrs else ""
    href_dark = f"{href}#gh-dark-mode-only" if href else "#gh-dark-mode-only"
    href_light = f"{href}#gh-light-mode-only" if href else "#gh-light-mode-only"
    alt_esc = html.escape(alt)
    return (
        f'<a href="{href_dark}"><picture>'
        f'<source media="(max-width: 600px)" srcset="./assets/sheet/{asset_base}-mobile-dark.svg">'
        f'<img src="./assets/sheet/{asset_base}-dark.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
        f'<a href="{href_light}"><picture>'
        f'<source media="(max-width: 600px)" srcset="./assets/sheet/{asset_base}-mobile-light.svg">'
        f'<img src="./assets/sheet/{asset_base}-light.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
    )


def desktop_only_linked_picture(
    href: str, asset_base: str, alt: str, extra_attrs: str = ""
) -> str:
    """Emit theme-fragmented links that show on desktop (>600px) and collapse to 0x0 on mobile (<=600px)."""
    attr_part = f" {extra_attrs}" if extra_attrs else ""
    href_dark = f"{href}#gh-dark-mode-only" if href else "#gh-dark-mode-only"
    href_light = f"{href}#gh-light-mode-only" if href else "#gh-light-mode-only"
    alt_esc = html.escape(alt)
    return (
        f'<a href="{href_dark}"><picture>'
        f'<source media="(max-width: 600px)" srcset="./assets/sheet/empty.svg" width="0" height="0">'
        f'<img src="./assets/sheet/{asset_base}-dark.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
        f'<a href="{href_light}"><picture>'
        f'<source media="(max-width: 600px)" srcset="./assets/sheet/empty.svg" width="0" height="0">'
        f'<img src="./assets/sheet/{asset_base}-light.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
    )


def mobile_only_linked_picture(
    href: str, asset_base: str, alt: str, extra_attrs: str = ""
) -> str:
    """Emit theme-fragmented links that show on mobile (<=600px) and collapse to 0x0 on desktop (>600px)."""
    attr_part = f" {extra_attrs}" if extra_attrs else ""
    href_dark = f"{href}#gh-dark-mode-only" if href else "#gh-dark-mode-only"
    href_light = f"{href}#gh-light-mode-only" if href else "#gh-light-mode-only"
    alt_esc = html.escape(alt)
    return (
        f'<a href="{href_dark}"><picture>'
        f'<source media="(min-width: 601px)" srcset="./assets/sheet/empty.svg" width="0" height="0">'
        f'<img src="./assets/sheet/{asset_base}-mobile-dark.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
        f'<a href="{href_light}"><picture>'
        f'<source media="(min-width: 601px)" srcset="./assets/sheet/empty.svg" width="0" height="0">'
        f'<img src="./assets/sheet/{asset_base}-mobile-light.svg" alt="{alt_esc}"{attr_part}>'
        f"</picture></a>"
    )


def build_readme(data: dict, all_repos: list[dict[str, str | int]]) -> str:
    """Compose the live interactive GitHub profile README.md."""
    u = data["username"]

    tabs_html = "".join(
        f'<a href="{href}">{theme_picture_tag(f"tab-{key}", label, f"width=\"{pct}%\"")}</a>'
        for key, label, pct, href in TABS
    )

    desktop_cards_html = "".join(
        desktop_only_linked_picture(
            proj["url"], f"card-{proj['name']}", proj["name"], 'width="50%"'
        )
        for proj in PROJECTS
    )
    mobile_cards_html = "".join(
        mobile_only_linked_picture(
            proj["url"], f"card-{proj['name']}", proj["name"], 'width="100%"'
        )
        for proj in PROJECTS[:MOBILE_PROJECT_COUNT]
    )
    projects_block = f'<p align="center">\n  {desktop_cards_html}{mobile_cards_html}\n</p>'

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
  {responsive_linked_picture(f"https://github.com/{u}?tab=repositories", "hero", "Mohammed Elansary — elansary.xlsx", 'width="100%"')}
</p>

<p align="center">
  {tabs_html}
</p>

<a id="projects"></a>

<p align="center">
  {responsive_linked_picture("", "label-projects", "Sheet: Projects", 'width="100%"')}
</p>

{projects_block}

<a id="stack"></a>

<p align="center">
  {responsive_linked_picture("", "label-stack", "Sheet: Stack", 'width="100%"')}
</p>

<p align="center">
  {responsive_linked_picture("", "stack", "Tech Stack", 'width="100%"')}
</p>

<a id="activity"></a>

<p align="center">
  {responsive_linked_picture("", "label-activity", "Sheet: Activity", 'width="100%"')}
</p>

<p align="center">
  {responsive_linked_picture(f"https://github.com/{u}?tab=overview", "contributions", "Contributions in the last year", 'width="100%"')}
</p>

{chr(10).join(recent_lines)}

<details>
<summary><b>Open full sheet</b> — all {len(all_repos)} public repositories <code>=FILTER(repos, NOT(fork))</code></summary>

{chr(10).join(table_rows)}

</details>

<p align="center"><sub>This sheet recalculates daily via GitHub Actions · <a href="mailto:MohammedElansary@proton.me">MohammedElansary@proton.me</a></sub></p>
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="Build interactive light/dark Spreadsheet profile.")
    parser.add_argument("--assets-dir", default="assets/sheet")
    parser.add_argument("--readme", default="README.md")
    args = parser.parse_args()

    username = os.environ.get("GITHUB_USERNAME", "MohammedElansary-dev")
    token = os.environ.get("GITHUB_TOKEN") or None

    data = fetch_extended_data(username, token)
    all_repos = fetch_all_repos(username, token)
    icons = load_icon_paths()

    assets_dir = Path(args.assets_dir)
    if not assets_dir.is_absolute():
        assets_dir = ROOT_DIR / assets_dir
    assets_dir.mkdir(parents=True, exist_ok=True)

    readme_path = Path(args.readme)
    if not readme_path.is_absolute():
        readme_path = ROOT_DIR / readme_path

    (assets_dir / "empty.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1 1" width="0" height="0"></svg>\n',
        encoding="utf-8",
    )

    for theme in ("light", "dark"):
        (assets_dir / f"hero-{theme}.svg").write_text(render_hero(theme, data), encoding="utf-8")
        (assets_dir / f"hero-mobile-{theme}.svg").write_text(
            render_hero_mobile(theme, data), encoding="utf-8"
        )
        for idx, (key, label, pct, _) in enumerate(TABS):
            (assets_dir / f"tab-{key}-{theme}.svg").write_text(
                render_tab(theme, key, label, pct, idx), encoding="utf-8"
            )
        (assets_dir / f"label-projects-{theme}.svg").write_text(
            render_label(theme, "Sheet: Projects", f"A1:C3 · {len(PROJECTS)} workbooks"),
            encoding="utf-8",
        )
        (assets_dir / f"label-projects-mobile-{theme}.svg").write_text(
            render_label_mobile(theme, "Sheet: Projects", f"{MOBILE_PROJECT_COUNT} featured"),
            encoding="utf-8",
        )
        (assets_dir / f"label-stack-{theme}.svg").write_text(
            render_label(theme, "Sheet: Stack", "4 categories · 17 tools"), encoding="utf-8"
        )
        (assets_dir / f"label-stack-mobile-{theme}.svg").write_text(
            render_label_mobile(theme, "Sheet: Stack", "17 tools"), encoding="utf-8"
        )
        (assets_dir / f"label-activity-{theme}.svg").write_text(
            render_label(theme, "Sheet: Activity", "HEATMAP(365d) · SORT(pushed_at, -1)"),
            encoding="utf-8",
        )
        (assets_dir / f"label-activity-mobile-{theme}.svg").write_text(
            render_label_mobile(theme, "Sheet: Activity", "365d · live"), encoding="utf-8"
        )
        for idx, proj in enumerate(PROJECTS):
            stars = data["stars_by_name"].get(proj["name"], 0)
            desktop_gap = 10 if idx < len(PROJECTS) - 2 else 0
            (assets_dir / f"card-{proj['name']}-{theme}.svg").write_text(
                render_card(theme, proj, idx, stars, bottom_gap=desktop_gap),
                encoding="utf-8",
            )
            if idx < MOBILE_PROJECT_COUNT:
                mobile_gap = 10 if idx < MOBILE_PROJECT_COUNT - 1 else 0
                (assets_dir / f"card-{proj['name']}-mobile-{theme}.svg").write_text(
                    render_card_mobile(theme, proj, idx, stars, bottom_gap=mobile_gap),
                    encoding="utf-8",
                )
        (assets_dir / f"stack-{theme}.svg").write_text(
            render_stack(theme, icons), encoding="utf-8"
        )
        (assets_dir / f"stack-mobile-{theme}.svg").write_text(
            render_stack_mobile(theme, icons), encoding="utf-8"
        )
        (assets_dir / f"contributions-{theme}.svg").write_text(
            render_contributions(theme, data), encoding="utf-8"
        )
        (assets_dir / f"contributions-mobile-{theme}.svg").write_text(
            render_contributions_mobile(theme, data), encoding="utf-8"
        )

    readme_path.write_text(build_readme(data, all_repos), encoding="utf-8")

    print(
        f"Built light/dark sheet assets ({data['total_repos']} repos, "
        f"{data['calendar']['totalContributions']} contribs) and updated {readme_path}."
    )


if __name__ == "__main__":
    main()
