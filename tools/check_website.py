#!/usr/bin/env python3
"""Check the project website, docs/index.html, against the repository.

GitHub Pages publishes docs/ from the default branch as it is, with no build
(docs/WEBSITE.md). A link that breaks there shows no error until a visitor
follows it, so this check reads the page offline and fails when:

- the page or docs/sitemap.xml is missing, or docs/.nojekyll is missing;
- the page holds a <script> element or an inline event handler (on...=): the
  page must work without JavaScript;
- a link or an image is a plain http:// URL, or root-relative;
- a relative href or src does not name a non-empty file under docs/, or a
  same-page #fragment names no id of the page;
- a link to a file of this repository on GitHub, https://github.com/OWNER/REPO
  /blob/BRANCH/PATH or /tree/BRANCH/PATH, names a PATH that does not exist in
  the checkout, or a #fragment that no heading or anchor of that Markdown file
  gives, as tools/check_links.py reads them;
- the canonical URL, the og:url and the only <loc> of the sitemap differ, or
  the og:image is not a file under docs/ published below the canonical URL.

It never changes a file and requests no URL. Without docs/index.html the check
passes and says so: the repository has no website.

Usage: python tools/check_website.py [--root .]
"""

from __future__ import annotations

import argparse
import re
import sys
from collections.abc import Sequence
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree

from check_links import markdown_links

ROOT = Path(__file__).resolve().parents[1]
SITE = "docs"
PAGE = "docs/index.html"
SITEMAP = "docs/sitemap.xml"
NOJEKYLL = "docs/.nojekyll"
GATE = "website"
SITEMAP_NS = "{http://www.sitemaps.org/schemas/sitemap/0.9}"
OWN_FILE = re.compile(r"^/(?P<owner>[^/]+)/(?P<repo>[^/]+)/(?:blob|tree)/[^/]+/(?P<path>.+)$")


class Page(HTMLParser):
    """The parts of the page this check reads."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.links: list[tuple[int, str]] = []
        self.ids: set[str] = set()
        self.meta: dict[str, str] = {}
        self.canonical: str | None = None
        self.scripts: list[int] = []
        self.handlers: list[tuple[int, str]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        line = self.getpos()[0]
        values = {name: value or "" for name, value in attrs}
        if tag == "script":
            self.scripts.append(line)
        self.handlers += [(line, name) for name in values if name.startswith("on")]
        if "id" in values:
            self.ids.add(values["id"])
        if tag == "link" and values.get("rel") == "canonical":
            self.canonical = values.get("href", "")
        elif tag == "meta" and "property" in values:
            self.meta[values["property"]] = values.get("content", "")
        for name in ("href", "src"):
            if name in values and not (tag == "link" and values.get("rel") == "canonical"):
                self.links.append((line, values[name]))


def own_repository(root: Path) -> tuple[str, str] | None:
    """The OWNER/REPO of the canonical URL's GitHub Pages address."""
    page = Page()
    page.feed((root / PAGE).read_text(encoding="utf-8"))
    url = urlsplit(page.canonical or "")
    host = url.hostname or ""
    if not host.endswith(".github.io"):
        return None
    parts = [part for part in url.path.split("/") if part]
    return (host.removesuffix(".github.io"), parts[0]) if parts else None


def repository_file_error(root: Path, path: str, fragment: str) -> str | None:
    """Why a link to a repository file on GitHub is broken, or None."""
    target = root / unquote(path)
    if not target.resolve().is_relative_to(root.resolve()) or not target.exists():
        return f"names {path}, which is not in the repository"
    if fragment and target.suffix == ".md":
        anchors = markdown_links(target.read_text(encoding="utf-8"))[1]
        if unquote(fragment) not in anchors:
            return f"names the anchor #{fragment}, which {path} does not give"
    return None


def link_error(root: Path, page: Page, link: str, repository: tuple[str, str] | None) -> str | None:
    """Why one href or src is broken, or None."""
    url = urlsplit(link)
    if url.scheme == "http":
        return "is a plain http:// link"
    if url.scheme in ("https", "mailto"):
        if url.hostname == "github.com" and repository is not None:
            match = OWN_FILE.match(url.path)
            if match and (match["owner"], match["repo"]) == repository:
                return repository_file_error(root, match["path"], url.fragment)
        return None
    if url.scheme or url.netloc:
        return "uses a scheme the page does not need"
    if url.path.startswith("/"):
        return "is root-relative, which breaks below the Pages address"
    if not url.path:
        return None if not url.fragment or url.fragment in page.ids else \
            f"names #{url.fragment}, which no id of the page gives"
    target = (root / SITE / unquote(url.path)).resolve()
    if not target.is_relative_to((root / SITE).resolve()):
        return "names a file outside docs/, which Pages does not publish"
    if url.path.endswith("/"):
        target = target / "index.html"
    if not target.is_file() or target.stat().st_size == 0:
        return "names no non-empty file under docs/"
    return None


def sitemap_locations(root: Path) -> list[str]:
    tree = ElementTree.parse(root / SITEMAP)
    return [(element.text or "").strip() for element in tree.iter(f"{SITEMAP_NS}loc")]


def findings(root: Path) -> list[str]:
    """The problems of the website."""
    problems = [f"{name} is missing" for name in (SITEMAP, NOJEKYLL) if not (root / name).is_file()]
    page = Page()
    page.feed((root / PAGE).read_text(encoding="utf-8"))
    problems += [f"{PAGE}:{line}: a <script> element; the page must work without JavaScript"
                 for line in page.scripts]
    problems += [f"{PAGE}:{line}: the event handler {name}; the page must work without JavaScript"
                 for line, name in page.handlers]
    repository = own_repository(root)
    for line, link in page.links:
        error = link_error(root, page, link, repository)
        if error:
            problems.append(f"{PAGE}:{line}: {link} {error}")
    canonical = page.canonical or ""
    if not canonical.startswith("https://") or not canonical.endswith("/"):
        problems.append(f"{PAGE}: the canonical URL {canonical!r} is not an https:// address "
                        "ending in /")
    if page.meta.get("og:url") != canonical:
        problems.append(f"{PAGE}: og:url {page.meta.get('og:url')!r} differs from the canonical "
                        f"URL {canonical!r}")
    image = page.meta.get("og:image", "")
    if not image.startswith(canonical) or not (root / SITE / image[len(canonical):]).is_file():
        problems.append(f"{PAGE}: og:image {image!r} is not a file under docs/ published below "
                        f"the canonical URL")
    if (root / SITEMAP).is_file():
        try:
            locations = sitemap_locations(root)
        except ElementTree.ParseError as error:
            problems.append(f"{SITEMAP}: not well formed: {error}")
        else:
            if locations != [canonical]:
                problems.append(f"{SITEMAP}: lists {locations}, not only the canonical URL "
                                f"{canonical!r}")
    return problems


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    root = args.root.resolve()
    if not (root / PAGE).is_file():
        print(f"{GATE}: PASS (no {PAGE}: the repository has no website)")
        return 0
    problems = findings(root)
    for problem in problems:
        print(f"FAIL: {problem}")
    print(f"{GATE}: {'FAIL' if problems else 'PASS'} ({PAGE}, {SITEMAP})")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
