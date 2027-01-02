"""Tests for tools/check_website.py: the project website against the repository."""

from __future__ import annotations

import contextlib
import io
import sys
import tempfile
import unittest
from collections.abc import Mapping
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import check_website as C  # noqa: E402

URL = "https://owner.github.io/Project/"
PAGE = f"""<!doctype html>
<html lang="en"><head>
<link rel="canonical" href="{URL}">
<meta property="og:url" content="{URL}">
<meta property="og:image" content="{URL}assets/preview.png">
</head><body>
<a href="#main">Skip</a>
<main id="main">
<a href="https://github.com/owner/Project/blob/main/GUIDE.md#start-here">Guide</a>
<a href="https://github.com/owner/Project/tree/main/docs">Docs</a>
<a href="https://github.com/other/Elsewhere/blob/main/MISSING.md">Elsewhere</a>
<a href="https://example.org/">Example</a>
<img src="assets/preview.png" alt="Preview">
</main></body></html>
"""
SITEMAP = ('<?xml version="1.0" encoding="UTF-8"?>\n'
           '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
           f"  <url><loc>{URL}</loc></url>\n</urlset>\n")
FILES: dict[str, str | bytes] = {
    "docs/index.html": PAGE,
    "docs/sitemap.xml": SITEMAP,
    "docs/.nojekyll": "",
    "docs/assets/preview.png": b"\x89PNG",
    "GUIDE.md": "# Guide\n\n## Start here\n",
}


def site(root: Path, files: Mapping[str, str | bytes]) -> Path:
    for path, content in files.items():
        (root / path).parent.mkdir(parents=True, exist_ok=True)
        if isinstance(content, bytes):
            (root / path).write_bytes(content)
        else:
            (root / path).write_text(content, encoding="utf-8")
    return root


class Website(unittest.TestCase):
    def findings(self, changes: Mapping[str, str | bytes | None] | None = None) -> list[str]:
        files = dict(FILES)
        for path, content in (changes or {}).items():
            if content is None:
                files.pop(path)
            else:
                files[path] = content
        with tempfile.TemporaryDirectory() as folder:
            return C.findings(site(Path(folder), files))

    def page(self, old: str, new: str) -> list[str]:
        self.assertIn(old, PAGE)
        return self.findings({"docs/index.html": PAGE.replace(old, new)})

    def test_a_consistent_site_passes(self) -> None:
        self.assertEqual(self.findings(), [])

    def test_a_script_or_an_event_handler_fails(self) -> None:
        self.assertIn("a <script> element", self.page("<main id=\"main\">",
                                                      "<main id=\"main\"><script></script>")[0])
        self.assertIn("the event handler onclick",
                      self.page('<a href="#main">', '<a href="#main" onclick="x()">')[0])

    def test_a_broken_local_link_or_image_fails(self) -> None:
        self.assertIn("names no non-empty file under docs/",
                      self.page('src="assets/preview.png"', 'src="assets/missing.png"')[0])
        self.assertIn("which no id of the page gives",
                      self.page('href="#main"', 'href="#nowhere"')[0])
        self.assertIn("outside docs/", self.page('src="assets/preview.png"',
                                                  'src="../GUIDE.md"')[0])
        self.assertIn("root-relative", self.page('src="assets/preview.png"',
                                                 'src="/assets/preview.png"')[0])

    def test_a_plain_http_link_fails(self) -> None:
        self.assertIn("plain http://", self.page("https://example.org/", "http://example.org/")[0])

    def test_a_link_to_a_missing_repository_file_or_anchor_fails(self) -> None:
        self.assertIn("not in the repository", self.page("blob/main/GUIDE.md",
                                                         "blob/main/OLD.md")[0])
        self.assertIn("does not give", self.page("#start-here", "#gone")[0])

    def test_another_repository_is_not_read(self) -> None:
        self.assertEqual([p for p in self.findings() if "Elsewhere" in p], [])

    def test_disagreeing_addresses_fail(self) -> None:
        self.assertIn("og:url", self.page(f'og:url" content="{URL}"',
                                          'og:url" content="https://example.org/"')[0])
        changed = SITEMAP.replace(URL, "https://owner.github.io/Other/")
        self.assertIn("not only the canonical URL", self.findings({"docs/sitemap.xml": changed})[0])
        self.assertIn("og:image", self.page(f"{URL}assets/preview.png",
                                            f"{URL}assets/other.png")[0])

    def test_missing_files_fail(self) -> None:
        self.assertEqual(self.findings({"docs/.nojekyll": None})[0], "docs/.nojekyll is missing")

    def test_no_page_passes_and_says_so(self) -> None:
        with tempfile.TemporaryDirectory() as folder, \
                contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(C.main(["--root", folder]), 0)
        self.assertIn("website: PASS (no docs/index.html", output.getvalue())

    def test_the_repository_page_passes(self) -> None:
        self.assertEqual(C.findings(ROOT), [])


if __name__ == "__main__":
    unittest.main()
