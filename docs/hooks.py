"""MkDocs hook: keep readers on the site.

README.md links to the docs pages with absolute GitHub URLs, because it is
also shown on PyPI. When the site includes README sections, those links would
send readers to GitHub. This hook points them at the site's own pages instead.
"""
from __future__ import annotations

import re

from mkdocs.utils import get_relative_url

REPO = "https://github.com/ninohardt/openpyxl-pivots"
DOCS_PAGE = re.compile(re.escape(REPO) + r'/blob/main/docs/([\w-]+\.md)(#[\w-]*)?"')
# Headings of README.md that the site shows on its own pages.
README_ANCHORS = {"#example": "index.md", "#validation-status": "validation.md"}
README_ANCHOR = re.compile(re.escape(REPO) + r'(#[\w-]+)"')


def on_page_content(html, page, config, files):
    def local(path, anchor, original):
        target = files.get_file_from_path(path)
        if target is None:
            return original
        return get_relative_url(target.url, page.url) + (anchor or "") + '"'

    html = DOCS_PAGE.sub(lambda m: local(m.group(1), m.group(2), m.group(0)), html)

    def readme(match):
        path = README_ANCHORS.get(match.group(1))
        return local(path, match.group(1), match.group(0)) if path else match.group(0)

    return README_ANCHOR.sub(readme, html)
