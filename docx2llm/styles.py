"""Parse /word/styles.xml to build a style-id → HTML tag / style-name map."""
from __future__ import annotations
import xml.etree.ElementTree as ET
from typing import Dict, Optional, Tuple

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
}

# Official Word heading style names → HTML tag
_HEADING_MAP: Dict[str, str] = {
    'heading 1': 'h1', 'heading1': 'h1',
    'heading 2': 'h2', 'heading2': 'h2',
    'heading 3': 'h3', 'heading3': 'h3',
    'heading 4': 'h4', 'heading4': 'h4',
    'heading 5': 'h5', 'heading5': 'h5',
    'heading 6': 'h6', 'heading6': 'h6',
}


class StyleRegistry:
    """Maps styleId → (html_tag, style_name)."""

    def __init__(self) -> None:
        self._by_id: Dict[str, Tuple[str, str]] = {}   # styleId → (tag, name)
        self._by_name: Dict[str, str] = {}              # lower name → tag
        # styleId → (numId, ilvl), for styles (e.g. Word's "List Bullet"/
        # "List Number" quick styles) that carry their own w:numPr instead
        # of each paragraph setting it directly.
        self._list_numid: Dict[str, Tuple[str, int]] = {}

    # ------------------------------------------------------------------
    def parse(self, xml_bytes: bytes) -> None:
        try:
            root = ET.fromstring(xml_bytes)
        except ET.ParseError:
            return
        for style in root.findall('w:style', NS):
            sid = style.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}styleId', '')
            stype = style.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type', '')
            name_el = style.find('w:name', NS)
            if name_el is None:
                continue
            name = name_el.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', '')
            tag = self._resolve_tag(name, stype)
            self._by_id[sid] = (tag, name)
            self._by_name[name.lower()] = tag

            ppr = style.find('w:pPr', NS)
            if ppr is not None:
                numpr = ppr.find('w:numPr', NS)
                if numpr is not None:
                    numid_el = numpr.find('w:numId', NS)
                    if numid_el is not None:
                        num_id = numid_el.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', '')
                        ilvl = 0
                        ilvl_el = numpr.find('w:ilvl', NS)
                        if ilvl_el is not None:
                            try:
                                ilvl = int(ilvl_el.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', '0'))
                            except ValueError:
                                ilvl = 0
                        if num_id:
                            self._list_numid[sid] = (num_id, ilvl)

    # ------------------------------------------------------------------
    def _resolve_tag(self, name: str, stype: str) -> str:
        lower = name.lower()
        if lower in _HEADING_MAP:
            return _HEADING_MAP[lower]
        # Numbered heading variants like "Heading1Char"
        for k, v in _HEADING_MAP.items():
            if lower.startswith(k.replace(' ', '')):
                return v
        return 'p'

    # ------------------------------------------------------------------
    def get_tag(self, style_id: Optional[str]) -> str:
        if style_id and style_id in self._by_id:
            return self._by_id[style_id][0]
        return 'p'

    def get_name(self, style_id: Optional[str]) -> str:
        if style_id and style_id in self._by_id:
            return self._by_id[style_id][1]
        return ''

    def is_heading(self, style_id: Optional[str]) -> bool:
        return self.get_tag(style_id) in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6')

    def get_list_numid(self, style_id: Optional[str]) -> Optional[Tuple[str, int]]:
        """(numId, ilvl) declared on the style itself, if any — the
        fallback for paragraphs that rely on a list quick style (e.g.
        "List Bullet") instead of setting w:numPr directly."""
        if style_id and style_id in self._list_numid:
            return self._list_numid[style_id]
        return None
