#!/usr/bin/env python3
"""
Convert Word/PDF docs to MadCap Flare topics with images, tables, bullets/lists, and styling.
Usage: python convert_doc.py input.pdf output.htm
       python convert_doc.py input.docx output.htm
"""

import sys
import os
import re
from pathlib import Path

# Force UTF-8 output so emoji in print() don't crash on Windows (cp1252).
# reconfigure() is available on Python 3.7+.
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except (AttributeError, ValueError):
    # Stream already wrapped or doesn't support reconfigure; safe to ignore.
    pass

# For PDF handling
try:
    import pymupdf
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

# For DOCX handling
try:
    from docx import Document
    from docx.table import Table, _Cell
    from docx.text.paragraph import Paragraph
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# ----------------------------------------------------------------------
# Settings: change these two names to match your own Flare project.
# TABLE_STYLE is the table style's name, without the "TableStyle-" prefix.
# NOTE_CLASS is the paragraph class that your stylesheet uses for notes.
# ----------------------------------------------------------------------
TABLE_STYLE = "TableTopNavigation"
NOTE_CLASS = "Note"

DEFAULT_TABLE_STYLE_CONFIG = {
    'class_name': f'TableStyle-{TABLE_STYLE}',
    'css_url': f"url('Resources/TableStyles/{TABLE_STYLE}.css')"
}

class DocParser:
    """Parse Word and PDF documents with images, tables, and lists support."""
    
    def __init__(self, output_dir, table_style_config=None, topic_name=None):
        """
        Initialize parser with output directory for images.
        
        Args:
            output_dir: Directory where output .htm file will be saved
            table_style_config: Dict with table styling info
            topic_name: Name of the topic. Its pictures get their own folder,
                images/<topic name>, so two topics that share a heading name
                (or two PDFs) never overwrite each other's pictures.
        """
        self.output_dir = Path(output_dir)
        topic_folder = re.sub(r'[^\w\-]+', '_', topic_name or '').strip('_')
        self.images_path = f"images/{topic_folder}" if topic_folder else "images"
        self.images_dir = self.output_dir / self.images_path
        
        self.table_style_config = table_style_config or DEFAULT_TABLE_STYLE_CONFIG
        self.image_count = 0

        # Code-block detection toggles.
        # detect_code_in_single_cell_table: a 1x1 table whose content looks like
        #   code is rendered as <pre><code> instead of a styled table.
        # detect_standalone_code_blocks: consecutive plain paragraphs that form a
        #   JSON/array block (strong { or [ opener, balanced) are merged into one
        #   <pre><code>. Conservative by design to avoid eating real prose.
        self.detect_code_in_single_cell_table = True
        self.detect_standalone_code_blocks = True

        # When code is indented via Word's paragraph indent (not literal spaces),
        # convert that indent into leading spaces. ~8 spaces/inch maps Word's
        # default 0.5" indent step to 4 spaces per level.
        self.code_indent_spaces_per_inch = 8

        # Image naming: Word images are named after the heading they appear under
        # (e.g. Setup_01, Setup_02) so they're easy to match to the right topic.
        # image_index_pad = zero-padding width for the per-heading counter.
        # image_default_prefix = fallback group when there is no heading yet.
        self.image_index_pad = 2
        self.image_default_prefix = "image"
    
    def parse_pdf(self, path: str) -> dict:
        """Extract text, images, and structure from PDF."""
        if not PDF_AVAILABLE:
            print("Error: pymupdf not installed. Run: pip install pymupdf", file=sys.stderr)
            sys.exit(1)
        
        doc = pymupdf.open(path)
        sections = []
        
        print(f"📄 Reading PDF: {path}")
        
        for page_num, page in enumerate(doc, 1):
            # Extract images
            image_list = page.get_images(full=True)
            for img_index, img in enumerate(image_list):
                try:
                    xref = img[0]
                    pix = pymupdf.Pixmap(doc, xref)
                    
                    if pix.n - pix.alpha < 4:  # GRAY or RGB
                        toCMYK = False
                    else:  # CMYK
                        toCMYK = True
                    
                    if toCMYK:
                        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                    
                    # Save image
                    img_filename = f"pdf_page{page_num}_img{img_index}.png"
                    img_path = self.images_dir / img_filename
                    self.images_dir.mkdir(parents=True, exist_ok=True)
                    pix.save(str(img_path))
                    
                    # Add to sections with relative path
                    sections.append({
                        "type": "img",
                        "src": f"{self.images_path}/{img_filename}",
                        "alt": img_filename
                    })
                    
                    print(f"  ✓ Extracted image: {img_filename}")
                    self.image_count += 1
                    
                except Exception as e:
                    print(f"  ⚠️  Could not extract image from PDF: {e}")
            
            # Extract text with span-level detail so bold is preserved.
            # Falls back to plain block extraction if dict parsing fails.
            text_sections = None
            try:
                text_sections = self._extract_pdf_text_sections(page)
            except Exception as e:
                print(f"  ⚠️  Span extraction failed, using plain text: {e}")
                text_sections = None

            if text_sections is not None:
                sections.extend(text_sections)
            else:
                for block in page.get_text("blocks"):
                    if len(block) >= 5:
                        text = block[4].strip()
                        if not text or text.isspace():
                            continue
                        section = self._classify_text_section(text, self._escape_html(text))
                        if section:
                            sections.append(section)
        
        doc.close()
        return {"source": "pdf", "sections": sections, "title": Path(path).stem}

    def _extract_pdf_text_sections(self, page) -> list:
        """Build text sections for one PDF page, preserving bold runs.

        Walks blocks -> lines -> spans from get_text('dict'). A span is treated as
        bold when its flags bold bit is set or its font name contains 'bold'.
        Each text block becomes one section, classified via _classify_text_section
        so Note: and heading detection apply uniformly with the DOCX path.
        """
        result = []
        page_dict = page.get_text("dict")
        for block in page_dict.get("blocks", []):
            if block.get("type") != 0:  # 0 = text block (1 = image)
                continue
            plain_lines = []
            html_lines = []
            for line in block.get("lines", []):
                spans = line.get("spans", [])
                plain_lines.append("".join(s.get("text", "") for s in spans))
                html_parts = []
                for s in spans:
                    t = s.get("text", "")
                    if not t:
                        continue
                    esc = self._escape_html(t)
                    flags = s.get("flags", 0)
                    font = (s.get("font", "") or "").lower()
                    if (flags & 16) or ("bold" in font):  # bit 4 = bold
                        esc = f"<b>{esc}</b>"
                    html_parts.append(esc)
                html_lines.append("".join(html_parts))
            text = "\n".join(plain_lines).strip()
            if not text or text.isspace():
                continue
            inline_html = "\n".join(html_lines).strip()
            raw_text = "\n".join(plain_lines).rstrip("\n")
            section = self._classify_text_section(text, inline_html, raw_text=raw_text)
            if section:
                result.append(section)
        return result
    
    def parse_docx(self, path: str) -> dict:
        """Extract text, images, tables, lists, and heading styles from DOCX."""
        if not DOCX_AVAILABLE:
            print("Error: python-docx not installed. Run: pip install python-docx", file=sys.stderr)
            sys.exit(1)
        
        try:
            doc = Document(path)
        except Exception as e:
            print(f"❌ Error reading DOCX file: {e}", file=sys.stderr)
            if path.lower().endswith(".doc"):
                print("   Older .doc files are not supported. Open the file in Word and save it as .docx.", file=sys.stderr)
            else:
                print("   This might be due to file corruption. Try resaving the file in Word.", file=sys.stderr)
            sys.exit(1)
        
        sections = []
        
        print(f"📄 Reading DOCX: {path}")
        
        # Image naming state. Images are named after the heading they fall under.
        # current_image_group starts as the document title so images that appear
        # before the first heading are still identifiable.
        self._group_counts = {}        # group slug -> images extracted so far
        self._heading_occurrence = {}  # heading slug -> times that heading seen
        current_image_group = self._slugify_heading(Path(path).stem)
        doc_rels = doc.part.rels
        
        # Track list context. list_blocks accumulates ('li', fmt_info, html)
        # tuples for the current contiguous run of list paragraphs (any mix of
        # levels/kinds, since sub-lists of a different kind still belong to
        # the same run); it's flushed as one {"type": "list", "blocks": [...]}
        # section so nesting and per-level bullet/number style survive,
        # rendered later by the same _render_cell_blocks used for table cells.
        list_blocks = []
        # Pictures (or None) found after the last list item. They wait here until
        # the next block shows whether the same list goes on.
        waiting = None

        def flush_list():
            nonlocal list_blocks, waiting
            if list_blocks:
                sections.append({"type": "list", "blocks": list_blocks})
                list_blocks = []
            for name in waiting or []:
                sections.append({"type": "img_placeholder", "filename": name})
            waiting = None
        
        # Then, iterate through document elements while preserving order
        try:
            for element in self._iter_blocks(doc.element.body):
                # Handle paragraphs
                if isinstance(element, CT_P):
                    para = Paragraph(element, doc._body)
                    
                    if para:
                        raw_text = self._paragraph_text(para)
                        text = raw_text.strip()
                        style = para.style.name if para.style else ""
                        inline_html = self._runs_to_inline_html(para)

                        # If this paragraph is a heading, start a new image group
                        # named after it. Duplicate heading names are disambiguated
                        # with a -2, -3, ... suffix so filenames never collide.
                        if self._heading_level_from_style(style) and text:
                            base = self._slugify_heading(text)
                            occ = self._heading_occurrence.get(base, 0) + 1
                            self._heading_occurrence[base] = occ
                            current_image_group = base if occ == 1 else f"{base}-{occ}"

                        # Extract any images in this paragraph under the current
                        # heading group (e.g. Setup_01, Setup_02), and drop an
                        # in-topic placeholder at this point for each one so the
                        # output shows exactly where an image belongs even
                        # though placement of the real <img> stays manual.
                        images = self._extract_blip_images(element, doc_rels, current_image_group)
                        
                        # Check if this is a list item
                        is_list_item = self._is_list_item(para)
                        
                        # A picture in a list item goes inside that item. For any
                        # other picture, the open list is closed first, so the
                        # placeholder comes after the list and not before it.
                        if is_list_item:
                            inline_html = (inline_html if text else "") + "".join(
                                self._image_placeholder_html(f) for f in images)
                            text = text or inline_html
                        elif list_blocks and not text:
                            # Only a picture or an empty line: it does not end
                            # the list yet.
                            waiting = (waiting or []) + images
                            continue
                        elif images:
                            flush_list()
                            for img_filename in images:
                                sections.append({"type": "img_placeholder", "filename": img_filename})
                        
                        if is_list_item:
                            # Add item to the current run (inline HTML preserves
                            # bold); fmt carries kind/css/ilvl for correct
                            # nesting and bullet/number-style fidelity.
                            if text:
                                fmt = self._get_list_format_info(para)
                                if waiting is not None:
                                    kind, last_fmt, last_html = list_blocks[-1]
                                    if fmt['ilvl'] > 0 or any(
                                            b[1]['numid'] == fmt['numid'] for b in list_blocks):
                                        # The same list goes on, so the picture
                                        # belongs to the step above it.
                                        last_html += "".join(
                                            self._image_placeholder_html(f) for f in waiting)
                                        list_blocks[-1] = (kind, last_fmt, last_html)
                                        waiting = None
                                    else:
                                        flush_list()
                                self._count_list_item(fmt)
                                list_blocks.append(('li', fmt, inline_html))
                        else:
                            # End current list run if one is open
                            flush_list()
                            
                            # Handle non-list paragraphs
                            if not text:
                                continue
                            
                            # Classify as Note:, heading (by Word style), or
                            # paragraph — preserving inline bold. raw_text keeps
                            # the original leading whitespace, indent captures
                            # Word's paragraph indent, both for code blocks.
                            section = self._classify_text_section(
                                text, inline_html, style,
                                raw_text=raw_text,
                                indent=self._leading_indent_spaces(para),
                            )
                            if section:
                                sections.append(section)
                
                # Handle tables
                elif isinstance(element, CT_Tbl):
                    # End current list if exists
                    flush_list()
                    
                    table = Table(element, doc._body)
                    
                    # Extract any images inside the table under the current
                    # group, placing their placeholders just ahead of the
                    # table itself (a per-cell placeholder isn't possible
                    # since cell content renders as a single HTML string).
                    for img_filename in self._extract_blip_images(element, doc_rels, current_image_group):
                        sections.append({"type": "img_placeholder", "filename": img_filename})
                    
                    if table:
                        handled_as_code = False

                        # A 1x1 table is almost never real tabular data. If its
                        # content looks like code, render it as <pre><code> so the
                        # table style is NOT applied (that style breaks
                        # Flare for code blocks).
                        if self.detect_code_in_single_cell_table and self._is_single_cell_table(table):
                            code_text = self._extract_cell_text_preserving_lines(
                                table.rows[0].cells[0]
                            )
                            if self._looks_like_code(code_text):
                                lang = self._detect_code_language(code_text)
                                sections.append({
                                    "type": "code",
                                    "lang": lang,
                                    "text": code_text,
                                })
                                print(f"  ℹ️  Detected code block in single-cell table (lang: {lang})")
                                handled_as_code = True

                        if not handled_as_code:
                            table_html = self._convert_table_to_html(table)
                            if table_html:
                                sections.append({"type": "table", "html": table_html})
        
        except Exception as e:
            print(f"⚠️  Warning: Error parsing document structure: {e}")
        
        # Handle any remaining list
        flush_list()

        # Merge plain paragraphs that together form a code block (no table).
        if self.detect_standalone_code_blocks:
            sections = self._merge_standalone_code_blocks(sections)

        return {"source": "docx", "sections": sections, "title": Path(path).stem}
    
    # ------------------------------------------------------------------
    # Walking the document
    # ------------------------------------------------------------------
    _W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    # Elements that wrap content without being content: text added with Track
    # Changes or moved, smart tags, simple fields and custom XML. Deleted text
    # (w:del, w:moveFrom) is left out on purpose.
    _WRAPPERS = {_W + 'ins', _W + 'moveTo', _W + 'smartTag', _W + 'fldSimple', _W + 'customXml'}

    def _iter_children(self, parent):
        """Yield the children of an XML element, looking inside content controls
        and the wrappers above. Skips Word's own table of contents, which Flare
        generates itself, and empty controls that only show a prompt such as
        'Click here to enter text'."""
        W = self._W
        for child in parent:
            if child.tag == f'{W}sdt':
                props = child.find(f'{W}sdtPr')
                if props is not None:
                    gallery = props.find(f'.//{W}docPartGallery')
                    if gallery is not None and gallery.get(f'{W}val') == 'Table of Contents':
                        continue
                    if props.find(f'{W}showingPlcHdr') is not None:
                        continue
                content = child.find(f'{W}sdtContent')
                if content is not None:
                    yield from self._iter_children(content)
            elif child.tag in self._WRAPPERS:
                yield from self._iter_children(child)
            else:
                yield child

    def _iter_blocks(self, parent):
        """Yield the paragraphs and tables of a document body or table cell, in order."""
        for child in self._iter_children(parent):
            if isinstance(child, (CT_P, CT_Tbl)):
                yield child

    def _paragraph_text(self, paragraph) -> str:
        """Plain text of a paragraph. Like python-docx's paragraph.text, but it
        includes content controls and text added with Track Changes."""
        W = self._W
        parts = []
        for child in self._iter_children(paragraph._element):
            if child.tag == f'{W}r':
                parts.append(child.text)
            elif child.tag == f'{W}hyperlink':
                parts.extend(r.text for r in self._iter_children(child) if r.tag == f'{W}r')
        return "".join(parts)

    def _image_placeholder_html(self, filename: str) -> str:
        """The red line that marks where a picture belongs in the topic."""
        return (f'<p class="mc-image-placeholder" style="color: #b00020; font-style: italic;">'
                f'[IMAGE PLACEHOLDER: insert {self.images_path}/{self._escape_html(filename)} here]</p>')

    def _is_list_item(self, paragraph) -> bool:
        """Check if paragraph is a list item."""
        return self._list_settings(paragraph) is not None

    def _list_settings(self, paragraph):
        """Return (numId, ilvl, nesting level) as (str, str, int) for a list
        item, or None. The settings are on the paragraph when the bullet or
        numbering button was used, and on the style for 'List Bullet',
        'List Number' and similar styles. Numbering that comes
        with a heading style is ignored, so the heading stays a heading."""
        W = self._W

        def read(props):
            numPr = props.find(f'{W}numPr') if props is not None else None
            if numPr is None:
                return None
            numId, ilvl = numPr.find(f'{W}numId'), numPr.find(f'{W}ilvl')
            return (numId.get(f'{W}val') if numId is not None else None,
                    ilvl.get(f'{W}val') if ilvl is not None else None)

        try:
            own = read(paragraph._element.pPr)
            if own and own[0] == '0':
                return None  # numbering was switched off for this paragraph
            if own and own[0]:
                return own[0], own[1] or '0', int(own[1] or 0)

            style = paragraph.style
            name = (style.name or '') if style is not None else ''
            if self._heading_level_from_style(name):
                return None
            while style is not None:
                found = read(style.element.pPr)
                if found and found[0]:
                    if found[0] == '0':
                        return None
                    ilvl = (own and own[1]) or found[1] or '0'
                    # 'List Bullet 2' is one level below 'List Bullet'
                    depth = re.search(r'^List .* ([2-9])$', name)
                    level = int(depth.group(1)) - 1 if depth and ilvl == '0' else int(ilvl)
                    return found[0], ilvl, level
                style = style.base_style
        except Exception as e:
            print(f"  ⚠️  Error reading list settings: {e}")
        return None

    def _count_list_item(self, fmt):
        """Work out the number that Word shows for a numbered item, and store it
        in fmt['number']. Word counts per list definition, so a list that
        continues after a paragraph or table keeps its numbering."""
        if fmt['kind'] != 'ol':
            return
        if not hasattr(self, '_list_counters'):
            self._list_counters, self._list_overrides_used = {}, set()
        level, ilvl = fmt['ilvl'], fmt['lookup']
        counters = self._list_counters.setdefault(fmt['definition'], {})
        override = fmt['restart']
        if override is not None and (fmt['numid'], ilvl) not in self._list_overrides_used:
            self._list_overrides_used.add((fmt['numid'], ilvl))
            counters[level] = override
        else:
            counters[level] = counters.get(level, fmt['start'] - 1) + 1
        for deeper in [k for k in counters if k > level]:
            del counters[deeper]
        fmt['number'] = counters[level]
    
    # Maps a bullet glyph (as found in <w:lvlText w:val="..."/>) to a CSS
    # list-style-type. Word expresses circle/square bullets as a Wingdings /
    # Symbol glyph, not as a semantic value, so matching on the literal
    # character is the standard, reliable way to tell disc/circle/square apart.
    _BULLET_GLYPH_TO_CSS = {
        '\uf0b7': 'disc',    # Symbol "l" -> solid round bullet
        '\u2022': 'disc',    # • solid round bullet
        '\uf06f': 'circle',  # Symbol "o" -> hollow circle (Word's default sub-bullet)
        'o': 'circle',
        '\u25cb': 'circle',  # ○
        '\u25e6': 'circle',  # ◦
        '\uf0a7': 'square',  # Wingdings "§" -> solid square
        '\u25a0': 'square',  # ■
        '\u25aa': 'square',  # ▪
        '\u25fb': 'square',  # □ (hollow, still rendered as square bullet in Word)
    }

    # Maps a Word ordered-list numFmt to the CSS list-style-type that
    # reproduces it (decimal, alphabetic, or Roman, upper/lower).
    _NUMFMT_TO_CSS = {
        'decimal': 'decimal',
        'decimalZero': 'decimal-leading-zero',
        'lowerRoman': 'lower-roman',
        'upperRoman': 'upper-roman',
        'lowerLetter': 'lower-alpha',
        'upperLetter': 'upper-alpha',
        'cardinalText': 'decimal',
        'ordinalText': 'decimal',
    }

    def _get_numbering_level_element(self, paragraph):
        """Return (numId_val, ilvl_val, <w:lvl> element) for a list paragraph,
        or (None, None, None) if the paragraph isn't a numbered/bulleted item
        or its numbering definition can't be resolved. Results are cached on
        the parser instance per (numId, ilvl) since the same list format is
        looked up for every item in a list.
        """
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        try:
            settings = self._list_settings(paragraph)
            if settings is None:
                return None, None, None
            numId_val, ilvl_val, _ = settings

            if not hasattr(self, '_numfmt_cache'):
                self._numfmt_cache = {}
            cache_key = (numId_val, ilvl_val)
            if cache_key in self._numfmt_cache:
                return numId_val, ilvl_val, self._numfmt_cache[cache_key]

            numbering_part = paragraph._parent.part.numbering_part
            if numbering_part is None:
                self._numfmt_cache[cache_key] = None
                return numId_val, ilvl_val, None

            level_elem = None
            for num_elem in numbering_part.element.findall(f'.//{W}num'):
                if num_elem.get(f'{W}numId') != numId_val:
                    continue
                abstractNumId_elem = num_elem.find(f'.//{W}abstractNumId')
                if abstractNumId_elem is None:
                    continue
                abstractNumId_val = abstractNumId_elem.get(f'{W}val')
                for abstract_num in numbering_part.element.findall(f'.//{W}abstractNum'):
                    if abstract_num.get(f'{W}abstractNumId') != abstractNumId_val:
                        continue
                    for level in abstract_num.findall(f'.//{W}lvl'):
                        if level.get(f'{W}ilvl') == ilvl_val:
                            level_elem = level
                            break
                    break
                break

            self._numfmt_cache[cache_key] = level_elem
            return numId_val, ilvl_val, level_elem
        except Exception as e:
            print(f"  ⚠️  Error resolving numbering level: {e}")
            return None, None, None

    def _get_list_format_info(self, paragraph) -> dict:
        """Return the full list formatting for a list paragraph:
        {'kind': 'ul'|'ol', 'css': <list-style-type>, 'ilvl': int, 'numid': str}.

        kind decides the wrapping tag (<ul> vs <ol>); css is applied as
        style="list-style-type: ..." on that tag so circle/square bullets and
        decimal/alpha/Roman numbering are reproduced instead of collapsing to
        a generic solid bullet or plain number.
        """
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        numid, ilvl_val, level = self._get_numbering_level_element(paragraph)
        settings = self._list_settings(paragraph)
        ilvl = settings[2] if settings else 0

        if level is None:
            # No resolvable numbering definition: fall back to a plain
            # unordered disc bullet at level 0.
            return {'kind': 'ul', 'css': 'disc', 'ilvl': ilvl, 'numid': numid}

        numFmt = level.find(f'.//{W}numFmt')
        fmt_val = numFmt.get(f'{W}val') if numFmt is not None else None

        if fmt_val in self._NUMFMT_TO_CSS:
            print(f"  ℹ️  Detected ordered list (format: {fmt_val}, level {ilvl})")
            return {'kind': 'ol', 'css': self._NUMFMT_TO_CSS[fmt_val], 'ilvl': ilvl, 'numid': numid,
                    **self._numbering_details(level, numid, ilvl_val)}

        # fmt_val in ('bullet', 'none', 'symbol', or unrecognized): treat as
        # unordered and use the level's actual glyph to pick disc/circle/square.
        levelText = level.find(f'.//{W}lvlText')
        glyph = levelText.get(f'{W}val') if levelText is not None else None
        if glyph and '%' in glyph and any(c.isdigit() for c in glyph):
            # levelText like "%1." despite a non-decimal numFmt: still ordered.
            print(f"  ℹ️  Detected ordered list (levelText pattern, level {ilvl})")
            return {'kind': 'ol', 'css': 'decimal', 'ilvl': ilvl, 'numid': numid,
                    **self._numbering_details(level, numid, ilvl_val)}

        css = self._BULLET_GLYPH_TO_CSS.get(glyph, 'disc') if glyph else 'disc'
        print(f"  ℹ️  Detected unordered list (bullet: {css}, level {ilvl})")
        return {'kind': 'ul', 'css': css, 'ilvl': ilvl, 'numid': numid}

    def _numbering_details(self, level, numid, ilvl_val) -> dict:
        """Where a numbered list starts: its definition, its first number, and
        the number it restarts at when 'Restart at 1' was used in Word."""
        W = self._W
        abstract = level.getparent()
        start = level.find(f'{W}start')
        restart = None
        for num in abstract.getparent().findall(f'{W}num'):
            if num.get(f'{W}numId') == numid:
                for item in num.findall(f'{W}lvlOverride'):
                    value = item.find(f'{W}startOverride')
                    if item.get(f'{W}ilvl') == ilvl_val and value is not None:
                        restart = int(value.get(f'{W}val'))
        return {'definition': abstract.get(f'{W}abstractNumId'), 'lookup': ilvl_val,
                'start': int(start.get(f'{W}val')) if start is not None else 1, 'restart': restart}

    def _get_list_type(self, paragraph) -> str:
        """Backward-compatible shim: return just 'ul' or 'ol'."""
        return self._get_list_format_info(paragraph)['kind']
    
    # ------------------------------------------------------------------
    # Image naming by heading (Word documents)
    # ------------------------------------------------------------------
    def _get_list_ilvl(self, paragraph) -> int:
        """Return a list paragraph's indent level (0-based) from numPr/ilvl."""
        return self._get_list_format_info(paragraph)['ilvl']

    def _extract_table_cell_html(self, cell) -> str:
        """Extract a table cell's content as HTML, preserving separate
        paragraphs, inline bold, hyperlinks, properly nested bullet/numbered
        lists, AND any table nested inside this cell.

        Walks the cell's own XML children (w:p / w:tbl) in document order —
        cell.paragraphs alone silently drops any table nested inside the cell
        (a common Word "wrapper table" pattern), which previously made that
        nested content vanish entirely from the converted topic and could
        look like the table style had failed to apply to the
        surrounding table. Nested tables recurse through
        _convert_table_to_html, so tables-inside-tables-inside-tables all
        render, each with the same styling.
        """
        try:
            blocks = []  # ('p', html) or ('li', fmt_info, html) or ('tbl', html)
            for child in self._iter_blocks(cell._tc):
                if isinstance(child, CT_P):
                    para = Paragraph(child, cell)
                    text = self._paragraph_text(para).strip()
                    if not text:
                        continue
                    inline_html = self._runs_to_inline_html(para)
                    if not inline_html:
                        inline_html = self._escape_html(text)

                    if self._is_list_item(para):
                        fmt = self._get_list_format_info(para)
                        self._count_list_item(fmt)
                        blocks.append(('li', fmt, inline_html))
                    else:
                        blocks.append(('p', inline_html))
                elif isinstance(child, CT_Tbl):
                    nested_table = Table(child, cell)
                    nested_html = self._convert_table_to_html(nested_table)
                    if nested_html:
                        blocks.append(('tbl', nested_html))

            return self._render_cell_blocks(blocks)
        except Exception as e:
            print(f"  ⚠️  Error extracting cell HTML, falling back to plain text: {e}")
            return self._escape_html(self._extract_table_cell_text(cell))

    def _render_cell_blocks(self, blocks) -> str:
        """Render ('p', html) / ('li', fmt_info, html) blocks into HTML,
        nesting a deeper-level run of list items inside the preceding <li>
        so the resulting <ul>/<ol> structure is properly nested rather than
        a same-level sibling of the parent list (which most authoring/CSS
        relies on for indentation). Each <ul>/<ol> gets a
        style="list-style-type: ..." matching its Word bullet/number format
        (disc, circle, square, decimal, lower-roman, upper-alpha, etc.)."""
        n = len(blocks)

        def render_list(i, level):
            tag = blocks[i][1]['kind']
            css = blocks[i][1]['css']
            number = blocks[i][1].get('number')
            # A numbered list that continues an earlier one keeps its numbering
            start = f' start="{number}"' if number is not None and number != 1 else ''
            parts = [f'<{tag}{start} style="list-style-type: {css};">']
            # Bullets that turn into numbers, or numbering that restarts, begin
            # a new list even when nothing stands between them.
            while (i < n and blocks[i][0] == 'li' and blocks[i][1]['ilvl'] == level
                   and blocks[i][1]['kind'] == tag and blocks[i][1].get('number') == number):
                _, _fmt, item_html = blocks[i]
                i += 1
                if number is not None:
                    number += 1
                sub_html = ''
                while i < n and blocks[i][0] == 'li' and blocks[i][1]['ilvl'] > level:
                    more_html, i = render_list(i, blocks[i][1]['ilvl'])
                    sub_html += more_html
                parts.append(f'<li>{item_html}{sub_html}</li>')
            parts.append(f'</{tag}>')
            return ''.join(parts), i

        out = []
        i = 0
        while i < n:
            if blocks[i][0] == 'p':
                out.append(f'<p>{blocks[i][1]}</p>')
                i += 1
            elif blocks[i][0] == 'tbl':
                # Nested table (e.g. Word "wrapper table" layouts): embed its
                # already styled HTML directly, in place.
                out.append(blocks[i][1])
                i += 1
            else:
                sub_html, i = render_list(i, blocks[i][1]['ilvl'])
                out.append(sub_html)
        return ''.join(out)

    def _slugify_heading(self, text: str) -> str:
        """Turn heading text into a filename-safe slug.

        Letters/digits are kept; every other run of characters becomes a single
        underscore. 'Setup' -> 'Setup', 'Setup Guide' -> 'Setup_Guide',
        'Step 1: Setup' -> 'Step_1_Setup'. Falls back to the default prefix when
        nothing usable remains.
        """
        s = re.sub(r'[^0-9A-Za-z]+', '_', (text or "").strip()).strip('_')
        return s or self.image_default_prefix

    def _bookmark_name(self, heading_text: str) -> str:
        """Build a MadCap Flare bookmark name from heading text: spaces become
        underscores, other characters are kept as-is apart from being safe for
        an HTML name="" attribute. Duplicate headings get a -2, -3, ... suffix
        (tracked in self._bookmark_occurrence) so bookmark names stay unique,
        since Flare bookmarks must be unique per topic.
        """
        base = re.sub(r'\s+', '_', (heading_text or "").strip())
        base = re.sub(r'[^0-9A-Za-z_\-]', '', base) or "Heading"
        if not hasattr(self, '_bookmark_occurrence'):
            self._bookmark_occurrence = {}
        occ = self._bookmark_occurrence.get(base, 0) + 1
        self._bookmark_occurrence[base] = occ
        return base if occ == 1 else f"{base}-{occ}"

    def _heading_level_from_style(self, style_name: str):
        """Return 'h1'..'h4' if the Word style is a heading, else None."""
        if not style_name:
            return None
        for lvl in ("1", "2", "3", "4"):
            if f"Heading {lvl}" in style_name:
                return f"h{lvl}"
        return None

    def _find_blip_embeds(self, element) -> list:
        """Return relationship IDs of images referenced inside an XML element,
        in document order. Covers inline and anchored pictures (a:blip)."""
        EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
        LINK = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link'
        ids = []
        try:
            for node in element.iter():
                tag = node.tag
                if isinstance(tag, str) and tag.endswith('}blip'):
                    rid = node.get(EMBED) or node.get(LINK)
                    if rid:
                        ids.append(rid)
        except Exception:
            pass
        return ids

    def _extract_blip_images(self, element, rels, group: str) -> list:
        """Extract every image referenced in `element`, naming each after the
        current heading group: <group>_<NN>.<ext>. Counts are tracked per group
        in self._group_counts so numbering continues correctly. Images are
        saved to the images folder, and the list of saved filenames is
        returned so the caller can drop an in-topic placeholder at the point
        the image occurred (see _classify_text_section's "img_placeholder"
        sections / generate_flare_html)."""
        saved = []
        for rid in self._find_blip_embeds(element):
            try:
                rel = rels.get(rid)
                if rel is None or "image" not in rel.reltype:
                    continue
                img_bytes = rel.target_part.blob
                img_type = self._detect_image_type(img_bytes)
                n = self._group_counts.get(group, 0) + 1
                self._group_counts[group] = n
                img_filename = f"{group}_{n:0{self.image_index_pad}d}.{img_type}"
                self.images_dir.mkdir(parents=True, exist_ok=True)
                with open(self.images_dir / img_filename, 'wb') as f:
                    f.write(img_bytes)
                print(f"  ✓ Extracted image: {img_filename}")
                self.image_count += 1
                saved.append(img_filename)
            except Exception as e:
                print(f"  ⚠️  Could not extract image: {e}")
        return saved

    def _detect_image_type(self, img_bytes):
        """Detect image type from bytes."""
        if img_bytes.startswith(b'\x89PNG'):
            return 'png'
        elif img_bytes.startswith(b'\xff\xd8\xff'):
            return 'jpg'
        elif img_bytes.startswith(b'GIF'):
            return 'gif'
        else:
            return 'png'  # Default
    
    def _table_grid(self, table) -> list:
        """Read a Word table as rows of cells, with merged cells resolved.

        Each row is a list of dicts: cell (None for a gap), col (first column),
        colspan and rowspan. Word stores a vertical merge as a 'restart' cell
        followed by hidden 'continue' cells, so only the first one is kept.
        """
        W = self._W

        def number(props, name, default):
            node = props.find(f'{W}{name}') if props is not None else None
            return int(node.get(f'{W}val')) if node is not None else default

        rows = []
        for tr in self._iter_children(table._tbl):
            if tr.tag != f'{W}tr':
                continue
            row, col = [], number(tr.find(f'{W}trPr'), 'gridBefore', 0)
            if col:
                row.append({'cell': None, 'col': 0, 'colspan': col, 'rowspan': 1, 'merge': None})
            for tc in self._iter_children(tr):
                if tc.tag != f'{W}tc':
                    continue
                props = tc.find(f'{W}tcPr')
                span = number(props, 'gridSpan', 1)
                merge = props.find(f'{W}vMerge') if props is not None else None
                if merge is not None:
                    merge = merge.get(f'{W}val') or 'continue'
                row.append({'cell': _Cell(tc, table), 'col': col, 'colspan': span, 'rowspan': 1, 'merge': merge})
                col += span
            rows.append(row)

        # Give each 'restart' cell its height, then drop the hidden cells below it.
        opened = {}
        for row in rows:
            seen = {}
            for item in row:
                start = opened.get(item['col']) if item['merge'] == 'continue' else None
                if start is not None:
                    start['rowspan'] += 1
                    item['hidden'] = True
                    seen[item['col']] = start
                elif item['merge']:
                    seen[item['col']] = item
            opened = seen
        return [[item for item in row if not item.get('hidden')] for row in rows]

    def _convert_table_to_html(self, table: Table) -> str:
        """Convert python-docx table to MadCap styled HTML."""
        try:
            rows = self._table_grid(table)
            num_rows = len(rows)
            num_cols = max((item['col'] + item['colspan'] for row in rows for item in row), default=0)
            
            if num_cols == 0:
                return None
            
            # The first row is the header. It takes in more rows when one of its
            # cells is merged downwards, because a cell cannot run from the
            # header into the body. A table needs a body to be valid, so a
            # table with a single row has a body and no header.
            head_rows = 1 if num_rows > 1 else 0
            row_idx = 0
            while row_idx < head_rows:
                head_rows = max([head_rows] + [row_idx + item['rowspan'] for item in rows[row_idx]])
                row_idx += 1
            if num_rows > 1 and head_rows >= num_rows:
                # A header cell runs down the whole table: split it below row 1.
                head_rows = 1
                for item in rows[0]:
                    if item['rowspan'] > 1:
                        rows[1].append({**item, 'cell': None, 'rowspan': item['rowspan'] - 1})
                        item['rowspan'] = 1
                rows[1].sort(key=lambda item: item['col'])
            
            # Build table HTML with MadCap styling
            style_class = self.table_style_config['class_name']
            html_parts = []
            html_parts.append(f'''<table style="width: 100%;mc-table-style: {self.table_style_config['css_url']};" class="{style_class}" cellspacing="0">''')
            
            # Add column definitions
            for i in range(num_cols):
                html_parts.append(f'  <col class="{style_class}-Column-Column{i+1}" />')
            
            # Process rows
            for row_idx, row in enumerate(rows):
                is_header = row_idx < head_rows
                if is_header:
                    if row_idx == 0:
                        html_parts.append('  <thead>')
                    row_name = 'Header1'
                    html_parts.append(f'    <tr class="{style_class}-Head-{row_name}">')
                else:
                    if row_idx == head_rows:
                        html_parts.append('  <tbody>')
                    row_name = f'Body{(row_idx - head_rows) % 2 + 1}'  # Alternate Body1, Body2
                    html_parts.append(f'    <tr class="{style_class}-Body-{row_name}">')
                
                for item in row:
                    content = self._extract_table_cell_html(item['cell']) if item['cell'] is not None else ''
                    is_last = item['col'] + item['colspan'] == num_cols
                    is_last_row = row_idx + item['rowspan'] == num_rows
                    
                    if is_header:
                        tag, part = 'th', 'Head'
                        suffix = 'D' if is_last else 'E'
                        style = 'style="vertical-align: top;padding-left: 10px;padding-right: 10px;padding-top: 5px;padding-bottom: 5px;border-bottom-style: solid;border-bottom-width: 1px;border-bottom-color: #ffffff;"'
                    else:
                        tag, part = 'td', 'Body'
                        if is_last_row and is_last:
                            suffix = 'A'  # BodyA for last cell
                        elif is_last_row:
                            suffix = 'B'  # BodyB for last row
                        elif is_last:
                            suffix = 'D'  # BodyD for last column
                        else:
                            suffix = 'E'  # BodyE for regular
                        style = 'style="vertical-align: top;text-align: left;padding-left: 10px;padding-right: 10px;padding-top: 5px;padding-bottom: 5px;"'
                    
                    spans = ''
                    if item['colspan'] > 1:
                        spans += f' colspan="{item["colspan"]}"'
                    if item['rowspan'] > 1:
                        spans += f' rowspan="{item["rowspan"]}"'
                    cell_class = f"{style_class}-{part}{suffix}-Column{item['col']+1}-{row_name}"
                    html_parts.append(f'      <{tag} class="{cell_class}"{spans} {style}>{content}</{tag}>')
                
                html_parts.append('    </tr>')
                if row_idx == head_rows - 1:
                    html_parts.append('  </thead>')
            
            html_parts.append('  </tbody>')
            html_parts.append('</table>')
            
            return '\n'.join(html_parts)
        
        except Exception as e:
            print(f"  ⚠️  Error converting table: {e}")
            return None
    
    def _extract_table_cell_text(self, cell) -> str:
        """Extract text from table cell."""
        try:
            text = ''.join(para.text for para in cell.paragraphs).strip()
            return text if text else ""
        except:
            return ""
    
    def _detect_heading_level(self, text: str):
        """Try to detect if text is a heading based on heuristics (PDF only)."""
        try:
            words = text.split()
            word_count = len(words)
            
            if 2 <= word_count <= 8:
                if not any(word in text.lower() for word in ["the ", "and ", "or ", "but "]):
                    if text.isupper() or (text[0].isupper() and not text.endswith(".")):
                        return "h2"
        except:
            pass
        
        return None

    # ------------------------------------------------------------------
    # Code-block detection helpers
    # ------------------------------------------------------------------
    def _is_single_cell_table(self, table) -> bool:
        """True if the table has exactly one row, one column, and no table
        nested inside that cell. A 1x1 wrapper containing a nested table is
        structurally a layout container, not a code block — routing it
        through the code-detection path would silently discard the nested
        table's content (it only reads cell.paragraphs), so such cells are
        excluded here and always fall through to normal cell rendering,
        which does walk and render nested tables.
        """
        try:
            if len(table.rows) != 1 or len(table.rows[0].cells) != 1:
                return False
            cell = table.rows[0].cells[0]
            has_nested_table = any(
                child.tag.endswith('}tbl') for child in self._iter_blocks(cell._tc)
            )
            return not has_nested_table
        except Exception:
            return False

    def _leading_indent_spaces(self, paragraph) -> int:
        """Convert a paragraph's Word left-indent into a count of leading spaces.

        Lets code indented with Word's indent (rather than typed spaces/tabs)
        still show its structure. Hanging indents (negative first-line) are
        ignored. Returns 0 when there is no positive indent.
        """
        try:
            pf = paragraph.paragraph_format
            inches = 0.0
            if pf.left_indent is not None:
                inches += pf.left_indent.inches
            if pf.first_line_indent is not None and pf.first_line_indent.inches > 0:
                inches += pf.first_line_indent.inches
            if inches <= 0:
                return 0
            return max(0, int(round(inches * self.code_indent_spaces_per_inch)))
        except Exception:
            return 0

    def _apply_indent(self, raw: str, indent_spaces: int) -> str:
        """Prepend indent_spaces spaces, but only when the line has no literal
        leading whitespace already (so typed indentation always wins and we
        never double-count)."""
        if indent_spaces and raw and not raw[:1].isspace():
            return (" " * indent_spaces) + raw
        return raw

    def _extract_cell_text_preserving_lines(self, cell) -> str:
        """Extract cell text preserving line breaks and indentation.

        Unlike _extract_table_cell_text (which collapses everything), this keeps
        newlines so multi-line code survives. python-docx already renders in-run
        <w:br/> and <w:cr/> as '\\n' and <w:tab/> as '\\t' within para.text, so we
        only need to join paragraphs with newlines. Per-line indentation is NOT
        stripped — it matters for code.
        """
        try:
            lines = [
                self._apply_indent(self._paragraph_text(p), self._leading_indent_spaces(p))
                for p in (Paragraph(b, cell) for b in self._iter_blocks(cell._tc) if isinstance(b, CT_P))
            ]
            return "\n".join(lines).strip("\n")
        except Exception:
            return ""

    def _looks_like_code(self, text: str) -> bool:
        """Heuristic: does this text look like a code block?

        Lenient enough to confirm a single-cell-table candidate, strict enough to
        leave prose alone. Recognises JSON/array (brace/bracket wrapped), markup
        (angle-bracket), or punctuation-dense multi-line content.

        Tightened against a real false-positive: an ordinary prose cell (e.g.
        "Note: applies when status = 'Open' only.") can rack up 2+ punctuation
        chars across 2 lines and used to trip the old, looser density check,
        which silently sent the cell through the code path and skipped the
        table style for that (often much larger, wrapper) table. The
        fallback now also requires prose-like signals to be absent and a much
        higher punctuation density before treating a cell as code.
        """
        s = (text or "").strip()
        if not s:
            return False
        # JSON object / array
        if s[0] in "{[" and s[-1] in "}]":
            return True
        # XML / HTML / markup
        if s.startswith("<") and ">" in s:
            return True

        non_empty_lines = [ln for ln in s.splitlines() if ln.strip()]
        if len(non_empty_lines) < 2:
            return False

        # Prose tell: sentence-ending punctuation followed by a space and a
        # capital letter, or just a healthy word count with few code symbols.
        looks_like_prose = bool(re.search(r'[.!?]\s+[A-Z]', s)) or (
            len(s.split()) >= 12 and sum(s.count(c) for c in '{}[]<>') == 0
        )
        if looks_like_prose:
            return False

        # Punctuation-density fallback for other code across multiple lines.
        # Require code-ish brackets specifically (not just : ; = " which show
        # up constantly in normal sentences), at real density per line.
        code_chars = sum(s.count(c) for c in '{}[]<>')
        total_chars = max(len(s), 1)
        if code_chars >= 2 and (code_chars / total_chars) >= 0.02:
            return True
        return False

    def _detect_code_language(self, text: str) -> str:
        """Pick a language class for the <code> tag. Defaults to json."""
        s = (text or "").strip()
        if s.startswith("<"):
            return "xml"
        if s and s[0] in "{[":
            return "json"
        return "json"

    def _is_json_balanced(self, text: str) -> bool:
        """True if {} and [] are balanced and at least one pair is present.

        Used to decide when a run of plain paragraphs has closed a JSON/array
        block. Brace counting ignores string contents, so pathological values
        containing literal braces could mis-balance — acceptable for a heuristic.
        """
        return (text.count("{") == text.count("}")
                and text.count("[") == text.count("]")
                and (text.count("{") + text.count("[")) > 0)

    def _merge_standalone_code_blocks(self, sections: list) -> list:
        """Merge consecutive paragraphs that form a JSON/array code block.

        Conservative: only starts on a paragraph whose text begins with '{' or '['
        (the most reliable content signal), then consumes following paragraphs
        until braces/brackets balance. 'note' sections are eligible too, so a
        'Note:' line *inside* the braces is kept as code text rather than
        splitting the block (accumulation still stops once braces balance, so a
        genuine note after the block is untouched). Markup-only code with no
        structural marker is left as paragraphs to avoid false positives.
        """
        def line_of(s):
            return self._apply_indent(s.get("raw", s.get("text") or ""), s.get("indent", 0))

        mergeable = ("p", "note")
        merged = []
        i = 0
        n = len(sections)
        while i < n:
            sec = sections[i]
            if sec.get("type") == "p" and (sec.get("text") or "").lstrip()[:1] in "{[":
                # Accumulate using raw text + Word indent so indentation survives.
                block_lines = [line_of(sec)]
                j = i + 1
                while (not self._is_json_balanced("\n".join(block_lines))
                       and j < n and sections[j].get("type") in mergeable):
                    block_lines.append(line_of(sections[j]))
                    j += 1
                code_text = "\n".join(block_lines).rstrip()
                if self._is_json_balanced(code_text) and self._looks_like_code(code_text):
                    lang = self._detect_code_language(code_text)
                    merged.append({"type": "code", "lang": lang, "text": code_text})
                    print(f"  ℹ️  Detected standalone code block (lang: {lang})")
                    i = j
                    continue
            merged.append(sec)
            i += 1
        return merged

    # ------------------------------------------------------------------
    # Inline formatting + text classification (bold, Note: style)
    # ------------------------------------------------------------------
    NOTE_PREFIX_RE = re.compile(
        r'^\s*(?:<b>)?\s*note\s*(?:</b>)?\s*:\s*(?:</b>)?\s*', re.IGNORECASE
    )

    def _run_element_to_html(self, run_elem) -> str:
        """Render a single <w:r> element (plain run OR a run nested inside a
        <w:hyperlink>) to escaped HTML, wrapping in <b> when that run has
        direct bold formatting (<w:b/> in <w:rPr>, not w:val="false"/"0").
        Text, tabs and line breaks are read in order, so a line break becomes
        <br /> where it was typed. Page and column breaks are ignored."""
        W = self._W
        is_bold = False
        rPr = run_elem.find(f'{W}rPr')
        if rPr is not None:
            b_elem = rPr.find(f'{W}b')
            if b_elem is not None:
                val = b_elem.get(f'{W}val')
                is_bold = val not in ('false', '0', 'off')

        lines = [""]
        for node in run_elem.iter(f'{W}t', f'{W}tab', f'{W}br', f'{W}cr'):
            if node.tag == f'{W}t':
                lines[-1] += node.text or ""
            elif node.tag == f'{W}tab':
                if node.getparent().tag != f'{W}tabs':  # a tab stop, not a tab
                    lines[-1] += "\t"
            elif node.get(f'{W}type', 'textWrapping') == 'textWrapping':
                lines.append("")

        def wrap(text):
            esc = self._escape_html(text)
            return f"<b>{esc}</b>" if esc and is_bold else esc

        return "<br />".join(wrap(line) for line in lines)

    def _hyperlink_href(self, hyperlink_elem, part) -> str:
        """Resolve a <w:hyperlink> element to a URL: an external target via
        its r:id relationship, or an internal '#Bookmark_Name' anchor via
        w:anchor. Returns '' if neither can be resolved (e.g. broken link)."""
        R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        rid = hyperlink_elem.get(f'{R}id')
        if rid:
            try:
                rel = part.rels.get(rid)
                if rel is not None and not rel.is_external:
                    return ""  # internal part relationship we can't map to an href
                if rel is not None:
                    return rel.target_ref
            except Exception:
                pass
        anchor = hyperlink_elem.get(f'{W}anchor')
        if anchor:
            # Matches the underscore-for-space convention used by the
            # heading bookmarks, so internal links land on the right heading.
            return "#" + re.sub(r'\s+', '_', anchor.strip())
        return ""

    def _runs_to_inline_html(self, paragraph) -> str:
        """Convert a paragraph's content to escaped inline HTML, preserving
        bold AND hyperlinks.

        paragraph.runs (python-docx) only returns <w:r> elements that are
        direct children of <w:p> — a hyperlink's runs live one level deeper,
        inside a <w:hyperlink> wrapper, so relying on paragraph.runs silently
        drops every hyperlinked phrase. This walks the paragraph's actual XML
        children instead, so plain runs and hyperlink-wrapped runs are both
        emitted, with hyperlinks rendered as <a href="...">...</a>.
        Falls back to escaped plain text if XML walking fails for any reason.
        """
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        try:
            part = paragraph.part
            parts = []
            for child in self._iter_children(paragraph._element):
                tag = child.tag
                if tag == f'{W}r':
                    parts.append(self._run_element_to_html(child))
                elif tag == f'{W}hyperlink':
                    inner = "".join(
                        self._run_element_to_html(r)
                        for r in self._iter_children(child) if r.tag == f'{W}r'
                    )
                    if not inner:
                        continue
                    href = self._hyperlink_href(child, part)
                    if href:
                        esc_href = self._escape_html(href)
                        parts.append(f'<a href="{esc_href}">{inner}</a>')
                    else:
                        # Unresolvable target: keep the visible text rather
                        # than silently dropping it (the original bug).
                        parts.append(inner)
            html = "".join(parts)
            # A line break at the very start or end of a paragraph shows nothing.
            html = re.sub(r'^(?:<br />)+|(?:<br />)+$', '', html)
            return html if html else self._escape_html(self._paragraph_text(paragraph))
        except Exception as e:
            print(f"  ⚠️  Error rendering hyperlinks/runs, using plain text: {e}")
            return self._escape_html(getattr(paragraph, "text", "") or "")

    def _build_note_html(self, inline_html: str) -> str:
        """Turn already-escaped inline HTML into note body HTML.

        Strips a leading 'Note:' label (plain or already bold, any case/spacing)
        and re-emits a normalized bold label, keeping any inline bold that
        followed it.
        """
        remainder = self.NOTE_PREFIX_RE.sub("", inline_html, count=1).strip()
        if remainder:
            return f"<b>Note:</b> {remainder}"
        return "<b>Note:</b>"

    def _is_note_text(self, plain_text: str) -> bool:
        """True if a line begins with a 'Note:' label."""
        return bool(re.match(r'^\s*note\s*:', plain_text or "", re.IGNORECASE))

    def _classify_text_section(self, plain_text, inline_html, style_name=None, raw_text=None, indent=0):
        """Build a section dict for a block of text.

        Precedence: Note: style first, then heading (by Word style if given,
        otherwise by the PDF heading heuristic), then a normal paragraph. Every
        returned section carries 'text' (plain stripped, for detection), 'raw'
        (unstripped, so leading indentation survives for standalone code blocks),
        'indent' (Word indent expressed as spaces), and 'html' (escaped inline
        markup, for rendering).
        """
        t = (plain_text or "").strip()
        if not t:
            return None
        raw = raw_text if raw_text is not None else plain_text

        if self._is_note_text(t):
            return {"type": "note", "text": t, "raw": raw, "indent": indent,
                    "html": self._build_note_html(inline_html)}

        if style_name:
            if "Heading 1" in style_name:
                tag = "h1"
            elif "Heading 2" in style_name:
                tag = "h2"
            elif "Heading 3" in style_name:
                tag = "h3"
            elif "Heading 4" in style_name:
                tag = "h4"
            else:
                tag = "p"
        else:
            tag = self._detect_heading_level(t) or "p"

        return {"type": tag, "text": t, "raw": raw, "indent": indent, "html": inline_html}

    def generate_flare_html(self, sections: list, title: str) -> str:
        """Generate MadCap Flare .htm with images, tables, lists, and styling."""
        
        body_html = []
        
        for section in sections:
            try:
                if section["type"] == "img":
                    # Link to separate image file
                    src = section.get("src", "")
                    alt = self._escape_html(section.get("alt", "image"))
                    if src:
                        body_html.append(f'  <p><img src="{src}" alt="{alt}" style="max-width: 100%; height: auto;" /></p>')
                
                elif section["type"] == "table":
                    # Embed table HTML directly
                    table_html = section.get("html")
                    if table_html:
                        body_html.append(table_html)
                
                elif section["type"] == "code":
                    # Code block -> <pre><code>. Escape only & < > (NOT quotes),
                    # and emit the content raw so the converter's own
                    # pretty-print indentation never corrupts the code's
                    # indentation inside <pre>.
                    code_text = section.get("text", "")
                    lang = section.get("lang", "json")
                    escaped = self._escape_code(code_text)
                    body_html.append(
                        f'  <pre><code class="language-{lang}">{escaped}</code></pre>'
                    )
                
                elif section["type"] == "list":
                    # Nested bullet/numbered list, rendered with the same
                    # renderer used for table-cell lists so top-level lists get
                    # identical nesting and list-style-type fidelity (disc,
                    # circle, square, decimal, lower-roman, upper-alpha, etc.)
                    blocks = section.get("blocks", [])
                    if blocks:
                        list_html = self._render_cell_blocks(blocks)
                        if list_html:
                            body_html.append(f'  {list_html}')

                # Backward-compatible fallback for the old flat list format,
                # in case any section still arrives as plain "ul"/"ol".
                elif section["type"] in ("ul", "ol"):
                    items = section.get("items", [])
                    if items:
                        tag = section["type"]
                        items_html = []
                        for item in items:
                            item_html = str(item) if item else ""
                            if item_html.strip():
                                items_html.append(f'    <li>{item_html}</li>')
                        if items_html:
                            body_html.append(f'  <{tag}>')
                            body_html.extend(items_html)
                            body_html.append(f'  </{tag}>')
                
                elif section["type"] == "note":
                    # Custom MadCap note style. html already contains the bold
                    # "Note:" label plus any inline formatting from the content.
                    note_html = section.get("html") or "<b>Note:</b>"
                    body_html.append(f'  <p class="{NOTE_CLASS}">{note_html}</p>')

                elif section["type"] == "img_placeholder":
                    # Marks the spot an extracted image should be inserted.
                    # The real <img> tag isn't generated automatically because
                    # correct sizing/alignment is usually a manual step in
                    # Flare; this placeholder makes the location unmissable.
                    body_html.append("  " + self._image_placeholder_html(section.get("filename", "")))
                
                else:
                    # Regular text elements (p, h1, h2, h3, h4).
                    # Prefer pre-built inline HTML (preserves bold); fall back to
                    # escaping plain text for sections that predate it.
                    tag = section.get("type", "p")
                    content = section.get("html")
                    if content is None:
                        content = self._escape_html(str(section.get("text", "")) if section.get("text") else "")
                    if content and content.strip():
                        if tag in ("h1", "h2", "h3", "h4", "h5"):
                            # Add a MadCap Flare bookmark named after the
                            # heading text (spaces -> underscores) so the
                            # heading is directly linkable within the topic.
                            bookmark = self._bookmark_name(section.get("text", ""))
                            body_html.append(
                                f'  <{tag}><a name="{bookmark}"></a>{content}</{tag}>'
                            )
                        else:
                            body_html.append(f'  <{tag}>{content}</{tag}>')
            
            except Exception as e:
                print(f"  ⚠️  Error processing section: {e}")
                continue
        
        html = f"""<?xml version="1.0" encoding="utf-8"?>
<html xmlns:MadCap="http://www.madcapsoftware.com/Schemas/MadCap.xsd" MadCap:lastBlockDepth="2" MadCap:lastHeight="635" MadCap:lastWidth="1173">
 <head>
  <title>{self._escape_html(title)}</title>
 </head>
 <body>
  <h1>{self._escape_html(title)}</h1>
{"".join(body_html)}
 </body>
</html>"""
        return html
    
    def _escape_html(self, text: str) -> str:
        """Escape HTML special characters."""
        if not text:
            return ""
        return (str(text).replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;")
                        .replace('"', "&quot;"))

    def _escape_code(self, text: str) -> str:
        """Escape only &, <, > for code blocks. Quotes are left intact so JSON/
        XML inside <pre><code> stays readable."""
        if not text:
            return ""
        return (str(text).replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;"))

def main():
    if len(sys.argv) < 3:
        print("Usage:")
        print("  python convert_doc.py input.pdf output.htm")
        print("  python convert_doc.py input.docx output.htm")
        print("")
        print("Example:")
        print("  python convert_doc.py myfile.pdf myfile.htm")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    
    # Check if input file exists
    if not Path(input_file).exists():
        print(f"❌ Error: File not found: {input_file}", file=sys.stderr)
        sys.exit(1)
    
    # Get output directory
    output_path = Path(output_file)
    output_dir = output_path.parent
    
    # Create output directory if needed
    output_dir.mkdir(parents=True, exist_ok=True)
    
    parser = DocParser(output_dir=output_dir, topic_name=output_path.stem)
    
    # Parse input based on extension
    try:
        if input_file.lower().endswith(".pdf"):
            data = parser.parse_pdf(input_file)
        elif input_file.lower().endswith(".docx") or input_file.lower().endswith(".doc"):
            data = parser.parse_docx(input_file)
        else:
            print("❌ Error: Unsupported format. Use .pdf or .docx", file=sys.stderr)
            sys.exit(1)
        
        sections = data["sections"]
        title = data["title"]
        
        print(f"✓ Found {len(sections)} sections/paragraphs/tables/lists")
        print(f"✓ Extracted {parser.image_count} images")
        
        # Generate Flare HTML
        html = parser.generate_flare_html(sections, title)
        
        # Write output
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(html)
        
        print(f"✅ Success! Generated: {output_file}")
        print(f"📂 Location: {output_path.absolute()}")
        print(f"📊 File size: {output_path.stat().st_size / 1024:.2f} KB")
        
        if parser.image_count > 0:
            print(f"🖼️  Images saved to: {parser.images_dir.absolute()}")
    
    except Exception as e:
        print(f"❌ Fatal error: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()

