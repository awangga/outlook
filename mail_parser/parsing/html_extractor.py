"""
HTML extraction utilities: parse templates and produce clean text.
Optimized for email templates with support for lists, hidden elements, and tracking pixels.

This module is adapted from mail_check project for use in outlook_parser.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import List, Optional

try:
    from bs4 import BeautifulSoup, Comment, NavigableString, Tag
except ImportError:
    raise ImportError("beautifulsoup4 is required. Install with: pip install beautifulsoup4 lxml")


SKIP_TAGS = {"script", "style", "noscript", "template", "head", "title", "meta"}
BLOCK_TAGS = {
    "address", "article", "aside", "blockquote", "div", "dl", "fieldset",
    "figcaption", "figure", "footer", "form", "h1", "h2", "h3", "h4",
    "h5", "h6", "header", "hr", "main", "nav", "ol", "p", "pre",
    "section", "table", "ul", "li", "tbody", "thead", "tfoot", "tr", "td", "th"
}

# Placeholder patterns for email templates
PLACEHOLDER_PATTERNS = (
    re.compile(r"\{\{[^{}]+\}\}"),
    re.compile(r"%[A-Z0-9_]+%"),
    re.compile(r"\[\[[^\[\]]+\]\]"),
)


@dataclass
class ExtractionConfig:
    """Configuration for the HTML extractor.

    Attributes:
        collapse_whitespace: Whether to collapse whitespace.
        remove_hidden_elements: Whether to remove hidden elements.
        remove_tracking_pixels: Whether to remove tracking pixels.
        preserve_list_structure: Whether to preserve list structure.
    """
    collapse_whitespace: bool = True
    remove_hidden_elements: bool = True
    remove_tracking_pixels: bool = True
    preserve_list_structure: bool = True


class HTMLExtractor:
    """Extracts visible text blocks from HTML templates with email-specific optimizations."""

    def __init__(self, config: Optional[ExtractionConfig] = None):
        """Initializes the HTML extractor.

        Args:
            config: The configuration for the extractor.
        """
        self.config = config or ExtractionConfig()

    def _is_hidden_element(self, element: Tag) -> bool:
        """Check if element is hidden via CSS or attributes (email analytics, etc).

        Args:
            element: The BeautifulSoup element to check.

        Returns:
            True if the element is hidden, False otherwise.
        """
        if not isinstance(element, Tag):
            return False

        # BeautifulSoup tags that were already decomposed may leave ``attrs`` as None.
        # Skip such nodes to avoid attribute errors when running ``get`` below.
        if getattr(element, "attrs", None) is None:
            return False

        # Check inline styles
        style = (element.get("style") or "").lower()
        if "display:none" in style.replace(" ", "") or "visibility:hidden" in style.replace(" ", ""):
            return True
        
        # Check aria-hidden
        if element.get("aria-hidden") == "true":
            return True
        
        # Check for hidden classes (e.g., translator-hidden from Yandex Translate)
        class_attr = element.get("class", [])
        if isinstance(class_attr, list):
            class_names = " ".join(class_attr).lower()
            if "hidden" in class_names or "translator-hidden" in class_names:
                return True
        elif isinstance(class_attr, str):
            if "hidden" in class_attr.lower() or "translator-hidden" in class_attr.lower():
                return True
        
        return False

    def _is_tracking_pixel(self, element: Tag) -> bool:
        """Detect 1x1 tracking pixels common in email templates.

        Args:
            element: The BeautifulSoup element to check.

        Returns:
            True if the element is a tracking pixel, False otherwise.
        """
        if not isinstance(element, Tag) or element.name != "img":
            return False
        
        width = (element.get("width") or "").strip()
        height = (element.get("height") or "").strip()
        alt = (element.get("alt") or "").lower()
        
        # Check for 1x1 or 0x0 dimensions
        if (width in ("1", "0") and height in ("1", "0")) or "pixel" in alt:
            return True
        
        return False

    def _clean_soup(self, soup: BeautifulSoup) -> None:
        """Remove unwanted elements: scripts, styles, comments, hidden elements, tracking pixels.

        Args:
            soup: The BeautifulSoup object to clean.
        """
        # Remove script, style, and other skip tags
        for tag_name in SKIP_TAGS:
            for tag in soup.find_all(tag_name):
                tag.decompose()
        
        # Remove HTML comments
        for comment in soup.find_all(string=lambda text: isinstance(text, Comment)):
            comment.extract()
        
        if self.config.remove_tracking_pixels:
            # Remove tracking pixels
            for img in soup.find_all("img"):
                if self._is_tracking_pixel(img):
                    img.decompose()
        
        if self.config.remove_hidden_elements:
            # Remove hidden elements
            for element in soup.find_all(True):  # True finds all tags
                if self._is_hidden_element(element):
                    element.decompose()

    def _extract_list_items(self, list_tag: Tag, list_type: str) -> List[str]:
        """Extract list items with appropriate markers (bullets or numbers).

        Args:
            list_tag: The BeautifulSoup `ul` or `ol` tag.
            list_type: The type of list ('ul' or 'ol').

        Returns:
            A list of text strings with markers.
        """
        items: List[str] = []
        counter = 1

        for li in list_tag.find_all("li", recursive=False):
            text = self._get_text_from_element(li)
            if not text:
                continue

            if list_type == "ol":
                marker = f"{counter}. "
                counter += 1
            else:
                marker = "• "

            items.append(f"{marker}{text}")

        return items

    def _get_text_from_element(self, element: Tag) -> str:
        """Extract all text from an element, handling nested tags and preserving spaces.

        Args:
            element: The BeautifulSoup element to extract text from.

        Returns:
            The extracted text with proper spacing between inline elements.
        """
        # Use get_text with separator to ensure spaces between tags
        return element.get_text(separator=' ', strip=False)

    def _is_junk_text(self, text: str) -> bool:
        """Check if text is junk/decorative content.
        
        Args:
            text: Text to check
            
        Returns:
            True if text is junk, False otherwise
        """
        stripped = text.strip()
        
        # Empty or whitespace-only
        if not stripped:
            return True
        
        # Single punctuation or special characters
        if len(stripped) <= 2 and all(c in '.,:;!?-–—…\u00A0\u2022\u2023' for c in stripped):
            return True
        
        # Only contains non-breaking spaces and dots
        if all(c in '.\u00A0 \t' for c in stripped):
            return True
        
        # Very short text with no letters (likely decorative)
        if len(stripped) < 3 and not any(c.isalpha() for c in stripped):
            return True
        
        return False

    def _normalize_text(self, text: str) -> str:
        """Normalize whitespace and fix common issues.

        Args:
            text: The text to normalize.

        Returns:
            The normalized text.
        """
        if not self.config.collapse_whitespace:
            return text.strip()
        
        # Collapse multiple spaces/tabs to single space
        text = re.sub(r"[ \t]+", " ", text)
        
        # Fix hyphenation: remove "word-\nword" → "wordword"
        text = re.sub(r"(\w+)-\s*\n\s*(\w+)", r"\1\2", text)
        
        # Clean up line breaks around text
        text = re.sub(r"[ \t]*\n[ \t]*", "\n", text)
        
        # Limit consecutive newlines to max 2
        text = re.sub(r"\n{3,}", "\n\n", text)
        
        return text.strip()

    def extract(self, html_source: str) -> str:
        """Extract visible text from HTML source with email-specific optimizations.

        Features:
        - Removes script, style, comments
        - Filters hidden elements (display:none, visibility:hidden)
        - Removes tracking pixels (1x1 images)
        - Preserves list structure with markers (• for ul, numbers for ol)
        - Normalizes whitespace and hyphenation

        Args:
            html_source: Raw HTML string

        Returns:
            str: Clean extracted text
        """
        soup = BeautifulSoup(html_source, "lxml")
        
        # Clean unwanted elements
        self._clean_soup(soup)
        
        # Collect text blocks
        text_blocks: List[str] = []
        container = soup.body if soup.body else soup
        
        if not isinstance(container, Tag):
            return ""
        
        # Process tables
        for table in container.find_all("table"):
            for cell in table.find_all(["td", "th"], recursive=True):
                cell_text = self._get_text_from_element(cell).strip()
                if cell_text and not self._is_junk_text(cell_text):
                    text_blocks.append(cell_text)
        
        # Process lists
        if self.config.preserve_list_structure:
            for list_tag in container.find_all(["ul", "ol"]):
                list_type = list_tag.name
                items = self._extract_list_items(list_tag, list_type)
                if items:
                    text_blocks.extend(items)
        
        # Process other block elements
        for element in container.find_all(True):
            tag_name = (element.name or "").lower()
            
            if tag_name in SKIP_TAGS:
                continue
            
            # Skip if already processed (in table or list)
            if element.find_parent(["table", "ul", "ol"]):
                continue
            
            if tag_name in BLOCK_TAGS:
                text = self._get_text_from_element(element).strip()
                if text and not self._is_junk_text(text):
                    text_blocks.append(text)
        
        # Join and normalize
        result = "\n\n".join(text_blocks)
        return self._normalize_text(result)


def extract_text_from_html(html_content: str, **kwargs) -> str:
    """Convenience function to extract text from HTML.
    
    Args:
        html_content: HTML string to extract text from
        **kwargs: Additional arguments passed to HTMLExtractor config
        
    Returns:
        Extracted plain text
    """
    config = ExtractionConfig(**kwargs)
    extractor = HTMLExtractor(config=config)
    return extractor.extract(html_content)

