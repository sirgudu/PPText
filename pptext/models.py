"""Data models for PPText intermediate representation."""

from dataclasses import dataclass, field
from typing import List, Optional, Union
from enum import Enum


class SlideLayout(Enum):
    """Supported slide layout types."""
    TITLE = "title"
    SECTION = "section"
    CONTENT = "content"
    BLANK = "blank"


@dataclass
class Run:
    """A text run with inline formatting."""
    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False


@dataclass
class Paragraph:
    """A text paragraph — plain text or bullet point."""
    runs: List[Run] = field(default_factory=list)
    level: int = 0
    is_bullet: bool = False


@dataclass
class ImageItem:
    """An image reference."""
    path: str
    caption: str = ""


@dataclass
class TableItem:
    """A table with headers and data rows."""
    headers: List[str] = field(default_factory=list)
    rows: List[List[str]] = field(default_factory=list)


@dataclass
class CodeItem:
    """A fenced code block."""
    code: str = ""
    language: str = ""


# Union of all content types that can appear inside a slide
ContentItem = Union[Paragraph, ImageItem, TableItem, CodeItem]


@dataclass
class Slide:
    """A single slide."""
    layout: SlideLayout = SlideLayout.CONTENT
    title: Optional[str] = None
    subtitle: Optional[str] = None
    content: List[ContentItem] = field(default_factory=list)
    notes: str = ""


@dataclass
class Document:
    """A complete PPText document (front-matter + slides)."""
    metadata: dict = field(default_factory=dict)
    slides: List[Slide] = field(default_factory=list)
