"""Pydantic models for everything the AI returns.

Each model is strict about what the deck builder needs and forgiving about small-model slips:
a string where a list is expected becomes a one-item list, an unknown slide type becomes "bullets",
and a table or chart with broken data is turned back into a bullet slide instead of failing.
"""
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

SLIDE_TYPES = ("bullets", "section", "two_column", "table", "chart", "quote")
CHART_KINDS = ("column", "bar", "line", "pie", "stacked_column", "stacked_bar", "stacked_column_100",
               "stacked_bar_100", "area", "doughnut")
TYPE_ALIASES = {"comparison": "two_column", "two-column": "two_column", "columns": "two_column",
                "divider": "section", "section_divider": "section", "header": "section",
                "stats": "chart", "statistics": "chart", "graph": "chart", "list": "bullets",
                "content": "bullets", "text": "bullets", "agenda": "bullets", "summary": "bullets"}


def _as_list(v):
    if v is None:
        return []
    if isinstance(v, str):
        return [x.strip(" -•\t") for x in v.splitlines() if x.strip(" -•\t")] or ([v] if v.strip() else [])
    return [str(x).strip() for x in v if str(x).strip()]


class _Base(BaseModel):
    model_config = ConfigDict(extra="ignore")


def _levels(levels, n):
    """One indent level (0-4) per bullet: missing ones are 0, extra ones are dropped."""
    out = []
    for v in list(levels or [])[:n]:
        try:
            out.append(max(0, min(4, int(v))))
        except (TypeError, ValueError):
            out.append(0)
    return out + [0] * (n - len(out))


class Column(_Base):
    heading: str = ""
    bullets: list[str] = Field(default_factory=list)
    levels: list[int] = Field(default_factory=list)   # indent level per bullet (sub-points)

    @model_validator(mode="after")
    def _lv(self):
        self.levels = _levels(self.levels, len(self.bullets))
        return self

    @field_validator("bullets", mode="before")
    @classmethod
    def _bullets(cls, v):
        return _as_list(v)

    @field_validator("heading", mode="before")
    @classmethod
    def _heading(cls, v):
        return "" if v is None else str(v).strip()


class Table(_Base):
    columns: list[str]
    rows: list[list[str]]
    header: bool = True    # False: the first line is an ordinary row (a converted table without a header row)
    merges: list[list[int]] = Field(default_factory=list)  # merged cells: [row, col, rows, cols], row 0 = first line

    @field_validator("rows", mode="before")
    @classmethod
    def _cells_to_text(cls, v):
        return [[("" if c is None else str(c)) for c in (r if isinstance(r, list) else [r])] for r in (v or [])]

    @model_validator(mode="after")
    def _square(self):
        n = len(self.columns)
        if n < 2 or not self.rows:
            raise ValueError("a table needs at least 2 columns and 1 row")
        self.rows = [(r + [""] * n)[:n] for r in self.rows][:12]  # same width as the header; at most 12 rows
        ok = []
        for m in self.merges:  # keep merges that fit inside the table
            try:
                r, c, rs, cs = (int(x) for x in m[:4])
            except (TypeError, ValueError):
                continue
            if r >= 0 and c >= 0 and rs >= 1 and cs >= 1 and (rs > 1 or cs > 1) \
                    and r + rs <= len(self.rows) + 1 and c + cs <= n:
                ok.append([r, c, rs, cs])
        self.merges = ok
        return self


class Series(_Base):
    name: str = ""
    values: list[float]


class Chart(_Base):
    kind: Literal[CHART_KINDS] = "column"
    categories: list[str]
    series: list[Series]
    unit: str = ""
    title: str = ""            # chart title (kept from a converted deck)
    category_label: str = ""   # category axis title

    @field_validator("kind", mode="before")
    @classmethod
    def _kind(cls, v):
        v = str(v or "column").lower()
        v = {"columns": "column", "barchart": "bar", "linechart": "line", "donut": "doughnut"}.get(v, v)
        return v if v in CHART_KINDS else "column"

    @field_validator("title", "category_label", "unit", mode="before")
    @classmethod
    def _ctext(cls, v):
        return "" if v is None else str(v).strip()

    @field_validator("categories", mode="before")
    @classmethod
    def _cats(cls, v):
        return [str(x) for x in (v or [])]

    @model_validator(mode="after")
    def _consistent(self):
        n = len(self.categories)
        if n < 2 or not self.series or any(len(s.values) != n for s in self.series):
            raise ValueError("every series needs one value per category (2 or more categories)")
        if self.kind in ("pie", "doughnut"):
            self.series = self.series[:1]
        return self


class Slide(_Base):
    type: str = "bullets"
    section: str = ""
    title: str = ""
    bullets: list[str] = Field(default_factory=list)
    takeaway: str = ""
    timestamp: Optional[float] = None
    notes: str = ""
    left: Optional[Column] = None
    right: Optional[Column] = None
    table: Optional[Table] = None
    chart: Optional[Chart] = None
    quote: str = ""
    author: str = ""
    levels: list[int] = Field(default_factory=list)   # indent level per bullet (0 = main point)
    numbered: bool = False                             # numbered list instead of bullets
    number_start: int = 1                              # first number (a list continued from the slide before)
    source: Optional[int] = None                       # converted deck: number of the original slide
    hidden: bool = False                               # converted deck: the original slide was hidden
    mono: list[int] = Field(default_factory=list)      # per bullet: 0 = normal, n = code line with n-1 leading spaces
    alt: str = ""                                      # alt text of the slide's picture (accessibility)
    layout: str = ""                                   # template layout chosen by the user ("" = automatic)

    @field_validator("type", mode="before")
    @classmethod
    def _type(cls, v):
        v = str(v or "bullets").strip().lower().replace(" ", "_")
        v = TYPE_ALIASES.get(v, v)
        return v if v in SLIDE_TYPES else "bullets"

    @field_validator("bullets", mode="before")
    @classmethod
    def _bullets(cls, v):
        return _as_list(v)

    @field_validator("section", "title", "takeaway", "notes", "quote", "author", mode="before")
    @classmethod
    def _text(cls, v):
        return "" if v is None else str(v).strip()

    @field_validator("timestamp", mode="before")
    @classmethod
    def _ts(cls, v):
        try:
            return None if v in (None, "", "null") else float(v)
        except (TypeError, ValueError):
            return None

    @field_validator("left", "right", "table", "chart", mode="wrap")
    @classmethod
    def _drop_broken(cls, v, handler):
        try:
            return handler(v)
        except Exception:  # broken part: drop it; _fallback turns the slide into bullets
            return None

    @model_validator(mode="after")
    def _fallback(self):
        """A special slide without the data it needs becomes a plain bullet slide."""
        if self.type == "two_column" and not (self.left and self.right):
            self.type = "bullets"
        elif self.type == "table" and not self.table:
            self.type = "bullets"
        elif self.type == "chart" and not self.chart:
            self.type = "bullets"
        elif self.type == "quote" and not self.quote:
            self.quote, self.type = (self.bullets[0], "quote") if self.bullets else ("", "bullets")
        if self.type == "bullets" and not self.bullets:
            for col in (self.left, self.right):
                if col:
                    self.bullets += [f"{col.heading}: {b}" if col.heading else b for b in col.bullets]
        self.levels = _levels(self.levels, len(self.bullets))
        mono = []
        for v in list(self.mono or [])[:len(self.bullets)]:
            try:
                mono.append(max(0, min(80, int(v))))
            except (TypeError, ValueError):
                mono.append(0)
        self.mono = mono + [0] * (len(self.bullets) - len(mono)) if any(mono) else []
        return self


class Outline(_Base):
    title: str = "Presentation"
    subtitle: str = ""
    slides: list[Slide] = Field(min_length=1)
    resources: list[str] = Field(default_factory=list)

    @field_validator("resources", mode="before")
    @classmethod
    def _res(cls, v):
        return _as_list(v)

    @field_validator("title", "subtitle", mode="before")
    @classmethod
    def _text(cls, v):
        return "" if v is None else str(v).strip()


class Match(_Base):
    picture: int
    slide: int


class Matches(_Base):
    matches: list[Match] = Field(default_factory=list)


class RepairedSlide(Slide):
    index: int


class Repair(_Base):
    slides: list[RepairedSlide]


def clean_outline(o):
    """Validate an outline dict (from the AI, a file or the editor) and return a clean dict."""
    return Outline.model_validate(o).model_dump()


def clean_slide(s):
    return Slide.model_validate(s).model_dump()
