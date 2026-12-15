"""Dynamic category & subcategory loader reading directly from the authoritative Markdown file."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple


@dataclass
class SubcategoryDef:
    name: str
    description: str


@dataclass
class CategoryDef:
    name: str
    description: str = ""
    provisional: bool = False
    subcategories: List[SubcategoryDef] = field(default_factory=list)

    @property
    def subcategory_names(self) -> List[str]:
        return [s.name for s in self.subcategories]


class CategoryCatalog:
    """Loaded from `Money and Accounting - Categories and Subcategories.md`."""

    def __init__(self, categories: List[CategoryDef], source_path: Path):
        self.categories = categories
        self.source_path = source_path
        self._by_lower: Dict[str, CategoryDef] = {c.name.lower(): c for c in categories}

    @classmethod
    def load(cls, md_path: Path) -> "CategoryCatalog":
        if not md_path.exists():
            raise FileNotFoundError(f"Category definitions file not found: {md_path}")
        text = md_path.read_text(encoding="utf-8")
        lines = text.splitlines()

        in_defs = False
        categories: List[CategoryDef] = []
        current: Optional[CategoryDef] = None

        sub_re = re.compile(r"^\s*-\s+\*\*(.+?)\*\*\s*:\s*(.*)$")

        for raw_line in lines:
            line = raw_line.strip()
            if line.startswith("## "):
                heading = line[3:].strip()
                in_defs = heading.lower().startswith("classification definitions")
                continue
            if not in_defs:
                continue

            if line.startswith("### "):
                cat_name = line[4:].strip()
                current = CategoryDef(name=cat_name)
                categories.append(current)
                continue

            if current is None or not line:
                continue

            if line.startswith(">") and "provisional" in line.lower():
                current.provisional = True
                continue

            m = sub_re.match(raw_line)
            if m:
                current.subcategories.append(
                    SubcategoryDef(name=m.group(1).strip(), description=m.group(2).strip())
                )
            elif not current.subcategories and not line.startswith(">"):
                current.description = (
                    f"{current.description} {line}".strip() if current.description else line
                )

        if not categories:
            raise ValueError(f"No categories parsed from {md_path}")
        return cls(categories=categories, source_path=md_path)

    def list_categories(self) -> List[CategoryDef]:
        return list(self.categories)

    def get_category(self, name: str) -> Optional[CategoryDef]:
        return self._by_lower.get(name.strip().lower())

    def validate(self, category: str, subcategory: str) -> Tuple[bool, str]:
        cat = self.get_category(category)
        if cat is None:
            return False, f"Unknown category '{category}' (not in {self.source_path.name})."
        sub_lower = subcategory.strip().lower()
        for sub in cat.subcategories:
            if sub.name.lower() == sub_lower:
                return True, ""
        valid = ", ".join(cat.subcategory_names)
        return (
            False,
            f"Unknown subcategory '{subcategory}' under '{cat.name}'. Valid options: {valid}",
        )

    def canonicalize(self, category: str, subcategory: str) -> Tuple[str, str]:
        cat = self.get_category(category)
        if cat is None:
            raise ValueError(f"Unknown category: {category}")
        sub_lower = subcategory.strip().lower()
        for sub in cat.subcategories:
            if sub.name.lower() == sub_lower:
                return cat.name, sub.name
        raise ValueError(f"Unknown subcategory '{subcategory}' for category '{cat.name}'")
