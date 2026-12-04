from dataclasses import dataclass, field


@dataclass
class SheetItem:
    file_path: str
    file_name: str
    original_sheet: str
    target_sheet: str
    selected: bool = True


@dataclass
class MergeTask:
    source_path: str
    source_sheet: str
    target_sheet: str


@dataclass
class MergeResult:
    output_path: str
    copied_count: int = 0
    copied_sheets: list[str] = field(default_factory=list)
    skipped_sheets: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
