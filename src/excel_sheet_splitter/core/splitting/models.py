"""Immutable models for worksheet split plans."""

from dataclasses import dataclass
from enum import Enum


class SplitStrategy(str, Enum):
    """How selected worksheets are assigned to output workbooks."""

    SEQUENTIAL = "sequential"
    BALANCED = "balanced"


@dataclass(frozen=True, slots=True)
class OutputWorkbookPlan:
    """Worksheets assigned to one output workbook."""

    index: int
    worksheet_names: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class SplitPlan:
    """A complete, ordered plan for splitting selected worksheets."""

    strategy: SplitStrategy
    total_worksheets: int
    output_workbooks: tuple[OutputWorkbookPlan, ...]

    @property
    def total_output_workbooks(self) -> int:
        return len(self.output_workbooks)
