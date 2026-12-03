"""Pure worksheet grouping logic; does not read or write Excel files."""

from collections.abc import Sequence

from .models import OutputWorkbookPlan, SplitPlan, SplitStrategy


class SplitPlanningError(ValueError):
    """Raised when a requested worksheet split cannot be planned."""


class SplitPlanner:
    """Create deterministic output groups from selected worksheet names."""

    def plan(
        self,
        worksheet_names: Sequence[str],
        *,
        strategy: SplitStrategy | str,
        sheets_per_file: int | None = None,
        number_of_files: int | None = None,
    ) -> SplitPlan:
        """Plan worksheet groups using one of the supported distribution modes.

        Sequential mode requires sheets_per_file and fills each output workbook
        in the original worksheet order.

        Balanced mode requires number_of_files and distributes worksheets
        as evenly as possible. Earlier output workbooks receive any remainder.
        """
        names = self._validate_worksheet_names(worksheet_names)
        try:
            selected_strategy = SplitStrategy(strategy)
        except (TypeError, ValueError) as exc:
            raise SplitPlanningError(
                "strategy must be 'sequential' or 'balanced'."
            ) from exc

        if selected_strategy is SplitStrategy.SEQUENTIAL:
            if number_of_files is not None:
                raise SplitPlanningError(
                    "number_of_files is only valid for balanced distribution."
                )
            size = self._positive_integer(sheets_per_file, "sheets_per_file")
            groups = tuple(
                tuple(names[start : start + size])
                for start in range(0, len(names), size)
            )
        else:
            if sheets_per_file is not None:
                raise SplitPlanningError(
                    "sheets_per_file is only valid for sequential distribution."
                )
            count = self._positive_integer(number_of_files, "number_of_files")
            if count > len(names):
                raise SplitPlanningError(
                    "number_of_files cannot exceed the number of selected worksheets."
                )
            base_size, remainder = divmod(len(names), count)
            groups_list: list[tuple[str, ...]] = []
            offset = 0
            for index in range(count):
                group_size = base_size + (1 if index < remainder else 0)
                groups_list.append(tuple(names[offset : offset + group_size]))
                offset += group_size
            groups = tuple(groups_list)

        outputs = tuple(
            OutputWorkbookPlan(index=index + 1, worksheet_names=group)
            for index, group in enumerate(groups)
        )
        return SplitPlan(
            strategy=selected_strategy,
            total_worksheets=len(names),
            output_workbooks=outputs,
        )

    @staticmethod
    def _validate_worksheet_names(worksheet_names: Sequence[str]) -> tuple[str, ...]:
        if isinstance(worksheet_names, (str, bytes)):
            raise SplitPlanningError("worksheet_names must be a sequence of names.")
        try:
            names = tuple(worksheet_names)
        except TypeError as exc:
            raise SplitPlanningError(
                "worksheet_names must be a sequence of names."
            ) from exc
        if not names:
            raise SplitPlanningError("Select at least one worksheet to split.")
        if any(not isinstance(name, str) or not name.strip() for name in names):
            raise SplitPlanningError("Worksheet names must be non-empty strings.")
        normalized = [name.casefold() for name in names]
        if len(normalized) != len(set(normalized)):
            raise SplitPlanningError("Worksheet names must be unique.")
        return names

    @staticmethod
    def _positive_integer(value: int | None, field: str) -> int:
        if isinstance(value, bool) or not isinstance(value, int) or value < 1:
            raise SplitPlanningError(f"{field} must be a positive integer.")
        return value
