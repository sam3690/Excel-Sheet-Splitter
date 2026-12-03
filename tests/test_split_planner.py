import pytest

from excel_sheet_splitter.core.splitting import (
    SplitPlanner,
    SplitPlanningError,
    SplitStrategy,
)


def _names(count):
    return [f"Sheet {index:02d}" for index in range(1, count + 1)]


def test_sequential_distribution_groups_by_fixed_sheet_count():
    plan = SplitPlanner().plan(
        _names(10), strategy=SplitStrategy.SEQUENTIAL, sheets_per_file=4
    )

    assert plan.strategy is SplitStrategy.SEQUENTIAL
    assert plan.total_worksheets == 10
    assert [len(item.worksheet_names) for item in plan.output_workbooks] == [4, 4, 2]
    assert [item.index for item in plan.output_workbooks] == [1, 2, 3]
    assert plan.output_workbooks[0].worksheet_names == (
        "Sheet 01", "Sheet 02", "Sheet 03", "Sheet 04"
    )
    assert plan.output_workbooks[-1].worksheet_names == ("Sheet 09", "Sheet 10")


def test_balanced_distribution_spreads_remainder_across_earlier_files():
    plan = SplitPlanner().plan(_names(50), strategy="balanced", number_of_files=4)

    assert plan.strategy is SplitStrategy.BALANCED
    assert [len(item.worksheet_names) for item in plan.output_workbooks] == [
        13, 13, 12, 12
    ]
    flattened = tuple(
        name
        for output in plan.output_workbooks
        for name in output.worksheet_names
    )
    assert flattened == tuple(_names(50))


def test_balanced_distribution_can_create_equal_halves():
    plan = SplitPlanner().plan(
        _names(50), strategy=SplitStrategy.BALANCED, number_of_files=2
    )
    assert [len(item.worksheet_names) for item in plan.output_workbooks] == [25, 25]


def test_balanced_distribution_handles_non_even_division():
    plan = SplitPlanner().plan(
        _names(7), strategy=SplitStrategy.BALANCED, number_of_files=3
    )
    assert [len(item.worksheet_names) for item in plan.output_workbooks] == [3, 2, 2]


@pytest.mark.parametrize(
    ("kwargs", "message"),
    [
        ({"strategy": "sequential"}, "sheets_per_file"),
        ({"strategy": "sequential", "sheets_per_file": 2, "number_of_files": 2}, "number_of_files"),
        ({"strategy": "balanced"}, "number_of_files"),
        ({"strategy": "balanced", "number_of_files": 2, "sheets_per_file": 2}, "sheets_per_file"),
        ({"strategy": "balanced", "number_of_files": 0}, "positive integer"),
        ({"strategy": "sequential", "sheets_per_file": True}, "positive integer"),
        ({"strategy": "balanced", "number_of_files": 4}, "cannot exceed"),
        ({"strategy": "unknown", "sheets_per_file": 2}, "strategy"),
    ],
)
def test_rejects_invalid_split_configuration(kwargs, message):
    with pytest.raises(SplitPlanningError, match=message):
        SplitPlanner().plan(_names(3), **kwargs)


@pytest.mark.parametrize(
    "names",
    [
        [],
        ["Sheet 1", ""],
        ["Sheet 1", "sheet 1"],
        "Sheet 1",
    ],
)
def test_rejects_invalid_worksheet_selection(names):
    with pytest.raises(SplitPlanningError):
        SplitPlanner().plan(names, strategy="sequential", sheets_per_file=2)


def test_planner_does_not_reorder_selected_worksheets():
    selected = ["PBW 3", "Child 1", "PBW 1", "Child 2"]
    plan = SplitPlanner().plan(selected, strategy="sequential", sheets_per_file=2)
    assert [group.worksheet_names for group in plan.output_workbooks] == [
        ("PBW 3", "Child 1"),
        ("PBW 1", "Child 2"),
    ]
