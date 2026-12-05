"""Sketch entities: relations, convert, offset, trim, delete, radius/angle dims.

These are the edits a person's sketch needs once the shared dimension is broken:
put a relation back, convert a body edge so it follows the part, offset a wall,
trim an overhanging line, delete a segment, or dimension an arc or an angle.
Marked `solidworks` -- they need a running SolidWorks (auto-skipped otherwise).
"""

import math

import pytest

from solidworks_mcp import binding
from solidworks_mcp.errors import SolidWorksError
from solidworks_mcp.session import SolidWorksSession
from solidworks_mcp.units import mm_to_m


def loose_sketch(part, draw):
    """Open a sketch on the Front plane, let `draw` fill it, close it; return its name."""
    part._first_ref_plane().Select2(False, 0)
    sketcher = binding.wrap(part._model.SketchManager, part._mod.ISketchManager)
    sketcher.InsertSketch(True)
    try:
        draw(sketcher)
    finally:
        part._model.ClearSelection2(True)
        sketcher.InsertSketch(True)
    return part.list_features()["features"][-1]["name"]


def crossing_lines(sketcher):
    sketcher.CreateLine(mm_to_m(-50), 0, 0, mm_to_m(50), 0, 0)
    sketcher.CreateLine(0, mm_to_m(-50), 0, 0, mm_to_m(50), 0)


@pytest.mark.solidworks
def test_a_relation_makes_a_slanted_line_horizontal(scratch):
    name = loose_sketch(scratch, lambda sk: sk.CreateLine(
        0, 0, 0, mm_to_m(50), mm_to_m(10), 0))
    before = scratch.read_sketch(name)["segments"][0]
    assert before["start_mm"][1] != pytest.approx(before["end_mm"][1])

    result = scratch.add_sketch_relation(name, "horizontal", [0])

    after = scratch.read_sketch(name)["segments"][0]
    assert result["relation"] == "horizontal"
    assert after["start_mm"][1] == pytest.approx(after["end_mm"][1])


@pytest.mark.solidworks
def test_a_symmetric_relation_can_be_added_between_two_sides(scratch):
    def draw(sketcher):
        sketcher.CreateLine(mm_to_m(-30), mm_to_m(-40), 0, mm_to_m(-10), mm_to_m(-40), 0)
        sketcher.CreateLine(mm_to_m(30), mm_to_m(-40), 0, mm_to_m(10), mm_to_m(-40), 0)
        sketcher.CreateLine(0, mm_to_m(-60), 0, 0, mm_to_m(20), 0)

    name = loose_sketch(scratch, draw)
    result = scratch.add_sketch_relation(name, "symmetric", [0, 1, 2])

    assert result["relation"] == "symmetric"
    relations = scratch.list_sketch_relations(name)["relations"]
    assert any(relation["type"] == "symmetric" and len(relation["entities"]) == 3
               for relation in relations)


@pytest.mark.solidworks
def test_offset_adds_a_segment_at_the_distance(scratch):
    name = loose_sketch(scratch, lambda sk: sk.CreateLine(
        mm_to_m(-50), 0, 0, mm_to_m(50), 0, 0))

    result = scratch.offset_sketch_entities(name, [0], 5.0)

    assert result["segments_added"] == 1
    heights = {round(abs(segment["end_mm"][1]), 3)
               for segment in scratch.read_sketch(name)["segments"] if segment["type"] == "line"}
    assert heights == {0.0, 5.0}


@pytest.mark.solidworks
def test_convert_projects_model_edges_into_the_sketch(scratch):
    scratch.add_box(80, 60, 10)
    name = loose_sketch(scratch, lambda sk: sk.CreateLine(0, 0, 0, mm_to_m(10), 0, 0))

    result = scratch.convert_sketch_entities(name, edges="+z:outline")

    assert result["edges_selected"] == 4
    assert result["segments_added"] == 4
    relations = scratch.list_sketch_relations(name)["relations"]
    assert sum(1 for relation in relations if relation["type"] == "on-edge") == 4


@pytest.mark.solidworks
def test_trim_removes_the_piece_the_point_lies_on(scratch):
    name = loose_sketch(scratch, crossing_lines)
    result = scratch.trim_sketch_entities(name, 0, [25.0, 0.0, 0.0])

    assert result["segments_before"] == 2
    flat = [segment for segment in result["segments"]
            if segment["type"] == "line"
            and abs(segment["start_mm"][1]) < 1e-6 and abs(segment["end_mm"][1]) < 1e-6]
    assert flat and max(max(segment["start_mm"][0], segment["end_mm"][0]) for segment in flat) == \
        pytest.approx(0.0)


@pytest.mark.solidworks
def test_delete_removes_a_segment(scratch):
    name = loose_sketch(scratch, crossing_lines)
    result = scratch.delete_sketch_entities(name, [0])
    assert result["removed"] == 1 and result["segments"] == 1


@pytest.mark.solidworks
def test_a_diameter_dimension_drives_a_circle(scratch):
    name = loose_sketch(scratch, lambda sk: sk.CreateCircleByRadius(0, 0, 0, mm_to_m(15)))

    result = scratch.add_sketch_entity_dimension(name, [0], kind="diameter", value=34.0)

    assert result["value_mm"] == pytest.approx(34.0)
    assert scratch.read_sketch(name)["segments"][0]["radius_mm"] == pytest.approx(17.0)
    names = {dimension["name"] for dimension in scratch.list_dimensions(name)["dimensions"]}
    assert result["dimension"] in names


@pytest.mark.solidworks
def test_an_angle_dimension_drives_two_lines(scratch):
    def draw(sketcher):
        sketcher.CreateLine(0, 0, 0, mm_to_m(50), 0, 0)
        sketcher.CreateLine(0, 0, 0, mm_to_m(50), mm_to_m(25), 0)

    name = loose_sketch(scratch, draw)
    result = scratch.add_sketch_entity_dimension(name, [0, 1], kind="angle", value=30.0)

    assert result["value_deg"] == pytest.approx(30.0)
    second = scratch.read_sketch(name)["segments"][1]
    angle = math.degrees(math.atan2(second["end_mm"][1] - second["start_mm"][1],
                                    second["end_mm"][0] - second["start_mm"][0]))
    assert abs(angle) == pytest.approx(30.0, abs=1e-3)


@pytest.mark.solidworks
def test_entity_edits_check_their_selectors(scratch):
    name = loose_sketch(scratch, lambda sk: sk.CreateLine(0, 0, 0, mm_to_m(50), 0, 0))
    with pytest.raises(SolidWorksError, match="is not a segment"):
        scratch.add_sketch_relation(name, "horizontal", [9])
    with pytest.raises(SolidWorksError, match="not an arc or circle"):
        scratch.add_sketch_entity_dimension(name, [0], kind="diameter", value=10.0)
    with pytest.raises(SolidWorksError):
        scratch.delete_sketch_entities(name, [9])


# --- the unit layer -----------------------------------------------------------

def test_segment_indices_are_checked_without_solidworks():
    session = SolidWorksSession()
    assert session._segment_indices([0, 2], 3) == [0, 2]
    assert session._segment_indices(1, 2) == [1]
    for bad in ([], [-1], [3], [0, 0], ["0"], [True], None):
        with pytest.raises(SolidWorksError):
            session._segment_indices(bad, 3)


def test_every_offered_relation_has_an_arity():
    for name, (kind, minimum, maximum) in SolidWorksSession._SKETCH_RELATIONS.items():
        assert isinstance(kind, int) and minimum >= 1
        assert maximum is None or maximum >= minimum
