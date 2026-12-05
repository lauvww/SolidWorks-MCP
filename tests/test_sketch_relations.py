"""Sketch relations: read them, break them, dimension a point again.

A person's sketch is held together by relations and a few shared dimensions;
changing one side means editing those relations, not stacking cuts. These tests
cover the unit layer (index checking) and, marked `solidworks`, the real calls:
a box's relations, deleting one, and re-dimensioning a point that was freed.
"""

import pythoncom
import pytest
import win32com.client

from solidworks_mcp import binding
from solidworks_mcp.constants import SW_CONSTRAINT_SYMMETRIC, SKETCH_RELATION_TYPES
from solidworks_mcp.errors import SolidWorksError
from solidworks_mcp.session import SolidWorksSession
from solidworks_mcp.units import mm_to_m

def sketch_of(result, role):
    """The sketch a tool drew, read from a dimension it returned ('width@Sketch1')."""
    return result["dimensions"][role].split("@")[1]


@pytest.fixture
def scratch(sw):
    """A new part for one test, closed unsaved afterwards.

    Not the `part` fixture: deleting a relation on purpose can leave the sketch
    under-defined, which `part` refuses at the end of a test.
    """
    sw.new_part()
    try:
        yield sw
    finally:
        sw.close_part(save=False)


def dimension_names(listing):
    return {relation["dimension"]["name"] for relation in listing["relations"] if "dimension" in relation}


@pytest.mark.solidworks
def test_listing_gives_the_box_its_lines_relations_and_dimensions(part):
    box = part.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    listing = part.list_sketch_relations(sketch)
    types = [relation["type"] for relation in listing["relations"]]
    assert listing["ok"] and listing["fully_defined"]
    assert types.count("horizontal") >= 2 and types.count("vertical") >= 2
    assert {box["dimensions"]["width"], box["dimensions"]["height"]} <= dimension_names(listing)
    lines = [entity for relation in listing["relations"] for entity in relation["entities"]
             if entity["kind"] == "line"]
    assert lines and all("start_mm" in line and "end_mm" in line for line in lines)
    assert any("segment_index" in line for line in lines)


@pytest.mark.solidworks
def test_deleting_a_relation_leaves_the_sketch_under_defined(scratch):
    box = scratch.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    before = scratch.list_sketch_relations(sketch)
    target = next(relation for relation in before["relations"] if relation["type"] == "horizontal")

    result = scratch.delete_sketch_relations(sketch, [target["index"]])

    assert result["ok"] and result["removed"] == 1
    assert result["remaining"] == len(before["relations"]) - 1
    assert not result["fully_defined"] and result["status"] == "under defined"
    after = scratch.list_sketch_relations(sketch)
    assert len(after["relations"]) == len(before["relations"]) - 1
    assert [relation["index"] for relation in after["relations"]] == \
        list(range(1, len(after["relations"]) + 1))


@pytest.mark.solidworks
def test_a_deleted_dimension_can_be_added_again_and_drives_the_shape(scratch):
    box = scratch.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    listing = scratch.list_sketch_relations(sketch)
    height = next(relation for relation in listing["relations"]
                  if relation.get("dimension", {}).get("name") == box["dimensions"]["height"])
    scratch.delete_sketch_relations(sketch, [height["index"]])

    result = scratch.add_sketch_dimension(sketch, [100.0, 80.0, 0.0], direction="y", value_mm=120.0,
                                          role="left_y")

    assert result["ok"] and result["value_mm"] == 120.0
    assert result["dimension"].startswith("left_y@")
    assert result["at_mm"] == pytest.approx([100.0, 120.0, 0.0])
    assert result["fully_defined"]
    top = max(segment["end_mm"][1] for segment in scratch.read_sketch(sketch)["segments"]
              if segment.get("type") == "line")
    assert top == pytest.approx(120.0)
    names = {dimension["name"] for dimension in scratch.list_dimensions(sketch)["dimensions"]}
    assert result["dimension"] in names


@pytest.mark.solidworks
def test_a_symmetric_relation_is_listed_with_its_three_entities_and_deleted(scratch):
    sw = scratch
    sw._first_ref_plane().Select2(False, 0)
    sketcher = binding.wrap(sw._model.SketchManager, sw._mod.ISketchManager)
    sketcher.InsertSketch(True)
    try:
        left = sketcher.CreateLine(mm_to_m(-30), mm_to_m(-40), 0, mm_to_m(-10), mm_to_m(-40), 0)
        right = sketcher.CreateLine(mm_to_m(30), mm_to_m(-40), 0, mm_to_m(10), mm_to_m(-40), 0)
        centre = sketcher.CreateLine(0, mm_to_m(-60), 0, 0, mm_to_m(20), 0)
        sketch = binding.wrap(sketcher.ActiveSketch, sw._mod.ISketch)
        manager = binding.wrap(sketch.RelationManager, sw._mod.ISketchRelationManager)
        entities = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH,
                                           [left._oleobj_, right._oleobj_, centre._oleobj_])
        assert manager.AddRelation(entities, SW_CONSTRAINT_SYMMETRIC) is not None
    finally:
        sketcher.InsertSketch(True)
    name = sw.list_features()["features"][-1]["name"]

    listing = sw.list_sketch_relations(name)
    symmetric = [relation for relation in listing["relations"] if relation["type"] == "symmetric"]
    assert len(symmetric) == 1 and len(symmetric[0]["entities"]) == 3
    assert sum(1 for entity in symmetric[0]["entities"] if entity["kind"] == "line") == 3

    result = sw.delete_sketch_relations(name, [symmetric[0]["index"]])
    assert result["removed"] == 1
    assert not any(relation["type"] == "symmetric"
                   for relation in sw.list_sketch_relations(name)["relations"])


@pytest.mark.solidworks
def test_a_point_not_in_the_sketch_is_refused(scratch):
    box = scratch.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    with pytest.raises(SolidWorksError, match="No sketch point"):
        scratch.add_sketch_dimension(sketch, [1.0, 2.0, 3.0], direction="y", value_mm=10.0)


@pytest.mark.solidworks
def test_a_redundant_dimension_is_removed_and_the_sketch_left_as_it_was(part):
    box = part.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    before = part.list_sketch_relations(sketch)
    with pytest.raises(SolidWorksError, match="already dimensions that point|over defined|kept its value"):
        part.add_sketch_dimension(sketch, [100.0, 80.0, 0.0], direction="y", value_mm=120.0)
    after = part.list_sketch_relations(sketch)
    assert after["fully_defined"]
    assert dimension_names(after) == dimension_names(before)


@pytest.mark.solidworks
def test_an_out_of_range_relation_is_refused_before_anything_is_deleted(scratch):
    box = scratch.add_box(100, 80, 10)
    sketch = sketch_of(box, "width")
    before = scratch.list_sketch_relations(sketch)
    with pytest.raises(SolidWorksError, match="there is no 999"):
        scratch.delete_sketch_relations(sketch, [999])
    assert len(scratch.list_sketch_relations(sketch)["relations"]) == len(before["relations"])


# --- the unit layer -----------------------------------------------------------

def test_relation_indices_are_checked_without_solidworks():
    session = SolidWorksSession()
    assert session._relation_indices([1, 3]) == [1, 3]
    assert session._relation_indices(2) == [2]
    for bad in ([], [0], [-1], [1, 1], ["1"], [True], None):
        with pytest.raises(SolidWorksError):
            session._relation_indices(bad)


def test_the_relation_types_a_person_meets_have_names():
    for value in (4, 5, 6, 9, 10, 11, 12, 14, 17, 25, 26, 27, 32, 40, 42):
        assert value in SKETCH_RELATION_TYPES
    assert SKETCH_RELATION_TYPES[11] == "symmetric"
    assert SKETCH_RELATION_TYPES[27] == "collinear"
