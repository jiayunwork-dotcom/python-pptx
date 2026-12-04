"""Additional edge-case tests for Slides.import_isolated().

These build shapes/relationships with raw XML manipulations that the high-level API
does not expose directly.
"""

import io
import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "src")))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from lxml import etree  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE  # noqa: E402
from pptx.oxml import parse_xml  # noqa: E402
from pptx.oxml.ns import nsdecls, qn  # noqa: E402
from pptx.util import Emu  # noqa: E402
from check_import_isolated import GIF, PNG, check, expect_value_error  # noqa: E402
import make_assets  # noqa: E402

ASSETS = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "assets"))
make_assets.main(ASSETS)


def text_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Emu(1), Emu(2), Emu(3), Emu(4))
    tb.text_frame.text = "valid text"
    return s


def test_unsupported_shape_kinds():
    print("test_unsupported_shape_kinds")
    src = Presentation()

    s_table = src.slides.add_slide(src.slide_layouts[6])
    s_table.shapes.add_table(2, 2, Emu(1), Emu(2), Emu(3), Emu(4))

    s_group = text_slide(src)
    s_group.shapes.add_group_shape()

    s_cxn = text_slide(src)
    s_cxn.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(1), Emu(2), Emu(3), Emu(4))

    s_autoshape = text_slide(src)
    s_autoshape.shapes.add_shape(MSO_SHAPE.OVAL, Emu(1), Emu(2), Emu(3), Emu(4))

    dest = Presentation()
    expect_value_error("table graphicFrame", lambda: dest.slides.import_isolated(src, [s_table.slide_id]))
    expect_value_error("group shape", lambda: dest.slides.import_isolated(src, [s_group.slide_id]))
    expect_value_error("connector", lambda: dest.slides.import_isolated(src, [s_cxn.slide_id]))
    expect_value_error("autoshape", lambda: dest.slides.import_isolated(src, [s_autoshape.slide_id]))
    check(len(dest.slides) == 0, "dest unchanged")


def test_hover_action_rejected():
    print("test_hover_action_rejected")
    src = Presentation()
    s = text_slide(src)
    tb = s.shapes[0]
    cNvPr = tb.element.xpath("./p:nvSpPr/p:cNvPr")[0]
    hlink_hover = cNvPr.get_or_add_hlinkHover()
    hlink_hover.action = "ppaction://hlinksldjump"
    hlink_hover.rId = s.part.relate_to(s.part, __import__(
        "pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]
    ).RELATIONSHIP_TYPE.SLIDE)

    dest = Presentation()
    expect_value_error("hover action", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_run_level_hyperlink_rejected():
    print("test_run_level_hyperlink_rejected")
    src = Presentation()
    s = text_slide(src)
    RT = __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE
    # external URL hyperlink embedded directly in a text run
    rId = s.part.relate_to("https://external.example/page", RT.HYPERLINK, is_external=True)
    run = s.shapes[0].element.xpath(".//a:r")[0]
    rPr = parse_xml("<a:rPr %s/>" % nsdecls("a"))
    run.insert(0, rPr)
    hlink = parse_xml(
        "<a:hlinkClick %s r:id='%s'/>" % (nsdecls("a", "r"), rId)
    )
    rPr.append(hlink)

    dest = Presentation()
    expect_value_error("run external hyperlink", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_run_level_slide_jump_accepted():
    print("test_run_level_slide_jump_accepted")
    src = Presentation()
    s1 = text_slide(src)
    s2 = text_slide(src)
    RT = __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE

    run = s1.shapes[0].element.xpath(".//a:r")[0]
    rPr = parse_xml("<a:rPr %s/>" % nsdecls("a"))
    run.insert(0, rPr)
    rId = s1.part.relate_to(s2.part, RT.SLIDE)
    hlink = parse_xml(
        "<a:hlinkClick %s action='ppaction://hlinksldjump' r:id='%s'/>"
        % (nsdecls("a", "r"), rId)
    )
    rPr.append(hlink)

    dest = Presentation()
    new = dest.slides.import_isolated(src, [s1.slide_id, s2.slide_id])
    run_hlink = new[0].shapes[0].element.xpath(".//a:r/a:rPr/a:hlinkClick")[0]
    target = new[0].part.related_part(run_hlink.rId).slide
    check(target is new[1], "run-level internal jump remapped to batch slide")


def test_background_image_rejected():
    print("test_background_image_rejected")
    src = Presentation()
    s = text_slide(src)
    RT = __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE
    # add an image relationship not used by any shape, then reference it from a p:bg
    image_part, image_rId = s.part.get_or_add_image_part(PNG)
    bg_xml = (
        "<p:bg %s><p:bgPr><a:blipFill><a:blip r:embed='%s'/>"
        "<a:stretch><a:fillRect/></a:stretch></a:blipFill>"
        "<a:effectLst/></p:bgPr></p:bg>" % (nsdecls("a", "p", "r"), image_rId)
    )
    bg = parse_xml(bg_xml)
    s.part._element.cSld.insert(0, bg)

    dest = Presentation()
    expect_value_error("background image", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_unused_image_relation_rejected():
    print("test_unused_image_relation_rejected")
    src = Presentation()
    s = text_slide(src)
    s.part.get_or_add_image_part(PNG)  # relationship exists but no shape uses it
    dest = Presentation()
    expect_value_error("dangling image rel", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_timing_element_rejected():
    print("test_timing_element_rejected")
    src = Presentation()
    s = text_slide(src)
    timing = parse_xml(
        "<p:timing %s><p:tnLst><p:par><p:cTn id='1' dur='indefinite' "
        "restart='never' nodeType='tmRoot'><p:childTnLst/></p:cTn></p:par></p:tnLst></p:timing>"
        % nsdecls("p")
    )
    s.part._element.append(timing)
    dest = Presentation()
    expect_value_error("p:timing", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_linked_image_rejected():
    print("test_linked_image_rejected")
    src = Presentation()
    s = text_slide(src)
    pic = s.shapes.add_picture(PNG, Emu(1), Emu(2), Emu(3), Emu(4))
    # force an external linked-image relationship onto the blip
    rId = s.part.relate_to(
        "external/image.png",
        __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE.IMAGE,
        is_external=True,
    )
    pic.element.blipFill.blip.set(qn("r:link"), rId)
    dest = Presentation()
    expect_value_error("linked image", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_notes_relationship_allowed_but_dropped():
    print("test_notes_relationship_allowed_but_dropped")
    src = Presentation()
    s = text_slide(src)
    s.notes_slide.notes_text_frame.text = "do not copy me"
    check(s.part.has_notes_slide, "fixture has a notes slide")
    dest = Presentation()
    new = dest.slides.import_isolated(src, [s.slide_id])
    check(not new[0].part.has_notes_slide, "notes relationship dropped")
    check(new[0].shapes[0].text_frame.text == "valid text", "shape text still present")
    reltypes = {r.reltype for r in new[0].part.rels.values()}
    RT = __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE
    check(RT.NOTES_SLIDE not in reltypes, "no notes rel on new slide")


def test_gif_rejected_even_with_png_present():
    print("test_gif_rejected_even_with_png_present")
    src = Presentation()
    s = text_slide(src)
    s.shapes.add_picture(PNG, Emu(1), Emu(2), Emu(3), Emu(4))
    s.shapes.add_picture(GIF, Emu(5), Emu(6), Emu(7), Emu(8))
    dest = Presentation()
    expect_value_error("mixed png+gif", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_stray_hyperlink_on_shape_tree_rejected():
    print("test_stray_hyperlink_on_shape_tree_rejected")
    src = Presentation()
    s = text_slide(src)
    RT = __import__("pptx.opc.constants", fromlist=["RELATIONSHIP_TYPE"]).RELATIONSHIP_TYPE
    rId = s.part.relate_to(s.part, RT.SLIDE)
    cNvPr = s.part._element.spTree.nvGrpSpPr.cNvPr
    hlink = parse_xml(
        "<a:hlinkClick %s action='ppaction://hlinksldjump' r:id='%s'/>"
        % (nsdecls("a", "r"), rId)
    )
    cNvPr.append(hlink)
    dest = Presentation()
    expect_value_error("hyperlink on shape tree", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def test_slide_ext_lst_rejected():
    print("test_slide_ext_lst_rejected")
    src = Presentation()
    s = text_slide(src)
    ext_lst = parse_xml(
        "<p:extLst %s><p:ext uri='{12345678-1234-1234-1234-123456789012}'/></p:extLst>"
        % nsdecls("p")
    )
    s.part._element.append(ext_lst)
    dest = Presentation()
    expect_value_error("p:extLst", lambda: dest.slides.import_isolated(src, [s.slide_id]))


def main():
    test_unsupported_shape_kinds()
    test_hover_action_rejected()
    test_run_level_hyperlink_rejected()
    test_run_level_slide_jump_accepted()
    test_background_image_rejected()
    test_unused_image_relation_rejected()
    test_timing_element_rejected()
    test_linked_image_rejected()
    test_notes_relationship_allowed_but_dropped()
    test_gif_rejected_even_with_png_present()
    test_stray_hyperlink_on_shape_tree_rejected()
    test_slide_ext_lst_rejected()
    print("\nedge-case suite finished")


if __name__ == "__main__":
    main()
