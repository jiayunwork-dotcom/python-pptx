"""Test suite for `pptx.importer` (Slides.import_isolated).

These tests build real presentations in memory so the full package plumbing (parts,
relationships, content types, serialization) is exercised rather than mocked.
"""

from __future__ import annotations

import io

import pytest
from PIL import Image as PIL_Image

from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu

# --------------------------------------------------------------------------------------
# fixtures and helpers
# --------------------------------------------------------------------------------------


@pytest.fixture
def png_bytes() -> bytes:
    stream = io.BytesIO()
    PIL_Image.new("RGBA", (16, 12), (255, 0, 0, 255)).save(stream, "PNG")
    return stream.getvalue()


@pytest.fixture
def jpg_bytes() -> bytes:
    stream = io.BytesIO()
    PIL_Image.new("RGB", (24, 18), (0, 0, 255)).save(stream, "JPEG")
    return stream.getvalue()


@pytest.fixture
def gif_bytes() -> bytes:
    stream = io.BytesIO()
    PIL_Image.new("P", (8, 8), 0).save(stream, "GIF")
    return stream.getvalue()


def _textbox(slide, name, text, x=100, y=200, cx=300, cy=400):
    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(cx), Emu(cy))
    box.name = name
    box.text_frame.text = text
    return box


def _source_deck(png_bytes, jpg_bytes, gif_bytes) -> Presentation:
    """Return a source deck exercising the accepted and rejected feature set."""
    prs = Presentation()

    s1 = prs.slides.add_slide(prs.slide_layouts[5])
    s1.shapes.title.text = "Source Title"
    box1 = _textbox(s1, "TextBoxOne", "first text")
    s1.shapes.add_picture(io.BytesIO(png_bytes), Emu(50), Emu(60), Emu(70), Emu(80)).name = "Png"

    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(s2, "TextBoxTwo", "second text", 10, 20, 30, 40)
    jpg_pic = s2.shapes.add_picture(io.BytesIO(jpg_bytes), Emu(11), Emu(22), Emu(33), Emu(44))
    jpg_pic.name = "Jpg"
    jpg_pic.click_action.target_slide = s1
    box1.click_action.target_slide = s2  # mutual jump

    s_notes = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(s_notes, "NotesSlideShape", "shape text", 7, 8, 9, 10)
    s_notes.notes_slide.notes_text_frame.text = "private notes"

    s_autoshape = prs.slides.add_slide(prs.slide_layouts[6])
    s_autoshape.shapes.add_shape(MSO_SHAPE.OVAL, Emu(1), Emu(2), Emu(3), Emu(4))

    s_link = prs.slides.add_slide(prs.slide_layouts[6])
    linked = _textbox(s_link, "WebLink", "web", 1, 2, 3, 4)
    linked.click_action.hyperlink.address = "https://example.test/x"

    s_gif = prs.slides.add_slide(prs.slide_layouts[6])
    s_gif.shapes.add_picture(io.BytesIO(gif_bytes), Emu(1), Emu(2), Emu(3), Emu(4))

    s_empty = prs.slides.add_slide(prs.slide_layouts[6])
    s_empty.shapes.add_textbox(Emu(1), Emu(2), Emu(3), Emu(4))

    s_out = prs.slides.add_slide(prs.slide_layouts[6])
    out_box = _textbox(s_out, "OutOfBatch", "jump out", 1, 2, 3, 4)
    out_box.click_action.target_slide = s_autoshape

    s_table = prs.slides.add_slide(prs.slide_layouts[6])
    s_table.shapes.add_table(2, 2, Emu(1), Emu(2), Emu(3), Emu(4))

    return prs


def _package_snapshot(prs: Presentation):
    pkg = prs.part.package
    return (
        sorted((str(p.partname), p.content_type, p.blob) for p in pkg.iter_parts()),
        sorted(
            (
                str(p.partname),
                r.rId,
                r.reltype,
                r.is_external,
                None if r.is_external else str(r.target_part.partname),
            )
            for p in pkg.iter_parts()
            for r in p.rels.values()
        ),
    )


def _has_external_relationship(prs: Presentation) -> bool:
    return any(
        rel.is_external
        for part in prs.part.package.iter_parts()
        for rel in part.rels.values()
    )


# --------------------------------------------------------------------------------------
# happy path
# --------------------------------------------------------------------------------------


class DescribeImportIsolated:
    def it_appends_slides_in_order_with_their_content(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        # accessing .slides lazily materializes an empty sldIdLst; do that before
        # snapshotting so that normal lazy initialization is not mistaken for a change
        _ = list(dest.slides)
        original_ids = [s.slide_id for s in dest.slides]

        ids = [s.slide_id for s in source.slides]
        new_slides = dest.slides.import_isolated(source, [ids[1], ids[0], ids[2]])

        assert len(new_slides) == 3
        assert len(dest.slides) == 3
        assert [s.slide_id for s in list(dest.slides)[: len(original_ids)]] == original_ids

        n2, n1, n_notes = new_slides

        # order matches the request, not the source ordering
        assert [sh.name for sh in n2.shapes] == [sh.name for sh in source.slides[1].shapes]
        assert n2.shapes[0].text_frame.text == "second text"

        # geometry, name, text of the text box
        box = n1.shapes[1]
        assert box.name == "TextBoxOne"
        assert box.text_frame.text == "first text"
        assert (box.left, box.top, box.width, box.height) == (
            Emu(100),
            Emu(200),
            Emu(300),
            Emu(400),
        )

        # placeholder text comes across and stays editable
        title = n1.shapes[0]
        assert title.text_frame.text == "Source Title"
        title.text_frame.text = "edited"
        assert title.text_frame.text == "edited"

        # image bytes identical for both PNG and JPEG
        assert n1.shapes[2].image.blob == source.slides[0].shapes[2].image.blob
        assert n2.shapes[1].image.blob == source.slides[1].shapes[1].image.blob

        # mutual jumps point to the new batch pages
        assert n1.shapes[1].click_action.target_slide is n2
        assert n2.shapes[1].click_action.target_slide is n1

        # notes are not carried
        assert n_notes.part.has_notes_slide is False
        assert n_notes.shapes[0].text_frame.text == "shape text"

        # nothing external and only permitted reltypes on the new slide parts
        assert _has_external_relationship(dest) is False
        for slide in new_slides:
            assert {r.reltype for r in slide.part.rels.values()} <= {
                RT.SLIDE_LAYOUT,
                RT.IMAGE,
                RT.SLIDE,
            }

    def it_round_trips_through_save(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        ids = [s.slide_id for s in source.slides]
        dest.slides.import_isolated(source, [ids[1], ids[0]])

        stream = io.BytesIO()
        dest.save(stream)
        stream.seek(0)
        reopened = Presentation(stream)

        assert len(reopened.slides) == 2
        r2, r1 = list(reopened.slides)
        assert r1.shapes[1].text_frame.text == "first text"
        assert r1.shapes[1].left == Emu(100)
        assert r1.shapes[2].image.blob == source.slides[0].shapes[2].image.blob
        assert r1.shapes[1].click_action.target_slide is r2
        assert r2.shapes[1].click_action.target_slide is r1

        stream.seek(0)
        import zipfile

        with zipfile.ZipFile(stream) as archive:
            assert not any(
                b'TargetMode="External"' in archive.read(name)
                for name in archive.namelist()
                if name.endswith(".rels")
            )

    def it_produces_independent_batches_on_reimport(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        notes_id = source.slides[2].slide_id

        batch_a = dest.slides.import_isolated(source, [notes_id])
        batch_b = dest.slides.import_isolated(source, [notes_id])
        assert len(dest.slides) == 2
        assert batch_a[0].part is not batch_b[0].part

        batch_a[0].shapes[0].text_frame.text = "edited A"
        assert batch_b[0].shapes[0].text_frame.text == "shape text"
        assert source.slides[2].shapes[0].text_frame.text == "shape text"

        # identical images used by several slides within one import batch share a single
        # image part; a later batch is independent and gets its own parts
        first_id, second_id = source.slides[0].slide_id, source.slides[1].slide_id
        other = Presentation()
        first = other.slides.import_isolated(source, [first_id, second_id])
        second = other.slides.import_isolated(source, [first_id, second_id])

        first_batch_images = [
            r.target_part
            for slide in first
            for r in slide.part.rels.values()
            if r.reltype == RT.IMAGE
        ]
        assert len(first_batch_images) == 2  # one PNG, one JPEG
        assert len({id(p) for p in first_batch_images}) == 2

        second_batch_images = [
            r.target_part
            for slide in second
            for r in slide.part.rels.values()
            if r.reltype == RT.IMAGE
        ]
        assert not set(map(id, first_batch_images)) & set(map(id, second_batch_images))

    # ------------------------------------------------------------------ validation --

    @pytest.mark.parametrize(
        "bad_ids",
        [
            [],
            (256,),
            [True],
            [256, 256],
            ["256"],
            [1.5],
        ],
    )
    def it_rejects_invalid_slide_id_arguments(self, bad_ids, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, bad_ids)

    def it_rejects_unknown_slide_ids_and_bad_source(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [999999])
        with pytest.raises(ValueError):
            dest.slides.import_isolated("not a presentation", [256])

    def it_rejects_size_mismatch(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        big = Presentation()
        big.slide_width = Emu(914400 * 12)
        with pytest.raises(ValueError):
            big.slides.import_isolated(source, [source.slides[0].slide_id])

    def it_rejects_importing_a_presentation_into_itself(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        with pytest.raises(ValueError):
            source.slides.import_isolated(source, [source.slides[0].slide_id])

    @pytest.mark.parametrize("slide_index", [3, 4, 5, 6, 7, 8])
    def it_rejects_unsupported_slides(
        self, slide_index, png_bytes, jpg_bytes, gif_bytes
    ):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [source.slides[slide_index].slide_id])

    def it_rejects_connectors_and_groups(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(slide, "WithConnector", "text")
        slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(1), Emu(2), Emu(3), Emu(4))
        group_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(group_slide, "WithGroup", "text")
        group_slide.shapes.add_group_shape()

        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [slide.slide_id])
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [group_slide.slide_id])

    def it_rejects_hover_actions(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        slide = source.slides.add_slide(source.slide_layouts[6])
        box = _textbox(slide, "Hover", "text")
        hlink = box.element.xpath("./p:nvSpPr/p:cNvPr")[0].get_or_add_hlinkHover()
        hlink.action = "ppaction://hlinksldjump"
        hlink.rId = slide.part.relate_to(slide.part, RT.SLIDE)

        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [slide.slide_id])

    def it_rejects_run_level_external_hyperlinks(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(slide, "RunLink", "text")
        r_id = slide.part.relate_to("https://external.test", RT.HYPERLINK, is_external=True)
        run = slide.shapes[0].element.xpath(".//a:r")[0]
        r_pr = parse_xml("<a:rPr %s/>" % nsdecls("a"))
        run.insert(0, r_pr)
        r_pr.append(
            parse_xml("<a:hlinkClick %s r:id='%s'/>" % (nsdecls("a", "r"), r_id))
        )

        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [slide.slide_id])

    def it_accepts_run_level_internal_jumps(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        s1 = source.slides.add_slide(source.slide_layouts[6])
        s2 = source.slides.add_slide(source.slide_layouts[6])
        _textbox(s1, "RunJump", "text")
        _textbox(s2, "Target", "target text")
        r_id = s1.part.relate_to(s2.part, RT.SLIDE)
        run = s1.shapes[0].element.xpath(".//a:r")[0]
        r_pr = parse_xml("<a:rPr %s/>" % nsdecls("a"))
        run.insert(0, r_pr)
        r_pr.append(
            parse_xml(
                "<a:hlinkClick %s action='ppaction://hlinksldjump' r:id='%s'/>"
                % (nsdecls("a", "r"), r_id)
            )
        )

        dest = Presentation()
        new = dest.slides.import_isolated(source, [s1.slide_id, s2.slide_id])
        hlink = new[0].shapes[0].element.xpath(".//a:hlinkClick")[0]
        assert new[0].part.related_part(hlink.rId).slide is new[1]

    def it_rejects_background_and_dangling_images(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)

        bg_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(bg_slide, "WithBackground", "text")
        _, image_rid = bg_slide.part.get_or_add_image_part(io.BytesIO(png_bytes))
        bg_slide.part._element.cSld.insert(
            0,
            parse_xml(
                "<p:bg %s><p:bgPr><a:blipFill><a:blip r:embed='%s'/>"
                "<a:stretch><a:fillRect/></a:stretch></a:blipFill>"
                "<a:effectLst/></p:bgPr></p:bg>"
                % (nsdecls("a", "p", "r"), image_rid)
            ),
        )

        dangling_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(dangling_slide, "Dangling", "text")
        dangling_slide.part.get_or_add_image_part(io.BytesIO(png_bytes))

        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [bg_slide.slide_id])
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [dangling_slide.slide_id])

    def it_rejects_timing_ext_lst_and_linked_images(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)

        timing_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(timing_slide, "Timing", "text")
        timing_slide.part._element.append(
            parse_xml(
                "<p:timing %s><p:tnLst><p:par><p:cTn id='1' dur='indefinite' "
                "restart='never' nodeType='tmRoot'><p:childTnLst/></p:cTn></p:par>"
                "</p:tnLst></p:timing>" % nsdecls("p")
            )
        )

        ext_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(ext_slide, "Ext", "text")
        ext_slide.part._element.append(
            parse_xml(
                "<p:extLst %s><p:ext uri='{12345678-1234-1234-1234-123456789012}'/>"
                "</p:extLst>" % nsdecls("p")
            )
        )

        linked_slide = source.slides.add_slide(source.slide_layouts[6])
        _textbox(linked_slide, "LinkedImage", "text")
        pic = linked_slide.shapes.add_picture(
            io.BytesIO(png_bytes), Emu(1), Emu(2), Emu(3), Emu(4)
        )
        external_rid = linked_slide.part.relate_to(
            "external/image.png", RT.IMAGE, is_external=True
        )
        pic.element.blipFill.blip.set(qn("r:link"), external_rid)

        dest = Presentation()
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [timing_slide.slide_id])
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [ext_slide.slide_id])
        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [linked_slide.slide_id])

    def it_leaves_the_destination_untouched_after_failure(
        self, png_bytes, jpg_bytes, gif_bytes
    ):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        _ = list(dest.slides)  # materialize lazy sldIdLst before snapshotting
        good_id, bad_id = source.slides[0].slide_id, source.slides[3].slide_id
        before = _package_snapshot(dest)

        with pytest.raises(ValueError):
            dest.slides.import_isolated(source, [good_id, bad_id])

        assert _package_snapshot(dest) == before
        assert len(dest.slides) == 0

    def it_never_modifies_the_source(self, png_bytes, jpg_bytes, gif_bytes):
        source = _source_deck(png_bytes, jpg_bytes, gif_bytes)
        dest = Presentation()
        before = _package_snapshot(source)
        ids = [source.slides[i].slide_id for i in (0, 1, 2)]
        dest.slides.import_isolated(source, ids)
        assert _package_snapshot(source) == before
