"""Integration tests for Slides.import_isolated().

Run with the project venv:
    .venv/bin/python -I lab/import_test/check_import_isolated.py
"""

import io
import os
import sys
import zipfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "src")))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.util import Emu  # noqa: E402

ASSETS = os.path.join(os.path.dirname(__file__), "..", "assets")
PNG = os.path.abspath(os.path.join(ASSETS, "red.png"))
JPG = os.path.abspath(os.path.join(ASSETS, "blue.jpg"))
GIF = os.path.abspath(os.path.join(ASSETS, "tiny.gif"))

PASS = 0
FAIL = 0


def check(cond, label):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  ok   {label}")
    else:
        FAIL += 1
        print(f"  FAIL {label}")


def expect_value_error(label, fn):
    try:
        fn()
    except ValueError as exc:
        check(True, f"{label} -> ValueError: {exc}"[:150])
        return
    check(False, f"{label} -> expected ValueError but none raised")


def make_source():
    prs = Presentation()
    blank = prs.slide_layouts[6]
    title_only = prs.slide_layouts[5]

    # slide 1: title placeholder + text box + picture
    s1 = prs.slides.add_slide(title_only)
    s1.shapes.title.text = "Source Title"
    tb = s1.shapes.add_textbox(Emu(100), Emu(200), Emu(300), Emu(400))
    tb.name = "MyTextBox"
    tb.text_frame.text = "hello text"
    pic = s1.shapes.add_picture(PNG, Emu(50), Emu(60), Emu(70), Emu(80))
    pic.name = "PngPic"

    # slide 2: jpeg picture + text box, cross-jump back to slide 1
    s2 = prs.slides.add_slide(blank)
    tb2 = s2.shapes.add_textbox(Emu(10), Emu(20), Emu(30), Emu(40))
    tb2.name = "JumpBox"
    tb2.text_frame.text = "jump source"
    jpg_pic = s2.shapes.add_picture(JPG, Emu(11), Emu(22), Emu(33), Emu(44))
    jpg_pic.name = "JpgPic"
    jpg_pic.click_action.target_slide = s1

    # mutual jump: slide 1 text box -> slide 2
    tb.click_action.target_slide = s2

    # slide 3: autoshape (unsupported shape)
    s3 = prs.slides.add_slide(blank)
    s3.shapes.add_shape(MSO_SHAPE.OVAL, Emu(1), Emu(2), Emu(3), Emu(4))

    # slide 4: external hyperlink (unsupported action)
    s4 = prs.slides.add_slide(blank)
    tb4 = s4.shapes.add_textbox(Emu(1), Emu(2), Emu(3), Emu(4))
    tb4.text_frame.text = "web"
    tb4.click_action.hyperlink.address = "https://example.test/x"

    # slide 5: GIF image (unsupported content type)
    s5 = prs.slides.add_slide(blank)
    s5.shapes.add_picture(GIF, Emu(1), Emu(2), Emu(3), Emu(4))

    # slide 6: notes attached, but only text shapes
    s6 = prs.slides.add_slide(blank)
    tb6 = s6.shapes.add_textbox(Emu(7), Emu(8), Emu(9), Emu(10))
    tb6.text_frame.text = "with notes"
    s6.notes_slide.notes_text_frame.text = "secret notes"

    # slide 7: empty text box (unsupported: no text)
    s7 = prs.slides.add_slide(blank)
    s7.shapes.add_textbox(Emu(1), Emu(2), Emu(3), Emu(4))

    # slide 8: jump to a slide outside the requested batch
    s8 = prs.slides.add_slide(blank)
    tb8 = s8.shapes.add_textbox(Emu(1), Emu(2), Emu(3), Emu(4))
    tb8.text_frame.text = "out of batch"
    tb8.click_action.target_slide = s3

    return prs


def ids(prs):
    return [s.slide_id for s in prs.slides]


def test_happy_path():
    print("test_happy_path")
    src = make_source()
    dest = Presentation()
    before_count = len(dest.slides)
    existing_ids = ids(dest)

    s1, s2, s6 = list(src.slides)[0], list(src.slides)[1], list(src.slides)[5]
    new_slides = dest.slides.import_isolated(src, [s1.slide_id, s2.slide_id, s6.slide_id])

    check(len(new_slides) == 3, "returns 3 new slides")
    check(len(dest.slides) == before_count + 3, "slides appended in order")
    check(ids(dest)[:before_count] == existing_ids, "original slide ids unchanged")
    check(all(s.slide_id not in existing_ids for s in new_slides), "new ids distinct")

    n1, n2, n6 = new_slides

    # shape order, names, text, geometry
    src_shapes, dst_shapes = list(s1.shapes), list(n1.shapes)
    check([s.name for s in dst_shapes] == [s.name for s in src_shapes], "shape order+name s1")
    check(
        [type(s).__name__ for s in dst_shapes] == [type(s).__name__ for s in src_shapes],
        "shape types preserved",
    )
    tb_dst = n1.shapes[1]
    check(tb_dst.text_frame.text == "hello text", "text preserved & editable")
    check(
        (tb_dst.left, tb_dst.top, tb_dst.width, tb_dst.height)
        == (Emu(100), Emu(200), Emu(300), Emu(400)),
        "geometry preserved",
    )
    pic_dst = n1.shapes[2]
    src_pic = s1.shapes[2]
    check(pic_dst.image.blob == src_pic.image.blob, "png bytes identical")
    check(
        (pic_dst.left, pic_dst.top, pic_dst.width, pic_dst.height)
        == (Emu(50), Emu(60), Emu(70), Emu(80)),
        "picture geometry preserved",
    )
    check(n1.shapes[0].text_frame.text == "Source Title", "placeholder text preserved")

    # cross jumps both directions (the reverse jump is attached to the picture itself)
    check(tb_dst.click_action.target_slide is n2, "s1->s2 jump remapped")
    jpg_dst = n2.shapes[1]
    check(jpg_dst.click_action.target_slide is n1, "s2->s1 jump remapped (mutual)")
    check(jpg_dst.image.blob == s2.shapes[1].image.blob, "jpeg bytes identical")

    # notes not carried
    check(not n6.part.has_notes_slide, "notes slide not imported")
    check(n6.shapes[0].text_frame.text == "with notes", "notes slide content shape still there")

    # no external rels anywhere in destination parts
    bad = []
    for part in dest.part.package.iter_parts():
        for rel in part.rels.values():
            if rel.is_external:
                bad.append((part.partname, rel.rId, rel.target_ref))
    check(not bad, f"no external relationships after import ({bad})")

    # new slide parts only relate to layout, image, slide
    allowed = {
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
    }
    ok = all(rel.reltype in allowed for s in new_slides for rel in s.part.rels.values())
    check(ok, "new slide rels limited to layout/image/slide")

    return src, dest, new_slides


def test_save_reopen(src, dest, new_slides):
    print("test_save_reopen")
    buf = io.BytesIO()
    dest.save(buf)
    buf.seek(0)
    reopened = Presentation(buf)

    check(len(reopened.slides) == len(dest.slides), "slide count survives save")
    r1, r2 = list(reopened.slides)[-3], list(reopened.slides)[-2]
    check(
        [s.name for s in r1.shapes] == [s.name for s in new_slides[0].shapes],
        "names survive save",
    )
    check(r1.shapes[1].text_frame.text == "hello text", "text survives save")
    check(
        (r1.shapes[1].left, r1.shapes[1].top) == (Emu(100), Emu(200)),
        "geometry survives save",
    )
    check(r1.shapes[2].image.blob == src.slides[0].shapes[2].image.blob, "image bytes survive")
    check(r1.shapes[1].click_action.target_slide is r2, "jump survives save")
    check(r2.shapes[1].click_action.target_slide is r1, "reverse jump survives save")

    # zip-level check: no external targetMode
    buf.seek(0)
    with zipfile.ZipFile(buf) as z:
        external_hits = []
        for name in z.namelist():
            if name.endswith(".rels"):
                if b'TargetMode="External"' in z.read(name):
                    external_hits.append(name)
    check(not external_hits, f"saved package has no external rels ({external_hits})")


def test_reimport_independence():
    print("test_reimport_independence")
    src = make_source()
    dest = Presentation()
    # slide 6 has only text and no jumps, so it can be imported twice on its own
    s6 = src.slides[5]
    batch_a = dest.slides.import_isolated(src, [s6.slide_id])
    batch_b = dest.slides.import_isolated(src, [s6.slide_id])
    check(batch_a[0] is not batch_b[0], "reimport yields distinct slide objects")
    check(len(dest.slides) == 2, "two batches appended")

    batch_a[0].shapes[0].text_frame.text = "edited A"
    check(batch_b[0].shapes[0].text_frame.text == "with notes", "batch B text untouched")
    check(src.slides[5].shapes[0].text_frame.text == "with notes", "source text untouched")

    # distinct parts, distinct image parts? images may dedupe by sha1, slide parts must differ
    check(batch_a[0].part is not batch_b[0].part, "distinct slide parts")

    # reimporting the whole original batch yields another independent set of pages
    big = Presentation()
    s1, s2 = src.slides[0], src.slides[1]
    set_a = big.slides.import_isolated(src, [s1.slide_id, s2.slide_id])
    set_b = big.slides.import_isolated(src, [s1.slide_id, s2.slide_id])
    check(len(big.slides) == 4, "full batch can be imported twice")
    check(set_a[0].part is not set_b[0].part, "reimported batch uses new parts")
    set_a[0].shapes[1].text_frame.text = "changed"
    check(set_b[0].shapes[1].text_frame.text == "hello text", "batches are independent")
    # jumps within each batch point at that batch's own pages
    check(set_a[0].shapes[1].click_action.target_slide is set_a[1], "batch A internal jump")
    check(set_b[0].shapes[1].click_action.target_slide is set_b[1], "batch B internal jump")


def test_invalid_arguments():
    print("test_invalid_arguments")
    src = make_source()
    dest = Presentation()
    sid = src.slides[0].slide_id

    expect_value_error("empty list", lambda: dest.slides.import_isolated(src, []))
    expect_value_error("tuple instead of list", lambda: dest.slides.import_isolated(src, (sid,)))
    expect_value_error("bool id", lambda: dest.slides.import_isolated(src, [True]))
    expect_value_error("duplicate id", lambda: dest.slides.import_isolated(src, [sid, sid]))
    expect_value_error("unknown id", lambda: dest.slides.import_isolated(src, [999999]))
    expect_value_error(
        "string id", lambda: dest.slides.import_isolated(src, [str(sid)])
    )
    expect_value_error(
        "source not a Presentation", lambda: dest.slides.import_isolated("nope", [sid])
    )
    own = dest.slides.add_slide(dest.slide_layouts[6])
    expect_value_error(
        "same presentation",
        lambda: dest.slides.import_isolated(dest, [own.slide_id]),
    )
    check(len(dest.slides) == 1, "dest unchanged after failed calls")

    # size mismatch
    big = Presentation()
    big.slide_width = Emu(914400 * 12)  # 12 inches wide, differs from default 10x7.5
    expect_value_error(
        "size mismatch", lambda: big.slides.import_isolated(src, [sid])
    )


def test_unsupported_content():
    print("test_unsupported_content")
    src = make_source()
    dest = Presentation()
    s3, s4, s5, s7, s8 = (src.slides[i] for i in (2, 3, 4, 6, 7))
    s1 = src.slides[0]

    expect_value_error("autoshape", lambda: dest.slides.import_isolated(src, [s3.slide_id]))
    expect_value_error("external hyperlink", lambda: dest.slides.import_isolated(src, [s4.slide_id]))
    expect_value_error("gif image", lambda: dest.slides.import_isolated(src, [s5.slide_id]))
    expect_value_error("empty textbox", lambda: dest.slides.import_isolated(src, [s7.slide_id]))
    expect_value_error(
        "jump outside batch", lambda: dest.slides.import_isolated(src, [s8.slide_id])
    )

    # whole batch rejected when one member is bad
    before = len(dest.slides)
    before_parts = sorted(p.partname for p in dest.part.package.iter_parts())
    expect_value_error(
        "mixed batch atomically rejected",
        lambda: dest.slides.import_isolated(src, [s1.slide_id, s3.slide_id]),
    )
    check(len(dest.slides) == before, "no slide appended after rejection")
    after_parts = sorted(p.partname for p in dest.part.package.iter_parts())
    check(before_parts == after_parts, "no parts left behind after rejection")

    # failed import must still save to the same content as before (compare package
    # parts and rels rather than raw zip bytes, which carry write timestamps)
    def snapshot(prs):
        pkg = prs.part.package
        return {
            "parts": sorted(
                (str(p.partname), p.content_type, p.blob) for p in pkg.iter_parts()
            ),
            "rels": sorted(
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
        }

    before_snap = snapshot(dest)
    try:
        dest.slides.import_isolated(src, [s4.slide_id])
    except ValueError:
        pass
    check(snapshot(dest) == before_snap, "package parts and rels identical after failed call")


def test_source_unchanged():
    print("test_source_unchanged")
    src = make_source()
    dest = Presentation()

    def snapshot(prs):
        pkg = prs.part.package
        return sorted(
            (str(p.partname), p.content_type, p.blob) for p in pkg.iter_parts()
        )

    before = snapshot(src)
    dest.slides.import_isolated(src, [src.slides[0].slide_id, src.slides[1].slide_id])
    check(snapshot(src) == before, "source package parts unchanged after import")


if __name__ == "__main__":
    import make_assets  # noqa: F401  (same directory)

    make_assets.main(os.path.abspath(os.path.join(ASSETS)))

    src, dest, new_slides = test_happy_path()
    test_save_reopen(src, dest, new_slides)
    test_reimport_independence()
    test_invalid_arguments()
    test_unsupported_content()
    test_source_unchanged()

    print(f"\n{PASS} passed, {FAIL} failed")
    sys.exit(1 if FAIL else 0)
