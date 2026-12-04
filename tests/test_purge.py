"""Test suite for `pptx.purge` crop-purging behavior.

These tests build real in-memory presentations so that the full relationship,
serialization, and re-open path is exercised.
"""

from __future__ import annotations

import io
import math
import os

import pytest
from PIL import Image

from pptx import Presentation
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.parts.image import ImagePart
from pptx.purge import purge_crops

PNG_CHUNK_TYPES = {b"IHDR", b"IDAT", b"IEND"}


def png_bytes(size=(10, 8), mode="RGBA"):
    image = Image.new(mode, size)
    pixels = image.load()
    for y in range(size[1]):
        for x in range(size[0]):
            if mode == "RGBA":
                pixels[x, y] = (x * 23 % 256, y * 31 % 256, (x + y) % 256, 255)
            elif mode == "RGB":
                pixels[x, y] = (x * 23 % 256, y * 31 % 256, (x + y) % 256)
            else:
                pixels[x, y] = (x + y) % 256
    stream = io.BytesIO()
    image.save(stream, format="PNG")
    return stream.getvalue()


def jpeg_bytes(size=(10, 8)):
    image = Image.new("RGB", size, (12, 34, 56))
    stream = io.BytesIO()
    image.save(stream, format="JPEG")
    return stream.getvalue()


def add_picture(prs, blob, crops=(0.0, 0.0, 0.0, 0.0), slide=None):
    if slide is None:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
    picture = slide.shapes.add_picture(io.BytesIO(blob), 0, 0)
    left, top, right, bottom = crops
    picture.crop_left = left
    picture.crop_top = top
    picture.crop_right = right
    picture.crop_bottom = bottom
    return slide, picture


def reopen(blob):
    return Presentation(io.BytesIO(blob))


def chunk_types(blob):
    offset, types = 8, []
    while offset < len(blob):
        length = int.from_bytes(blob[offset : offset + 4], "big")
        types.append(blob[offset + 4 : offset + 8])
        offset += 12 + length
    return types


class DescribePurgeCrops:
    def it_returns_no_overrides_when_no_picture_is_cropped(self):
        prs = Presentation()
        add_picture(prs, png_bytes())

        assert purge_crops(prs.part.package) == {}

    def it_purges_pixels_outside_the_visible_rectangle(self):
        original = png_bytes((10, 8))
        prs = Presentation()
        add_picture(prs, original, crops=(0.2, 0.25, 0.1, 0.0))

        overrides = purge_crops(prs.part.package)
        assert len(overrides) == 1
        image = Image.open(io.BytesIO(next(iter(overrides.values()))))
        assert image.format == "PNG"
        assert image.mode == "RGBA"
        assert image.size == (10, 8)

        source = Image.open(io.BytesIO(original)).convert("RGBA")
        left, top = math.floor(10 * 0.2), math.floor(8 * 0.25)
        right, bottom = math.ceil(10 * 0.9), math.ceil(8 * 1.0)
        for y in range(8):
            for x in range(10):
                visible = left <= x < right and top <= y < bottom
                expected = source.getpixel((x, y)) if visible else (0, 0, 0, 0)
                assert image.getpixel((x, y)) == expected

    def it_writes_only_minimal_png_chunks(self):
        prs = Presentation()
        add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))

        blob = next(iter(purge_crops(prs.part.package).values()))

        assert set(chunk_types(blob)) <= PNG_CHUNK_TYPES
        assert chunk_types(blob)[0] == b"IHDR"
        assert chunk_types(blob)[-1] == b"IEND"

    def it_includes_uncropped_pictures_sharing_the_same_original(self):
        original = png_bytes()
        prs = Presentation()
        slide_1, picture = add_picture(prs, original, crops=(0.5, 0.0, 0.0, 0.0))
        # -- a second, distinct image part holds the same original bytes but a
        # -- different partname (defeating the SHA1 de-duplication on insert) --
        package = prs.part.package
        duplicate_part = ImagePart(
            PackURI("/ppt/media/image99.png"), CT.PNG, package, original
        )
        slide_2 = prs.slides.add_slide(prs.slide_layouts[6])
        duplicate_rId = slide_2.part.relate_to(duplicate_part, RT.IMAGE)
        pic_elm = picture._element.__class__.new_pic(
            99, "Picture 98", "image.png", duplicate_rId, 0, 0, 914400, 914400
        )
        slide_2.part._element.cSld.spTree.append(pic_elm)

        image_parts = [p for p in package.iter_parts() if p.content_type == CT.PNG]
        assert len(image_parts) == 2
        assert image_parts[0].blob == image_parts[1].blob

        overrides = purge_crops(package)
        # -- both parts are rewritten, with the same shared replacement --
        assert set(overrides) == set(image_parts)
        assert len(set(overrides.values())) == 1

    def it_takes_the_union_of_visible_rectangles(self):
        original = png_bytes((12, 4))
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_picture(prs, original, crops=(0.75, 0.0, 0.0, 0.0), slide=slide)
        add_picture(prs, original, crops=(0.0, 0.0, 0.75, 0.0), slide=slide)

        blob = next(iter(purge_crops(prs.part.package).values()))
        image = Image.open(io.BytesIO(blob))
        # -- first rect starts at floor(12*.75)=9, second ends at ceil(12*.25)=3 --
        assert image.getpixel((0, 0))[3] == 255
        assert image.getpixel((11, 0))[3] == 255
        assert image.getpixel((5, 0)) == (0, 0, 0, 0)

    def it_purges_pictures_inside_group_shapes(self):
        original = png_bytes((8, 8))
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        group = slide.shapes.add_group_shape()
        picture = group.shapes.add_picture(io.BytesIO(original), 0, 0)
        picture.crop_top = 0.5

        overrides = purge_crops(prs.part.package)
        image = Image.open(io.BytesIO(next(iter(overrides.values()))))
        assert image.getpixel((0, 0)) == (0, 0, 0, 0)
        assert image.getpixel((0, 7))[3] == 255

    @pytest.mark.parametrize("mode", ["P", "L", "RGB"])
    def it_converts_palette_and_grayscale_png_to_rgba(self, mode):
        prs = Presentation()
        add_picture(prs, png_bytes((6, 6), mode=mode), crops=(0.5, 0.0, 0.0, 0.0))

        image = Image.open(io.BytesIO(next(iter(purge_crops(prs.part.package).values()))))
        assert image.mode == "RGBA"
        assert image.getpixel((0, 0)) == (0, 0, 0, 0)

    def it_rejects_non_png_images(self):
        prs = Presentation()
        add_picture(prs, jpeg_bytes(), crops=(0.2, 0.0, 0.0, 0.0))

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_animated_png(self):
        import struct
        import zlib

        original = png_bytes((8, 8))
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.0, 0.0, 0.0))
        ihdr_end = 8 + 4 + 4 + int.from_bytes(original[8:12], "big") + 4
        data = struct.pack(">II", 2, 0)
        actl = (
            struct.pack(">I", len(data))
            + b"acTL"
            + data
            + struct.pack(">I", zlib.crc32(b"acTL" + data))
        )
        slide.part.related_part(picture._pic.blip_rId)._blob = (
            original[:ihdr_end] + actl + original[ihdr_end:]
        )

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    @pytest.mark.parametrize("crops", [(-0.1, 0, 0, 0), (1.0, 0, 0, 0), (0.6, 0, 0.5, 0)])
    def it_rejects_invalid_crop_ratios(self, crops):
        prs = Presentation()
        add_picture(prs, png_bytes(), crops=crops)

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_tiled_fill(self):
        prs = Presentation()
        slide, picture = add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        blip_fill = picture._element.blipFill
        blip_fill.remove(blip_fill.find(qn("a:stretch")))
        blip_fill.append(parse_xml("<a:tile %s/>" % nsdecls("a")))

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_nonzero_fillrect_insets(self):
        prs = Presentation()
        slide, picture = add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        fill_rect = picture._element.blipFill.find(qn("a:stretch")).find(qn("a:fillRect"))
        fill_rect.set("l", "10000")

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_missing_stretch_fill(self):
        prs = Presentation()
        slide, picture = add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        blip_fill = picture._element.blipFill
        blip_fill.remove(blip_fill.find(qn("a:stretch")))

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_linked_blips(self):
        prs = Presentation()
        slide, picture = add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        picture._element.blipFill.blip.set(qn("r:link"), "rId99")

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_undecodable_images(self):
        prs = Presentation()
        slide, picture = add_picture(prs, png_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        slide.part.related_part(picture._pic.blip_rId)._blob = (
            b"\x89PNG\r\n\x1a\ngarbage"
        )

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_images_referenced_by_a_background(self):
        original = png_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.0, 0.0, 0.0))
        other_slide = prs.slides.add_slide(prs.slide_layouts[6])
        image_part = next(
            part for part in prs.part.package.iter_parts() if part.blob == original
        )
        rId = other_slide.part.relate_to(image_part, RT.IMAGE)
        background_xml = (
            '<p:bg %s><p:bgPr><a:blipFill><a:blip r:embed="%s"/>'
            '<a:stretch><a:fillRect/></a:stretch></a:blipFill>'
            "<a:effectLst/></p:bgPr></p:bg>"
        ) % (nsdecls("p", "a", "r"), rId)
        other_slide.part._element.cSld.insert(0, parse_xml(background_xml))

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_images_referenced_by_a_layout(self):
        original = png_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.0, 0.0, 0.0))
        image_part = next(
            part for part in prs.part.package.iter_parts() if part.blob == original
        )
        layout_part = slide.part.part_related_by(RT.SLIDE_LAYOUT)
        layout_part.relate_to(image_part, RT.IMAGE)

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_rejects_an_image_used_as_a_shape_fill(self):
        original = png_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.25, 0.0, 0.0, 0.0))
        image_part = next(
            part for part in prs.part.package.iter_parts() if part.blob == original
        )
        rId = slide.part.relate_to(image_part, RT.IMAGE)
        shape = slide.shapes.add_shape(1, 4_000_000, 0, 1_000_000, 1_000_000)
        shape._element.spPr.append(
            parse_xml(
                '<a:blipFill %s><a:blip r:embed="%s"/>'
                '<a:stretch><a:fillRect/></a:stretch></a:blipFill>'
                % (nsdecls("a", "r"), rId)
            )
        )

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_distinguishes_relationships_on_different_parts_sharing_an_rId(self):
        original = png_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.0, 0.0, 0.0))
        image_part = next(
            part for part in prs.part.package.iter_parts() if part.blob == original
        )
        other_slide = prs.slides.add_slide(prs.slide_layouts[6])
        background_rId = other_slide.part.relate_to(image_part, RT.IMAGE)
        other_slide.part._element.cSld.insert(
            0,
            parse_xml(
                '<p:bg %s><p:bgPr><a:blipFill><a:blip r:embed="%s"/>'
                '<a:stretch><a:fillRect/></a:stretch></a:blipFill>'
                "<a:effectLst/></p:bgPr></p:bg>"
                % (nsdecls("p", "a", "r"), background_rId)
            ),
        )

        with pytest.raises(ValueError):
            purge_crops(prs.part.package)

    def it_does_not_mutate_the_open_package(self):
        original = png_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.5, 0.0, 0.0, 0.0))

        purge_crops(prs.part.package)

        assert slide.shapes[0].image.blob == original
        assert picture.crop_left == 0.5


class DescribePurgeSave:
    def it_purges_when_saving_and_round_trips(self):
        original = png_bytes((10, 8))
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.25, 0.1, 0.0))
        shape_id, left, top = picture.shape_id, picture.left, picture.top
        width, height, rotation = picture.width, picture.height, picture.rotation

        stream = io.BytesIO()
        assert prs.save(stream, purge_crops=True) is None
        reopened = reopen(stream.getvalue())
        repicture = reopened.slides[0].shapes[0]

        assert repicture.shape_id == shape_id
        assert repicture.left == left
        assert repicture.top == top
        assert repicture.width == width
        assert repicture.height == height
        assert repicture.rotation == rotation
        assert (
            repicture.crop_left,
            repicture.crop_top,
            repicture.crop_right,
            repicture.crop_bottom,
        ) == (0.2, 0.25, 0.1, 0.0)

        image = Image.open(io.BytesIO(repicture.image.blob))
        assert image.mode == "RGBA"
        assert image.size == (10, 8)
        assert image.getpixel((0, 0)) == (0, 0, 0, 0)

    def it_saves_normally_without_the_option(self):
        original = png_bytes()
        prs = Presentation()
        add_picture(prs, original, crops=(0.5, 0.0, 0.0, 0.0))

        stream = io.BytesIO()
        prs.save(stream)
        reopened = reopen(stream.getvalue())

        assert reopened.slides[0].shapes[0].image.blob == original

    def it_leaves_an_existing_file_untouched_on_rejection(self, tmpdir):
        prs = Presentation()
        add_picture(prs, jpeg_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        path = os.path.join(str(tmpdir), "out.pptx")
        with open(path, "wb") as f:
            f.write(b"ORIGINAL")

        with pytest.raises(ValueError):
            prs.save(path, purge_crops=True)

        with open(path, "rb") as f:
            assert f.read() == b"ORIGINAL"

    def it_does_not_create_a_missing_file_on_rejection(self, tmpdir):
        prs = Presentation()
        add_picture(prs, jpeg_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        path = os.path.join(str(tmpdir), "never.pptx")

        with pytest.raises(ValueError):
            prs.save(path, purge_crops=True)

        assert not os.path.exists(path)

    def it_sends_no_bytes_to_a_stream_on_rejection(self):
        prs = Presentation()
        add_picture(prs, jpeg_bytes(), crops=(0.2, 0.0, 0.0, 0.0))
        stream = io.BytesIO()

        with pytest.raises(ValueError):
            prs.save(stream, purge_crops=True)

        assert stream.getvalue() == b""

    def it_keeps_the_live_object_unchanged_after_a_failed_save(self):
        original = jpeg_bytes()
        prs = Presentation()
        slide, picture = add_picture(prs, original, crops=(0.2, 0.0, 0.0, 0.0))

        with pytest.raises(ValueError):
            prs.save(io.BytesIO(), purge_crops=True)

        assert picture.crop_left == 0.2
        assert slide.shapes[0].image.blob == original

    def it_presents_original_bytes_to_a_nested_save_during_export(self):
        original = png_bytes((6, 6))
        prs = Presentation()
        add_picture(prs, original, crops=(0.5, 0.0, 0.0, 0.0))
        seen = {}

        class SpyStream(io.BytesIO):
            def write(self, data):
                if not seen and len(data) > 100:
                    nested = io.BytesIO()
                    prs.save(nested)
                    seen["blob"] = reopen(nested.getvalue()).slides[0].shapes[0].image.blob
                return super().write(data)

        prs.save(SpyStream(), purge_crops=True)

        assert seen["blob"] == original
        assert prs.slides[0].shapes[0].image.blob == original

    def it_is_idempotent_across_repeat_purges(self):
        original = png_bytes((12, 10))
        prs = Presentation()
        add_picture(prs, original, crops=(0.1, 0.2, 0.3, 0.4))
        first = io.BytesIO()
        prs.save(first, purge_crops=True)
        second = io.BytesIO()
        reopen(first.getvalue()).save(second, purge_crops=True)

        first_blob = reopen(first.getvalue()).slides[0].shapes[0].image.blob
        second_blob = reopen(second.getvalue()).slides[0].shapes[0].image.blob
        # -- the exported image bytes and pixels stabilize after one purge --
        assert first_blob == second_blob
        first_image = Image.open(io.BytesIO(first_blob)).load()
        second_image = Image.open(io.BytesIO(second_blob)).load()
        width, height = Image.open(io.BytesIO(first_blob)).size
        assert all(
            first_image[x, y] == second_image[x, y]
            for y in range(height)
            for x in range(width)
        )
