"""Purge cropped-away pixels from the images embedded in a presentation.

A picture shape placed on a slide references an embedded image and may crop it
using an `a:srcRect` element. python-pptx never removes the cropped-away pixels
from the underlying image part, so the full original image can still be
extracted from a saved file.

The :func:`purge_crops` function produces a mapping of replacement blobs for
the image parts of a package. Only image parts whose original bytes are used by
at least one cropped picture are rewritten. Each replacement image retains the
full dimensions of the original; pixels outside the union of the visible
rectangles of every picture sharing those original bytes are set to
transparent black. The mapping is applied at serialization time without
mutating any part of the open presentation, so a failed or interrupted export
leaves the in-memory presentation exactly as it was.
"""

from __future__ import annotations

import io
import math
from typing import TYPE_CHECKING, Dict, List, Tuple

from PIL import Image as PIL_Image

from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

if TYPE_CHECKING:
    from pptx.opc.package import Part
    from pptx.oxml.dml.fill import CT_Blip
    from pptx.oxml.shapes.picture import CT_Picture
    from pptx.package import Package

_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
_PNG_CHUNK_TYPES = frozenset({b"IHDR", b"IDAT", b"IEND"})
_FILL_RECT_ATTRS = ("l", "t", "r", "b")


class CropPurgeError(ValueError):
    """Raised when cropped pixels cannot safely be purged from a package."""


def purge_crops(package: Package) -> Dict[Part, bytes]:
    """Return `{image_part: replacement_blob}` mapping that purges crop data.

    The mapping is empty when no picture on any slide is cropped. Only image
    parts whose original bytes back at least one cropped picture are rewritten;
    each replacement is an eight-bit RGBA PNG containing no pixels outside the
    union of the visible rectangles of all pictures sharing the same original
    bytes.

    Raises |ValueError| when a picture that must be purged uses an unsupported
    fill configuration, when an affected image is not a single-frame PNG that
    can be decoded, when a recorded crop ratio is outside the supported range,
    or when an affected image part is referenced by something other than a
    slide picture (such as a background, a layout, or a master).
    """
    return _CropPurger(package).purge()


class _PicRecord:
    """A single picture shape and the image part it displays."""

    def __init__(self, pic_elm: CT_Picture, slide_part: Part, rId: str, image_part: Part):
        self._pic_elm = pic_elm
        self.slide_part = slide_part
        self.rId = rId
        self.image_part = image_part

    @property
    def blip_fill(self):
        """The `p:blipFill` element of this picture."""
        return self._pic_elm.blipFill

    @property
    def is_cropped(self) -> bool:
        """True when any edge crop ratio of this picture is non-zero."""
        return any(self.crop_ratios)

    @property
    def crop_ratios(self) -> Tuple[float, float, float, float]:
        """The (left, top, right, bottom) crop ratios of this picture."""
        srcRect = self.blip_fill.srcRect
        if srcRect is None:
            return (0.0, 0.0, 0.0, 0.0)
        return (srcRect.l, srcRect.t, srcRect.r, srcRect.b)


class _CropPurger:
    """Compute replacement image blobs that contain no cropped-away pixels."""

    def __init__(self, package: Package):
        self._package = package

    def purge(self) -> Dict[Part, bytes]:
        """Compute and return the `{image_part: replacement_blob}` mapping."""
        records = self._records
        if not any(record.is_cropped for record in records):
            return {}

        blob_overrides: Dict[Part, bytes] = {}
        for group_records in self._group_records(records):
            if not any(record.is_cropped for record in group_records):
                continue
            blob = self._replacement_blob_for(group_records)
            # -- every part in the group holds the same original bytes --
            for part in {record.image_part for record in group_records}:
                blob_overrides[part] = blob
        return blob_overrides

    # -- analysis ----------------------------------------------------------

    @property
    def _records(self) -> List[_PicRecord]:
        """A record for each picture shape on every slide part."""
        records: List[_PicRecord] = []
        for slide_part in self._slide_parts:
            for pic_elm in slide_part._element.iter(qn("p:pic")):
                record = self._record_for(pic_elm, slide_part)
                if record is not None:
                    records.append(record)
        return records

    @property
    def _slide_parts(self) -> List[Part]:
        """All slide (not layout, master, or notes) parts in the package."""
        return [
            part
            for part in self._package.iter_parts()
            if part.content_type == CT.PML_SLIDE
        ]

    def _record_for(self, pic_elm: CT_Picture, slide_part: Part) -> _PicRecord | None:
        """Return a record for `pic_elm`, or None if it has no embedded image."""
        blip = pic_elm.blipFill.blip
        if blip is None or blip.rEmbed is None:
            # -- linked or imageless pictures cannot be cropped away --
            return None
        image_part = slide_part.related_part(blip.rEmbed)
        return _PicRecord(pic_elm, slide_part, blip.rEmbed, image_part)

    def _group_records(self, records: List[_PicRecord]) -> List[List[_PicRecord]]:
        """Group records whose image parts contain the same original bytes."""
        groups_by_blob: Dict[bytes, List[_PicRecord]] = {}
        for record in records:
            groups_by_blob.setdefault(record.image_part.blob, []).append(record)
        return list(groups_by_blob.values())

    # -- validation and rendering -----------------------------------------

    def _replacement_blob_for(self, records: List[_PicRecord]) -> bytes:
        """Return the replacement PNG bytes for one group of records."""
        self._validate_fills(records)
        self._validate_references(records)

        original_blob = records[0].image_part.blob
        rgba_image, width, height = self._decode_rgba_png(original_blob)

        replacement = PIL_Image.new("RGBA", (width, height), (0, 0, 0, 0))
        for record in records:
            left, top, right, bottom = self._visible_rectangle(
                record, width, height
            )
            replacement.paste(
                rgba_image.crop((left, top, right, bottom)), (left, top)
            )

        blob = self._encode_png(replacement)
        self._assert_minimal_png(blob)
        return blob

    def _validate_fills(self, records: List[_PicRecord]) -> None:
        """Reject pictures whose fill cannot be reproduced by pixel cropping."""
        for record in records:
            blip_fill = record.blip_fill
            blip = blip_fill.blip
            if blip is None or blip.rEmbed is None:
                raise CropPurgeError("only embedded pictures can be cropped")
            # -- a linked blip cannot be purged from this package --
            if blip.get(qn("r:link")) is not None:
                raise CropPurgeError("linked pictures cannot be cropped")
            # -- a stretch fill with an all-zero fillRect is the only fill
            # -- that maps source pixels directly onto the shape --
            if blip_fill.find(qn("a:tile")) is not None:
                raise CropPurgeError("tiled picture fill is not supported")
            stretch = blip_fill.find(qn("a:stretch"))
            if stretch is None:
                raise CropPurgeError("only stretch picture fill is supported")
            fill_rect = stretch.find(qn("a:fillRect"))
            if fill_rect is None:
                raise CropPurgeError("stretch fill must contain a fillRect")
            for attr in _FILL_RECT_ATTRS:
                if fill_rect.get(attr) is not None:
                    raise CropPurgeError(
                        "fillRect must have zero insets on every edge"
                    )

    def _validate_references(self, records: List[_PicRecord]) -> None:
        """Reject affected image parts referenced outside slide pictures.

        An affected image part may only back the `a:blip` of a `p:pic/p:blipFill` on
        a slide. Any other image relationship or blip usage, such as a background, a
        shape fill, a layout, a master, or a notes slide, prevents purging.
        """
        affected_parts = {record.image_part for record in records}
        # -- (owning-part, rId) pairs legitimately consumed by a slide p:pic blip.
        # -- rIds are only unique within a single part's relationships --
        picture_refs = {(record.slide_part, record.rId) for record in records}

        # -- inspect every part's own relationships, so the owning part is known
        # -- directly rather than inferred from a (non-unique) base URI --
        for source_part in self._package.iter_parts():
            for rel in source_part.rels.values():
                if rel.is_external or rel.reltype != RT.IMAGE:
                    continue
                if rel.target_part not in affected_parts:
                    continue
                if (source_part, rel.rId) not in picture_refs:
                    raise CropPurgeError(
                        "cropped image is also referenced by another part, such as a "
                        "background, layout, or master"
                    )

        # -- a single relationship can be consumed by more than one element; make
        # -- sure every blip on a slide that points at an affected part belongs to
        # -- a picture (rather than a shape fill or background) --
        for record in records:
            slide_part = record.slide_part
            for blip in slide_part._element.iter(qn("a:blip")):
                rId = blip.rEmbed
                if rId is None:
                    continue
                target = slide_part.related_part(rId)
                if target not in affected_parts:
                    continue
                if not self._is_inside_picture(blip):
                    raise CropPurgeError(
                        "cropped image is also referenced by a non-picture element "
                        "such as a shape fill or background"
                    )

    @staticmethod
    def _is_inside_picture(blip: CT_Blip) -> bool:
        """True when `blip` is nested inside a `p:pic` element."""
        ancestor = blip.getparent()
        while ancestor is not None:
            if ancestor.tag == qn("p:pic"):
                return True
            ancestor = ancestor.getparent()
        return False

    def _decode_rgba_png(self, blob: bytes) -> Tuple[PIL_Image.Image, int, int]:
        """Decode `blob` as a single-frame PNG and return its RGBA pixels."""
        if not blob.startswith(_PNG_SIGNATURE):
            raise CropPurgeError("cropped image must be a PNG")
        try:
            image = PIL_Image.open(io.BytesIO(blob))
            image.load()
        except Exception as exc:
            raise CropPurgeError("cropped image could not be decoded") from exc
        if image.format != "PNG":
            raise CropPurgeError("cropped image must be a PNG")
        if getattr(image, "is_animated", False) or getattr(image, "n_frames", 1) > 1:
            raise CropPurgeError("animated (multi-frame) PNG is not supported")
        rgba_image = image.convert("RGBA")
        width, height = rgba_image.size
        return rgba_image, width, height

    def _visible_rectangle(
        self, record: _PicRecord, width: int, height: int
    ) -> Tuple[int, int, int, int]:
        """Return the (left, top, right, bottom) visible pixel rectangle."""
        left, top, right, bottom = record.crop_ratios
        self._validate_ratios(left, top, right, bottom)

        rect_left = math.floor(width * left)
        rect_top = math.floor(height * top)
        rect_right = math.ceil(width * (1.0 - right))
        rect_bottom = math.ceil(height * (1.0 - bottom))
        return rect_left, rect_top, rect_right, rect_bottom

    @staticmethod
    def _validate_ratios(left: float, top: float, right: float, bottom: float) -> None:
        """Raise if any crop ratio is outside its supported range."""
        for name, value in (
            ("left", left),
            ("top", top),
            ("right", right),
            ("bottom", bottom),
        ):
            if not (0.0 <= value < 1.0):
                raise CropPurgeError(
                    f"invalid {name} crop ratio {value!r}, expected a value in [0, 1)"
                )
        if left + right >= 1.0 or top + bottom >= 1.0:
            raise CropPurgeError("crop ratios on the same axis must sum to less than 1")

    @staticmethod
    def _encode_png(image: PIL_Image.Image) -> bytes:
        """Return the PNG bytes of `image`, written without ancillary chunks."""
        stream = io.BytesIO()
        image.save(stream, format="PNG")
        return stream.getvalue()

    @staticmethod
    def _assert_minimal_png(blob: bytes) -> None:
        """Assert `blob` contains only IHDR, IDAT, and IEND chunks."""
        if not blob.startswith(_PNG_SIGNATURE):  # pragma: no cover
            raise CropPurgeError("internal error: replacement is not a PNG")
        offset = len(_PNG_SIGNATURE)
        chunk_types: List[bytes] = []
        while offset < len(blob):
            if offset + 8 > len(blob):  # pragma: no cover
                raise CropPurgeError("internal error: malformed replacement PNG")
            chunk_type = blob[offset + 4 : offset + 8]
            chunk_types.append(chunk_type)
            # -- skip length field, type, data, and CRC --
            length = int.from_bytes(blob[offset : offset + 4], "big")
            offset += 12 + length
        if chunk_types[0] != b"IHDR" or chunk_types[-1] != b"IEND":  # pragma: no cover
            raise CropPurgeError("internal error: replacement PNG is malformed")
        if any(chunk_type not in _PNG_CHUNK_TYPES for chunk_type in chunk_types):
            raise CropPurgeError(  # pragma: no cover
                "internal error: replacement PNG contains ancillary chunks"
            )
