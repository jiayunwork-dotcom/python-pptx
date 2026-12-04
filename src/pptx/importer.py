"""Isolated slide import between open presentations.

Provides :meth:`Slides.import_isolated`, which copies selected slides from another
already-open |Presentation| into this one without retaining any reference to an external
file or URL. Only plain text boxes, text-bearing placeholders, and embedded PNG/JPEG
pictures are copied; notes are dropped and all other content is rejected.
"""

from __future__ import annotations

import copy
from typing import TYPE_CHECKING

from lxml import etree

from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.parts.image import ImagePart
from pptx.parts.slide import SlidePart

if TYPE_CHECKING:
    from pptx.presentation import Presentation
    from pptx.slide import Slide

#: relationship types a source slide part is permitted to use
_ALLOWED_RELTYPES = frozenset(
    (
        RT.SLIDE_LAYOUT,
        RT.NOTES_SLIDE,
        RT.IMAGE,
        RT.SLIDE,
    )
)

#: image content types accepted for embedded pictures
_ALLOWED_IMAGE_CONTENT_TYPES = frozenset((CT.PNG, CT.JPEG))

#: shape element tags accepted on a source slide (text shapes and pictures only)
_SP_TAG = qn("p:sp")
_PIC_TAG = qn("p:pic")
_ALLOWED_SHAPE_TAGS = frozenset((_SP_TAG, _PIC_TAG))

#: slide-level child elements that cannot be copied without external machinery
_FORBIDDEN_SLIDE_CHILD_TAGS = frozenset(
    (qn("p:timing"), qn("p:transition"), qn("p:custShowLst"), qn("p:extLst"))
)

#: shape-level child elements of cSld that are never accepted
_FORBIDDEN_CSLD_CHILD_TAGS = frozenset(
    (qn("p:custDataLst"), qn("p:controls"), qn("p:extLst"))
)


def import_isolated(slides, source: "Presentation", slide_ids: list[int]) -> "list[Slide]":
    """Append copies of the slides identified by `slide_ids` in `source` to `slides`.

    The copies are *isolated*: they reference only parts inside the destination package.
    No external relationship, embedded attachment, or notes slide is introduced and the
    source presentation is never modified. Only plain text boxes, text-bearing
    placeholders, and pictures embedding a PNG or JPEG image are supported; any other
    shape, relationship, or click action causes |ValueError| and leaves the destination
    unchanged.

    `source` must be an open |Presentation| whose slide width and height match those of
    the destination presentation. `slide_ids` must be a non-empty list of integer
    `slide_id` values of slides in `source`, without duplicates or boolean values.

    Returns the list of newly created |Slide| objects, in the order given by
    `slide_ids`. Raises |ValueError| for any invalid argument or unsupported content; in
    that case no slide is appended and the destination package is left as it was before
    the call.
    """
    _validate_arguments(slides, source, slide_ids)

    destination = slides.part.presentation
    source_parts = [
        _resolve_source_slide(source, slide_id).part for slide_id in slide_ids
    ]
    selected_source_parts = {id(part) for part in source_parts}

    # --- everything is validated against immutable source state before any part of the
    # --- destination package is touched, so a rejection changes nothing in the target ---
    plans = [
        _SlideImportPlan.build(part, selected_source_parts) for part in source_parts
    ]

    return _Importer(slides, destination, plans).commit()


def _validate_arguments(slides, source, slide_ids) -> None:
    """Raise |ValueError| unless the public arguments satisfy the contract."""
    from pptx.presentation import Presentation
    from pptx.slide import Slides

    if not isinstance(slides, Slides):
        raise ValueError("import_isolated() must be called on a Slides collection")
    if not isinstance(source, Presentation):
        raise ValueError("'source' must be an open Presentation object")
    if source is slides.part.presentation:
        raise ValueError("'source' must be a different presentation from the destination")
    if not isinstance(slide_ids, list) or not slide_ids:
        raise ValueError("'slide_ids' must be a non-empty list of integer slide ids")

    seen: set[int] = set()
    for slide_id in slide_ids:
        # bool is a subclass of int; reject it explicitly as required by the contract
        if isinstance(slide_id, bool) or not isinstance(slide_id, int):
            raise ValueError("'slide_ids' must contain only integer slide ids")
        if slide_id in seen:
            raise ValueError("'slide_ids' must not contain duplicate slide ids")
        seen.add(slide_id)

    destination = slides.part.presentation
    if (source.slide_width, source.slide_height) != (
        destination.slide_width,
        destination.slide_height,
    ):
        raise ValueError(
            "'source' slide width and height must match those of the destination "
            "presentation"
        )


def _resolve_source_slide(source: "Presentation", slide_id: int) -> "Slide":
    """Return the source |Slide| having `slide_id`, or raise |ValueError|."""
    slide = source.slides.get(slide_id)
    if slide is None:
        raise ValueError("no slide with slide_id %d in source presentation" % slide_id)
    return slide


class _SlideImportPlan:
    """Validated description of how one source slide is to be copied.

    Building a plan inspects the source slide part and its shapes/relationships but does
    not mutate anything. The relationship map describes, for every relationship id used
    by the slide XML, how that reference is satisfied inside the destination package.
    """

    def __init__(self, source_slide_part, used_rids: dict[str, str]):
        self.source_slide_part = source_slide_part
        # maps source rId -> how it is satisfied in the destination: "image", "slide",
        # or "ignored" (layout/notes relationships that never enter the copied XML)
        self.used_rids = used_rids

    @classmethod
    def build(cls, source_slide_part, selected_source_parts: set[int]) -> "_SlideImportPlan":
        used_rids = cls._validate_relationships(source_slide_part, selected_source_parts)
        cls._validate_slide_element(source_slide_part, used_rids)
        return cls(source_slide_part, used_rids)

    @staticmethod
    def _validate_relationships(
        source_slide_part, selected_source_parts: set[int]
    ) -> dict[str, str]:
        """Validate every relationship of the source slide part.

        Returns a map of each rId referenced in the slide XML to how it must be handled
        in the destination. Raises |ValueError| on an external relationship, a
        disallowed relationship type, an unused relationship, or a slide jump that points
        outside the imported batch.
        """
        referenced_rids = set(
            source_slide_part._element.xpath(".//@r:id | .//@r:embed | .//@r:link")
        )
        # an image is only allowed when an imported p:pic actually embeds it; this keeps
        # background images and other non-shape image references out of the package
        picture_rids = set(
            source_slide_part._element.xpath(".//p:pic//a:blip/@r:embed")
        )
        # slide relationships are only valid as click-action jump targets
        jump_rids = set(
            source_slide_part._element.xpath(".//a:hlinkClick/@r:id")
        )
        used_rids: dict[str, str] = {}

        for rel in source_slide_part.rels.values():
            if rel.is_external:
                raise ValueError(
                    "source slide %d has an external relationship (rId %s); slides "
                    "imported in isolation cannot reference external files or URLs"
                    % (source_slide_part.slide_id, rel.rId)
                )

            reltype = rel.reltype
            if reltype not in _ALLOWED_RELTYPES:
                raise ValueError(
                    "unsupported relationship type %s (rId %s) on source slide %d"
                    % (reltype, rel.rId, source_slide_part.slide_id)
                )

            if rel.rId not in referenced_rids:
                # the layout and notes relationships live outside the slide XML and are
                # inherently unused by the copied shapes; layout is replaced with a
                # destination layout and notes are deliberately dropped. Any other unused
                # relationship is rejected like the external resources it usually points at
                if reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                    used_rids[rel.rId] = "ignored"
                    continue
                raise ValueError(
                    "source slide %d has an unused relationship (rId %s); only "
                    "relationships used by imported shapes are allowed"
                    % (source_slide_part.slide_id, rel.rId)
                )

            if reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                # these part-level relationships must never be referenced from the slide
                # content itself; the copied cSld attaches to a destination layout instead
                # and notes are deliberately dropped
                raise ValueError(
                    "relationship (rId %s) of type %s on source slide %d is referenced "
                    "from slide content, which is not supported"
                    % (rel.rId, reltype.rsplit("/", 1)[-1], source_slide_part.slide_id)
                )
            if reltype == RT.IMAGE:
                if rel.rId not in picture_rids:
                    raise ValueError(
                        "image relationship (rId %s) on source slide %d is not used by "
                        "a picture shape; only embedded picture images are supported"
                        % (rel.rId, source_slide_part.slide_id)
                    )
                image_part = rel.target_part
                if not isinstance(image_part, ImagePart):
                    raise ValueError(
                        "image relationship (rId %s) on source slide %d does not "
                        "target an embedded image part"
                        % (rel.rId, source_slide_part.slide_id)
                    )
                if image_part.content_type not in _ALLOWED_IMAGE_CONTENT_TYPES:
                    raise ValueError(
                        "only embedded PNG and JPEG images are supported; image on "
                        "rId %s of source slide %d has content type %s"
                        % (rel.rId, source_slide_part.slide_id, image_part.content_type)
                    )
                used_rids[rel.rId] = "image"
            elif reltype == RT.SLIDE:
                if rel.rId not in jump_rids:
                    raise ValueError(
                        "slide relationship (rId %s) on source slide %d is not used by "
                        "a click action"
                        % (rel.rId, source_slide_part.slide_id)
                    )
                if id(rel.target_part) not in selected_source_parts:
                    raise ValueError(
                        "click action on source slide %d jumps to a slide that is not "
                        "part of this import batch" % source_slide_part.slide_id
                    )
                used_rids[rel.rId] = "slide"

        # every r:id appearing in the XML must resolve to a known relationship
        for rId in referenced_rids:
            if rId not in used_rids:
                raise ValueError(
                    "source slide %d references unknown relationship id %s"
                    % (source_slide_part.slide_id, rId)
                )

        return used_rids

    @staticmethod
    def _validate_slide_element(source_slide_part, used_rids: dict[str, str]) -> None:
        """Validate the slide XML structure, shapes, and click actions."""
        sld = source_slide_part._element

        for child in sld:
            if child.tag in _FORBIDDEN_SLIDE_CHILD_TAGS:
                raise ValueError(
                    "unsupported <%s> element on source slide %d"
                    % (etree.QName(child).localname, source_slide_part.slide_id)
                )

        cSld = sld.cSld
        for child in cSld:
            if child.tag in _FORBIDDEN_CSLD_CHILD_TAGS:
                raise ValueError(
                    "unsupported <%s> element on source slide %d"
                    % (etree.QName(child).localname, source_slide_part.slide_id)
                )

        spTree = sld.spTree
        shape_elms = list(spTree.iter_shape_elms())
        if not shape_elms:
            raise ValueError(
                "source slide %d contains no importable shapes" % source_slide_part.slide_id
            )

        for shape_elm in shape_elms:
            _ShapeValidator.validate(shape_elm, source_slide_part, used_rids)

        # hyperlinks are only accepted on the imported shapes themselves; anything on the
        # shape tree, background, or other non-shape locations is rejected
        shape_hlinks: set = set()
        for shape_elm in shape_elms:
            shape_hlinks.update(shape_elm.xpath(".//a:hlinkClick | .//a:hlinkHover"))
        stray_hlinks = [
            hlink
            for hlink in sld.xpath(".//a:hlinkClick | .//a:hlinkHover")
            if hlink not in shape_hlinks
        ]
        if stray_hlinks:
            raise ValueError(
                "source slide %d has a hyperlink action outside its shapes; only shape "
                "click actions are supported" % source_slide_part.slide_id
            )


class _ShapeValidator:
    """Validation rules for a single source shape element."""

    @staticmethod
    def validate(shape_elm, source_slide_part, used_rids: dict[str, str]) -> None:
        if shape_elm.tag not in _ALLOWED_SHAPE_TAGS:
            raise ValueError(
                "unsupported shape element <%s> on source slide %d; only text boxes, "
                "text-bearing placeholders, and embedded pictures are supported"
                % (etree.QName(shape_elm).localname, source_slide_part.slide_id)
            )

        if shape_elm.tag == _SP_TAG:
            _ShapeValidator._validate_text_shape(shape_elm, source_slide_part)
        else:
            _ShapeValidator._validate_picture(shape_elm, source_slide_part, used_rids)

        _ShapeValidator._validate_actions(shape_elm, source_slide_part, used_rids)

    @staticmethod
    def _validate_text_shape(shape_elm, source_slide_part) -> None:
        # an imported p:sp must be either a placeholder or a plain text box, and must
        # actually carry text; empty auto shapes and other shapes are not supported
        is_placeholder = shape_elm.has_ph_elm
        is_textbox = shape_elm.is_textbox
        if not (is_placeholder or is_textbox):
            raise ValueError(
                "shape %s on source slide %d is neither a text box nor a placeholder"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

        txBody = shape_elm.txBody
        text = "" if txBody is None else "".join(p.text or "" for p in txBody.p_lst)
        if not text.strip():
            raise ValueError(
                "shape %s on source slide %d has no text; only text-bearing shapes "
                "are supported" % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

    @staticmethod
    def _validate_picture(shape_elm, source_slide_part, used_rids: dict[str, str]) -> None:
        if shape_elm.has_ph_elm:
            raise ValueError(
                "picture placeholder %s on source slide %d is not supported"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )
        rId = shape_elm.blip_rId
        if rId is None:
            raise ValueError(
                "picture %s on source slide %d has no embedded image"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )
        if used_rids.get(rId) != "image":
            raise ValueError(
                "picture %s on source slide %d does not reference an embedded image "
                "relationship" % (_shape_name(shape_elm), source_slide_part.slide_id)
            )
        # a:blip/@r:link would point at a linked image; such a reference can never pass
        # relationship validation because it requires an external relationship, but make
        # the rejection explicit here as well
        blip = shape_elm.blipFill.blip
        if blip.get(qn("r:link")) is not None:
            raise ValueError(
                "picture %s on source slide %d uses a linked image; only embedded "
                "images are supported"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

    @staticmethod
    def _validate_actions(shape_elm, source_slide_part, used_rids: dict[str, str]) -> None:
        cNvPr = shape_elm.xpath("./p:nvSpPr/p:cNvPr | ./p:nvPicPr/p:cNvPr")
        if not cNvPr:
            return
        cNvPr = cNvPr[0]

        if cNvPr.hlinkHover is not None:
            raise ValueError(
                "shape %s on source slide %d has a hover action; only click actions "
                "jumping to a slide of the import batch are supported"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

        hlink_click = cNvPr.hlinkClick
        if hlink_click is None:
            return

        if hlink_click.action != "ppaction://hlinksldjump":
            raise ValueError(
                "shape %s on source slide %d has a click action that is not an "
                "internal slide jump"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

        rId = hlink_click.rId
        if not rId or used_rids.get(rId) != "slide":
            raise ValueError(
                "shape %s on source slide %d has a click action that does not target "
                "a slide of the import batch"
                % (_shape_name(shape_elm), source_slide_part.slide_id)
            )

        # hyperlinks may also be attached to individual runs of text; reject anything
        # that is not an internal slide jump covered by a slide relationship
        for run_hlink in shape_elm.xpath(".//a:hlinkClick | .//a:hlinkHover"):
            if run_hlink is hlink_click:
                continue
            if run_hlink.tag == qn("a:hlinkHover"):
                raise ValueError(
                    "text on shape %s of source slide %d has a hover action"
                    % (_shape_name(shape_elm), source_slide_part.slide_id)
                )
            if run_hlink.action != "ppaction://hlinksldjump":
                raise ValueError(
                    "text on shape %s of source slide %d has a click action that is "
                    "not an internal slide jump"
                    % (_shape_name(shape_elm), source_slide_part.slide_id)
                )
            run_rId = run_hlink.rId
            if not run_rId or used_rids.get(run_rId) != "slide":
                raise ValueError(
                    "text on shape %s of source slide %d jumps to a slide outside the "
                    "import batch"
                    % (_shape_name(shape_elm), source_slide_part.slide_id)
                )


def _shape_name(shape_elm) -> str:
    """Return the drawing name of a shape element for use in error messages."""
    cNvPr = shape_elm.xpath("./p:nvSpPr/p:cNvPr | ./p:nvPicPr/p:cNvPr")
    if cNvPr and cNvPr[0].name:
        return repr(cNvPr[0].name)
    return "<unnamed>"


class _Importer:
    """Performs the previously validated copy into the destination package.

    All validation has completed successfully before an importer runs, so failures here
    would indicate an internal error; the commit is nonetheless ordered so that nothing
    is published to the slide list until every new part exists.
    """

    def __init__(self, slides, destination, plans):
        self._slides = slides
        self._destination = destination
        self._plans = plans
        self._dest_package = destination.part.package
        # source image part -> destination image part (image bytes are deduplicated)
        self._image_parts: dict = {}
        # source slide part -> new destination slide part
        self._new_slide_parts: dict = {}
        self._partnames_in_use: set[PackURI] = {
            part.partname for part in self._dest_package.iter_parts()
        }

    def commit(self) -> "list[Slide]":
        layout_part = self._select_layout_part()

        # first pass: create every slide part (without relationships beyond the layout)
        # and all image parts, so cross-slide jump targets already exist when relating
        for plan in self._plans:
            self._new_slide_parts[plan.source_slide_part] = self._new_slide_part(
                layout_part
            )

        for plan in self._plans:
            self._copy_images(plan)

        # second pass: build the copied XML and wire every relationship
        for plan in self._plans:
            self._populate_slide(plan)

        # publish only once the whole batch is complete
        new_slides = []
        for plan in self._plans:
            new_part = self._new_slide_parts[plan.source_slide_part]
            rId = self._destination.part.relate_to(new_part, RT.SLIDE)
            self._slides._sldIdLst.add_sldId(rId)
            new_slides.append(new_part.slide)

        return new_slides

    def _select_layout_part(self):
        """Return a destination slide layout the new slides inherit from.

        Placeholder geometry is carried in the copied shape XML itself, so the chosen
        layout only supplies master/theme defaults; any layout of the destination is
        suitable.
        """
        masters = self._destination.slide_masters
        for master in masters:
            if len(master.slide_layouts):
                return master.slide_layouts[0].part
        raise ValueError("destination presentation has no slide layout to attach to")

    def _new_slide_part(self, layout_part) -> SlidePart:
        partname = self._next_partname("/ppt/slides/slide%d.xml")
        slide_part = SlidePart.new(partname, self._dest_package, layout_part)
        self._register_part(slide_part)
        return slide_part

    def _new_image_partname(self, ext: str) -> PackURI:
        return self._next_partname("/ppt/media/image%d." + ext)

    def _next_partname(self, template: str) -> PackURI:
        """Return the first partname matching `template` not already used.

        Parts created earlier in this batch are not yet reachable through a relationship
        and therefore do not appear in :meth:`iter_parts`; track them explicitly so each
        new part gets a unique name.
        """
        n = 1
        while True:
            candidate = PackURI(template % n)
            if candidate not in self._partnames_in_use:
                return candidate
            n += 1

    def _register_part(self, part) -> None:
        self._partnames_in_use.add(part.partname)

    def _copy_images(self, plan: _SlideImportPlan) -> None:
        source_part = plan.source_slide_part
        for rId, kind in plan.used_rids.items():
            if kind != "image":
                continue
            source_image_part = source_part.related_part(rId)
            dest_image_part = self._image_parts.get(id(source_image_part))
            if dest_image_part is None:
                dest_image_part = ImagePart(
                    self._new_image_partname(source_image_part.ext),
                    source_image_part.content_type,
                    self._dest_package,
                    source_image_part.blob,
                )
                self._register_part(dest_image_part)
                self._image_parts[id(source_image_part)] = dest_image_part

    def _populate_slide(self, plan: _SlideImportPlan) -> None:
        source_part = plan.source_slide_part
        new_part = self._new_slide_parts[source_part]
        rid_map = self._build_rid_map(plan, new_part)

        new_sld = new_part._element
        source_sld = source_part._element

        # retain the freshly created, valid p:sld shell (layout relationship etc.) and
        # replace only its common-slide-data with a deep, remapped copy of the source
        new_cSld = copy.deepcopy(source_sld.cSld)
        self._remap_rids(new_cSld, rid_map)
        existing_cSld = new_sld.cSld
        new_sld.replace(existing_cSld, new_cSld)

        # copy the optional color-mapping override verbatim; it carries no relationships
        source_clr_map = source_sld.clrMapOvr
        if source_clr_map is not None:
            existing_clr_map = new_sld.clrMapOvr
            if existing_clr_map is not None:
                new_sld.remove(existing_clr_map)
            new_sld.insert(1, copy.deepcopy(source_clr_map))

    def _build_rid_map(self, plan: _SlideImportPlan, new_part) -> dict[str, str]:
        """Relate `new_part` to the destination parts and map source rIds to new rIds."""
        source_part = plan.source_slide_part
        rid_map: dict[str, str] = {}
        for rId, kind in plan.used_rids.items():
            if kind == "image":
                source_image_part = source_part.related_part(rId)
                target_part = self._image_parts[id(source_image_part)]
                rid_map[rId] = new_part.relate_to(target_part, RT.IMAGE)
            elif kind == "slide":
                target_part = self._new_slide_parts[source_part.related_part(rId)]
                rid_map[rId] = new_part.relate_to(target_part, RT.SLIDE)
            # layout/notes rIds never appear in the copied cSld XML, so no mapping entry
            # is needed for them
        return rid_map

    @staticmethod
    def _remap_rids(element, rid_map: dict[str, str]) -> None:
        """Rewrite every r:id and r:embed attribute inside `element` using `rid_map`."""
        r_id_attr = qn("r:id")
        r_embed_attr = qn("r:embed")
        for descendant in element.iter():
            for attr in (r_id_attr, r_embed_attr):
                value = descendant.get(attr)
                if value is not None:
                    if value not in rid_map:
                        # validation should have prevented this; keep the failure type as
                        # ValueError rather than leaking a KeyError
                        raise ValueError(
                            "internal error: no destination relationship for source rId "
                            "%s" % value
                        )
                    descendant.set(attr, rid_map[value])
