"""PowerPoint tool package.

``main.py`` calls :func:`_create_presentation_buffer` (build, return
``(BytesIO, warnings)``) and the template registry in :mod:`.templates`;
``{{name}}`` template arguments live in :mod:`.template_args`. See
docs/development/tools/powerpoint.md.
"""
from .base_pptx_tool import create_presentation, _create_presentation_buffer
from .slide_builder import PowerpointPresentation
from image_utils import (
    download_image, load_image, decode_data_uri,
    ImageDownloadError, ImageValidationError,
)
from .chart_utils import (
    add_chart_to_slide, add_scatter_to_slide,
    CHART_TYPE_MAP, UNSUPPORTED_CHART_TYPES, ChartDataError,
)
from .template_args import TemplateArgsInput
from .schema import (
    AnySlide, Slides, SlidesInput, SLIDE_TYPES,
    coerce_slides, flat_slide_schema, slide_from_text,
)

__all__ = [
    "create_presentation",
    "_create_presentation_buffer",
    "PowerpointPresentation",
    "download_image",
    "load_image",
    "decode_data_uri",
    "ImageDownloadError",
    "ImageValidationError",
    "add_chart_to_slide",
    "add_scatter_to_slide",
    "CHART_TYPE_MAP",
    "UNSUPPORTED_CHART_TYPES",
    "ChartDataError",
    "AnySlide",
    "Slides",
    "SlidesInput",
    "SLIDE_TYPES",
    "coerce_slides",
    "flat_slide_schema",
    "slide_from_text",
    "TemplateArgsInput",
]
