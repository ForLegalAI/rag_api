"""Presentations for the tests, and edits of their XML python-pptx cannot make."""

import io
import zipfile

from pptx import Presentation

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
TITLE, CONTENT, TITLE_ONLY, BLANK = 0, 1, 5, 6  # layouts of the default template


def saved(presentation) -> bytes:
    data = io.BytesIO()
    presentation.save(data)
    return data.getvalue()


def deck(*slides) -> bytes:
    """A deck of (title, text) slides; ``None`` leaves a placeholder unfilled."""
    presentation = Presentation()
    for title, text in slides:
        slide = presentation.slides.add_slide(presentation.slide_layouts[CONTENT])
        if title is not None:
            slide.shapes.title.text = title
        if text is not None:
            slide.placeholders[1].text = text
    return saved(presentation)


def edited(data: bytes, change=None, **parts) -> bytes:
    """The package with ``change(name, bytes)`` applied; ``None`` drops a part."""
    result = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(
        result, "w", zipfile.ZIP_DEFLATED
    ) as new:
        for name in old.namelist():
            content = old.read(name)
            content = change(name, content) if change else content
            if content is not None:
                new.writestr(name, content)
        for name, content in parts.get("add", {}).items():
            new.writestr(name, content)
    return result.getvalue()
