"""Print a JSON summary of a .pptx deck for the E2E tests.

Each entry carries the 1-based slide number, the OOXML hidden flag (null when
the attribute is absent), the text runs found on the slide, and the notes
paragraphs (null when the slide has no notes part).
"""

import json
import sys

from pptx import Presentation


def notes_of(slide) -> list[str] | None:
    """The notes slide's paragraphs, or None when the slide has no notes part."""
    if not slide.has_notes_slide:
        return None
    return [
        paragraph.text.replace("\v", "\n")
        for paragraph in slide.notes_slide.notes_text_frame.paragraphs
    ]


def texts_of(slide) -> list[str]:
    texts: list[str] = []
    for shape in slide.shapes:
        frame = getattr(shape, "text_frame", None)
        if frame is None:
            continue
        for paragraph in frame.paragraphs:
            text = "".join(run.text for run in paragraph.runs)
            if text:
                texts.append(text)
    return texts


def main() -> int:
    if len(sys.argv) != 2:
        print("usage: inspect_pptx.py <deck.pptx>", file=sys.stderr)
        return 2
    prs = Presentation(sys.argv[1])
    payload = [
        {
            "slide": index,
            "show": slide._element.get("show"),
            "texts": texts_of(slide),
            "notes": notes_of(slide),
        }
        for index, slide in enumerate(prs.slides, start=1)
    ]
    print(json.dumps(payload))
    return 0


if __name__ == "__main__":
    sys.exit(main())
