"""Optional Windows PowerPoint export for a newly generated PPTX, in a child process."""

import json
import sys
from pathlib import Path


def export(source, target):
    if source.suffix.lower() != ".pptx" or target.suffix.lower() != ".pdf":
        raise ValueError("Expected a PPTX input and a PDF output")
    if not source.is_file() or target.exists():
        raise ValueError("Input missing or output already exists")
    try:
        from comtypes.client import CreateObject
    except ImportError as exc:
        raise RuntimeError("Windows PowerPoint export requires comtypes") from exc

    office = CreateObject("PowerPoint.Application", dynamic=True)
    doc = office.Presentations.Open(str(source), -1, 0, 0)
    try:
        counts = dict(
            renderer="PowerPoint " + str(office.Version),
            pages=doc.Slides.Count,
            native_tables=0,
            pictures=0,
            text_shapes=0,
            notes=0,
        )
        for i in range(1, counts["pages"] + 1):
            slide = doc.Slides.Item(i)
            for j in range(1, slide.Shapes.Count + 1):
                obj = slide.Shapes.Item(j)
                counts["native_tables"] += int(bool(obj.HasTable))
                if obj.Type == 13 or (
                    obj.Type == 14 and obj.PlaceholderFormat.ContainedType == 13
                ):
                    counts["pictures"] += 1
                if obj.HasTextFrame and obj.TextFrame.HasText:
                    counts["text_shapes"] += 1
            notes = slide.NotesPage.Shapes
            for j in range(1, notes.Count + 1):
                obj = notes.Item(j)
                if (
                    obj.Type == 14
                    and obj.PlaceholderFormat.Type == 2
                    and obj.TextFrame.HasText
                ):
                    counts["notes"] += 1
        doc.SaveAs(str(target), 32)
        return counts
    finally:
        doc.Close()


if __name__ == "__main__":
    try:
        print(
            json.dumps(export(Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()))
        )
    except Exception as error:
        sys.exit(str(error))
