"""Makes a large made-up deck for trying the PowerPoint tools (open item 300, LD-1). Kestrel is fictional; nothing real is in it.

    python tools/make_large_deck.py "work/large-deck/Kestrel 400.pptx" --slides 400

Needs python-pptx (the app's own venv has it). The same call always makes the same slides. Beside the deck it writes
"<deck>.json": how many of each thing are in it and every fault put in, by slide, so a check can be held to it.
SmartArt and more masters are added in PowerPoint itself by tools/trial_large_deck.ps1: python-pptx makes neither.
"""
import argparse
import io
import json
import random
import struct
import zlib
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

TOPICS = ("Ground Station Uplink", "Shoreline Survey", "Payload Integration", "Tide Model", "Data Handling", "Launch Window",
          "Crew Training", "Power Budget", "Thermal Control", "Risk Review", "Test Campaign", "Schedule Margin")
CLEAN = (
    "The Kestrel team maps the shore and records each marker before the tide turns",
    "Each reading is checked against the chart, the log, and the tide table",
    "The ground station receives the file within one orbit",
    "Two operators confirm the depth of the channel at every marker",
    "The payload draws less power than the budget allows",
    "Test results feed the next revision of the tide model",
    "The survey boat carries a spare antenna and a second recorder",
    "Schedule margin is held at the end of each phase",
)
# kind (the rule's id in both tools), the words with the fault, the words as they should read
FAULTS = (
    ("doubled", "The team checks the the log at every marker", "The team checks the log at every marker"),
    ("spaces", "The antenna  points at the relay buoy", "The antenna points at the relay buoy"),
    ("banned", "Operators utilize the backup recorder in heavy weather", "Operators use the backup recorder in heavy weather"),
    ("range_dash", "Passes 10-20 cover the northern shore", "Passes 10\u201320 cover the northern shore"),
    ("serial_comma", "The kit holds a chart, a lamp and a radio", "The kit holds a chart, a lamp, and a radio"),
    ("quotes", 'The crew calls this the "slack hour" on the chart', "The crew calls this the \u201cslack hour\u201d on the chart"),
    ("unit_space", "The mast stands 12m above the deck", "The mast stands 12 m above the deck"),
    ("space_punct", "The relay buoy answers twice , then sleeps", "The relay buoy answers twice, then sleeps"),
)


def picture(rng):
    """A small flat PNG, its color by chance."""
    w, h = 320, 180
    row = b"\0" + bytes(rng.randrange(256) for _ in range(3)) * w
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    return io.BytesIO(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                      + chunk(b"IDAT", zlib.compress(row * h)) + chunk(b"IEND", b""))


class Deck:
    def __init__(self, slides):
        self.rng = random.Random(slides)
        self.p = Presentation()
        self.p.slide_width, self.p.slide_height = Inches(13.333), Inches(7.5)
        self.want = slides
        self.faults = []
        self.n = {k: 0 for k in ("tables", "table_cells", "pictures", "groups", "text_boxes", "notes", "hidden", "paragraphs", "words")}
        self.turn = 0

    def words(self, slide, where):
        """The next paragraph: about one in six carries a fault."""
        self.turn += 1
        if self.turn % 6:
            text = self.rng.choice(CLEAN)
        else:
            kind, text, right = FAULTS[self.turn // 6 % len(FAULTS)]
            self.faults.append({"slide": slide, "where": where, "kind": kind, "text": text, "right": right})
        self.count(text)
        return text

    def count(self, text):
        self.n["paragraphs"] += 1
        self.n["words"] += len(text.split())

    def fill(self, frame, texts, size=None):
        """One paragraph for each text; every third has its middle words in bold and color, so a change must keep them."""
        for i, text in enumerate(texts):
            para = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
            parts = [text]
            if i % 3 == 1:
                a = text.find(" ") + 1
                b = text.find(" ", a + 12)
                parts = [text[:a], text[a:b], text[b:]]
            for j, part in enumerate(parts):
                run = para.add_run()
                run.text = part
                if size:
                    run.font.size = Pt(size)
                if j == 1:
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    def make(self):
        layouts = self.p.slide_layouts
        for i in range(1, self.want + 1):
            topic = TOPICS[i % len(TOPICS)]
            kind = i % 8
            divider = i % 40 == 1
            s = self.p.slides.add_slide(layouts[2 if divider else 5 if kind in (3, 5, 6) else 1])
            title = f"{topic}, Part {i // len(TOPICS) + 1}"
            s.shapes.title.text = title
            self.count(title)
            if divider:
                self.fill(s.placeholders[1].text_frame, [self.words(i, "body")])
            elif kind in (3, 5, 6):
                {3: self.table, 5: self.pictures, 6: self.boxes}[kind](s, i)
            else:
                self.fill(s.placeholders[1].text_frame, [self.words(i, "body") for _ in range(6)])
            if i % 3 == 0:
                self.fill(s.notes_slide.notes_text_frame, [self.words(i, "notes") for _ in range(3)])
                self.n["notes"] += 1
            if i % 50 == 0:
                s._element.set("show", "0")
                self.n["hidden"] += 1
        return self

    def table(self, s, i):
        rows, cols = 7, 5
        t = s.shapes.add_table(rows, cols, Inches(0.6), Inches(1.6), Inches(12), Inches(4.5)).table
        for r in range(rows):
            for c in range(cols):
                if r == 0:
                    text = ("Item", "Owner", "Reading", "Limit", "Remark")[c]
                    self.count(text)
                elif c == 4:
                    text = self.words(i, "table")
                else:
                    text = (f"Marker {r}", "Survey", f"{r * 3 + i % 9}.2", str(20 + r))[c]
                    self.count(text)
                self.fill(t.cell(r, c).text_frame, [text], 11)
        self.n["tables"] += 1
        self.n["table_cells"] += rows * cols

    def pictures(self, s, i):
        for k in range(2):
            pic = s.shapes.add_picture(picture(self.rng), Inches(0.8 + 6 * k), Inches(1.7), Inches(5.6))
            if k == 0:
                pic._element.nvPicPr.cNvPr.set("descr", f"Kestrel survey frame {i}")
            self.n["pictures"] += 1
        self.box(s.shapes, i, 0.8, 5.4, 11.5)

    def boxes(self, s, i):
        for k in range(3):
            self.box(s.shapes, i, 0.8 + 4 * k, 1.8, 3.7)
        g = s.shapes.add_group_shape()
        for k in range(2):
            self.box(g.shapes, i, 0.8 + 6 * k, 4.4, 5.5)
        self.n["groups"] += 1

    def box(self, shapes, i, left, top, width):
        b = shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(1.4))
        b.text_frame.word_wrap = True
        self.fill(b.text_frame, [self.words(i, "box"), self.words(i, "box")], 14)
        self.n["text_boxes"] += 1

    def save(self, path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.p.save(str(path))
        kinds = {}
        for f in self.faults:
            kinds[f["kind"]] = kinds.get(f["kind"], 0) + 1
        info = {"slides": self.want, "counts": self.n, "fault_kinds": kinds, "faults": self.faults}
        Path(f"{path}.json").write_text(json.dumps(info, ensure_ascii=False, indent=1), encoding="utf-8")
        return info


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("path", type=Path)
    ap.add_argument("--slides", type=int, default=400)
    a = ap.parse_args()
    info = Deck(a.slides).make().save(a.path)
    print(f"{a.path.name}: {info['slides']} slides, {info['counts']}, faults {info['fault_kinds']}")


if __name__ == "__main__":
    main()
