from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": WORD_NS}
QUESTION_PREFIX = re.compile(r"^\s*Câu\s*(\d+)\s*[.:]\s*", re.IGNORECASE)
OPTION_PREFIX = re.compile(r"^\s*([A-Ea-e]|[1-5])\s*[.)]\s*")
OPTION_MARKER = re.compile(r"(?<!\w)([A-Ea-e]|[1-5])\s*[.)]\s*")
SETTINGS = (
    ("CAU HOI ON TAP LẦN 1.docx", "lan1", "Ôn tập lần 1"),
    ("CAU HOI ON TAP LẦN 2.docx", "lan2", "Ôn tập lần 2"),
)
LABELS = "ABCDE"


def local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1]


def run_text(run: ET.Element) -> tuple[str, str | None, bool]:
    text_parts: list[str] = []
    for child in run:
        name = local_name(child.tag)
        if name == "t":
            text_parts.append(child.text or "")
        elif name == "br":
            text_parts.append("\n")
        elif name == "tab":
            text_parts.append("\t")

    properties = run.find("w:rPr", NS)
    color = None
    bold = False
    if properties is not None:
        color_node = properties.find("w:color", NS)
        if color_node is not None:
            color = color_node.attrib.get(f"{{{WORD_NS}}}val")
        bold_node = properties.find("w:b", NS)
        bold = bold_node is not None and bold_node.attrib.get(f"{{{WORD_NS}}}val", "1") not in {"0", "false", "off"}

    return "".join(text_parts), color, bold


def read_paragraphs(path: Path) -> list[dict[str, Any]]:
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))

    paragraphs = []
    for paragraph in root.findall(".//w:body/w:p", NS):
        spans = []
        for run in paragraph.findall(".//w:r", NS):
            text, color, bold = run_text(run)
            if text:
                spans.append({"text": text, "color": color, "bold": bold})

        text = "".join(span["text"] for span in spans).strip()
        if text:
            paragraphs.append({
                "text": text,
                "spans": spans,
                "bold": any(span["bold"] for span in spans),
            })
    return paragraphs


def is_red(color: str | None) -> bool:
    if not color or color.lower() == "auto":
        return False
    value = color.lstrip("#").upper()
    if len(value) != 6:
        return False
    try:
        red, green, blue = (int(value[i:i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return False
    return red >= 180 and green <= 100 and blue <= 100


def red_in_range(paragraph: dict[str, Any], start: int, end: int) -> bool:
    offset = 0
    for span in paragraph["spans"]:
        next_offset = offset + len(span["text"])
        if offset < end and next_offset > start and is_red(span["color"]):
            return True
        offset = next_offset
    return False


def strip_question_prefix(text: str) -> tuple[str, int | None]:
    match = QUESTION_PREFIX.match(text)
    if not match:
        return text.strip(), None
    return text[match.end():].strip(), int(match.group(1))


def option_key(label: str) -> str:
    label = label.upper()
    if label.isdigit():
        return LABELS[int(label) - 1]
    return label


def split_inline_options(paragraph: dict[str, Any]) -> tuple[str, list[tuple[str, str, bool]]]:
    text, _ = strip_question_prefix(paragraph["text"])
    markers = list(OPTION_MARKER.finditer(text))

    # Prefer a run of options labelled A-D or 1-4 when they share one paragraph.
    best: list[re.Match[str]] = []
    for index, marker in enumerate(markers):
        first = option_key(marker.group(1))
        if first != "A":
            continue
        sequence = [marker]
        expected = "B"
        for next_marker in markers[index + 1:]:
            key = option_key(next_marker.group(1))
            if key == expected:
                sequence.append(next_marker)
                expected = LABELS[len(sequence)] if len(sequence) < len(LABELS) else ""
            elif key == "A":
                break
        if len(sequence) > len(best):
            best = sequence

    if len(best) < 2:
        # A prompt can have only its first option inline, such as a question ending
        # in "...?a. option". Treat it as an option only at a clear boundary.
        for marker in markers:
            if option_key(marker.group(1)) != "A":
                continue
            prefix = text[:marker.start()]
            if prefix and (prefix[-1].isspace() and "\n" in prefix or prefix[-1] in "?:;\n"):
                best = [marker]
                break

    if not best:
        return paragraph["text"].strip(), []

    question = text[:best[0].start()].strip()
    options = []
    for index, marker in enumerate(best):
        end = best[index + 1].start() if index + 1 < len(best) else len(text)
        raw_value = text[marker.end():end]
        value = raw_value.strip()
        content_start = marker.end() + len(raw_value) - len(raw_value.lstrip())
        content_end = end - (len(raw_value) - len(raw_value.rstrip()))
        prefix_offset = len(paragraph["text"]) - len(text)
        start_in_original = prefix_offset + content_start
        end_in_original = prefix_offset + content_end
        if value:
            options.append((option_key(marker.group(1)), value, red_in_range(paragraph, start_in_original, end_in_original)))
    return question, options


def parse_standalone_option(paragraph: dict[str, Any]) -> tuple[str | None, str]:
    match = OPTION_PREFIX.match(paragraph["text"])
    if not match:
        return None, paragraph["text"].strip()
    return option_key(match.group(1)), paragraph["text"][match.end():].strip()


def prompt_title(text: str) -> bool:
    return text.strip().upper().startswith("CÂU HỎI ÔN TẬP")


def new_question(question: str, source_id: str, source_label: str, original_number: int | None) -> dict[str, Any]:
    return {
        "id": 0,
        "set": source_id,
        "sourceLabel": source_label,
        "sourceQuestionNumber": original_number,
        "question": question.strip(),
        "options": {},
        "answer": None,
    }


def add_option(current: dict[str, Any], key: str | None, value: str, correct: bool) -> None:
    value = value.strip()
    if not value:
        return
    if key is None or key in current["options"]:
        key = next((label for label in LABELS if label not in current["options"]), None)
    if key is None:
        return
    current["options"][key] = value
    if correct:
        if current["answer"] is not None and current["answer"] != key:
            raise ValueError(f"Có nhiều lựa chọn tô đỏ ở câu: {current['question']}")
        current["answer"] = key


def starts_implicit_question(paragraphs: list[dict[str, Any]], index: int, current: dict[str, Any] | None) -> bool:
    if current is None or len(current["options"]) < 4:
        return False
    text = paragraphs[index]["text"].strip()
    if not text.endswith(("?", ":", ";")):
        return False
    if index + 1 >= len(paragraphs):
        return False
    next_text = paragraphs[index + 1]["text"]
    return OPTION_PREFIX.match(next_text) is not None


def parse_question_set(path: Path, source_id: str, source_label: str) -> list[dict[str, Any]]:
    paragraphs = read_paragraphs(path)
    questions = []
    current = None

    def finish_current() -> None:
        nonlocal current
        if current is not None:
            if current["question"] and current["options"]:
                questions.append(current)
            current = None

    for index, paragraph in enumerate(paragraphs):
        text = paragraph["text"].strip()
        if prompt_title(text):
            continue

        cleaned, original_number = strip_question_prefix(text)
        inline_question, inline_options = split_inline_options(paragraph)
        option_label, option_text = parse_standalone_option(paragraph)
        is_question = (
            paragraph["bold"] and option_label is None
        ) or bool(inline_options and inline_question.strip() and inline_question.strip() != text)
        if starts_implicit_question(paragraphs, index, current):
            is_question = True

        if is_question:
            if current is not None and not current["options"] and paragraph["bold"]:
                current["question"] = f"{current['question']} {cleaned}".strip()
                continue
            finish_current()
            question_text = inline_question if inline_options else cleaned
            current = new_question(question_text, source_id, source_label, original_number)
            for key, value, correct in inline_options:
                add_option(current, key, value, correct)
            continue

        if current is None:
            continue

        if inline_options:
            for key, value, correct in inline_options:
                add_option(current, key, value, correct)
            continue

        if option_label is None and current["options"]:
            previous_key = next(reversed(current["options"]))
            previous_text = current["options"][previous_key]
            same_color_continuation = (
                red_in_range(paragraph, 0, len(text)) == (current["answer"] == previous_key)
                and text[:1].islower()
                and not previous_text.endswith((".", "?", "!", ";", ":"))
            )
            if same_color_continuation:
                current["options"][previous_key] = f"{previous_text} {text}".strip()
                continue

        add_option(current, option_label, option_text, red_in_range(paragraph, 0, len(text)))

    finish_current()

    for question in questions:
        if len(question["options"]) < 4:
            raise ValueError(f"Câu có ít hơn 4 lựa chọn trong {path.name}: {question}")
        if question["answer"] is None:
            raise ValueError(f"Không tìm được lựa chọn tô đỏ trong {path.name}: {question['question']}")
    return questions


def main() -> None:
    questions = []
    set_counts = {}
    for filename, source_id, source_label in SETTINGS:
        parsed = parse_question_set(ROOT / filename, source_id, source_label)
        set_counts[source_label] = len(parsed)
        questions.extend(parsed)

    for index, question in enumerate(questions, start=1):
        question["id"] = index

    data = {
        "title": "Ôn tập Giáo dục Quốc phòng và An ninh",
        "subtitle": "Trắc nghiệm từ bộ câu hỏi ôn tập lần 1 và lần 2",
        "source": "Bộ câu hỏi ôn tập",
        "notes": "Đáp án được nhận diện từ phương án tô đỏ trong tài liệu Word gốc.",
        "sets": [
            {"id": source_id, "label": source_label, "count": set_counts[source_label]}
            for _, source_id, source_label in SETTINGS
        ],
        "summary": {"total": len(questions), **set_counts},
        "questions": questions,
    }

    output_path = ROOT / "questions.json"
    output_path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Generated {output_path} with {len(questions)} questions.")
    for label, count in set_counts.items():
        print(f"{label}: {count}")


if __name__ == "__main__":
    main()
