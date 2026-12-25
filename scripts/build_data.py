#!/usr/bin/env python3
"""Convert course Excel files into JSON and a GitHub Raw manifest."""

from __future__ import annotations

import argparse
import json
import posixpath
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from urllib.parse import quote
from xml.etree import ElementTree


# Keep workbook header aliases and repository settings together for easy edits.
CONFIG = {
    "github_user": "sefakacmaz",
    "github_repo": "sinavlar",
    "branch": "main",
    "input_root": "data",
    "question_headers": ["Soru", "Question", "Soru Metni"],
    "answer_headers": [
        "Doğru Cevap",
        "Dogru Cevap",
        "Doğru Yanıt",
        "Cevap",
        "Answer",
        "Correct Answer",
    ],
    "question_number_headers": ["Soru No", "Soru No.", "Question No", "Question Number"],
    "option_headers": {
        "A": ["A", "Şık A", "Secenek A", "Option A"],
        "B": ["B", "Şık B", "Secenek B", "Option B"],
        "C": ["C", "Şık C", "Secenek C", "Option C"],
        "D": ["D", "Şık D", "Secenek D", "Option D"],
        "E": ["E", "Şık E", "Secenek E", "Option E"],
    },
    "wrong_answer_headers": [
        "Yanlış Cevap 1",
        "Yanlış Cevap 2",
        "Yanlış Cevap 3",
        "Yanlış Cevap 4",
        "Wrong Answer 1",
        "Wrong Answer 2",
        "Wrong Answer 3",
        "Wrong Answer 4",
    ],
}

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OPTION_LABEL = re.compile(r"^\s*([A-E])\s*[\)\].:\-]\s*(.*?)\s*$", re.IGNORECASE)
WRONG_HEADER = re.compile(r"^(?:yanlis|wrong)(?: cevap| answer| secenek| option)?\s*[1-4]$")


def warn(message: str) -> None:
    print(f"[UYARI] {message}", file=sys.stderr)


def normalize_header(value: object) -> str:
    text = str(value or "").strip().lower().replace("ı", "i")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    return " ".join(re.sub(r"[^a-z0-9]+", " ", text).split())


def column_number(reference: str) -> int:
    letters = re.match(r"[A-Z]+", reference.upper())
    if not letters:
        return 0
    result = 0
    for char in letters.group(0):
        result = result * 26 + ord(char) - ord("A") + 1
    return result


def shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ElementTree.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    return ["".join(node.itertext()) for node in root.findall(f"{{{MAIN_NS}}}si")]


def worksheet_paths(archive: zipfile.ZipFile) -> list[str]:
    workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
    relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {
        relation.attrib["Id"]: relation.attrib["Target"]
        for relation in relationships.findall(f"{{{PKG_REL_NS}}}Relationship")
    }
    paths = []
    for sheet in workbook.findall(f".//{{{MAIN_NS}}}sheet"):
        relation_id = sheet.attrib.get(f"{{{DOC_REL_NS}}}id")
        target = targets.get(relation_id)
        if target:
            paths.append(
                target.lstrip("/")
                if target.startswith("/")
                else posixpath.normpath(posixpath.join("xl", target))
            )
    return paths


def read_worksheet(archive: zipfile.ZipFile, path: str, strings: list[str]):
    root = ElementTree.fromstring(archive.read(path))
    rows = []
    for row_node in root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row"):
        cells: dict[int, str] = {}
        for cell in row_node.findall(f"{{{MAIN_NS}}}c"):
            index = column_number(cell.attrib.get("r", ""))
            if not index:
                continue
            kind = cell.attrib.get("t")
            if kind == "inlineStr":
                value = "".join(cell.find(f"{{{MAIN_NS}}}is").itertext()) if cell.find(
                    f"{{{MAIN_NS}}}is"
                ) is not None else ""
            else:
                value_node = cell.find(f"{{{MAIN_NS}}}v")
                value = value_node.text if value_node is not None and value_node.text else ""
                if kind == "s" and value:
                    try:
                        value = strings[int(value)]
                    except (ValueError, IndexError):
                        value = ""
                elif kind == "b":
                    value = "TRUE" if value == "1" else "FALSE"
            cells[index] = value.strip() if isinstance(value, str) else str(value)
        if cells:
            values = [cells.get(index, "") for index in range(1, max(cells) + 1)]
            rows.append((int(row_node.attrib.get("r", len(rows) + 1)), values))
    return rows


def first_populated_sheet(archive: zipfile.ZipFile):
    strings = shared_strings(archive)
    for path in worksheet_paths(archive):
        rows = read_worksheet(archive, path, strings)
        if any(any(value.strip() for value in values) for _, values in rows):
            return rows
    return []


def find_header(rows):
    question_aliases = {normalize_header(value) for value in CONFIG["question_headers"]}
    answer_aliases = {normalize_header(value) for value in CONFIG["answer_headers"]}
    option_aliases = {
        normalize_header(alias)
        for aliases in CONFIG["option_headers"].values()
        for alias in aliases
    }
    wrong_aliases = {normalize_header(value) for value in CONFIG["wrong_answer_headers"]}

    for index, (row_number, values) in enumerate(rows[:20]):
        normalized = [normalize_header(value) for value in values]
        has_question = any(value in question_aliases for value in normalized)
        has_choices = any(
            value in answer_aliases | option_aliases | wrong_aliases
            or WRONG_HEADER.fullmatch(value)
            for value in normalized
        )
        if has_question and has_choices:
            return index, row_number, values
    return None


def match_columns(headers: list[str]):
    normalized = [normalize_header(value) for value in headers]

    def first_match(aliases):
        alias_set = {normalize_header(alias) for alias in aliases}
        return next((index for index, value in enumerate(normalized) if value in alias_set), None)

    result = {
        "question": first_match(CONFIG["question_headers"]),
        "answer": first_match(CONFIG["answer_headers"]),
        "question_number": first_match(CONFIG["question_number_headers"]),
        "options": {
            letter: first_match(aliases)
            for letter, aliases in CONFIG["option_headers"].items()
        },
        "wrong": [],
    }
    wrong_aliases = {normalize_header(value) for value in CONFIG["wrong_answer_headers"]}
    result["wrong"] = [
        index
        for index, value in enumerate(normalized)
        if value in wrong_aliases or WRONG_HEADER.fullmatch(value)
    ]
    return result


def parse_labeled_option(value: str):
    match = OPTION_LABEL.match(value)
    if not match:
        return None, value.strip()
    return match.group(1).upper(), match.group(2).strip()


def row_question(values, columns, headers, source, row_number):
    question_index = columns["question"]
    question = (
        values[question_index].strip()
        if question_index is not None and question_index < len(values)
        else ""
    )
    if not question:
        if any(value.strip() for value in values):
            warn(f"{source} satır {row_number}: soru boş, satır atlandı.")
        return None

    options: dict[str, str] = {}
    conflict = False

    def add_option(letter, text, column_name):
        nonlocal conflict
        if not text:
            return
        if letter in options and options[letter] != text:
            warn(f"{source} satır {row_number}: {letter} seçeneği birden fazla değer içeriyor.")
            conflict = True
        else:
            options[letter] = text

    for letter, index in columns["options"].items():
        if index is not None and index < len(values):
            parsed_letter, text = parse_labeled_option(values[index])
            add_option(parsed_letter or letter, text, headers[index])

    answer_raw = (
        values[columns["answer"]].strip()
        if columns["answer"] is not None and columns["answer"] < len(values)
        else ""
    )
    answer_letter, answer_text = parse_labeled_option(answer_raw)
    if answer_letter:
        add_option(answer_letter, answer_text, headers[columns["answer"]])

    unlabelled_wrong = []
    for index in columns["wrong"]:
        raw = values[index].strip() if index < len(values) else ""
        if not raw:
            continue
        letter, text = parse_labeled_option(raw)
        if letter:
            add_option(letter, text, headers[index])
        else:
            unlabelled_wrong.append(text)

    if not answer_letter and answer_text:
        answer_norm = normalize_header(answer_text)
        answer_letter = next(
            (
                letter
                for letter, text in options.items()
                if normalize_header(text) == answer_norm
            ),
            None,
        )
        if answer_letter is None:
            free_letters = [letter for letter in "ABCDE" if letter not in options]
            if free_letters:
                answer_letter = free_letters[0]
                add_option(answer_letter, answer_text, headers[columns["answer"]])

    for text in unlabelled_wrong:
        free_letters = [letter for letter in "ABCDE" if letter not in options]
        if not free_letters:
            warn(f"{source} satır {row_number}: fazladan yanlış seçenek atlandı.")
            continue
        add_option(free_letters[0], text, "yanlış cevap")

    if conflict:
        warn(f"{source} satır {row_number}: seçenek eşleşmesi belirsiz, satır atlandı.")
        return None
    if not answer_letter or answer_letter not in options:
        warn(f"{source} satır {row_number}: doğru cevap belirlenemedi, satır atlandı.")
        return None
    missing = [letter for letter in "ABCDE" if not options.get(letter)]
    if missing:
        warn(
            f"{source} satır {row_number}: eksik şık {', '.join(missing)}, satır atlandı."
        )
        return None

    return {
        "id": f"{source}:{row_number}",
        "question": question,
        "options": [options[letter] for letter in "ABCDE"],
        "answer": answer_letter,
        "sourceFile": source,
    }


def column_summary(headers, columns):
    matched = []
    for key in ("question", "answer", "question_number"):
        index = columns[key]
        if index is not None:
            matched.append(f"{key}='{headers[index]}'")
    for letter, index in columns["options"].items():
        if index is not None:
            matched.append(f"{letter}='{headers[index]}'")
    matched.extend(f"yanlış='{headers[index]}'" for index in columns["wrong"])
    return ", ".join(matched)


def course_output_path(dist_dir: Path, course_key: str) -> Path:
    parts = course_key.split("/")
    return dist_dir / "courses" / Path(*parts[:-1]) / f"{parts[-1]}.json"


def raw_url(course_key: str) -> str:
    base = (
        f"https://raw.githubusercontent.com/{CONFIG['github_user']}/"
        f"{CONFIG['github_repo']}/{CONFIG['branch']}/dist/courses/"
    )
    encoded = "/".join(quote(part, safe="") for part in course_key.split("/"))
    return base + encoded + ".json"


def build(root: Path, dist_dir: Path) -> int:
    if not root.is_dir():
        raise FileNotFoundError(f"Girdi klasörü bulunamadı: {root}")

    course_data: dict[str, list[dict]] = {}
    for workbook_path in sorted(
        (path for path in root.rglob("*") if path.is_file() and path.suffix.lower() == ".xlsx"),
        key=lambda path: path.as_posix().lower(),
    ):
        relative = workbook_path.relative_to(root)
        if len(relative.parts) < 4:
            warn(f"{relative.as_posix()}: okul/bolum/ders yapısı eksik, dosya atlandı.")
            continue
        course_key = "/".join(relative.parts[:3])
        source = relative.as_posix()
        try:
            with zipfile.ZipFile(workbook_path) as archive:
                rows = first_populated_sheet(archive)
        except (OSError, KeyError, zipfile.BadZipFile, ElementTree.ParseError) as error:
            warn(f"{source}: Excel dosyası okunamadı ({error}), dosya atlandı.")
            continue

        header_info = find_header(rows)
        if header_info is None:
            warn(f"{source}: soru ve cevap başlıkları bulunamadı, dosya atlandı.")
            continue
        header_index, header_row_number, headers = header_info
        columns = match_columns(headers)
        if columns["question"] is None or columns["answer"] is None:
            warn(f"{source}: soru veya cevap sütunu eşleşmedi, dosya atlandı.")
            continue

        print(f"[SÜTUN] {source}: {column_summary(headers, columns)}")
        for row_number, values in rows[header_index + 1 :]:
            if not any(value.strip() for value in values):
                continue
            question = row_question(values, columns, headers, source, row_number)
            if question:
                course_data.setdefault(course_key, []).append(question)

    old_manifest_path = dist_dir / "manifest.json"
    previous_manifest = None
    if old_manifest_path.exists():
        try:
            previous_manifest = json.loads(old_manifest_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as error:
            warn(f"Önceki manifest okunamadı ({error}); sürüm 1 ile başlatılıyor.")

    expected_course_files = {}
    course_urls = {}
    for course_key in sorted(course_data):
        course_data[course_key].sort(key=lambda item: (item["sourceFile"], item["id"]))
        output_path = course_output_path(dist_dir, course_key)
        content = json.dumps(course_data[course_key], ensure_ascii=False, indent=2) + "\n"
        expected_course_files[output_path] = content
        course_urls[course_key] = raw_url(course_key)

    courses_dir = dist_dir / "courses"
    existing_course_files = set(courses_dir.rglob("*.json")) if courses_dir.exists() else set()
    expected_paths = set(expected_course_files)
    files_changed = any(
        not path.exists() or path.read_text(encoding="utf-8") != content
        for path, content in expected_course_files.items()
    )
    stale_paths = existing_course_files - expected_paths
    files_changed = files_changed or bool(stale_paths)

    previous_courses = previous_manifest.get("courses") if isinstance(previous_manifest, dict) else None
    courses_changed = previous_courses != course_urls
    changed = previous_manifest is None or files_changed or courses_changed
    try:
        previous_version = int(previous_manifest.get("version", 0))
    except (AttributeError, TypeError, ValueError):
        previous_version = 0
    version = 1 if previous_version < 1 else previous_version + int(changed)

    for path, content in expected_course_files.items():
        path.parent.mkdir(parents=True, exist_ok=True)
        if not path.exists() or path.read_text(encoding="utf-8") != content:
            path.write_text(content, encoding="utf-8")
    for path in stale_paths:
        path.unlink()

    manifest = {"version": version, "courses": course_urls}
    manifest_content = json.dumps(manifest, ensure_ascii=False, indent=2) + "\n"
    dist_dir.mkdir(parents=True, exist_ok=True)
    if not old_manifest_path.exists() or old_manifest_path.read_text(encoding="utf-8") != manifest_content:
        old_manifest_path.write_text(manifest_content, encoding="utf-8")

    print(f"[TAMAM] {len(course_data)} ders üretildi; manifest sürümü: {version}.")
    return sum(len(questions) for questions in course_data.values())


def main() -> int:
    parser = argparse.ArgumentParser(description="Excel ders dosyalarını JSON'a dönüştürür.")
    parser.add_argument("--root", type=Path, default=Path(CONFIG["input_root"]))
    parser.add_argument("--dist", type=Path, default=Path("dist"))
    args = parser.parse_args()
    try:
        count = build(args.root, args.dist)
    except OSError as error:
        print(f"[HATA] {error}", file=sys.stderr)
        return 1
    print(f"[TAMAM] {count} soru işlendi.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
