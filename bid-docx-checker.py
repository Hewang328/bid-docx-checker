import argparse
import csv
import os
import shutil
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET

import pywintypes
import win32com.client as win32


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
PKG_NS = {"pkg": "http://schemas.microsoft.com/office/2006/xmlPackage"}

WD_GOTO_PAGE = 1
WD_GOTO_ABSOLUTE = 1
WD_STATISTIC_LINES = 1
WD_STATISTIC_PAGES = 2
WD_ACTIVE_END_PAGE_NUMBER = 3
WD_FIRST_CHARACTER_LINE_NUMBER = 10

CHINESE_PUNCT = {
    "\uFF0C",
    "\u3002",
    "\uFF01",
    "\uFF1F",
    "\uFF1A",
    "\uFF1B",
    "\u3001",
    "\uFF08",
    "\uFF09",
    "\u3010",
    "\u3011",
    "\u300A",
    "\u300B",
    "\u201C",
    "\u201D",
    "\u2018",
    "\u2019",
    "\u2014",
    "\u2026",
    "\u00B7",
    "\u300C",
    "\u300D",
    "\u300E",
    "\u300F",
    "\u3008",
    "\u3009",
}

SKIP_CHARS = {"\r", "\n", "\x07"}
RESYNC_LOOKAHEAD = 24
RESYNC_ANCHOR_MATCHES = 2

BAR_FILL = "\u2588"


class ConsoleProgress:
    """Single-line progress bar: [########          ]  42%

    Filled part is drawn with block characters, the rest stays blank so the
    black console background shows through as the "empty" half of the box.
    Falls back to one line per 10% when the output is redirected.
    """

    def __init__(self, total, stream=None, enabled=None):
        self.total = max(int(total), 0)
        self.stream = stream if stream is not None else sys.stdout
        self.enabled = self._is_rewritable() if enabled is None else bool(enabled)
        self.width = self._bar_width()
        self.last_percent = -1
        self.last_decile = -1
        self.dirty = False

    def _is_rewritable(self):
        try:
            return bool(self.stream.isatty())
        except Exception:
            return False

    def _bar_width(self):
        columns = 80
        if self.enabled:
            try:
                columns = shutil.get_terminal_size((80, 24)).columns
            except Exception:
                columns = 80
        return max(10, min(40, columns - 12))

    def _ratio(self, done):
        if self.total <= 0:
            return 1.0
        return min(max(done / self.total, 0.0), 1.0)

    def _percent(self, done):
        if self.total <= 0 or done >= self.total:
            return 100
        return min(99, int(self._ratio(done) * 100))

    def render(self, done):
        percent = self._percent(done)
        if percent >= 100:
            filled = self.width
        else:
            filled = int(self._ratio(done) * self.width)
        bar = BAR_FILL * filled + " " * (self.width - filled)
        return "[{}] {:3d}%".format(bar, percent)

    def clear(self):
        if not self.enabled or not self.dirty:
            return
        self.stream.write("\r" + " " * (self.width + 7) + "\r")
        self.stream.flush()
        self.dirty = False

    def update(self, done):
        percent = self._percent(done)
        if self.enabled:
            if percent == self.last_percent:
                return
            self.last_percent = percent
            self.stream.write("\r" + self.render(done))
            self.stream.flush()
            self.dirty = True
            return

        decile = percent // 10
        if decile < 1 or decile == self.last_decile:
            return
        self.last_decile = decile
        self.last_percent = percent
        self.stream.write(self.render(done) + "\n")

    def finish(self, done=None):
        done = self.total if done is None else done
        percent = self._percent(done)
        if self.enabled:
            self.stream.write("\r" + self.render(done) + "\n")
            self.stream.flush()
            self.dirty = False
        elif percent == 100 and self.last_percent == 100:
            return
        else:
            self.stream.write(self.render(done) + "\n")


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def is_non_chinese_punct(ch: str) -> bool:
    return len(ch) == 1 and unicodedata.category(ch).startswith("P") and ch not in CHINESE_PUNCT


def is_punct(text: str, idx: int) -> bool:
    if idx < 0 or idx >= len(text):
        return False
    ch = text[idx]
    if ch in SKIP_CHARS:
        return False
    if ch == "." and is_decimal_point(text, idx):
        return False
    return len(ch) == 1 and unicodedata.category(ch).startswith("P")


def has_adjacent_punct(text: str, idx: int) -> bool:
    return is_punct(text, idx) and (is_punct(text, idx - 1) or is_punct(text, idx + 1))


def has_space(text: str) -> bool:
    return any(ch in {" ", "\u00A0", "\u3000"} for ch in text)


def is_blank_paragraph(text: str) -> bool:
    return text.strip(" \t\r\n\x07\u00A0\u3000") == ""


def normalize_paragraph_text(text: str) -> str:
    return (text or "").replace("\r", "").replace("\x07", "")


def is_decimal_point(text: str, idx: int) -> bool:
    if idx <= 0 or idx >= len(text) - 1 or text[idx] != ".":
        return False
    return text[idx - 1].isdigit() and text[idx + 1].isdigit()


def iter_run_elements(node):
    for child in list(node):
        name = local_name(child.tag)
        if name == "r":
            yield child
        else:
            yield from iter_run_elements(child)


def text_of_run(run) -> str:
    parts = []
    for node in list(run):
        name = local_name(node.tag)
        if name == "t":
            parts.append(node.text or "")
        elif name == "tab":
            parts.append("\t")
        elif name in {"br", "cr"}:
            parts.append("\n")
        elif name == "noBreakHyphen":
            parts.append("\u2011")
        elif name == "softHyphen":
            parts.append("\u00AD")
    return "".join(parts)


def extract_paragraph_items(docx_path):
    with zipfile.ZipFile(docx_path) as zf:
        with zf.open("word/document.xml") as f:
            root = ET.parse(f).getroot()

    body = root.find("w:body", NS)
    if body is None:
        return []

    return [paragraph_item_from_node(para) for para in body.iterfind(".//w:p", NS)]


def paragraph_item_from_node(para):
    runs = []
    text_parts = []
    for run in iter_run_elements(para):
        run_text = text_of_run(run)
        if run_text:
            runs.append(run_text)
            text_parts.append(run_text)
    return {"text": "".join(text_parts), "runs": runs}


def extract_word_open_xml_paragraph_item(flat_xml: str):
    root = ET.fromstring(flat_xml)
    part = None
    pkg_name = "{http://schemas.microsoft.com/office/2006/xmlPackage}name"
    for child in list(root):
        if local_name(child.tag) != "part":
            continue
        if child.attrib.get(pkg_name) == "/word/document.xml":
            part = child
            break

    if part is None or not list(part):
        return None

    xml_data = list(part)[0]
    para = xml_data.find(".//w:p", NS)
    if para is None:
        return None
    return paragraph_item_from_node(para)


def safe_info(rng, code) -> str:
    try:
        return str(int(rng.Information(code)))
    except Exception:
        return ""


def has_bold(font) -> bool:
    try:
        return font.Bold in (-1, True)
    except Exception:
        return False


def has_italic(font) -> bool:
    try:
        return font.Italic in (-1, True)
    except Exception:
        return False


def has_underline(font) -> bool:
    try:
        return font.Underline not in (0, None)
    except Exception:
        return False


def has_color(font) -> bool:
    try:
        color = font.Color
        color_index = font.ColorIndex
    except Exception:
        return False
    return color not in (0, -16777216, None) or color_index not in (0, None)


def detect_format_issues(rng):
    issues = []
    try:
        font = rng.Font
    except Exception:
        return issues

    if has_bold(font):
        issues.append("加粗")
    if has_color(font):
        issues.append("加色")
    if has_italic(font):
        issues.append("倾斜")
    if has_underline(font):
        issues.append("下划线")
    return issues


def row(page, line, location, issues, content):
    return [page, line, location, "、".join(issues), content]


def word_paragraphs(doc):
    return [doc.Paragraphs.Item(i) for i in range(1, int(doc.Paragraphs.Count) + 1)]


def word_paragraph(doc, index):
    return doc.Paragraphs.Item(index + 1)


def paragraph_excerpt(text: str, limit: int = 40) -> str:
    text = (text or "").replace("\n", " ").replace("\r", " ").replace("\x07", " ").strip()
    if len(text) <= limit:
        return text
    return text[:limit] + "..."


def start_word():
    word = win32.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    return word


def open_document(word, doc_path):
    doc = word.Documents.Open(doc_path, ReadOnly=True)
    doc.Repaginate()
    return doc


def safe_close_doc(doc):
    if doc is None:
        return
    try:
        doc.Close(False)
    except Exception:
        pass


def safe_quit_word(word):
    if word is None:
        return
    try:
        word.Quit()
    except Exception:
        pass


def find_resync(word_texts, xml_texts, word_idx, xml_idx):
    best = None

    for word_skip in range(0, RESYNC_LOOKAHEAD + 1):
        for xml_skip in range(0, RESYNC_LOOKAHEAD + 1):
            if word_skip == 0 and xml_skip == 0:
                continue

            next_word = word_idx + word_skip
            next_xml = xml_idx + xml_skip
            if next_word >= len(word_texts) or next_xml >= len(xml_texts):
                continue

            matches = 0
            probe_word = next_word
            probe_xml = next_xml
            while probe_word < len(word_texts) and probe_xml < len(xml_texts):
                if word_texts[probe_word] != xml_texts[probe_xml]:
                    break
                matches += 1
                if matches >= RESYNC_ANCHOR_MATCHES:
                    score = word_skip + xml_skip
                    candidate = (score, max(word_skip, xml_skip), word_skip, xml_skip)
                    if best is None or candidate < best:
                        best = candidate
                    break
                probe_word += 1
                probe_xml += 1

    if best is None:
        return None

    return best[2], best[3]


def page_line_count(doc, page_num):
    page_start = doc.GoTo(What=WD_GOTO_PAGE, Which=WD_GOTO_ABSOLUTE, Count=page_num)
    start = int(page_start.Start)
    try:
        next_start = doc.GoTo(What=WD_GOTO_PAGE, Which=WD_GOTO_ABSOLUTE, Count=page_num + 1)
        end = int(next_start.Start)
    except Exception:
        end = int(doc.Content.End)

    if end <= start:
        return 0

    page_range = doc.Range(start, end)
    try:
        return int(page_range.ComputeStatistics(WD_STATISTIC_LINES))
    except Exception:
        return 0


def scan_page_line_counts(doc):
    rows = []
    try:
        total_pages = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
    except Exception:
        total_pages = 0

    for page_num in range(1, total_pages + 1):
        lines = page_line_count(doc, page_num)
        if lines != 23:
            rows.append([str(page_num), "", "整页", f"页行数不是23行(实际{lines})", ""])
    return rows


def scan_paragraph_fast(doc, word_para, xml_para):
    para_range = word_para.Range
    if normalize_paragraph_text(para_range.Text) != xml_para["text"]:
        return None
    return scan_paragraph_runs(doc, para_range, xml_para)


def scan_paragraph_runs(doc, para_range, para_item):
    rows = []
    para_start = int(para_range.Start)
    xml_text = para_item["text"]

    try:
        in_table = bool(para_range.Information(12))
    except Exception:
        in_table = False

    location = "表格" if in_table else "正文"

    if is_blank_paragraph(xml_text):
        rows.append(
            row(
                safe_info(para_range, WD_ACTIVE_END_PAGE_NUMBER),
                safe_info(para_range, WD_FIRST_CHARACTER_LINE_NUMBER),
                location,
                ["段落前后不设置空行"],
                "",
            )
        )
        return rows

    offset = 0
    for run_text in para_item["runs"]:
        run_start = para_start + offset
        run_end = run_start + len(run_text)
        run_range = doc.Range(run_start, run_end)

        issues = detect_format_issues(run_range)
        if has_space(run_text):
            issues.append("文字内容不得有空格")
        if issues:
            rows.append(
                row(
                    safe_info(run_range, WD_ACTIVE_END_PAGE_NUMBER),
                    safe_info(run_range, WD_FIRST_CHARACTER_LINE_NUMBER),
                    location,
                    issues,
                    run_text,
                )
            )

        for idx, ch in enumerate(run_text):
            text_idx = offset + idx
            issues = []
            if is_non_chinese_punct(ch) and not (ch == "." and is_decimal_point(xml_text, text_idx)):
                issues.append("非中文标点")
            if has_adjacent_punct(xml_text, text_idx):
                issues.append("标点连续使用")
            if not issues:
                continue
            ch_range = doc.Range(run_start + idx, run_start + idx + 1)
            rows.append(
                row(
                    safe_info(ch_range, WD_ACTIVE_END_PAGE_NUMBER),
                    safe_info(ch_range, WD_FIRST_CHARACTER_LINE_NUMBER),
                    location,
                    issues,
                    ch,
                )
            )

        offset += len(run_text)

    return rows


def scan_paragraph_charwise(doc, word_para):
    rows = []
    para_range = word_para.Range
    try:
        in_table = bool(para_range.Information(12))
    except Exception:
        in_table = False

    location = "表格" if in_table else "正文"
    text = normalize_paragraph_text(para_range.Text)
    start = int(para_range.Start)

    if is_blank_paragraph(text):
        rows.append(
            row(
                safe_info(para_range, WD_ACTIVE_END_PAGE_NUMBER),
                safe_info(para_range, WD_FIRST_CHARACTER_LINE_NUMBER),
                location,
                ["段落前后不设置空行"],
                "",
            )
        )
        return rows

    for idx, ch in enumerate(text):
        if ch in SKIP_CHARS:
            continue
        ch_range = doc.Range(start + idx, start + idx + 1)
        issues = detect_format_issues(ch_range)
        if is_non_chinese_punct(ch) and not (ch == "." and is_decimal_point(text, idx)):
            issues.append("非中文标点")
        if has_adjacent_punct(text, idx):
            issues.append("标点连续使用")
        if ch in {" ", "\u00A0", "\u3000"}:
            issues.append("文字内容不得有空格")
        if issues:
            rows.append(
                row(
                    safe_info(ch_range, WD_ACTIVE_END_PAGE_NUMBER),
                    safe_info(ch_range, WD_FIRST_CHARACTER_LINE_NUMBER),
                    location,
                    issues,
                    ch,
                )
            )
    return rows


def scan_paragraph_fallback(doc, word_para):
    para_range = word_para.Range
    word_text = normalize_paragraph_text(para_range.Text)
    try:
        para_item = extract_word_open_xml_paragraph_item(para_range.WordOpenXML)
    except Exception:
        para_item = None

    if para_item is not None and para_item["text"] == word_text:
        return scan_paragraph_runs(doc, para_range, para_item)
    return scan_paragraph_charwise(doc, word_para)


def main() -> int:
    parser = argparse.ArgumentParser(description="Scan a Word document.")
    parser.add_argument("docx", nargs="?", help="Path to the .docx file")
    args = parser.parse_args()

    doc_path = args.docx or input("Enter Word path: ").strip('"').strip()
    doc_path = os.path.abspath(doc_path)
    if not os.path.exists(doc_path):
        print(f"File not found: {doc_path}")
        return 1

    out_path = os.path.splitext(doc_path)[0] + "_scan_report.csv"
    incomplete_out_path = os.path.splitext(doc_path)[0] + "_scan_report_INCOMPLETE.csv"
    print(f"Opening: {doc_path}")
    print("Reading DOCX structure...")

    try:
        xml_paragraphs = extract_paragraph_items(doc_path)
    except Exception as exc:
        print("Failed to read DOCX structure.")
        print(exc)
        return 1

    print(f"Paragraphs: {len(xml_paragraphs)}")
    print("Starting Microsoft Word...")

    word = None
    try:
        word = start_word()
    except Exception as exc:
        print("Cannot start Microsoft Word.")
        print(exc)
        return 1

    doc = None
    rows = []
    progress = None
    try:
        doc = open_document(word, doc_path)
        word_texts = [normalize_paragraph_text(word_paragraph(doc, i).Range.Text) for i in range(int(doc.Paragraphs.Count))]
        xml_texts = [item["text"] for item in xml_paragraphs]

        if len(xml_paragraphs) != len(word_texts):
            print(f"Warning: XML paragraphs={len(xml_paragraphs)}, Word paragraphs={len(word_texts)}")
            print("Scanning all Word paragraphs and auto-resyncing when possible.")

        fast_ok = 0
        fallback_ok = 0
        resync_ok = 0
        skipped_xml = 0

        print("Scanning...")
        rows.extend(scan_page_line_counts(doc))

        word_idx = 0
        xml_idx = 0
        total = len(word_texts)
        progress = ConsoleProgress(total)
        disconnect_retries = 0
        while word_idx < total:
            progress.update(word_idx)

            try:
                current_para = word_paragraph(doc, word_idx)

                if xml_idx < len(xml_paragraphs):
                    fast_rows = scan_paragraph_fast(doc, current_para, xml_paragraphs[xml_idx])
                    if fast_rows is not None:
                        rows.extend(fast_rows)
                        fast_ok += 1
                        word_idx += 1
                        xml_idx += 1
                        disconnect_retries = 0
                        continue

                    resync = find_resync(word_texts, xml_texts, word_idx, xml_idx)
                    if resync is not None:
                        word_skip, xml_skip = resync
                        for offset in range(word_skip):
                            rows.extend(scan_paragraph_fallback(doc, word_paragraph(doc, word_idx + offset)))
                            fallback_ok += 1
                        word_idx += word_skip
                        xml_idx += xml_skip
                        skipped_xml += xml_skip
                        resync_ok += 1
                        disconnect_retries = 0
                        continue

                rows.extend(scan_paragraph_fallback(doc, current_para))
                fallback_ok += 1
                word_idx += 1
                disconnect_retries = 0
            except pywintypes.com_error as exc:
                excerpt = paragraph_excerpt(word_texts[word_idx]) if word_idx < len(word_texts) else ""
                progress.clear()
                print(f"Word COM disconnected at paragraph {word_idx + 1}/{total}.")
                if excerpt:
                    print(f"Paragraph excerpt: {excerpt}")
                print(exc)

                safe_close_doc(doc)
                safe_quit_word(word)
                doc = None
                word = None

                if disconnect_retries >= 1:
                    raise RuntimeError(
                        f"Scan incomplete: Word COM disconnected twice at paragraph {word_idx + 1}/{total}. "
                        "No paragraph was skipped."
                    ) from exc

                print("Restarting Microsoft Word and retrying current paragraph...")
                disconnect_retries += 1

                try:
                    word = start_word()
                    doc = open_document(word, doc_path)
                except Exception as reopen_exc:
                    print("Cannot reopen Microsoft Word after disconnect.")
                    print(reopen_exc)
                    break

        progress.finish(word_idx)

        rows.sort(
            key=lambda x: (
                int(x[0]) if str(x[0]).isdigit() else 10**9,
                int(x[1]) if str(x[1]).isdigit() else 10**9,
                x[2],
                x[3],
                x[4],
            )
        )

        with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["页码", "行号", "位置", "问题", "内容"])
            writer.writerows(rows)

        print(f"Fast paragraphs: {fast_ok}")
        print(f"Fallback paragraphs: {fallback_ok}")
        print(f"Resync operations: {resync_ok}")
        print(f"Skipped XML paragraphs: {skipped_xml}")
        print(f"Rows: {len(rows)}")
        print(f"Saved to: {out_path}")
        return 0
    except Exception as exc:
        if progress is not None:
            progress.clear()
        print("Scan failed.")
        print(exc)
        if rows:
            try:
                with open(incomplete_out_path, "w", encoding="utf-8-sig", newline="") as f:
                    writer = csv.writer(f)
                    writer.writerow(["页码", "行号", "位置", "问题", "内容"])
                    writer.writerows(rows)
                print(f"Incomplete report saved to: {incomplete_out_path}")
            except Exception as save_exc:
                print("Failed to save incomplete report.")
                print(save_exc)
        return 1
    finally:
        safe_close_doc(doc)
        safe_quit_word(word)


if __name__ == "__main__":
    raise SystemExit(main())
