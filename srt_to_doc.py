#!/usr/bin/env python3
"""
SRT to DOCX Converter

Converts SRT subtitle files to a formatted Word document (.docx).
Subtitle entries are merged into natural paragraphs with a timecode
appearing only at the start of each paragraph.

Paragraph breaks are triggered by silence gaps between subtitles,
grouping related speech together rather than breaking on every sentence.
"""

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional

from docx import Document
from docx.shared import Pt, RGBColor, Inches


@dataclass
class SubtitleEntry:
    index: int
    start_seconds: float
    end_seconds: float
    text: str


def parse_srt_time(time_str: str) -> float:
    """Convert SRT timecode (HH:MM:SS,mmm) to total seconds."""
    time_str = time_str.replace(',', '.')
    parts = time_str.split(':')
    hours = int(parts[0])
    minutes = int(parts[1])
    sec_parts = parts[2].split('.')
    seconds = int(sec_parts[0])
    millis = int(sec_parts[1]) if len(sec_parts) > 1 else 0
    return hours * 3600 + minutes * 60 + seconds + millis / 1000


def strip_html_tags(text: str) -> str:
    """Remove HTML/XML tags commonly found in SRT files."""
    return re.sub(r'<[^>]+>', '', text)


def clean_text(text: str) -> str:
    """Strip HTML tags and normalise whitespace."""
    text = strip_html_tags(text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def parse_srt(filepath: Path) -> List[SubtitleEntry]:
    """
    Parse an SRT file and return a list of SubtitleEntry objects.

    Tries UTF-8 (with BOM) first, then falls back to Latin-1 so that
    common encodings used by subtitle editors are handled automatically.
    """
    for encoding in ('utf-8-sig', 'latin-1'):
        try:
            content = filepath.read_text(encoding=encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        print(f"Error: Could not decode {filepath} with UTF-8 or Latin-1.", file=sys.stderr)
        sys.exit(1)

    blocks = re.split(r'\n\s*\n', content.strip())
    entries: List[SubtitleEntry] = []

    for block in blocks:
        lines = block.strip().splitlines()
        if len(lines) < 3:
            continue

        # First line: sequence number
        try:
            index = int(lines[0].strip())
        except ValueError:
            continue

        # Second line: timecodes
        time_match = re.match(
            r'(\d{1,2}:\d{2}:\d{2}[,\.]\d{3})\s*-->\s*(\d{1,2}:\d{2}:\d{2}[,\.]\d{3})',
            lines[1].strip(),
        )
        if not time_match:
            continue

        start_seconds = parse_srt_time(time_match.group(1))
        end_seconds = parse_srt_time(time_match.group(2))

        # Remaining lines: subtitle text (may span multiple lines)
        text = ' '.join(clean_text(line) for line in lines[2:] if line.strip())

        if text:
            entries.append(SubtitleEntry(
                index=index,
                start_seconds=start_seconds,
                end_seconds=end_seconds,
                text=text,
            ))

    return entries


def group_into_paragraphs(
    entries: List[SubtitleEntry],
    long_gap: float = 5.0,
    medium_gap: float = 2.0,
    min_words: int = 40,
) -> List[List[SubtitleEntry]]:
    """
    Group subtitle entries into paragraph-sized chunks.

    A new paragraph is started when:
      - The silence gap between two entries exceeds `long_gap` seconds (always),
        OR
      - The silence gap exceeds `medium_gap` seconds AND the current paragraph
        already contains at least `min_words` words.

    This keeps related speech together and only breaks when there is a
    meaningful pause that signals a change of subject or thought.
    """
    if not entries:
        return []

    paragraphs: List[List[SubtitleEntry]] = []
    current: List[SubtitleEntry] = [entries[0]]

    for i in range(1, len(entries)):
        prev = entries[i - 1]
        curr = entries[i]
        gap = curr.start_seconds - prev.end_seconds
        word_count = sum(len(e.text.split()) for e in current)

        if gap > long_gap:
            paragraphs.append(current)
            current = [curr]
        elif gap > medium_gap and word_count >= min_words:
            paragraphs.append(current)
            current = [curr]
        else:
            current.append(curr)

    if current:
        paragraphs.append(current)

    return paragraphs


def format_timecode(seconds: float) -> str:
    """Format a number of seconds as HH:MM:SS."""
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = int(seconds % 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


def create_document(
    paragraphs: List[List[SubtitleEntry]],
    output_path: Path,
    title: Optional[str] = None,
) -> None:
    """
    Write the grouped paragraphs to a formatted .docx file.

    Each paragraph is preceded by a small grey timecode line showing
    when that paragraph begins in the source recording.
    """
    doc = Document()

    # Page margins (1 inch all around)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.25)
        section.right_margin = Inches(1.25)

    # Base body text style
    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(11)

    # Optional document title
    if title:
        heading = doc.add_heading(title, level=1)
        heading.paragraph_format.space_after = Pt(18)

    for para_entries in paragraphs:
        timecode = format_timecode(para_entries[0].start_seconds)

        # --- Timecode line ---
        tc_para = doc.add_paragraph()
        tc_run = tc_para.add_run(timecode)
        tc_run.font.name = 'Calibri'
        tc_run.font.size = Pt(9)
        tc_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        tc_para.paragraph_format.space_before = Pt(14)
        tc_para.paragraph_format.space_after = Pt(1)

        # --- Paragraph body ---
        body_text = ' '.join(e.text for e in para_entries)
        body = doc.add_paragraph(body_text)
        body.paragraph_format.space_before = Pt(0)
        body.paragraph_format.space_after = Pt(4)

    doc.save(output_path)
    print(f"Saved: {output_path}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description='Convert an SRT subtitle file to a formatted Word document (.docx).',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Paragraph grouping is driven by silence gaps between subtitles.
  --gap        Long pause (seconds) — always starts a new paragraph.
  --medium-gap Shorter pause — starts a new paragraph only after
               enough words have accumulated (see --min-words).

Examples:
  %(prog)s interview.srt
  %(prog)s interview.srt -o transcript.docx
  %(prog)s interview.srt --title "Board Meeting 2024-03-01"
  %(prog)s lecture.srt --gap 8 --medium-gap 3 --min-words 60
        """,
    )
    parser.add_argument('input', type=Path, help='Input .srt file')
    parser.add_argument(
        '-o', '--output', type=Path,
        help='Output .docx file (default: same name as input with .docx extension)',
    )
    parser.add_argument(
        '--gap', type=float, default=5.0, metavar='SECONDS',
        help='Silence gap that always triggers a new paragraph (default: 5.0)',
    )
    parser.add_argument(
        '--medium-gap', type=float, default=2.0, metavar='SECONDS',
        help='Shorter gap that triggers a break once --min-words is reached (default: 2.0)',
    )
    parser.add_argument(
        '--min-words', type=int, default=40, metavar='N',
        help='Minimum words before a medium gap can break a paragraph (default: 40)',
    )
    parser.add_argument(
        '--title', type=str, default=None,
        help='Optional title to add at the top of the document',
    )

    args = parser.parse_args()

    if not args.input.exists():
        print(f"Error: File not found: {args.input}", file=sys.stderr)
        sys.exit(1)

    if args.input.suffix.lower() != '.srt':
        print(f"Warning: Input does not have a .srt extension: {args.input}", file=sys.stderr)

    output_path: Path = args.output or args.input.with_suffix('.docx')

    print(f"Parsing: {args.input}")
    entries = parse_srt(args.input)
    if not entries:
        print("Error: No subtitle entries found in the input file.", file=sys.stderr)
        sys.exit(1)
    print(f"  {len(entries)} subtitle entries")

    paragraphs = group_into_paragraphs(
        entries,
        long_gap=args.gap,
        medium_gap=args.medium_gap,
        min_words=args.min_words,
    )
    print(f"  {len(paragraphs)} paragraphs")

    create_document(paragraphs, output_path, title=args.title)


if __name__ == '__main__':
    main()
