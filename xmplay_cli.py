"""
XMPlay Library CLI Exporter
Использование: python xmplay_cli.py [
"""

import os
import sys
import argparse
import struct
import csv
import re
from datetime import datetime, timezone
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

_WIN_ABS_PATH_RE = re.compile(r"^[A-Za-z]:[\\/]")
_WIN_UNC_PATH_RE = re.compile(r"^\\\\")
_WIN_ABS_PATH_ANYWHERE_RE = re.compile(r"(?i)([A-Za-z]:[\\/]|\\\\\\\\)")

def clean_string(value):
    if not isinstance(value, str):
        return str(value) if value is not None else ""
    cleaned = ''.join(c for c in value if (32 <= ord(c) <= 126) or (ord(c) >= 1024 and ord(c) <= 1114111))
    return ' '.join(cleaned.split()).strip()

def utf8_writable(s: str) -> str:
    """Strip lone surrogates so strings can be encoded as UTF-8 (CSV/XML/Excel)."""
    if not s:
        return s
    return "".join(c if not (0xD800 <= ord(c) <= 0xDFFF) else "\ufffd" for c in s)

def looks_like_windows_path(s: str) -> bool:
    if not s:
        return False
    return bool(_WIN_ABS_PATH_RE.match(s) or _WIN_UNC_PATH_RE.match(s))

def strip_garbage_prefix_to_path(s: str) -> str:
    if not s:
        return ""
    m = _WIN_ABS_PATH_ANYWHERE_RE.search(s)
    return s[m.start():] if m else s

def fix_mojibake_cp1251_utf8(s: str):
    """
    Repair classic mojibake: UTF-8 bytes decoded as cp1251 (e.g. 'РњСѓ...' -> 'Му...').
    """
    if not s:
        return None
    if ("Р" not in s and "С" not in s) or len(s) < 4:
        return None
    try:
        repaired = s.encode("cp1251", errors="strict").decode("utf-8", errors="strict")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return None
    return repaired if repaired and repaired != s else None

_AUDIO_EXT = ('.mp3', '.flac', '.wav', '.ogg', '.m4a', '.wma', '.aac')

# After Type: skip trailing 0x00 bytes, then fixed little-endian tail (see parse).
RECORD_BINARY_TAIL = 22

def upgrade_path_mojibake(filepath: str) -> str:
    """If path is already drive/UNC-valid but folders are cp1251 mojibake, repair whole path."""
    if not filepath or ("Р" not in filepath and "С" not in filepath):
        return filepath
    r = fix_mojibake_cp1251_utf8(filepath)
    if not r:
        return filepath
    r = strip_garbage_prefix_to_path(clean_string(r))
    if not looks_like_windows_path(r) or not any(ext in r.lower() for ext in _AUDIO_EXT):
        return filepath
    return r

def extract_filename(path):
    if not path:
        return ""
    if '/' in path:
        return path.split('/')[-1]
    elif '\\' in path:
        return path.split('\\')[-1]
    return path

def normalize_path(path):
    if not path:
        return ""
    path = str(path)
    path = os.path.expandvars(path)
    try:
        path = os.path.normpath(path)
    except:
        pass
    path = path.lower().replace('\\', '/').strip().strip('"').strip("'")
    while '//' in path:
        path = path.replace('//', '/')
    return path

def decode_string_with_null(data, start_pos, *, hint=None):
    if start_pos >= len(data):
        return "", start_pos
    end_pos = start_pos
    while end_pos < len(data) and data[end_pos] != 0:
        end_pos += 1
    raw_bytes = data[start_pos:end_pos]
    next_pos = end_pos + 1 if end_pos < len(data) and data[end_pos] == 0 else end_pos
    if not raw_bytes:
        return "", next_pos

    def _postprocess(decoded: str) -> str:
        cleaned = utf8_writable(clean_string(decoded))
        if hint == "path":
            cleaned = strip_garbage_prefix_to_path(cleaned)
        return cleaned

    try:
        decoded = raw_bytes.decode("utf-8", errors="replace")
        cleaned = _postprocess(decoded)
        if cleaned:
            if hint != "path" or looks_like_windows_path(cleaned):
                return cleaned, next_pos
            repaired = fix_mojibake_cp1251_utf8(cleaned)
            if repaired:
                repaired = _postprocess(repaired)
                if looks_like_windows_path(repaired):
                    return repaired, next_pos
    except Exception:
        pass

    encodings = ["windows-1251", "cp1251"] if hint == "path" else ["windows-1251", "cp1251", "latin-1"]
    for encoding in encodings:
        try:
            decoded = raw_bytes.decode(encoding)
            cleaned = _postprocess(decoded)
            if not cleaned:
                continue
            if hint == "path":
                if looks_like_windows_path(cleaned):
                    return cleaned, next_pos
                repaired = fix_mojibake_cp1251_utf8(cleaned)
                if repaired:
                    repaired = _postprocess(repaired)
                    if looks_like_windows_path(repaired):
                        return repaired, next_pos
                continue
            return cleaned, next_pos
        except Exception:
            continue

    try:
        decoded = raw_bytes.decode("utf-8", errors="replace")
        cleaned = _postprocess(decoded)
        return cleaned, next_pos
    except Exception:
        return "", next_pos

def find_rating(data, start_pos, end_pos=None):
    """
    Legacy heuristic (byte before 0x2E is often 0x69 from library-since uint32).
    Used only when RECORD_BINARY_TAIL marker 0x2E at +20 is missing.
    """
    if end_pos is None:
        end_pos = min(start_pos + 100, len(data))
    for i in range(start_pos, end_pos - 2):
        if data[i] == 0x69 and data[i + 1] == 0x2E and 0 <= data[i + 2] <= 5:
            return data[i + 2], i + 3
    return 0, start_pos

def parse_pls_file(pls_path):
    lengths = {}
    if not os.path.exists(pls_path):
        return lengths
    try:
        with open(pls_path, 'r', encoding='utf-8-sig') as f:
            content = f.read()
    except:
        try:
            with open(pls_path, 'r', encoding='windows-1251') as f:
                content = f.read()
        except:
            return lengths
    lines = content.split('\n')
    file_dict, length_dict = {}, {}
    for line in lines:
        line = line.strip()
        if not line or line.startswith(';') or line.startswith('#'):
            continue
        if line.lower().startswith('file'):
            if '=' in line:
                key, value = line.split('=', 1)
                num = key[4:].strip()
                if num.isdigit():
                    file_dict[num] = value.strip()
        elif line.lower().startswith('length'):
            if '=' in line:
                key, value = line.split('=', 1)
                num = key[6:].strip()
                if num.isdigit():
                    try:
                        length_dict[num] = int(float(value.strip()))
                    except:
                        pass
    for num in file_dict:
        if num in length_dict:
            path = file_dict[num]
            lengths[normalize_path(path)] = {
                'length': length_dict[num],
                'original': path,
                'filename': extract_filename(path)
            }
    return lengths

def find_length_for_track(track_path, length_dict):
    if not track_path or not length_dict:
        return 0
    normalized_track = normalize_path(track_path)
    if normalized_track in length_dict:
        return length_dict[normalized_track]['length']
    if '%' in track_path:
        expanded = normalize_path(os.path.expandvars(track_path))
        if expanded in length_dict:
            return length_dict[expanded]['length']
    track_filename = extract_filename(track_path).lower()
    for info in length_dict.values():
        if track_filename == info['filename'].lower():
            return info['length']
    return 0

def format_duration(seconds):
    try:
        seconds = int(seconds)
        return f"{seconds // 60:02d}:{seconds % 60:02d}" if seconds > 0 else "00:00"
    except:
        return "00:00"

def format_unix_local(ts: int) -> str:
    if ts is None or ts == 0:
        return ""
    try:
        return (
            datetime.fromtimestamp(int(ts), tz=timezone.utc)
            .astimezone()
            .strftime("%Y-%m-%d %H:%M:%S")
        )
    except (OSError, ValueError, OverflowError):
        return ""

def skip_field_padding(data, pos):
    """Optional extra null byte(s) between null-terminated strings in library records."""
    if pos + 1 < len(data) and data[pos] == 0 and data[pos + 1] == 0:
        return pos + 2
    if pos < len(data) and data[pos] == 0:
        return pos + 1
    return pos

def parse_track_structure(data, start_pos, length_dict):
    pos = start_pos
    filepath, pos = decode_string_with_null(data, pos, hint="path")
    filepath = strip_garbage_prefix_to_path(filepath)
    if (
        not filepath
        or not looks_like_windows_path(filepath)
        or not any(ext in filepath.lower() for ext in _AUDIO_EXT)
    ):
        return None, start_pos + 1
    filepath = upgrade_path_mojibake(filepath)
    track = {"File Path": filepath}
    length = find_length_for_track(filepath, length_dict)
    track["Length"] = length
    track["Duration"] = format_duration(length)
    for field in ["Short Name", "Title", "Artist", "Album", "Year"]:
        value, pos = decode_string_with_null(data, pos)
        track[field] = value
    track["Track"], pos = decode_string_with_null(data, pos)
    track["Genre"], pos = decode_string_with_null(data, pos)
    track["Comment"], pos = decode_string_with_null(data, pos)
    track["Type"], pos = decode_string_with_null(data, pos)
    pos_after_type = pos
    bin_start = pos_after_type
    while bin_start < len(data) and data[bin_start] == 0:
        bin_start += 1
    last_unix = file_size = play_count = lib_unix = 0
    rating = 0
    marker_ok = False
    if bin_start + RECORD_BINARY_TAIL <= len(data):
        # uint32: reserved, Last play, File size (bytes), Play count, In library since
        _, last_unix, file_size, play_count, lib_unix = struct.unpack_from("<5I", data, bin_start)
        if data[bin_start + 20] == 0x2E:
            r = data[bin_start + 21]
            if 0 <= r <= 5:
                rating = r
                marker_ok = True
    if not marker_ok:
        rating = find_rating(data, pos_after_type)[0]
    track["Play count"] = play_count
    track["Rating"] = rating
    track["Size (bytes)"] = file_size
    track["Last play"] = format_unix_local(last_unix)
    track["In library since"] = format_unix_local(lib_unix)
    pos = bin_start + RECORD_BINARY_TAIL if bin_start + RECORD_BINARY_TAIL <= len(data) else bin_start
    while pos < len(data) - 10:
        if data[pos] != 0:
            test_str, _ = decode_string_with_null(data, pos, hint="path")
            test_str = strip_garbage_prefix_to_path(test_str)
            if (
                test_str
                and looks_like_windows_path(test_str)
                and any(ext in test_str.lower() for ext in ['.mp3', '.flac', '.wav'])
            ):
                break
        pos += 1
    return track, pos

def find_all_tracks(data, length_dict):
    tracks, pos = [], 0
    while pos < len(data) - 50:
        track, new_pos = parse_track_structure(data, pos, length_dict)
        if track and track.get("File Path"):
            tracks.append(track)
            pos = new_pos
        else:
            pos += 1
    return tracks

def create_excel_file(tracks, filename, quiet=False):
    if not tracks:
        return False
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "XMPlay Library"
        headers = ["File Path", "Short Name", "Title", "Artist", "Album", "Year",
                   "Play count", "Track", "Comment", "Genre", "Type",
                   "Size (bytes)", "Last play", "In library since",
                   "Length (sec)", "Duration", "Rating"]
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        border = Border(left=Side(style='thin'), right=Side(style='thin'),
                        top=Side(style='thin'), bottom=Side(style='thin'))
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')
            cell.border = border
        col_widths = {'A': 60, 'B': 25, 'C': 35, 'D': 25, 'E': 30, 'F': 10,
                      'G': 10, 'H': 8, 'I': 28, 'J': 20, 'K': 10,
                      'L': 12, 'M': 19, 'N': 19, 'O': 12, 'P': 10, 'Q': 8}
        for col, width in col_widths.items():
            ws.column_dimensions[col].width = width
        for row_idx, track in enumerate(tracks, 2):
            values = [
                track.get("File Path", ""),
                track.get("Short Name", ""),
                track.get("Title", ""),
                track.get("Artist", ""),
                track.get("Album", ""),
                track.get("Year", ""),
                track.get("Play count", 0),
                track.get("Track", ""),
                track.get("Comment", ""),
                track.get("Genre", ""),
                track.get("Type", ""),
                track.get("Size (bytes)", 0),
                track.get("Last play", ""),
                track.get("In library since", ""),
                track.get("Length", 0),
                track.get("Duration", "00:00"),
                track.get("Rating", 0)
            ]
            for col_idx, value in enumerate(values, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = border
                cell.alignment = Alignment(vertical='top')
                if col_idx == 17:
                    if value == 5:
                        cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                        cell.font = Font(bold=True)
                    elif value == 4:
                        cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    elif value == 3:
                        cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                elif col_idx == 15 and value > 0:
                    cell.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
        ws.auto_filter.ref = "A1:Q1"
        ws.freeze_panes = "A2"
        wb.save(filename)
        if not quiet:
            print(f"Excel: {filename}")
        return True
    except Exception as e:
        if not quiet:
            print(f"Excel error: {e}", file=sys.stderr)
        return False

def create_csv_file(tracks, filename, quiet=False):
    if not tracks:
        return False
    try:
        headers = ["File Path", "Short Name", "Title", "Artist", "Album", "Year",
                   "Play count", "Track", "Comment", "Genre", "Type",
                   "Size (bytes)", "Last play", "In library since",
                   "Length (sec)", "Duration", "Rating"]
        with open(filename, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.DictWriter(f, fieldnames=headers)
            writer.writeheader()
            for track in tracks:
                writer.writerow({
                    "File Path": track.get("File Path", ""),
                    "Short Name": track.get("Short Name", ""),
                    "Title": track.get("Title", ""),
                    "Artist": track.get("Artist", ""),
                    "Album": track.get("Album", ""),
                    "Year": track.get("Year", ""),
                    "Play count": track.get("Play count", 0),
                    "Track": track.get("Track", ""),
                    "Comment": track.get("Comment", ""),
                    "Genre": track.get("Genre", ""),
                    "Type": track.get("Type", ""),
                    "Size (bytes)": track.get("Size (bytes)", 0),
                    "Last play": track.get("Last play", ""),
                    "In library since": track.get("In library since", ""),
                    "Length (sec)": track.get("Length", 0),
                    "Duration": track.get("Duration", "00:00"),
                    "Rating": track.get("Rating", 0)
                })
        if not quiet:
            print(f"CSV: {filename}")
        return True
    except Exception as e:
        if not quiet:
            print(f"CSV error: {e}", file=sys.stderr)
        return False

def export_library(library_path, pls_path, output_xlsx, output_csv,
                   export_xlsx, export_csv, quiet, force):
    if not os.path.exists(library_path):
        if not quiet:
            print(f"Library not found: {library_path}", file=sys.stderr)
        return 1

    if not force:
        if export_xlsx and os.path.exists(output_xlsx):
            if not quiet:
                print(f"{output_xlsx} exists. Use --force to overwrite", file=sys.stderr)
            return 1
        if export_csv and os.path.exists(output_csv):
            if not quiet:
                print(f"{output_csv} exists. Use --force to overwrite", file=sys.stderr)
            return 1

    length_dict = parse_pls_file(pls_path) if os.path.exists(pls_path) else {}

    try:
        with open(library_path, "rb") as f:
            data = f.read()
    except Exception as e:
        if not quiet:
            print(f"Read error: {e}", file=sys.stderr)
        return 1

    tracks = find_all_tracks(data, length_dict)
    if not tracks:
        if not quiet:
            print("No tracks found", file=sys.stderr)
        return 1

    if not quiet:
        print(f"Found {len(tracks)} tracks")
        with_len = sum(1 for t in tracks if t.get("Length", 0) > 0)
        print(f"  With duration: {with_len} ({with_len/len(tracks)*100:.1f}%)")
        with_rating = sum(1 for t in tracks if t.get("Rating", 0) > 0)
        print(f"  With rating >0: {with_rating} ({with_rating/len(tracks)*100:.1f}%)")

    success = True
    if export_xlsx:
        success &= create_excel_file(tracks, output_xlsx, quiet)
    if export_csv:
        success &= create_csv_file(tracks, output_csv, quiet)

    return 0 if success else 1

def main():
    parser = argparse.ArgumentParser(
        description="XMPlay Library Exporter (CLI)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python xmplay_cli.py
  python xmplay_cli.py --xlsx report.xlsx
  python xmplay_cli.py --csv --quiet
  python xmplay_cli.py --both --force
  python xmplay_cli.py --library my.lib --pls my.pls
        """
    )

    parser.add_argument('--library', default='xmplay.library',
                        help='Path to library file (default: xmplay.library)')
    parser.add_argument('--pls', default='xmplay.pls',
                        help='Path to PLS file with durations (default: xmplay.pls)')

    output_group = parser.add_mutually_exclusive_group()
    output_group.add_argument('--xlsx', metavar='FILE',
                              help='Export to XLSX only')
    output_group.add_argument('--csv', metavar='FILE',
                              help='Export to CSV only')
    output_group.add_argument('--both', action='store_true',
                              help='Export to both formats (default)')

    parser.add_argument('--output-xlsx', default='xmplay_export.xlsx',
                        help='XLSX filename if not specified (default: xmplay_export.xlsx)')
    parser.add_argument('--output-csv', default='xmplay_export.csv',
                        help='CSV filename if not specified (default: xmplay_export.csv)')

    parser.add_argument('--quiet', '-q', action='store_true',
                        help='Quiet mode (errors only)')
    parser.add_argument('--force', '-f', action='store_true',
                        help='Overwrite existing files')
    parser.add_argument('--version', action='version', version='xmplay_cli 1.0')

    args = parser.parse_args()

    if args.xlsx:
        export_xlsx, export_csv = True, False
        xlsx_file, csv_file = args.xlsx, None
    elif args.csv:
        export_xlsx, export_csv = False, True
        xlsx_file, csv_file = None, args.csv
    else:
        export_xlsx, export_csv = True, True
        xlsx_file = args.xlsx if args.xlsx else args.output_xlsx
        csv_file = args.csv if args.csv else args.output_csv

    exit_code = export_library(
        library_path=args.library,
        pls_path=args.pls,
        output_xlsx=xlsx_file,
        output_csv=csv_file,
        export_xlsx=export_xlsx,
        export_csv=export_csv,
        quiet=args.quiet,
        force=args.force
    )

    sys.exit(exit_code)

if __name__ == "__main__":
    main()
