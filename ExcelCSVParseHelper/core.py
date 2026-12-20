import pandas
import os
import datetime
from decimal import Decimal
from numbers import Integral, Rational, Real
import csv
import gzip
import string
import math
import logging
import warnings
import platform
import subprocess
from io import BufferedRandom, BytesIO, FileIO, StringIO, TextIOBase
from itertools import chain
from tempfile import SpooledTemporaryFile, TemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile
from openpyxl.writer.excel import ExcelWriter
from openpyxl import load_workbook
from typing import Optional, Iterable, List, NamedTuple, Union, IO

try:
    import fcntl
except ImportError:
    fcntl = None

_logger = logging.getLogger(__name__)

# Windows-only optional dependencies (Excel process close/reopen helpers)
_IS_WINDOWS = platform.system() == "Windows"

if _IS_WINDOWS:
    try:
        import psutil  # type: ignore
    except Exception:
        psutil = None  # type: ignore

    try:
        import win32com.client  # type: ignore
    except Exception:
        win32com = None  # type: ignore
else:
    psutil = None  # type: ignore
    win32com = None  # type: ignore

def _should_keep_vba(file_path: str) -> bool:
    """Detect whether the workbook contains VBA macros (xlsm-like).

    We infer this from the presence of xl/vbaProject.bin in the OOXML zip container.
    If the file is not a zip container or the VBA payload is absent, return False.
    
    Rationale: opening/saving a non-macro XLSX with keep_vba=True can produce
    a workbook that advertises macro-enabled content types/relationships without
    actually containing a VBA project, which some Excel builds treat as
    "invalid format/extension".
    """
    try:
        import zipfile
        if not zipfile.is_zipfile(file_path):
            return False
        with zipfile.ZipFile(file_path) as z:
            names = set(z.namelist())
        return "xl/vbaProject.bin" in names
    except Exception:
        return False


def _report_write(message: str) -> None:
    try:
        print(message)
    except (OSError, ValueError):
        # A closed stream or an encoding error must not mask the write result.
        pass


_EXCEL_CELL_TEXT_LIMIT = 32767


def _check_windows_overwrite(raw, old_size):
    """Check a Windows disk descriptor before copying back a staged workbook."""
    import msvcrt
    import pywintypes
    import win32con
    import win32file

    fd = raw.fileno()
    handle = msvcrt.get_osfhandle(fd)
    boundary = pywintypes.OVERLAPPED()
    boundary.Offset = old_size & 0xFFFFFFFF
    boundary.OffsetHigh = old_size >> 32
    # A shared Windows byte-range lock denies even our own writes at EOF.
    win32file.LockFileEx(handle, win32con.LOCKFILE_FAIL_IMMEDIATELY, 1, 0, boundary)
    try:
        if os.fstat(fd).st_size != old_size:
            raise OSError("Workbook size changed before overwrite")
        raw.seek(0)
        first = raw.read(1)
        if len(first) != 1:
            raise OSError("Cannot read the original workbook prefix")
        raw.seek(0)
        try:
            # Write the identical byte, unbuffered. Append attempts hit the
            # locked boundary and cannot leave a pending write in Python.
            written = raw.write(first)
        except PermissionError as exc:
            if raw.tell() == old_size:
                raise ValueError("Cannot update a workbook in append mode; open it with 'r+b'") from exc
            raise
        if written != 1 or raw.tell() != 1:
            raise OSError("Workbook descriptor does not support positional writes")
    finally:
        try:
            raw.seek(old_size)
        finally:
            win32file.UnlockFileEx(handle, 1, 0, boundary)


def insert_data_to_excel(file_path, data, sheet_arg=None, *, raise_on_error: bool = False, zero_nonfinite=False) -> bool:
    """Write a mapping of cell addresses to values on an existing worksheet.

    Return True after saving. On failure, print a warning and return False
    unless raise_on_error=True, in which case the original exception propagates.
    """
    wb = None
    try:
        mode = getattr(file_path, "mode", None)
        if isinstance(mode, str) and "a" in mode:
            raise ValueError("Cannot update a workbook in append mode; open it with 'r+b'")
        # Check the raw descriptor even when fdopen labels an append handle as r+b.
        raw = file_path.raw if isinstance(file_path, BufferedRandom) else file_path
        if fcntl is not None and isinstance(raw, FileIO):
            if fcntl.fcntl(raw.fileno(), fcntl.F_GETFL) & os.O_APPEND:
                raise ValueError("Cannot update a workbook in append mode; open it with 'r+b'")
        is_VBA = _should_keep_vba(file_path=file_path)
        wb = load_workbook(file_path, data_only=False, keep_vba=is_VBA, keep_links=True, rich_text=True)
        sheet = wb[sheet_arg]

        for cell, value in data.items():
            value = check_isnumber(value, zero_nonfinite=zero_nonfinite)
            if isinstance(value, str) and len(value) > _EXCEL_CELL_TEXT_LIMIT:
                warnings.warn(
                    f"{sheet.title}!{cell} contains {len(value):,} characters. "
                    f"Excel cell text will be truncated to {_EXCEL_CELL_TEXT_LIMIT:,} characters.",
                    UserWarning,
                    stacklevel=2,
                )
            sheet[cell] = value

        if isinstance(file_path, (str, os.PathLike)):
            # openpyxl can reject a value after truncating the destination.
            # Finish serializing first, then update the existing file in place.
            buffer = BytesIO()
            wb.save(buffer)
            with open(file_path, "wb") as output:
                output.write(buffer.getbuffer())
        else:
            # Serialize before touching the caller's stream. A disk-backed stage
            # avoids keeping an additional workbook-sized buffer in Python memory.
            with TemporaryFile() as staged:
                # Close the ZIP even if a cell fails serialization.
                with ZipFile(staged, "w", ZIP_DEFLATED, allowZip64=True) as archive:
                    wb.properties.modified = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)
                    ExcelWriter(wb, archive).write_data()
                size = staged.seek(0, os.SEEK_END)
                staged.seek(0)
                file_path.seek(0, os.SEEK_END)
                old_size = file_path.tell()
                truncate = getattr(file_path, "truncate", None)
                if old_size > size and not callable(truncate):
                    raise OSError("Workbook stream must support truncation to shrink")
                if _IS_WINDOWS and isinstance(raw, FileIO):
                    _check_windows_overwrite(raw, old_size)
                file_path.seek(0)
                while chunk := staged.read(64 * 1024):
                    pending = memoryview(chunk)
                    while pending:
                        written = file_path.write(pending)
                        if written is None or not 0 < written <= len(pending):
                            raise OSError("Incomplete workbook stream write")
                        pending = pending[written:]
                if old_size > size:
                    truncate(size)
                flush = getattr(file_path, "flush", None)
                if callable(flush):
                    flush()
    except Exception as e:
        if raise_on_error:
            raise
        _report_write(
            f"WARNING: insert_data_to_excel could not update '{file_path}'. "
            f"{type(e).__name__}: {e}"
        )
        return False
    else:
        _report_write(f"Data inserted successfully to: {file_path} into {sheet_arg}")
        return True
    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass



def reopen_excel_file(file_path):
    """
    Reopens the Excel file using the default application.

    Notes:
    - Best-effort: failure is non-fatal; you may need to open the file manually.
    """
    try:
        if hasattr(os, "startfile"):
            os.startfile(file_path)  # type: ignore[attr-defined]
        else:
            if platform.system() == "Darwin":
                subprocess.Popen(["open", file_path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            else:
                subprocess.Popen(["xdg-open", file_path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        print(f"Reopened the file: {os.path.basename(file_path)}")
    except Exception as e:
        print(
            f"WARNING: Could not reopen the file automatically: {os.path.basename(file_path)}. "
            "Please open it manually. "
            f"Details: {e}"
        )



def close_excel_file_if_open(file_path):
    """
    Checks if the Excel file is open, and if so, closes it without closing the entire Excel application.

    Notes:
    - Windows-only best-effort helper. On non-Windows, or if Windows automation deps are missing,
      it will not raise; it will print a note and return False.
    """
    file_name = os.path.basename(file_path)
    file_closed = False

    if not _IS_WINDOWS:
        print(
            f"NOTE: close_excel_file_if_open is Windows-only. "
            f"If '{file_name}' is open, please close it manually."
        )
        return False

    if psutil is None or win32com is None:
        print(
            f"NOTE: close_excel_file_if_open requires 'psutil' and 'pywin32' on Windows. "
            f"If '{file_name}' is open, please close it manually."
        )
        return False

    try:
        for proc in psutil.process_iter(attrs=["pid", "name"]):
            proc_name = (proc.info.get("name") or "").lower()
            if proc_name == "excel.exe":
                # Attach to the running Excel application
                try:
                    excel_app = win32com.client.Dispatch("Excel.Application")
                except Exception as e:
                    print(
                        f"WARNING: Could not attach to Excel to close '{file_name}'. "
                        "Please close it manually. "
                        f"Details: {e}"
                    )
                    return False

                try:
                    # Iterate over open workbooks
                    for wb in excel_app.Workbooks:
                        try:
                            full_name = wb.FullName
                            # An unsaved workbook can report only a name, and a
                            # different directory can contain a file of the same name.
                            if (
                                os.path.isabs(full_name)
                                and os.path.basename(full_name).lower() == file_name.lower()
                                and os.path.samefile(file_path, full_name)
                            ):
                                wb.Close(SaveChanges=True)  # Close the workbook
                                print(f"Closed the file: {file_name}")
                                file_closed = True
                                break
                        except Exception:
                            continue
                except Exception as e:
                    print(
                        f"WARNING: Failed while scanning/closing workbooks for '{file_name}'. "
                        "Please close it manually. "
                        f"Details: {e}"
                    )
                finally:
                    try:
                        del excel_app
                    except Exception:
                        pass
                break
    except Exception as e:
        print(
            f"WARNING: Unable to check/close '{file_name}' automatically. "
            "Please close it manually. "
            f"Details: {e}"
        )
        return False

    if not file_closed:
        print(f"No matching workbook was closed for {file_name}.")

    return file_closed



# Decode a UTF-8 BOM before CSV parsing so a quoted first field starts with its quote.
_CSV_ENCODING = "utf-8-sig"


class _CSVLines(TextIOBase):
    """Replay sampled lines to pandas' line-oriented Python parser."""

    def __init__(self, prefix, stream):
        self.lines = chain(prefix, stream)

    def __iter__(self):
        return self.lines


class _CSVLayout(NamedTuple):
    header: list[str]
    widths: list[int]
    quotes: int

    @property
    def rectangular(self):
        return bool(self.widths) and all(n == len(self.header) for n in self.widths)


def _sample_layout(sample, delimiter):
    rows = csv.reader(sample, delimiter=delimiter, strict=True)
    try:
        header = next(rows)
        if len(header) < 2:
            return None
        quotes = sum(field.count('"') for field in header)
        widths = []
        for row in rows:
            if row:
                if len(row) > len(header):
                    return None
                widths.append(len(row))
                quotes += sum(field.count('"') for field in row)
    except (csv.Error, StopIteration):
        return None
    return _CSVLayout(header, widths, quotes)


def _wider_header(layouts, *, min_gap=2):
    # A list inside one field can repeat punctuation arbitrarily often.
    # Use width only for a clear two-dialect choice with independent fields.
    plausible = [(sep, table) for sep, table in layouts.items() if table is not None]
    if len(plausible) != 2:
        return None
    (sep, wide), (other, narrow) = sorted(plausible, key=lambda item: -len(item[1].header))
    width = len(wide.header)
    if width < len(narrow.header) + min_gap or not all(field.strip() for field in wide.header):
        return None
    if wide.quotes > narrow.quotes or wide.widths.count(width) * 2 < len(wide.widths):
        return None
    if sum(other in field for field in wide.header) > 1:
        return None
    # Keep the conventional comma interpretation in a tie. For a different
    # separator, punctuation confined to one comma field is weak evidence.
    if sep == "," or sum(sep in field for field in narrow.header) >= 2:
        return sep
    return None


def _source_delimiter(lines, *, preamble=False):
    header = lines[0].lstrip("\ufeff")
    sample = [header, *lines[1:]]
    # A sequence of snake_case identifiers is ambiguous. Preserve the names;
    # callers can still select "_" explicitly when these are separate fields.
    name = header.strip()
    if ("_" in name and name.isidentifier() and name.islower()
            and all(line.strip().isidentifier() for line in lines[1:] if line.strip())):
        return ","

    common = ",;\t|^~"
    candidates = [sep for sep in common + ":" if sep in header]
    if len(candidates) > 1:
        layouts = {sep: _sample_layout(sample, sep) for sep in candidates}
        complete = [sep for sep, layout in layouts.items() if layout and layout.rectangular]
        comma = layouts.get(",")
        # A comma in a column name may be the only comma in the sample.
        # Allow a one-column lead only if another dialect fits every row
        # and there is no preamble to corroborate the comma interpretation.
        min_gap = 2
        if not preamble and len(complete) == 1 and comma and max(comma.widths, default=0) == 1:
            min_gap = 1
        wider = _wider_header(layouts, min_gap=min_gap)
        if wider is not None:
            return wider
        # A missing trailing field is valid in a comma export. Repeated
        # punctuation alone cannot distinguish that file from a rectangular
        # table. Quoting can independently corroborate the other dialect.
        if comma and comma.widths and all(layouts[sep].quotes >= comma.quotes for sep in complete):
            return ","
        if len(complete) == 1:
            return complete[0]

    fallback = None
    punctuation = string.punctuation + " \t"
    for text, candidates in ((header, common), (header, None),
                             ("".join(sample), punctuation), (header, punctuation)):
        try:
            sep = csv.Sniffer().sniff(text, delimiters=candidates).delimiter
            # Sniffer can guess a closing quote from a partial multiline record.
            if sep in '"\r\n':
                continue
            records = csv.reader(sample, delimiter=sep, strict=True)
            fields = next(records)
            width = len(fields)
            if width < 2 or (sep.isalnum() and not all(fields)):
                continue
            if fallback is None and (candidates == common or
                                     (candidates is None and sep in string.punctuation)):
                # The header can establish a punctuation delimiter even when
                # every sampled record omits the trailing fields.
                fallback = sep
            widths = {len(row) for row in records if row}
            # Short records are valid CSV. One complete row supports the guess;
            # with only a header, preserve the header's own delimiter.
            if not widths or max(widths) == width:
                return sep
        except (csv.Error, StopIteration):
            continue
    return fallback or ","


def _source_sample(stream):
    header = next((line for line in stream if line.rstrip("\r\n")), "")
    prefix = [header]
    size = len(header)
    while len(prefix) < 12 and size < 65536:
        line = next(stream, "")
        if not line:
            break
        prefix.append(line)
        size += len(line)
    return prefix if header else []


def _sample_delimiter(prefix, *, preamble=False):
    # A tab-only (or space-only) first record can contain unnamed fields.
    # Let pandas see it. Use the first populated record to sniff the dialect.
    sample_start = next((i for i, line in enumerate(prefix) if line.strip()), None)
    if sample_start is None:
        return "\t" if prefix and "\t" in prefix[0] else " "
    return _source_delimiter(prefix[sample_start:], preamble=preamble)


def _replay_probe(cache, stream):
    cache.seek(0)
    for line in cache:
        yield line
    for line in stream:
        cache.write(line)
        yield line


def _later_header_delimiter(cache, stream, index):
    # A quoted preamble can span physical lines. Count CSV records using each
    # prospective dialect, then check it against the selected header.
    candidates = list(",;\t|^~:")
    fallback = ","
    best_evidence = None
    for candidate in candidates:
        lines = _replay_probe(cache, stream)
        records = csv.reader(lines, delimiter=candidate)
        multiline = False
        structured_preamble = False
        literal_quote = False
        remaining = index
        try:
            while remaining:
                start = records.line_num
                record = next(records)
                if len(record) > 1:
                    structured_preamble = True
                if not literal_quote:
                    literal_quote = any('"' in field for field in record)
                if records.line_num > start + 1:
                    multiline = True
                if len(record) > 1 or (record and record[0].strip()):
                    remaining -= 1
            sample = _source_sample(lines)
            # When the table alone fits two dialects, the metadata can
            # corroborate one of them. Check the same separator in both.
            delimiter = _sample_delimiter(sample, preamble=True)
            if structured_preamble and not literal_quote:
                layout = _sample_layout(sample, candidate)
                if layout and layout.widths and (layout.rectangular or candidate == delimiter):
                    return candidate
            if candidate == ",":
                fallback = delimiter
                # A nonstandard separator can put our initial probe inside
                # a multiline title. Retry punctuation visible in the table.
                punctuation = set("".join(sample)) & set(string.punctuation)
                candidates.extend(c for c in sorted(punctuation)
                                  if c != '"' and c not in candidates)
            if delimiter == candidate and sample:
                rows = csv.reader(sample, delimiter=delimiter)
                width = len(next(rows))
                if width > 1:
                    # A different dialect may stop inside a quoted title and
                    # see its punctuation as a header. Prefer a complete
                    # multiline preamble, then a matching data-row width.
                    confirmed = any(len(row) == width for row in rows)
                    if confirmed and (multiline or (structured_preamble and not literal_quote)):
                        return delimiter
                    evidence = (multiline, confirmed)
                    if best_evidence is None or evidence > best_evidence:
                        best_evidence = evidence
                        fallback = delimiter
            elif delimiter not in candidates:
                candidates.append(delimiter)
        except (csv.Error, StopIteration):
            continue
    return fallback


def _read_source_csv(source, sep, encoding, **options):
    if sep is not None:
        return pandas.read_csv(source, sep=sep, encoding=encoding, **options)

    # Use pandas' opener for the same compression, encoding and ownership rules.
    with pandas.io.common.get_handle(source, "r", encoding=encoding, compression="infer") as handles:
        stream = handles.handle
        index = options.get("header")
        if isinstance(index, Integral) and index > 0:
            # Cache only the preamble and lookahead, including for pipes. Let
            # pandas read the original records and apply its own header rules.
            with SpooledTemporaryFile(max_size=65536, mode="w+t", encoding="utf-8",
                                      errors="surrogatepass", newline="") as cache:
                delimiter = _later_header_delimiter(cache, stream, index)
                cache.seek(0)
                return pandas.read_csv(_CSVLines(cache, stream), sep=delimiter, **options)
        prefix = _source_sample(stream)
        delimiter = _sample_delimiter(prefix)
        lines = _CSVLines(prefix, stream)
        return pandas.read_csv(lines, sep=delimiter, **options)


def prepare_source(
    columns_to_keep,
    date="",
    postfix=None,
    base_path=None,
    sep=None,
    columns_to_drop=None,
    white_list=True,
    infer=True,
    header_start=0,
    range_of_interest_start=0,
    range_of_interest_end=-1,
    legacy_drop=False,
    *,
    dtype=None,
):
    # Let pandas preserve the encoding of streams opened by the caller.
    encoding = _CSV_ENCODING if isinstance(base_path, (str, os.PathLike)) else None
    _logger.debug("Reading CSV source with legacy_drop=%s", legacy_drop)
    if legacy_drop:
        prefix = f"{date}"
        if infer:
            file = pandas.read_csv(base_path, sep=sep, dtype=dtype, encoding=encoding, on_bad_lines='warn')
        else:
            file = pandas.read_csv(base_path, sep=sep, dtype=dtype, encoding=encoding, header=header_start, on_bad_lines='warn')

        raw_column_list = list(file.columns)
        target_list = []
        if white_list:
            for i in range(len(columns_to_keep)):
                target_list.append(raw_column_list.pop(int(columns_to_keep[i])))
        if not white_list:
            clean_file = file.drop(columns=columns_to_drop)
        elif white_list:
            clean_file = file.filter(items=target_list)
            return clean_file.iloc[range_of_interest_start: range_of_interest_end]
        
        return clean_file
    else:
        prefix = f"{date}"
        file = _read_source_csv(
            base_path, sep, encoding, header="infer" if infer else header_start,
            on_bad_lines="warn", engine="python", usecols=columns_to_keep, dtype=dtype,
        )

        raw_column_list = list(file.columns)
        if white_list:
            clean_file = file
        else:
            clean_file = file.drop(columns=columns_to_drop, errors="ignore") if columns_to_drop else file

        end = None if range_of_interest_end == -1 else range_of_interest_end
        return clean_file.iloc[range_of_interest_start:end]



def prepare_columns(column_name="", source=None, numeric = False, column_number= None, is_series = False, already_list= False):
    values = []
    
    if already_list is True and numeric is False and is_series is False:
        return source

    if numeric is False and is_series is True and already_list is False:
        values = source.tolist()

    if numeric is False and is_series is False and already_list is False:
        values = source[column_name].values.tolist()
    
    if numeric is True and is_series is False and already_list is False:
        values = source.iloc[:, column_number].values.tolist()
    
    return values


def build_dict(keys=None, values=None, header=None, include_header=False, *, standalone=False):
    """Map prepare_cells output by default, or pass exact keys with standalone=True.

    Standalone mode requires one unique key per entry, including any header.
    It leaves the supplied list of values intact.
    """
    if standalone:
        entries = [header, *values] if include_header else values
        result = {}
        for key, value in zip(keys, entries, strict=True):
            if key in result:
                raise ValueError(f"duplicate key: {key}")
            result[key] = value
        return result

    column_dict = {}
    if include_header:
        values.insert(0, header)

    key_len = len(keys) - 1
    offset_range = range(key_len)[-1]
    
    if include_header:
        offset_with_header = offset_range+1

    else:
        offset_with_header = offset_range

    for i in range(0, offset_with_header):
        column_dict[keys[i]] = values[i]
    return column_dict


def prepare_cells(prefix="A", leng=-1, start=1, skip_after_four=False, *, legacy_skip_mode=False):
    """With skipping enabled, leave one spacer after every four entries.

    Set legacy_skip_mode=True to reproduce the 1.2.3 collisions.
    This option is ignored when skipping is off.
    """
    cells = []
    first_row = start + 1
    for index, row in enumerate(range(first_row, leng + 2 + first_row)):
        if skip_after_four is True:
            if legacy_skip_mode is not True:
                row += index // 4
            elif (index + 1) % 5 == 0:
                # 1.2.3 shifts only every fifth address, with no cumulative offset.
                row += 1
        cells.append(prefix + str(row))
    return cells


def _zero_if_nonfinite(value):
    if isinstance(value, str):
        try:
            number = float(value.replace(",", "."))
        except ValueError:
            return value
        return value if math.isfinite(number) else 0
    if isinstance(value, Decimal):
        return value if value.is_finite() else 0
    if isinstance(value, Real) and not isinstance(value, Rational):
        # Compare in the input's precision. Converting to float can overflow.
        return value if -math.inf < value < math.inf else 0
    return value


def check_isnumber(value=None, *, zero_nonfinite=False):
    if isinstance(value, (int, float)):
        number = float(value)
        return 0 if zero_nonfinite and not math.isfinite(number) else number
    
    if isinstance(value, str):
        try:
            number = float(value.replace(",", "."))
        except ValueError:
            return value
        # openpyxl writes non-finite numbers as blank cells.
        if math.isfinite(number):
            return number
        return 0 if zero_nonfinite else value
    
    return _zero_if_nonfinite(value) if zero_nonfinite else value


def set_source(
    columns_to_keep,
    file_path=None,
    prefix_letter=None,
    skip_after_four= False,
    column_target=None,
    date_target=None,
    start_int=1,
    header=None,
    postfix=None,
    base_path=None,
    sep=None,
    columns_to_drop=None,
    white_list=True,
    infer=True,
    header_start=0,
    range_of_interest_start=0,
    range_of_interest_end=-1,
    include_header= False,
    legacy_drop=False,
    *,
    legacy_skip_mode=False,
    dtype=None,
):
    """Map CSV values to cells. If skip_after_four=True, leave a spacer
    after every four entries, counting an included header as the first.
    legacy_skip_mode=True restores 1.2.3 overwrites only when skipping.
    """
    if isinstance(file_path, (str, os.PathLike)):
        file_path = os.fspath(file_path)
    elif not hasattr(file_path, "write"):
        file_path = str(file_path)
    clean_file = prepare_source(
        date=date_target,
        postfix=postfix,
        base_path=base_path,
        sep=sep,
        columns_to_drop=columns_to_drop,
        white_list= white_list,
        columns_to_keep=columns_to_keep,
        infer=infer,
        header_start=header_start,
        range_of_interest_start=range_of_interest_start,
        range_of_interest_end=range_of_interest_end,
        legacy_drop=legacy_drop,
        dtype=dtype,
    )
    column_to_insert = build_dict(
        keys=prepare_cells(
            prefix=prefix_letter,
            leng=len(clean_file),
            start=start_int,
            skip_after_four=skip_after_four,
            legacy_skip_mode=legacy_skip_mode,
        ),
        values=prepare_columns(column_name=column_target, source=clean_file),
        header=header, include_header= include_header
    )
    return {"file_path": file_path, "column_insert": column_to_insert}


def _parse_date(value, date_format):
    if value is None or value is pandas.NaT:
        raise ValueError("date is blank")
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str):
        return datetime.datetime.strptime(value, date_format).date()
    raise ValueError(f"expected a date or date string, got {type(value).__name__}")


def get_date(file_path=None, sheet=None, *, use_today=False, date_value=None,
             date_format="%Y-%m-%d"):
    """Return YYYY-MM-DD from an explicit value, local today, or the sheet's A1."""
    if use_today and date_value is not None:
        raise ValueError("choose either use_today or date_value")
    if use_today:
        return datetime.date.today().isoformat()
    if date_value is not None:
        return _parse_date(date_value, date_format).isoformat()

    if file_path is None or sheet is None:
        raise ValueError("reading A1 requires both file_path and sheet")
    workbook = load_workbook(file_path, data_only=True, keep_vba=_should_keep_vba(file_path),
                             keep_links=True, rich_text=True)
    try:
        value = workbook[sheet]["A1"].value
        try:
            return _parse_date(value, date_format).isoformat()
        except ValueError as exc:
            raise ValueError(f"Invalid date in {file_path}, {sheet}!A1: {exc}") from exc
    finally:
        workbook.close()


def get_weekday(date=None, *, date_format="%Y-%m-%d"):
    """Return the English three-letter weekday, or print an error and return None."""
    try:
        day = _parse_date(date, date_format)
    except (ValueError, TypeError) as exc:
        print(f"error: {exc}")
        return None
    return ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")[day.weekday()]


def parse_range(
    source_path=None,
    sheet=None,
    start_row=None,
    end_row=None,
    start_column=None,
    end_column=None,
    *, zero_nonfinite=False,
):
    """Read non-None cells left to right, then down. Omit end_row for one row."""
    if end_row is None:
        end_row = start_row or 1
    workbook = load_workbook(
        source_path, data_only=True, keep_vba=_should_keep_vba(file_path=source_path),
        keep_links=True, rich_text=True,
    )
    try:
        worksheet = workbook[sheet]
        cell_values = []
        for row in worksheet.iter_rows(
            min_row=start_row, max_row=end_row,
            min_col=start_column, max_col=end_column, values_only=True,
        ):
            cell_values.extend(check_isnumber(cell, zero_nonfinite=zero_nonfinite) for cell in row if cell is not None)
        return cell_values
    finally:
        workbook.close()


def _split_value(value, zero_nonfinite):
    if zero_nonfinite:
        return _zero_if_nonfinite(value)
    if isinstance(value, Decimal) and value.is_nan():
        return 0
    if isinstance(value, str):
        token = value.strip().lower()
        if token in {"nan", "+nan", "-nan"}:
            return 0
        if token in {"inf", "+inf", "-inf", "infinity", "+infinity", "-infinity"}:
            return float(token)
    return value


def split_positives(numbers= None, *, zero_nonfinite=False):
    positives= []
    for value in numbers:
        x = _split_value(value, zero_nonfinite)
        if x >= 0:
            positives.append(x)
        else:
            positives.append(0)
    return positives

def split_negatives(numbers= None, *, zero_nonfinite=False):
    negatives= []
    for value in numbers:
        x = _split_value(value, zero_nonfinite)
        if x <= 0:
            negatives.append(x)
        else:
            negatives.append(0)
    return negatives


def split_on_header(header= None, target_header=None, source_list= None, *, zero_nonfinite=False):
    if header== target_header:

        positive_list= split_positives(source_list, zero_nonfinite=zero_nonfinite)
        negative_list= split_negatives(source_list, zero_nonfinite=zero_nonfinite)

        return {"positive_list": positive_list, "negative_list": negative_list}
    
    return source_list

def parse_split_lists(positive_sign= None, input= None):
    if positive_sign:
        return input["positive_list"]
    else:
        return input["negative_list"]


def parse_from_excel(base_path, source_sheet, start_row, end_row, start_column, end_column, file_path, header, include_header, prefix_letter, start_int, *, zero_nonfinite=False):
    
    values = []
    
    values = parse_range(
    source_path=base_path,
    sheet=source_sheet,
    start_row=start_row,
    end_row=end_row,
    start_column=start_column,
    end_column=end_column,
    zero_nonfinite=zero_nonfinite,
    )
    
    values_len= len(values)
    
    column_to_insert = build_dict(
        keys=prepare_cells(prefix=prefix_letter, leng=values_len, start=start_int, skip_after_four= False),
        values=values,
        header=header, include_header= include_header
    )
    return {"file_path": file_path, "column_insert": column_to_insert}

def _ragged_delimiter(sample, candidates):
    matches = []
    for candidate in dict.fromkeys(candidates):
        rows = csv.reader(StringIO(sample, newline=""), delimiter=candidate, strict=True)
        try:
            width = len(next(rows))
            if width < 2:
                continue
            widths = {len(row) for row in rows if row}
        except (csv.Error, StopIteration):
            continue
        if width in widths and max(widths) == width:
            matches.append(candidate)
    return matches[0] if len(matches) == 1 else None


def sniff_delimiter(
    f_or_path: Union[str, os.PathLike, IO[str]],
    sniff_candidates: Iterable[str],
    encoding: str = _CSV_ENCODING,
) -> Optional[str]:
    """Accepts either an open text handle or a path (.csv or .gz)."""

    def _read_and_sniff(f) -> Optional[str]:
        # preserve caller's file position if it's a handle
        pos = None
        try:
            pos = f.tell()
        except Exception:
            pass
        sample = f.read(64 * 1024)  # ~64 KB
        if pos is not None:
            try:
                f.seek(pos)
            except Exception:
                pass
        try:
            candidates = "".join(sniff_candidates)
            # Trim a partial final line from the bounded prefix before using
            # row widths. Sniffer retains its original sample and candidates.
            prefix = sample
            if len(sample) == 64 * 1024:
                prefix = sample[:max(sample.rfind("\n"), sample.rfind("\r")) + 1]
            lines = _source_sample(StringIO(prefix, newline=""))
            if lines and all(sep in ",;\t|^~:" for sep in candidates):
                options = [sep for sep in dict.fromkeys(candidates) if sep in lines[0]]
                if len(options) > 1:
                    layouts = {sep: _sample_layout(lines, sep) for sep in options}
                    wider = _wider_header(layouts)
                    if wider is not None:
                        return wider
            return csv.Sniffer().sniff(sample, delimiters=candidates).delimiter
        except csv.Error:
            # A short record can defeat Sniffer's frequency test. Only use
            # a unique candidate supported by the header and a full data row.
            if len(sample) == 64 * 1024:
                sample = sample[:max(sample.rfind("\n"), sample.rfind("\r")) + 1]
            return _ragged_delimiter(sample, candidates)
        except Exception:
            return None

    # Case 1: already a file-like object
    if hasattr(f_or_path, "read"):
        return _read_and_sniff(f_or_path)  # type: ignore[arg-type]

    # Case 2: a path -> open briefly just to sniff
    path = os.fspath(f_or_path)
    opener = gzip.open if path.lower().endswith((".gz", ".gzip")) else open
    try:
        with opener(path, "rt", encoding=encoding, newline="") as f:
            return _read_and_sniff(f)
    except Exception:
        return None


def _open_text(path: str | os.PathLike[str], *, encoding: str):
    """
    Open plain text or gzip-compressed text transparently.
    """
    path = os.fspath(path)
    if path.lower().endswith((".gz", ".gzip")):
        return gzip.open(path, "rt", encoding=encoding, errors="replace", newline="")
    return open(path, "r", encoding=encoding, errors="replace", newline="")

def _map_column_names(header: List[str], names: List[str]) -> List[int]:
    """
    Map a list of column names to 0-based indices using the header row.
    Raises ValueError if any name is missing.
    """
    name_to_idx = {h: i for i, h in enumerate(header)}
    try:
        return [name_to_idx[n] for n in names]
    except KeyError as e:
        missing = [n for n in names if n not in name_to_idx]
        raise ValueError(f"Column(s) not found in header: {missing}") from e

def tag_scanner_csv_helper_v5(
    file_path: str | os.PathLike[str],
    keyword: str,
    *,
    exact: bool = False,
    case_sensitive: bool = False,
    encoding: str = _CSV_ENCODING,
    delimiter: Optional[str] = None,
    sniff: bool = True,
    sniff_candidates: Iterable[str] = (",", ";", "\t", "|", "^", "~"),
    columns: Optional[list[int]] = None,
    columns_by_name: Optional[list[str]] = None,
    occurrence: int = 1,
    exclude_header: bool = False,
    pandas_convention: bool = False,
) -> int:
    """
    Return the row index of the Nth matching row; -1 if not found.

    Current default behavior:
      - (1-based, header included)      [Excel-like]

    Display controls (affect only the returned number):
      - exclude_header & pandas_convention:
          True,  True  -> +0  (0-based, header excluded)     
          True,  False -> +1  (1-based, header excluded)
          False, True  -> +1  (0-based, header included)
          False, False -> +2  (1-based, header included)      [Excel-like]  [default]
    """
    if occurrence < 1:
        raise ValueError("occurrence must be >= 1")

    
    offset = 0 if (exclude_header and pandas_convention) else (1 if (exclude_header ^ pandas_convention) else 2)

    kw = keyword if case_sensitive else keyword.lower()

    with _open_text(file_path, encoding=encoding) as f:
        use_delim = delimiter or (sniff_delimiter(f, sniff_candidates) if sniff else ",") or ","
        reader = csv.reader(f, delimiter=use_delim)

        header = next(reader, None)
        if header is None:
            return -1

        if columns is None and columns_by_name:
            columns = _map_column_names(header, columns_by_name)

        seen = 0
        for idx, row in enumerate(reader):  
            cells = row if case_sensitive else [c.lower() for c in row]
            # A missing field is distinct from an explicitly empty field.
            if columns is None:
                probe = cells
            else:
                width = len(cells)
                probe = [cells[i] for i in columns if -width <= i < width]

            hit = (kw in probe) if exact else any(kw in c for c in probe)
            if hit:
                seen += 1
                if seen == occurrence:
                    return idx + offset

        return -1

