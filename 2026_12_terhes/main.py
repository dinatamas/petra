#!/usr/bin/env python3
from copy import copy
from pathlib import Path
from typing import NamedTuple
import re
import sys

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


EXCEL_DIR = Path("./data/")
RESULT_FILE = "terhes.xlsx"
HIDE_UNUSED_CELLS = False
PRINT_BEHAVIOR_NAMES = False
BEHAVIOR_NAMES = set()
DEBUG = False


class Behavior(NamedTuple):
    name: str
    time: float


class Trial(NamedTuple):
    idx: int
    valid: bool
    valid_count: int
    lat_pass: float
    lat_arrive: float
    lat_hesit_start: float
    lat_hesit_pass: float
    freq_attempt_pass: int
    freq_alternative_side: int
    freq_lookback_exp: int


def main():
    columns = ("name", *Trial._fields)
    first_rows, second_rows, third_rows = [], [], []

    for subdir in sorted(EXCEL_DIR.iterdir()):
        if not subdir.is_dir():
            continue

        try:
            first, second, third = load_files(subdir)
        except (DataLoadError, InvalidDataError):
            continue

        first_rows.extend(first)
        second_rows.extend(second)
        third_rows.extend(third)

    if PRINT_BEHAVIOR_NAMES:
        print("\n [i] Behavior oszlop értékei:\n")
        for name in sorted(BEHAVIOR_NAMES):
            print(f"    - {name}")
        sys.exit()

    first_df = pd.DataFrame(first_rows, columns=columns)
    second_df = pd.DataFrame(second_rows, columns=columns)
    third_df = pd.DataFrame(third_rows, columns=columns)

    with pd.ExcelWriter(RESULT_FILE, engine="openpyxl") as writer:

        first_df.to_excel(writer, sheet_name="First", index=False)
        second_df.to_excel(writer, sheet_name="Second", index=False)
        third_df.to_excel(writer, sheet_name="Third", index=False)

        # Styles used in the worksheet.
        header_fill = PatternFill(fill_type="solid", fgColor="000000")
        header_font = Font(bold=True, color="FFFFFF")
        light_green_fill = PatternFill(fill_type="solid", bgColor="FFC6EFCE")
        dark_green_fill = PatternFill(fill_type="solid", bgColor="FF81C784")
        light_red_fill = PatternFill(fill_type="solid", bgColor="FFFFC7CE")
        dark_red_fill = PatternFill(fill_type="solid", bgColor="FFE57373")
        gray_side = Side(style="thick", color="FF404040")

        for worksheet in writer.sheets.values():

            # Expand each column to fit the longest text in it.
            for cells in worksheet.columns:
                max_length = max(len(str(c.value)) if c.value is not None else 0 for c in cells)
                column_letter = get_column_letter(cells[0].column)
                worksheet.column_dimensions[column_letter].width = max_length + 1

            # Make first row and column inverse colored and bold.
            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font
            for row in worksheet.iter_rows(min_col=1, max_col=1):
                row[0].fill = header_fill
                row[0].font = header_font

            # Hide unpopulated rows and columns at the worksheet edges.
            if HIDE_UNUSED_CELLS:
                hide_row_start, hide_row_end = worksheet.max_row + 1, 1048576
                hide_col_start, hide_col_end = get_column_letter(worksheet.max_column + 1), get_column_letter(16384)
                worksheet.row_dimensions.group(hide_row_start, hide_row_end, hidden=True)
                worksheet.column_dimensions.group(hide_col_start, hide_col_end, hidden=True)

            # Conditionally color frequencies when data is available.
            data_range = f"I2:{worksheet.cell(row=worksheet.max_row, column=worksheet.max_column).coordinate}"
            worksheet.conditional_formatting.add(data_range, FormulaRule(formula=['=AND($C2=TRUE,I2>0)'], fill=dark_green_fill))
            worksheet.conditional_formatting.add(data_range, FormulaRule(formula=['=AND($C2=FALSE,I2>0)'], fill=dark_red_fill))

            # Conditionally color based on attempt success.
            data_range = f"B2:{worksheet.cell(row=worksheet.max_row, column=worksheet.max_column).coordinate}"
            worksheet.conditional_formatting.add(data_range, FormulaRule(formula=['$C2=TRUE'], fill=light_green_fill))
            worksheet.conditional_formatting.add(data_range, FormulaRule(formula=['$C2=FALSE'], fill=light_red_fill))

            # Add an outer border around the entire populated part of the sheet.
            for row in range(1, worksheet.max_row + 1):
                for col in range(1, worksheet.max_column + 1):
                    cell = worksheet.cell(row=row, column=col)
                    border = copy(cell.border)
                    if row == 1:
                        border.top = gray_side
                    if row == worksheet.max_row:
                        border.bottom = gray_side
                    if col == 1:
                        border.left = gray_side
                    if col == worksheet.max_column:
                        border.right = gray_side
                    cell.border = border

            # Add an inner border when the subject changes.
            for row in range(1, worksheet.max_row):
                current_name = worksheet.cell(row=row, column=1).value
                next_name = worksheet.cell(row=row + 1, column=1).value
                if current_name != next_name:
                    for col in range(1, worksheet.max_column + 1):
                        cell = worksheet.cell(row=row, column=col)
                        border = copy(cell.border)
                        border.bottom = gray_side
                        cell.border = border

    green("A terhes.xlsx file sikeresen elkészítve!")


def load_files(subdir):
    files = [f for f in subdir.iterdir() if f.suffix.lower() in (".xls", ".xlsx") and not f.name.startswith("~$")]
    if len(files) != 3:
        red(f" [!] A(z) {subdir.name} mappában {len(files)} Excel fájl van, nem 3.")
        raise DataLoadError

    def find_file_with_word(word):
        matches = [f for f in files if word in f.name.lower()]
        if len(matches) == 0:
            red(f' [!] A(z) {subdir.name} mappában nincs "{word}" Excel file.')
            raise DataLoadError
        if len(matches) > 1:
            red(f' [!] A(z) {subdir.name} mappában túl sok file nevében szerepel a "{word}" szó.')
            raise DataLoadError
        return matches[0]

    first = find_file_with_word("elso")
    first_trials = process_excel(first)
    first_rows = [(subdir.name, *trial) for trial in first_trials]

    second = find_file_with_word("masodik")
    second_trials = process_excel(second)
    second_rows = [(subdir.name, *trial) for trial in second_trials]

    third = find_file_with_word("harmadik")
    third_trials = process_excel(third)
    third_rows = [(subdir.name, *trial) for trial in third_trials]

    return first_rows, second_rows, third_rows


def process_excel(file):
    df = pd.read_excel(file, usecols=["Behavior", "Start (s)"])
    behaviors = [Behavior(str(row["Behavior"]), float(row["Start (s)"])) for _, row in df.iterrows()]
    starts = [i for i, b in enumerate(behaviors) if re.fullmatch(r"start\d+", b.name)]
    groups = [behaviors[start:end] for start, end in zip(starts, starts[1:] + [len(behaviors)])]
    trials = []

    for behavior in behaviors:
        BEHAVIOR_NAMES.add(behavior.name)

    for i, group in enumerate(groups):

        def find_behaviors(regex, min=None, max=None):
            matches = [behavior for behavior in group if re.fullmatch(regex, behavior.name)]
            if min and len(matches) < min:
                red(f" [!] A {file} file {i+1}. tesztben {len(matches)} db {regex} van (min: {min})")
                raise InvalidDataError
            if max and len(matches) > max:
                red(f" [!] A {file} file {i+1}. tesztben {len(matches)} db {regex} van (max: {max})")
                raise InvalidDataError
            if max == 1:
                return matches[0] if matches else None
            return matches

        start = find_behaviors(r"start\d+", min=1, max=1)
        stop = find_behaviors(r"stop\d+", max=1)
        approach_start = find_behaviors(r"approach_start", min=1, max=1)
        arrive_door = find_behaviors(r"arrive_door", max=1)

        valid = stop is not None

        # The trial cannot pass without arriving at the door.
        if not arrive_door:
            if stop:
                cyan(f' [x] A {file} file {i+1}. tesztben van stop de nincs arrive_door.')
            valid = False

        if stop and group[-1].name[:4] != "stop" and stop.time > group[-1].time:
            yellow(f' [?] A {file} file {i+1}. tesztben van behavior a stop után.')

        trials.append(Trial(
            idx = i + 1,
            valid = valid,
            valid_count = 0,  # Temporarily.
            lat_pass = stop.time - approach_start.time if valid else None,
            lat_arrive = arrive_door.time - approach_start.time if arrive_door else None,
            lat_hesit_start = approach_start.time - start.time,
            lat_hesit_pass = stop.time - arrive_door.time if valid and arrive_door else None,
            freq_attempt_pass = len(find_behaviors(r"attempt_pass")),
            freq_alternative_side = len(find_behaviors(r"alternative_side")),
            freq_lookback_exp = len(find_behaviors(r"lookback_exp")),
        ))

        # If the attempt did not pass, do not consider future trials.
        if not valid:
            if i != len(groups) - 1:
                cyan(f' [!] A {file} file {i+1}. teszt bukott de van következő trial.')
            break

    valid_count = len([t for t in trials if t.valid])
    trials = [Trial(**{**t._asdict(), "valid_count": valid_count}) for t in trials]

    return trials


class InvalidDataError(Exception):
    pass


class DataLoadError(Exception):
    pass


def red(msg):
    print(f"\n\033[31m{msg}\033[0m")

def green(msg):
    print(f"\n\033[32m{msg}\033[0m")

def yellow(msg):
    print(f"\n\033[33m{msg}\033[0m")

def cyan(msg):
    if DEBUG:
        print(f"\n\033[36m{msg}\033[0m")


if __name__ == "__main__":
    main()
