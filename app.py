import io
import re
from copy import copy
from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection

INVALID_SHEET_CHARS = r'[\\/*?:\[\]]'
MAX_SHEET_NAME_LENGTH = 31


def clean_sheet_title(title: str) -> str:
    """Make a string safe as an Excel sheet name."""
    title = Path(title).stem if title else "Ark"
    title = re.sub(INVALID_SHEET_CHARS, "-", title).strip()
    title = title.strip("'")
    if not title:
        title = "Ark"
    return title[:MAX_SHEET_NAME_LENGTH]


def unique_sheet_title(workbook: Workbook, desired_title: str) -> str:
    """Return a valid, unique Excel sheet title within a workbook."""
    base = clean_sheet_title(desired_title)
    if base not in workbook.sheetnames:
        return base

    counter = 2
    while True:
        suffix = f"_{counter}"
        candidate = f"{base[:MAX_SHEET_NAME_LENGTH - len(suffix)]}{suffix}"
        if candidate not in workbook.sheetnames:
            return candidate
        counter += 1


def copy_cell(source_cell, target_cell, translate_formula: bool = False):
    """Copy value/formula and cell-level formatting from one cell to another."""
    value = source_cell.value

    if translate_formula and source_cell.data_type == "f" and isinstance(value, str):
        try:
            value = Translator(value, origin=source_cell.coordinate).translate_formula(target_cell.coordinate)
        except Exception:
            # If a formula is too complex to translate, keep it exactly as written.
            value = source_cell.value

    target_cell.value = value

    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.fill = copy(source_cell.fill)
        target_cell.border = copy(source_cell.border)
        target_cell.alignment = copy(source_cell.alignment)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)

    if source_cell.hyperlink:
        target_cell._hyperlink = copy(source_cell.hyperlink)

    if source_cell.comment:
        target_cell.comment = copy(source_cell.comment)


def copy_row_dimensions(source_ws, target_ws, row_offset: int = 0):
    for row_idx, source_dim in source_ws.row_dimensions.items():
        target_dim = target_ws.row_dimensions[row_idx + row_offset]
        target_dim.height = source_dim.height
        target_dim.hidden = source_dim.hidden
        target_dim.outlineLevel = source_dim.outlineLevel
        target_dim.collapsed = source_dim.collapsed


def copy_column_dimensions_same_position(source_ws, target_ws):
    for col_letter, source_dim in source_ws.column_dimensions.items():
        target_dim = target_ws.column_dimensions[col_letter]
        target_dim.width = source_dim.width
        target_dim.hidden = source_dim.hidden
        target_dim.outlineLevel = source_dim.outlineLevel
        target_dim.collapsed = source_dim.collapsed
        target_dim.bestFit = source_dim.bestFit


def merge_column_dimensions_by_max_width(source_ws, target_ws):
    """For one-long-sheet mode, use the widest width seen for each column."""
    for col_idx in range(1, source_ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        source_width = source_ws.column_dimensions[col_letter].width
        if source_width is None:
            continue
        target_width = target_ws.column_dimensions[col_letter].width
        if target_width is None or source_width > target_width:
            target_ws.column_dimensions[col_letter].width = min(source_width, 80)


def copy_merged_cells(source_ws, target_ws, row_offset: int = 0):
    for merged_range in source_ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        target_ws.merge_cells(
            start_row=min_row + row_offset,
            start_column=min_col,
            end_row=max_row + row_offset,
            end_column=max_col,
        )


def copy_same_position_conditional_formatting(source_ws, target_ws):
    """Best-effort copy of conditional formatting for sheets copied 1:1."""
    try:
        for cf_range, rules in source_ws.conditional_formatting._cf_rules.items():
            for rule in rules:
                target_ws.conditional_formatting.add(str(cf_range), copy(rule))
    except Exception:
        # Conditional formatting can contain rules openpyxl cannot safely duplicate.
        pass


def copy_same_position_data_validations(source_ws, target_ws):
    """Best-effort copy of dropdowns/data validation for sheets copied 1:1."""
    try:
        for data_validation in source_ws.data_validations.dataValidation:
            target_ws.add_data_validation(copy(data_validation))
    except Exception:
        pass


def copy_basic_sheet_settings_same_position(source_ws, target_ws):
    """Copy settings that make sense when a sheet is copied to its own output sheet."""
    try:
        target_ws.sheet_format = copy(source_ws.sheet_format)
        target_ws.sheet_properties = copy(source_ws.sheet_properties)
        target_ws.page_margins = copy(source_ws.page_margins)
        target_ws.page_setup = copy(source_ws.page_setup)
        target_ws.print_options = copy(source_ws.print_options)
        target_ws.freeze_panes = source_ws.freeze_panes
        target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
        target_ws.sheet_view.zoomScale = source_ws.sheet_view.zoomScale
        target_ws.sheet_view.zoomScaleNormal = source_ws.sheet_view.zoomScaleNormal
        target_ws.sheet_view.view = source_ws.sheet_view.view
        if source_ws.auto_filter and source_ws.auto_filter.ref:
            target_ws.auto_filter.ref = source_ws.auto_filter.ref
        target_ws.print_title_rows = source_ws.print_title_rows
        target_ws.print_title_cols = source_ws.print_title_cols
    except Exception:
        pass


def copy_worksheet_to_new_sheet(source_ws, target_ws):
    """Copy a source worksheet into a new worksheet in the same cell positions."""
    copy_basic_sheet_settings_same_position(source_ws, target_ws)
    copy_column_dimensions_same_position(source_ws, target_ws)
    copy_row_dimensions(source_ws, target_ws, row_offset=0)

    for row in source_ws.iter_rows():
        for source_cell in row:
            target_cell = target_ws.cell(row=source_cell.row, column=source_cell.column)
            copy_cell(source_cell, target_cell, translate_formula=False)

    copy_merged_cells(source_ws, target_ws, row_offset=0)
    copy_same_position_conditional_formatting(source_ws, target_ws)
    copy_same_position_data_validations(source_ws, target_ws)


def add_separator_row(target_ws, row_number: int, text: str, width: int):
    """Add a clear divider row between imported sheets/files."""
    width = max(width, 1)
    cell = target_ws.cell(row=row_number, column=1)
    cell.value = text
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="4F81BD")
    cell.alignment = Alignment(vertical="center")

    if width > 1:
        target_ws.merge_cells(start_row=row_number, start_column=1, end_row=row_number, end_column=width)

    target_ws.row_dimensions[row_number].height = 22


def append_worksheet_to_long_sheet(source_ws, target_ws, start_row: int, file_name: str, sheet_name: str) -> int:
    """Append a worksheet to one long sheet, preserving cell-level formatting as much as possible."""
    source_width = max(source_ws.max_column, 1)
    separator_text = f"FIL: {file_name} | FANE: {sheet_name}"
    add_separator_row(target_ws, start_row, separator_text, source_width)

    first_data_row = start_row + 1
    row_offset = first_data_row - 1

    merge_column_dimensions_by_max_width(source_ws, target_ws)
    copy_row_dimensions(source_ws, target_ws, row_offset=row_offset)

    for row in source_ws.iter_rows():
        for source_cell in row:
            target_cell = target_ws.cell(row=source_cell.row + row_offset, column=source_cell.column)
            copy_cell(source_cell, target_cell, translate_formula=True)

    copy_merged_cells(source_ws, target_ws, row_offset=row_offset)

    # Empty row after each imported block.
    return first_data_row + source_ws.max_row + 1


def save_workbook_to_bytes(workbook: Workbook) -> bytes:
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


def load_uploaded_workbooks(uploaded_files):
    """Read uploaded .xlsx files and return workbook records plus errors."""
    records = []
    errors = []

    for idx, uploaded_file in enumerate(uploaded_files):
        try:
            raw_bytes = uploaded_file.getvalue()
            wb = load_workbook(io.BytesIO(raw_bytes), data_only=False)
            records.append(
                {
                    "id": f"{idx}_{uploaded_file.name}",
                    "name": uploaded_file.name,
                    "size": len(raw_bytes),
                    "workbook": wb,
                    "sheetnames": wb.sheetnames,
                }
            )
        except BadZipFile:
            errors.append(f"{uploaded_file.name}: Filen ligner ikke en gyldig .xlsx-fil.")
        except Exception as exc:
            errors.append(f"{uploaded_file.name}: Kunne ikke læses ({exc}).")

    return records, errors


def build_combined_workbook(records, selected_sheets_by_record_id, combination_mode: str) -> Workbook:
    output_wb = Workbook()
    default_sheet = output_wb.active
    output_wb.remove(default_sheet)

    if combination_mode == "Én lang samlet fane":
        target_ws = output_wb.create_sheet("Samlet data")
        next_row = 1

        for record in records:
            selected_sheets = selected_sheets_by_record_id.get(record["id"], [])
            for sheet_name in selected_sheets:
                source_ws = record["workbook"][sheet_name]
                next_row = append_worksheet_to_long_sheet(
                    source_ws=source_ws,
                    target_ws=target_ws,
                    start_row=next_row,
                    file_name=record["name"],
                    sheet_name=sheet_name,
                )
        target_ws.freeze_panes = "A1"
        return output_wb

    for record in records:
        selected_sheets = selected_sheets_by_record_id.get(record["id"], [])
        multiple_sheets_from_file = len(selected_sheets) > 1

        for sheet_name in selected_sheets:
            source_ws = record["workbook"][sheet_name]
            if multiple_sheets_from_file:
                desired_title = f"{Path(record['name']).stem} - {sheet_name}"
            else:
                desired_title = Path(record["name"]).stem
            target_title = unique_sheet_title(output_wb, desired_title)
            target_ws = output_wb.create_sheet(target_title)
            copy_worksheet_to_new_sheet(source_ws, target_ws)

    if not output_wb.sheetnames:
        output_wb.create_sheet("Tom")

    return output_wb


def count_selected_sheets(records, selected_sheets_by_record_id) -> int:
    return sum(len(selected_sheets_by_record_id.get(record["id"], [])) for record in records)


st.set_page_config(
    page_title="Excel-samler",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Excel-samler")
st.write(
    "Upload flere `.xlsx`-filer, vælg hvordan de skal kombineres, "
    "og download én samlet Excel-workbook."
)

with st.expander("Hvad kan programmet bevare?", expanded=False):
    st.write(
        "Programmet bevarer almindelig Excel-formatering som farver, skrifttyper, "
        "talformater, kolonnebredder, rækkehøjder, merged cells, links, kommentarer "
        "og formler. Ved én lang samlet fane bliver der indsat en blå skillerække "
        "mellem hver fil/fane. Avancerede Excel-elementer som makroer, pivottabeller, "
        "slicers, indlejrede billeder og nogle grafer kan ikke garanteres 1:1."
    )

uploaded_files = st.file_uploader(
    "Vælg Excel-filer",
    type=["xlsx"],
    accept_multiple_files=True,
    help="Du kan vælge mange filer på én gang. Hold Shift eller Cmd/Ctrl nede, når du vælger filer.",
)

if uploaded_files:
    records, loading_errors = load_uploaded_workbooks(uploaded_files)

    if loading_errors:
        st.error("Nogle filer kunne ikke læses:")
        for error in loading_errors:
            st.write(f"- {error}")

    if records:
        total_size_mb = sum(record["size"] for record in records) / (1024 * 1024)
        st.success(f"{len(records)} fil(er) indlæst. Samlet størrelse: {total_size_mb:.2f} MB")

        combination_mode = st.radio(
            "Hvordan skal filerne kombineres?",
            options=["Én fane pr. fil/fane", "Én lang samlet fane"],
            help="Vælg om hver fil/fane skal ligge på sin egen Excel-fane, eller om alt skal lægges efter hinanden på én fane.",
        )

        sheet_selection_mode = st.radio(
            "Hvilke faner skal med fra filerne?",
            options=["Første fane i hver fil", "Alle faner", "Vælg faner manuelt"],
            help="Hvis nogle filer har flere faner, kan du vælge præcis hvilke faner der skal med.",
        )

        selected_sheets_by_record_id = {}

        if sheet_selection_mode == "Første fane i hver fil":
            for record in records:
                selected_sheets_by_record_id[record["id"]] = [record["sheetnames"][0]]

        elif sheet_selection_mode == "Alle faner":
            for record in records:
                selected_sheets_by_record_id[record["id"]] = record["sheetnames"]

        else:
            st.write("Vælg faner pr. fil:")
            for record in records:
                with st.expander(f"{record['name']} — {len(record['sheetnames'])} fane(r)"):
                    selected_sheets_by_record_id[record["id"]] = st.multiselect(
                        label="Faner der skal med",
                        options=record["sheetnames"],
                        default=[record["sheetnames"][0]],
                        key=f"sheets_{record['id']}",
                    )

        selected_count = count_selected_sheets(records, selected_sheets_by_record_id)
        st.info(f"Klar til at kombinere {selected_count} fane(r) fra {len(records)} fil(er).")

        if st.button("Kombinér og lav Excel-fil", type="primary", disabled=selected_count == 0):
            if selected_count == 0:
                st.error("Du skal vælge mindst én fane.")
            else:
                try:
                    with st.spinner("Kombinerer filerne..."):
                        combined_workbook = build_combined_workbook(
                            records=records,
                            selected_sheets_by_record_id=selected_sheets_by_record_id,
                            combination_mode=combination_mode,
                        )
                        output_bytes = save_workbook_to_bytes(combined_workbook)

                    output_name = f"samlet_excel_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
                    st.success("Færdig! Download den samlede Excel-fil herunder.")
                    st.download_button(
                        label="Download samlet Excel-workbook",
                        data=output_bytes,
                        file_name=output_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                except Exception as exc:
                    st.error("Der gik noget galt under kombinationen.")
                    st.exception(exc)
else:
    st.info("Start med at uploade dine `.xlsx`-filer ovenfor.")
