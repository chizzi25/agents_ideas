"""Excel workbook management with deduplication and run history.

Manages persistent Excel workbook with two sheets:
- Items sheet: accumulates news items across runs with deduplication
- Run History sheet: audit trail of every run
"""

import logging
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path
from typing import List, Optional, Tuple
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import fetch
import config

logger = logging.getLogger(__name__)


def normalize_url(url: str) -> str:
    """Normalize URL for deduplication."""
    url = url.strip().rstrip("/")
    for param in ["utm_source", "utm_medium", "utm_campaign", "fbclid"]:
        url = url.split(f"{param}=")[0].rstrip("?&")
    return url.lower()


def titles_similar(title1: str, title2: str, threshold: float = None) -> bool:
    """Check if two titles are near-identical."""
    if threshold is None:
        threshold = config.TITLE_SIMILARITY_THRESHOLD
    return SequenceMatcher(None, title1.lower(), title2.lower()).ratio() >= threshold


def is_duplicate_in_workbook(item: fetch.NewsItem, existing_urls: set, existing_titles: List[str]) -> bool:
    """Check if item already exists in workbook by URL or near-identical title."""
    normalized_url = normalize_url(item.url)
    if normalized_url in existing_urls:
        return True
    for existing_title in existing_titles:
        if titles_similar(item.title, existing_title):
            return True
    return False


def load_existing_items(workbook_path: str) -> Tuple[set, List[str]]:
    """Load existing URLs and titles from workbook for deduplication.
    
    Returns:
        Tuple of (set of normalized URLs, list of titles)
    """
    existing_urls = set()
    existing_titles = []
    
    path = Path(workbook_path)
    if not path.exists():
        return existing_urls, existing_titles
    
    wb = None
    try:
        wb = openpyxl.load_workbook(workbook_path, read_only=True)
        
        if config.WORKBOOK_SHEET_ITEMS in wb.sheetnames:
            ws = wb[config.WORKBOOK_SHEET_ITEMS]
            
            # Skip header row
            for row in ws.iter_rows(min_row=2):
                # URL is at index 8 (0-based in new schema), Title at index 3
                # For old schema, URL was at index 6, Title at index 2
                # We'll check the column count to determine schema
                url_idx = 8 if ws.max_column >= 9 else 6
                title_idx = 3 if ws.max_column >= 9 else 2
                
                if len(row) > url_idx and row[url_idx].value:
                    existing_urls.add(normalize_url(str(row[url_idx].value)))
                if len(row) > title_idx and row[title_idx].value:
                    existing_titles.append(str(row[title_idx].value))
        
        logger.info(f"Loaded {len(existing_urls)} existing URLs and {len(existing_titles)} titles from workbook")
        
    except Exception as e:
        logger.error(f"Error loading existing items from workbook: {e}")
    finally:
        if wb:
            wb.close()
    
    return existing_urls, existing_titles


def detect_workbook_schema(workbook_path: str) -> bool:
    """Detect if workbook has the new schema (with Business Group and Case Study columns).
    
    Returns:
        True if workbook has new schema, False if old schema
    """
    path = Path(workbook_path)
    if not path.exists():
        return True  # New workbooks will use new schema
    
    wb = None
    try:
        wb = openpyxl.load_workbook(workbook_path, read_only=True)
        
        if config.WORKBOOK_SHEET_ITEMS not in wb.sheetnames:
            return True  # New sheet will use new schema
        
        ws = wb[config.WORKBOOK_SHEET_ITEMS]
        
        # Check if header row has the new columns
        header_row = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        
        # New schema has "Business Group" and "Case Study" columns
        has_business_group = "Business Group" in header_row
        has_case_study = "Case Study" in header_row
        
        return has_business_group and has_case_study
        
    except Exception as e:
        logger.warning(f"Error detecting workbook schema: {e}")
        return True  # Assume new schema on error
    finally:
        if wb:
            wb.close()


def migrate_workbook_schema(workbook_path: str):
    """Migrate an old schema workbook to the new schema.
    
    Inserts "Business Group" and "Case Study" columns into the Items sheet,
    preserving all existing data, hyperlinks, formatting, freeze panes, and autofilter.
    
    This is a safe migration that reads the full workbook before writing.
    """
    logger.info(f"Migrating workbook to new schema: {workbook_path}")
    
    wb = openpyxl.load_workbook(workbook_path)
    
    try:
        if config.WORKBOOK_SHEET_ITEMS not in wb.sheetnames:
            logger.warning("Items sheet not found, skipping migration")
            return
        
        ws = wb[config.WORKBOOK_SHEET_ITEMS]
        
        # Read all data from the sheet
        all_data = []
        all_hyperlinks = {}
        
        for row_idx, row in enumerate(ws.iter_rows(), start=1):
            row_values = [cell.value for cell in row]
            all_data.append(row_values)
            
            # Store hyperlinks by (row, col)
            for col_idx, cell in enumerate(row, start=1):
                if cell.hyperlink:
                    all_hyperlinks[(row_idx, col_idx)] = cell.hyperlink
        
        # Clear the sheet
        ws.delete_rows(1, ws.max_row)
        
        # Write new header with new columns
        # Old columns: Date Added, Category, Title, Source, Published Date, Summary, URL, Score
        # New columns: Date Added, Category, Business Group, Title, Source, Published Date, Summary, Case Study, URL, Score
        new_header = [
            "Date Added",
            "Category",
            "Business Group",
            "Title",
            "Source",
            "Published Date",
            "Summary",
            "Case Study",
            "URL",
            "Score"
        ]
        
        for col_idx, header_value in enumerate(new_header, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header_value)
            cell.font = Font(bold=True)
        
        # Write data with new columns inserted
        # Business Group goes after Category (index 2 -> insert at 3)
        # Case Study goes after Summary (index 6 -> insert at 8)
        for row_idx, old_row in enumerate(all_data[1:], start=2):  # Skip header
            if not old_row:  # Skip empty rows
                continue
            
            # Map old columns to new positions
            # Old: 0=Date, 1=Category, 2=Title, 3=Source, 4=PubDate, 5=Summary, 6=URL, 7=Score
            # New: 0=Date, 1=Category, 2=BusinessGroup, 3=Title, 4=Source, 5=PubDate, 6=Summary, 7=CaseStudy, 8=URL, 9=Score
            new_row = [None] * len(new_header)
            new_row[0] = old_row[0] if len(old_row) > 0 else None  # Date Added
            new_row[1] = old_row[1] if len(old_row) > 1 else None  # Category
            new_row[2] = ""  # Business Group (new, blank for old rows)
            new_row[3] = old_row[2] if len(old_row) > 2 else None  # Title
            new_row[4] = old_row[3] if len(old_row) > 3 else None  # Source
            new_row[5] = old_row[4] if len(old_row) > 4 else None  # Published Date
            new_row[6] = old_row[5] if len(old_row) > 5 else None  # Summary
            new_row[7] = ""  # Case Study (new, blank for old rows)
            new_row[8] = old_row[6] if len(old_row) > 6 else None  # URL
            new_row[9] = old_row[7] if len(old_row) > 7 else None  # Score
            
            # Write the row
            for col_idx, value in enumerate(new_row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)
        
        # Restore hyperlinks (URL column moved from index 7 to index 9)
        for (row_idx, col_idx), hyperlink in all_hyperlinks.items():
            # Old URL column was 8 (1-based), new is 10 (1-based)
            if col_idx == 8:  # Old URL column
                ws.cell(row=row_idx, column=10).hyperlink = hyperlink
                ws.cell(row=row_idx, column=10).style = "Hyperlink"
            else:
                # Other columns shifted
                if col_idx < 3:  # Before Business Group insertion
                    ws.cell(row=row_idx, column=col_idx).hyperlink = hyperlink
                elif col_idx < 7:  # Before Case Study insertion (shifted by 1)
                    ws.cell(row=row_idx, column=col_idx + 1).hyperlink = hyperlink
                else:  # After Case Study insertion (shifted by 2)
                    ws.cell(row=row_idx, column=col_idx + 2).hyperlink = hyperlink
        
        # Re-apply formatting
        setup_worksheet(ws, new_header, freeze_header=False)
        
        # Save the migrated workbook
        wb.save(workbook_path)
        logger.info(f"Successfully migrated workbook to new schema")
        
    except Exception as e:
        logger.error(f"Error migrating workbook schema: {e}")
        raise
    finally:
        wb.close()


def setup_worksheet(ws, columns: List[str], freeze_header: bool = True):
    """Setup worksheet with headers, formatting, and autofilter."""
    # Write headers
    for col_idx, column_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=column_name)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        
        # Set column width
        col_letter = get_column_letter(col_idx)
        width = config.COLUMN_WIDTHS.get(column_name, 20)
        ws.column_dimensions[col_letter].width = width
    
    # Freeze header row
    if freeze_header:
        ws.freeze_panes = "A2"
    
    # Enable autofilter
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"


def create_workbook(workbook_path: str):
    """Create a new workbook with both sheets."""
    wb = openpyxl.Workbook()
    
    # Remove default sheet
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])
    
    # Create Items sheet
    ws_items = wb.create_sheet(config.WORKBOOK_SHEET_ITEMS)
    setup_worksheet(ws_items, config.ITEMS_COLUMNS)
    
    # Create Run History sheet
    ws_history = wb.create_sheet(config.WORKBOOK_SHEET_HISTORY)
    setup_worksheet(ws_history, config.HISTORY_COLUMNS)
    
    wb.save(workbook_path)
    logger.info(f"Created new workbook: {workbook_path}")


def is_workbook_locked(workbook_path: str) -> bool:
    """Check if workbook is locked (open in Excel)."""
    path = Path(workbook_path)
    if not path.exists():
        return False
    
    try:
        # Try to open in read-only mode to check if locked
        wb = openpyxl.load_workbook(workbook_path, read_only=True)
        wb.close()
        return False
    except PermissionError:
        return True
    except Exception:
        return False


def append_items_to_workbook(
    workbook_path: str,
    summarized_items: dict[str, List[tuple[fetch.NewsItem, float, str, str, str]]],
    run_date: datetime
) -> Tuple[int, int]:
    """Append new items to workbook, skipping duplicates.
    
    Args:
        workbook_path: Path to Excel workbook
        summarized_items: Dict of category -> list of (item, score, summary, case_study_desc, case_study_url)
        run_date: Date of this run for "Date Added" column
    
    Returns:
        Tuple of (items_added, items_skipped)
    """
    # Load existing items for deduplication
    existing_urls, existing_titles = load_existing_items(workbook_path)
    
    # Create workbook if it doesn't exist
    path = Path(workbook_path)
    if not path.exists():
        create_workbook(workbook_path)
        existing_urls, existing_titles = load_existing_items(workbook_path)
    else:
        # Check if migration is needed
        if not detect_workbook_schema(workbook_path):
            migrate_workbook_schema(workbook_path)
            # Reload existing items after migration
            existing_urls, existing_titles = load_existing_items(workbook_path)
    
    # Check if locked
    if is_workbook_locked(workbook_path):
        raise PermissionError(
            f"Workbook '{workbook_path}' is open in Excel. "
            f"Please close it and try again."
        )
    
    # Load workbook for writing
    wb = openpyxl.load_workbook(workbook_path)
    
    try:
        # Ensure Items sheet exists
        if config.WORKBOOK_SHEET_ITEMS not in wb.sheetnames:
            ws_items = wb.create_sheet(config.WORKBOOK_SHEET_ITEMS)
            setup_worksheet(ws_items, config.ITEMS_COLUMNS)
        else:
            ws_items = wb[config.WORKBOOK_SHEET_ITEMS]
        
        # Find next empty row
        next_row = ws_items.max_row + 1 if ws_items.max_row > 1 else 2
        
        items_added = 0
        items_skipped = 0
        
        # Add items from all categories
        for category_key, items_with_summaries in summarized_items.items():
            category_name = config.CATEGORIES[category_key].name
            
            for item, score, summary, case_study_desc, case_study_url in items_with_summaries:
                # Check for duplicates
                if is_duplicate_in_workbook(item, existing_urls, existing_titles):
                    items_skipped += 1
                    logger.debug(f"Skipping duplicate: {item.title}")
                    continue
                
                # Add new row with new schema
                # Columns: Date Added, Category, Business Group, Title, Source, Published Date, Summary, Case Study, URL, Score
                ws_items.cell(row=next_row, column=1, value=run_date.strftime("%Y-%m-%d"))
                ws_items.cell(row=next_row, column=2, value=category_name)
                ws_items.cell(row=next_row, column=3, value=item.business_group or "")
                ws_items.cell(row=next_row, column=4, value=item.title)
                ws_items.cell(row=next_row, column=5, value=item.source)
                ws_items.cell(row=next_row, column=6, value=item.published_date.strftime("%Y-%m-%d") if item.published_date else "")
                ws_items.cell(row=next_row, column=7, value=summary)
                ws_items.cell(row=next_row, column=8, value=case_study_desc)
                ws_items.cell(row=next_row, column=9, value=case_study_url)
                ws_items.cell(row=next_row, column=10, value=round(score, 3))
                
                # Make URL a hyperlink (column 9)
                cell = ws_items.cell(row=next_row, column=9)
                cell.hyperlink = item.url
                cell.style = "Hyperlink"
                
                # Make Case Study URL a hyperlink if present (column 8)
                if case_study_url:
                    cell_cs = ws_items.cell(row=next_row, column=8)
                    cell_cs.hyperlink = case_study_url
                    cell_cs.style = "Hyperlink"
                
                # Track for deduplication
                existing_urls.add(normalize_url(item.url))
                existing_titles.append(item.title)
                
                items_added += 1
                next_row += 1
        
        # Sort by Date Added descending (newest first)
        if items_added > 0:
            # Convert to list for sorting (extract cell values, not Cell objects)
            data = []
            for row in ws_items.iter_rows(min_row=2):
                if row[0].value:  # Date Added column
                    row_values = [cell.value for cell in row]
                    row_hyperlinks = [cell.hyperlink for cell in row]
                    data.append((row_values, row_hyperlinks))
            
            # Sort by Date Added (column 0) descending
            data.sort(key=lambda x: x[0][0] or datetime.min, reverse=True)
            
            # Clear and re-write sorted data
            for row in ws_items.iter_rows(min_row=2):
                for cell in row:
                    cell.value = None
                    cell.hyperlink = None
            
            for row_idx, (row_values, row_hyperlinks) in enumerate(data, start=2):
                for col_idx, cell_value in enumerate(row_values, start=1):
                    ws_items.cell(row=row_idx, column=col_idx, value=cell_value)
                    # Restore hyperlink for URL column (column 9)
                    if col_idx == 9 and row_hyperlinks[col_idx - 1]:
                        ws_items.cell(row=row_idx, column=col_idx).hyperlink = row_hyperlinks[col_idx - 1]
                        ws_items.cell(row=row_idx, column=col_idx).style = "Hyperlink"
                    # Restore hyperlink for Case Study column (column 8)
                    if col_idx == 8 and row_hyperlinks[col_idx - 1]:
                        ws_items.cell(row=row_idx, column=col_idx).hyperlink = row_hyperlinks[col_idx - 1]
                        ws_items.cell(row=row_idx, column=col_idx).style = "Hyperlink"
        
        # Save workbook
        wb.save(workbook_path)
        
        logger.info(f"Appended {items_added} items, skipped {items_skipped} duplicates")
        
        return items_added, items_skipped
    finally:
        wb.close()


def create_this_week_sheet(workbook_path: str, summarized_items: dict[str, List[tuple[fetch.NewsItem, float, str, str, str]]], run_date: datetime):
    """Create or refresh 'This Week' sheet with only current run's items."""
    # Check if locked
    if is_workbook_locked(workbook_path):
        raise PermissionError(
            f"Workbook '{workbook_path}' is open in Excel. "
            f"Please close it and try again."
        )
    
    wb = openpyxl.load_workbook(workbook_path)
    
    try:
        # Remove existing This Week sheet if present
        if config.WORKBOOK_SHEET_THIS_WEEK in wb.sheetnames:
            wb.remove(wb[config.WORKBOOK_SHEET_THIS_WEEK])
        
        # Create new This Week sheet
        ws_this_week = wb.create_sheet(config.WORKBOOK_SHEET_THIS_WEEK)
        setup_worksheet(ws_this_week, config.ITEMS_COLUMNS)
        
        # Add current run's items
        row = 2
        for category_key, items_with_summaries in summarized_items.items():
            category_name = config.CATEGORIES[category_key].name
            
            for item, score, summary, case_study_desc, case_study_url in items_with_summaries:
                # Columns: Date Added, Category, Business Group, Title, Source, Published Date, Summary, Case Study, URL, Score
                ws_this_week.cell(row=row, column=1, value=run_date.strftime("%Y-%m-%d"))
                ws_this_week.cell(row=row, column=2, value=category_name)
                ws_this_week.cell(row=row, column=3, value=item.business_group or "")
                ws_this_week.cell(row=row, column=4, value=item.title)
                ws_this_week.cell(row=row, column=5, value=item.source)
                ws_this_week.cell(row=row, column=6, value=item.published_date.strftime("%Y-%m-%d") if item.published_date else "")
                ws_this_week.cell(row=row, column=7, value=summary)
                ws_this_week.cell(row=row, column=8, value=case_study_desc)
                ws_this_week.cell(row=row, column=9, value=case_study_url)
                ws_this_week.cell(row=row, column=10, value=round(score, 3))
                
                # Make URL a hyperlink (column 9)
                cell = ws_this_week.cell(row=row, column=9)
                cell.hyperlink = item.url
                cell.style = "Hyperlink"
                
                # Make Case Study URL a hyperlink if present (column 8)
                if case_study_url:
                    cell_cs = ws_this_week.cell(row=row, column=8)
                    cell_cs.hyperlink = case_study_url
                    cell_cs.style = "Hyperlink"
                
                row += 1
        
        wb.save(workbook_path)
        
        logger.info(f"Created/refreshed 'This Week' sheet with {row - 2} items")
    finally:
        wb.close()


def append_run_history(
    workbook_path: str,
    run_timestamp: datetime,
    items_fetched: int,
    items_shortlisted: int,
    new_items_added: int,
    duplicates_skipped: int,
    status: str,
    notes: str
):
    """Append a row to the Run History sheet."""
    # Check if locked
    if is_workbook_locked(workbook_path):
        raise PermissionError(
            f"Workbook '{workbook_path}' is open in Excel. "
            f"Please close it and try again."
        )
    
    # Create workbook if it doesn't exist
    path = Path(workbook_path)
    if not path.exists():
        create_workbook(workbook_path)
    
    wb = openpyxl.load_workbook(workbook_path)
    
    try:
        # Ensure Run History sheet exists
        if config.WORKBOOK_SHEET_HISTORY not in wb.sheetnames:
            ws_history = wb.create_sheet(config.WORKBOOK_SHEET_HISTORY)
            setup_worksheet(ws_history, config.HISTORY_COLUMNS)
        else:
            ws_history = wb[config.WORKBOOK_SHEET_HISTORY]
        
        # Find next empty row
        next_row = ws_history.max_row + 1 if ws_history.max_row > 1 else 2
        
        # Add run history row
        ws_history.cell(row=next_row, column=1, value=run_timestamp.isoformat())
        ws_history.cell(row=next_row, column=2, value=items_fetched)
        ws_history.cell(row=next_row, column=3, value=items_shortlisted)
        ws_history.cell(row=next_row, column=4, value=new_items_added)
        ws_history.cell(row=next_row, column=5, value=duplicates_skipped)
        ws_history.cell(row=next_row, column=6, value=status)
        ws_history.cell(row=next_row, column=7, value=notes)
        
        # Sort by Run Timestamp descending (newest first)
        if next_row > 2:
            data = []
            for row in ws_history.iter_rows(min_row=2):
                if row[0].value:
                    row_values = [cell.value for cell in row]
                    data.append(row_values)
            
            data.sort(key=lambda x: x[0] or "", reverse=True)
            
            for row in ws_history.iter_rows(min_row=2):
                for cell in row:
                    cell.value = None
            
            for row_idx, row_values in enumerate(data, start=2):
                for col_idx, cell_value in enumerate(row_values, start=1):
                    ws_history.cell(row=row_idx, column=col_idx, value=cell_value)
        
        wb.save(workbook_path)
        
        logger.info(f"Appended run history: {status} - {notes}")
    finally:
        wb.close()


def write_to_workbook(
    workbook_path: str,
    summarized_items: dict[str, List[tuple[fetch.NewsItem, float, str]]],
    run_date: datetime,
    items_fetched: int,
    items_shortlisted: int,
    status: str,
    notes: str,
    create_this_week: bool = True
) -> Tuple[int, int]:
    """Write items and run history to workbook.
    
    Args:
        workbook_path: Path to Excel workbook
        summarized_items: Dict of category -> list of (item, score, summary)
        run_date: Date of this run
        items_fetched: Total items fetched
        items_shortlisted: Total items shortlisted
        status: Run status (SUCCESS, PARTIAL, FAILED)
        notes: Run notes
        create_this_week: Whether to create/refresh This Week sheet
    
    Returns:
        Tuple of (items_added, items_skipped)
    """
    # Append items to main sheet
    items_added, items_skipped = append_items_to_workbook(
        workbook_path, summarized_items, run_date
    )
    
    # Create/refresh This Week sheet
    if create_this_week:
        create_this_week_sheet(workbook_path, summarized_items, run_date)
    
    # Append run history
    append_run_history(
        workbook_path=workbook_path,
        run_timestamp=run_date,
        items_fetched=items_fetched,
        items_shortlisted=items_shortlisted,
        new_items_added=items_added,
        duplicates_skipped=items_skipped,
        status=status,
        notes=notes
    )
    
    return items_added, items_skipped
