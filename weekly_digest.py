"""Weekly AI Digest orchestrator.

Orchestrates the full pipeline: fetch → shortlist → summarize → write to workbook.
Supports --dry-run flag for preview without modifications.
"""

import argparse
import logging
import sys
from datetime import datetime, timezone
from logging.handlers import RotatingFileHandler
from typing import Tuple

import fetch
import shortlist
import summarize
import workbook
import casestudy
import config


def setup_logging():
    """Setup structured logging to console and rotating log file."""
    logger = logging.getLogger()
    logger.setLevel(getattr(logging, config.LOG_LEVEL.upper()))
    
    # Clear existing handlers to avoid duplicates
    logger.handlers.clear()
    
    # Console handler
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(getattr(logging, config.LOG_LEVEL.upper()))
    console_formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    console_handler.setFormatter(console_formatter)
    logger.addHandler(console_handler)
    
    # File handler with rotation
    file_handler = RotatingFileHandler(
        config.LOG_FILE,
        maxBytes=config.LOG_MAX_BYTES,
        backupCount=config.LOG_BACKUP_COUNT
    )
    file_handler.setLevel(logging.DEBUG)
    file_formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    file_handler.setFormatter(file_formatter)
    logger.addHandler(file_handler)
    
    return logger


def run_digest(dry_run: bool = False) -> Tuple[int, int, str, str]:
    """Run the full digest pipeline.
    
    Args:
        dry_run: If True, print what would happen without modifying files
    
    Returns:
        Tuple of (items_shortlisted, items_added, status, notes)
    """
    logger = logging.getLogger()
    run_start = datetime.now(timezone.utc)
    logger.info("=" * 60)
    logger.info(f"AI Digest Run Started: {run_start.isoformat()}")
    logger.info(f"Dry run: {dry_run}")
    logger.info("=" * 60)
    
    status = "SUCCESS"
    notes = ""
    items_fetched = 0
    items_shortlisted = 0
    items_added = 0
    duplicates_skipped = 0
    
    try:
        # Step 1: Fetch news
        logger.info("Step 1: Fetching news from RSS and Tavily...")
        all_items = fetch.fetch_all_news()
        items_fetched = sum(len(items) for items in all_items.values())
        logger.info(f"Fetched {items_fetched} total items across all categories")
        
        # Step 2: Shortlist items
        logger.info("Step 2: Shortlisting items using deterministic scoring...")
        shortlisted = shortlist.shortlist_all_categories(all_items)
        items_shortlisted = sum(len(items) for items in shortlisted.values())
        logger.info(f"Shortlisted {items_shortlisted} total items")
        
        # Step 3: Summarize items
        logger.info("Step 3: Summarizing items with Ollama...")
        summarized = summarize.summarize_items(shortlisted)
        logger.info(f"Summarized {sum(len(items) for items in summarized.values())} items")
        
        # Step 4: Enrich with case studies
        logger.info("Step 4: Enriching items with case studies...")
        enriched = {}
        for category_key, items_with_summaries in summarized.items():
            # Extract (item, score) pairs for case study enrichment
            items_with_scores = [(item, score) for item, score, summary in items_with_summaries]
            # Enrich with case studies
            items_with_case_studies = casestudy.enrich_items_with_case_studies(items_with_scores)
            # Combine back with summaries
            enriched_items = []
            for idx, (item, score, case_study_desc, case_study_url) in enumerate(items_with_case_studies):
                summary = items_with_summaries[idx][2]
                enriched_items.append((item, score, summary, case_study_desc, case_study_url))
            enriched[category_key] = enriched_items
        logger.info(f"Enriched {sum(len(items) for items in enriched.values())} items with case studies")
        
        # Step 5: Write to workbook (or dry-run)
        if dry_run:
            logger.info("Step 5: DRY RUN - would write to workbook")
            
            # Simulate deduplication check
            existing_urls, existing_titles = workbook.load_existing_items(config.WORKBOOK_PATH)
            
            for category_key, items_with_enriched in enriched.items():
                for item, score, summary, case_study_desc, case_study_url in items_with_enriched:
                    if workbook.is_duplicate_in_workbook(item, existing_urls, existing_titles):
                        duplicates_skipped += 1
                    else:
                        items_added += 1
                        existing_urls.add(workbook.normalize_url(item.url))
                        existing_titles.append(item.title)
            
            logger.info(f"DRY RUN: Would add {items_added} new items")
            logger.info(f"DRY RUN: Would skip {duplicates_skipped} duplicates")
            logger.info(f"DRY RUN: Would append Run History row with status=SUCCESS")
            
            notes = f"Dry run - fetched {items_fetched}, shortlisted {items_shortlisted}, would add {items_added}, skip {duplicates_skipped}"
            
        else:
            logger.info("Step 5: Writing to workbook...")
            items_added, duplicates_skipped = workbook.write_to_workbook(
                workbook_path=config.WORKBOOK_PATH,
                summarized_items=enriched,
                run_date=run_start,
                items_fetched=items_fetched,
                items_shortlisted=items_shortlisted,
                status=status,
                notes=notes
            )
            logger.info(f"Added {items_added} items, skipped {duplicates_skipped} duplicates")
        
    except PermissionError as e:
        status = "FAILED"
        notes = f"Workbook locked: {str(e)}"
        logger.error(notes)
        if not dry_run:
            # Still try to write failed run history
            try:
                workbook.append_run_history(
                    workbook_path=config.WORKBOOK_PATH,
                    run_timestamp=run_start,
                    items_fetched=items_fetched,
                    items_shortlisted=items_shortlisted,
                    new_items_added=items_added,
                    duplicates_skipped=duplicates_skipped,
                    status=status,
                    notes=notes
                )
            except Exception as e2:
                logger.error(f"Failed to write run history: {e2}")
        raise
    except Exception as e:
        status = "FAILED"
        notes = f"Pipeline error: {str(e)}"
        logger.error(notes, exc_info=True)
        if not dry_run:
            # Still try to write failed run history
            try:
                workbook.append_run_history(
                    workbook_path=config.WORKBOOK_PATH,
                    run_timestamp=run_start,
                    items_fetched=items_fetched,
                    items_shortlisted=items_shortlisted,
                    new_items_added=items_added,
                    duplicates_skipped=duplicates_skipped,
                    status=status,
                    notes=notes
                )
            except Exception as e2:
                logger.error(f"Failed to write run history: {e2}")
        raise
    
    run_end = datetime.now(timezone.utc)
    duration = (run_end - run_start).total_seconds()
    
    logger.info("=" * 60)
    logger.info(f"AI Digest Run Completed: {run_end.isoformat()}")
    logger.info(f"Duration: {duration:.2f} seconds")
    logger.info(f"Status: {status}")
    logger.info(f"Fetched: {items_fetched}, Shortlisted: {items_shortlisted}")
    logger.info(f"Added: {items_added}, Skipped: {duplicates_skipped}")
    logger.info(f"Notes: {notes}")
    logger.info("=" * 60)
    
    return items_shortlisted, items_added, status, notes


def main():
    """Main entry point with CLI arguments."""
    parser = argparse.ArgumentParser(
        description="Weekly AI Digest - Fetch, shortlist, summarize, and archive AI news"
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview what would happen without modifying files"
    )
    
    args = parser.parse_args()
    
    # Setup logging
    setup_logging()
    
    try:
        run_digest(dry_run=args.dry_run)
        sys.exit(0)
    except Exception as e:
        logger.error(f"Fatal error: {e}", exc_info=True)
        sys.exit(1)


if __name__ == "__main__":
    main()
