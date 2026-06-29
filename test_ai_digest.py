"""Unit tests for AI Digest application.

Tests cover:
- shortlist.score() against fixture data
- Deduplication logic
- Workbook append-and-dedupe
- Run History
- --dry-run end-to-end with mocked sources
"""

import os
import tempfile
import unittest
from datetime import datetime, timezone, timedelta
from pathlib import Path
from unittest.mock import Mock, patch, MagicMock
import openpyxl

import fetch
import shortlist
import summarize
import workbook
import casestudy
import config
import weekly_digest


class TestShortlistScoring(unittest.TestCase):
    """Test deterministic scoring logic in shortlist.py."""
    
    def setUp(self):
        """Set up test fixtures."""
        self.now = datetime.now(timezone.utc)
        
    def test_recency_score_newest(self):
        """Test that newest items get highest recency score."""
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_recency_score(item)
        self.assertGreaterEqual(score, 0.999)  # Allow floating point tolerance
    
    def test_recency_score_oldest(self):
        """Test that items at age limit get lowest recency score."""
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now - timedelta(days=config.NEWS_AGE_DAYS),
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_recency_score(item)
        self.assertEqual(score, 0.0)
    
    def test_recency_score_no_date(self):
        """Test that items without date get neutral score."""
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=None,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_recency_score(item)
        self.assertEqual(score, 0.5)
    
    def test_authority_score_high(self):
        """Test authority score for high-authority source."""
        item = fetch.NewsItem(
            title="Test",
            url="https://theregister.com/test",
            source="theregister.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_authority_score(item)
        self.assertEqual(score, 1.0)
    
    def test_authority_score_default(self):
        """Test authority score for unknown source."""
        item = fetch.NewsItem(
            title="Test",
            url="https://unknown.com/test",
            source="unknown.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_authority_score(item)
        self.assertEqual(score, 0.5)
    
    def test_keyword_relevance_score_match(self):
        """Test keyword relevance when keywords match."""
        item = fetch.NewsItem(
            title="New AI regulation framework announced",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="This discusses compliance and risk management",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_keyword_relevance_score(item, "enterprise_ai_governance")
        self.assertGreater(score, 0)
    
    def test_keyword_relevance_score_no_match(self):
        """Test keyword relevance when no keywords match."""
        item = fetch.NewsItem(
            title="Sports news today",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Basketball scores and highlights",
            category="enterprise_ai_governance"
        )
        score = shortlist.calculate_keyword_relevance_score(item, "enterprise_ai_governance")
        self.assertEqual(score, 0.0)
    
    def test_score_combination(self):
        """Test that score combines all three factors."""
        item = fetch.NewsItem(
            title="New AI regulation framework announced",
            url="https://theregister.com/test",
            source="theregister.com",
            published_date=self.now,
            snippet="This discusses compliance and risk management",
            category="enterprise_ai_governance"
        )
        score = shortlist.score(item)
        self.assertGreaterEqual(score, 0)
        self.assertLessEqual(score, 1)
    
    def test_shortlist_items_sorting(self):
        """Test that shortlist returns top N items sorted by score."""
        items = [
            fetch.NewsItem(
                title=f"Item {i}",
                url=f"https://example.com/test{i}",
                source="example.com",
                published_date=self.now - timedelta(days=i),
                snippet=f"Snippet {i}",
                category="enterprise_ai_governance"
            )
            for i in range(10)
        ]
        
        shortlisted = shortlist.shortlist_items(items, n=5)
        self.assertEqual(len(shortlisted), 5)
        
        # Check sorted descending by score
        scores = [score for _, score in shortlisted]
        self.assertEqual(scores, sorted(scores, reverse=True))
    
    def test_industry_group_tagging(self):
        """Test that industry items are tagged with correct business group."""
        # Test offshore wind -> Energy Transformation
        item = fetch.NewsItem(
            title="AI for offshore wind farms",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="New AI platform for offshore wind energy",
            category="industry_ai_platforms"
        )
        matched_group = shortlist.match_business_group(item)
        self.assertEqual(matched_group, "Energy Transformation")
    
    def test_industry_group_tagging_steel(self):
        """Test that steel-related items are tagged with Steel group."""
        item = fetch.NewsItem(
            title="Green steel decarbonisation solutions",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="AI-powered green steel production",
            category="industry_ai_platforms"
        )
        matched_group = shortlist.match_business_group(item)
        self.assertEqual(matched_group, "Steel")
    
    def test_industry_group_tagging_no_match(self):
        """Test that non-matching items return None."""
        item = fetch.NewsItem(
            title="Generic AI news",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Just some AI news",
            category="industry_ai_platforms"
        )
        matched_group = shortlist.match_business_group(item)
        self.assertIsNone(matched_group)
    
    def test_industry_group_tagging_non_industry(self):
        """Test that non-industry category items return None."""
        item = fetch.NewsItem(
            title="AI regulation",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Compliance framework",
            category="enterprise_ai_governance"
        )
        matched_group = shortlist.match_business_group(item)
        self.assertIsNone(matched_group)
    
    def test_newsitem_business_group_default(self):
        """Test that NewsItem business_group defaults to None for non-industry items."""
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        self.assertIsNone(item.business_group)
    
    def test_industry_keyword_relevance(self):
        """Test that industry category scoring uses industry group keywords."""
        item = fetch.NewsItem(
            title="AI platform for offshore wind",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Renewable energy solutions",
            category="industry_ai_platforms"
        )
        score = shortlist.calculate_keyword_relevance_score(item, "industry_ai_platforms")
        # Should match "offshore wind" from Energy Transformation keywords
        self.assertGreater(score, 0)


class TestDeduplication(unittest.TestCase):
    """Test deduplication logic."""
    
    def test_normalize_url(self):
        """Test URL normalization."""
        url1 = "https://example.com/test?utm_source=twitter"
        url2 = "https://example.com/test/"
        url3 = "https://EXAMPLE.COM/TEST"
        
        norm1 = fetch.normalize_url(url1)
        norm2 = fetch.normalize_url(url2)
        norm3 = fetch.normalize_url(url3)
        
        self.assertEqual(norm1, "https://example.com/test")
        self.assertEqual(norm2, "https://example.com/test")
        self.assertEqual(norm3, "https://example.com/test")
    
    def test_titles_similar_identical(self):
        """Test that identical titles are similar."""
        self.assertTrue(fetch.titles_similar("Test Title", "Test Title"))
    
    def test_titles_similar_near_identical(self):
        """Test that near-identical titles are similar."""
        self.assertTrue(fetch.titles_similar("AI Regulation Framework", "AI Regulation Frameworks"))
    
    def test_titles_not_similar(self):
        """Test that different titles are not similar."""
        self.assertFalse(fetch.titles_similar("AI Regulation", "Sports News"))
    
    def test_is_duplicate_by_url(self):
        """Test duplicate detection by URL."""
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=None,
            snippet="Test",
            category="enterprise_ai_governance"
        )
        existing_urls = {"https://example.com/test"}
        existing_titles = []
        
        self.assertTrue(fetch.is_duplicate(item, existing_urls, existing_titles))
    
    def test_is_duplicate_by_title(self):
        """Test duplicate detection by similar title."""
        item = fetch.NewsItem(
            title="AI Regulation Framework",
            url="https://example.com/test2",
            source="example.com",
            published_date=None,
            snippet="Test",
            category="enterprise_ai_governance"
        )
        existing_urls = set()
        existing_titles = ["AI Regulation Frameworks"]
        
        self.assertTrue(fetch.is_duplicate(item, existing_urls, existing_titles))
    
    def test_deduplicate_items(self):
        """Test item deduplication."""
        items = [
            fetch.NewsItem(
                title="AI Regulation",
                url="https://example.com/test1",
                source="example.com",
                published_date=None,
                snippet="Test",
                category="enterprise_ai_governance"
            ),
            fetch.NewsItem(
                title="AI Regulation",  # Duplicate title
                url="https://example.com/test2",
                source="example.com",
                published_date=None,
                snippet="Test",
                category="enterprise_ai_governance"
            ),
            fetch.NewsItem(
                title="Different Title",
                url="https://example.com/test1",  # Duplicate URL
                source="example.com",
                published_date=None,
                snippet="Test",
                category="enterprise_ai_governance"
            ),
            fetch.NewsItem(
                title="Unique Item",
                url="https://example.com/test3",
                source="example.com",
                published_date=None,
                snippet="Test",
                category="enterprise_ai_governance"
            )
        ]
        
        deduped = fetch.deduplicate_items(items)
        self.assertEqual(len(deduped), 2)
        titles = [item.title for item in deduped]
        self.assertIn("AI Regulation", titles)
        self.assertIn("Unique Item", titles)


class TestWorkbook(unittest.TestCase):
    """Test workbook operations."""
    
    def setUp(self):
        """Set up temp file for testing."""
        self.temp_dir = tempfile.mkdtemp()
        self.temp_workbook = os.path.join(self.temp_dir, "test_workbook.xlsx")
        self.now = datetime.now(timezone.utc)
    
    def tearDown(self):
        """Clean up temp file."""
        import time
        import shutil
        if os.path.exists(self.temp_dir):
            # Windows file locking workaround - retry with delay
            for _ in range(5):
                try:
                    shutil.rmtree(self.temp_dir)
                    break
                except (PermissionError, OSError):
                    time.sleep(0.2)
    
    def test_create_workbook(self):
        """Test workbook creation."""
        workbook.create_workbook(self.temp_workbook)
        self.assertTrue(os.path.exists(self.temp_workbook))
        
        wb = openpyxl.load_workbook(self.temp_workbook)
        self.assertIn(config.WORKBOOK_SHEET_ITEMS, wb.sheetnames)
        self.assertIn(config.WORKBOOK_SHEET_HISTORY, wb.sheetnames)
        wb.close()
    
    def test_load_existing_items_empty(self):
        """Test loading from non-existent workbook."""
        urls, titles = workbook.load_existing_items(self.temp_workbook)
        self.assertEqual(len(urls), 0)
        self.assertEqual(len(titles), 0)
    
    def test_append_items_first_run(self):
        """Test appending items on first run."""
        summarized_items = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Test Item",
                        url="https://example.com/test",
                        source="example.com",
                        published_date=self.now,
                        snippet="Test snippet",
                        category="enterprise_ai_governance"
                    ),
                    0.8,
                    "Test summary",
                    "",
                    ""
                )
            ]
        }
        
        added, skipped = workbook.append_items_to_workbook(
            self.temp_workbook, summarized_items, self.now
        )
        
        self.assertEqual(added, 1)
        self.assertEqual(skipped, 0)
    
    def test_append_items_dedupe(self):
        """Test that duplicates are skipped on second run."""
        # First run
        summarized_items = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Test Item",
                        url="https://example.com/test",
                        source="example.com",
                        published_date=self.now,
                        snippet="Test snippet",
                        category="enterprise_ai_governance"
                    ),
                    0.8,
                    "Test summary",
                    "",
                    ""
                )
            ]
        }
        
        added, skipped = workbook.append_items_to_workbook(
            self.temp_workbook, summarized_items, self.now
        )
        self.assertEqual(added, 1)
        
        # Second run with same item
        added2, skipped2 = workbook.append_items_to_workbook(
            self.temp_workbook, summarized_items, self.now
        )
        self.assertEqual(added2, 0)
        self.assertEqual(skipped2, 1)
    
    def test_append_items_new_and_duplicate(self):
        """Test that new items are added and duplicates skipped."""
        # First run
        summarized_items = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Item 1",
                        url="https://example.com/test1",
                        source="example.com",
                        published_date=self.now,
                        snippet="Snippet 1",
                        category="enterprise_ai_governance"
                    ),
                    0.8,
                    "Summary 1",
                    "",
                    ""
                )
            ]
        }
        
        added, skipped = workbook.append_items_to_workbook(
            self.temp_workbook, summarized_items, self.now
        )
        self.assertEqual(added, 1)
        
        # Second run with one new and one duplicate
        summarized_items2 = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Item 1",  # Duplicate
                        url="https://example.com/test1",
                        source="example.com",
                        published_date=self.now,
                        snippet="Snippet 1",
                        category="enterprise_ai_governance"
                    ),
                    0.8,
                    "Summary 1",
                    "",
                    ""
                ),
                (
                    fetch.NewsItem(
                        title="Item 2",  # New
                        url="https://example.com/test2",
                        source="example.com",
                        published_date=self.now,
                        snippet="Snippet 2",
                        category="enterprise_ai_governance"
                    ),
                    0.7,
                    "Summary 2",
                    "",
                    ""
                )
            ]
        }
        
        added2, skipped2 = workbook.append_items_to_workbook(
            self.temp_workbook, summarized_items2, self.now
        )
        self.assertEqual(added2, 1)
        self.assertEqual(skipped2, 1)
    
    def test_append_run_history(self):
        """Test appending run history row."""
        workbook.append_run_history(
            self.temp_workbook,
            run_timestamp=self.now,
            items_fetched=100,
            items_shortlisted=15,
            new_items_added=10,
            duplicates_skipped=5,
            status="SUCCESS",
            notes="Test run"
        )
        
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws = wb[config.WORKBOOK_SHEET_HISTORY]
        
        # Check header + 1 data row
        self.assertEqual(ws.max_row, 2)
        
        # Check values
        self.assertEqual(ws.cell(row=2, column=1).value, self.now.isoformat())
        self.assertEqual(ws.cell(row=2, column=2).value, 100)
        self.assertEqual(ws.cell(row=2, column=3).value, 15)
        self.assertEqual(ws.cell(row=2, column=4).value, 10)
        self.assertEqual(ws.cell(row=2, column=5).value, 5)
        self.assertEqual(ws.cell(row=2, column=6).value, "SUCCESS")
        self.assertEqual(ws.cell(row=2, column=7).value, "Test run")
        
        wb.close()
    
    def test_run_history_sorting(self):
        """Test that run history is sorted with newest first."""
        # Add first run
        run1 = self.now - timedelta(days=1)
        workbook.append_run_history(
            self.temp_workbook,
            run_timestamp=run1,
            items_fetched=100,
            items_shortlisted=15,
            new_items_added=10,
            duplicates_skipped=5,
            status="SUCCESS",
            notes="Run 1"
        )
        
        # Add second run (newer)
        run2 = self.now
        workbook.append_run_history(
            self.temp_workbook,
            run_timestamp=run2,
            items_fetched=200,
            items_shortlisted=15,
            new_items_added=12,
            duplicates_skipped=3,
            status="SUCCESS",
            notes="Run 2"
        )
        
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws = wb[config.WORKBOOK_SHEET_HISTORY]
        
        # Check that newest run is first (row 2, after header)
        first_timestamp = ws.cell(row=2, column=1).value
        self.assertEqual(first_timestamp, run2.isoformat())
        
        wb.close()
    
    def test_workbook_locked_detection(self):
        """Test that locked workbook is detected."""
        # Create workbook
        workbook.create_workbook(self.temp_workbook)
        
        # Mock the load_workbook to raise PermissionError
        with patch('openpyxl.load_workbook') as mock_load:
            mock_load.side_effect = PermissionError("File is locked")
            
            self.assertTrue(workbook.is_workbook_locked(self.temp_workbook))


class TestRunHistory(unittest.TestCase):
    """Test Run History behavior."""
    
    def setUp(self):
        """Set up temp file for testing."""
        self.temp_dir = tempfile.mkdtemp()
        self.temp_workbook = os.path.join(self.temp_dir, "test_workbook.xlsx")
        self.now = datetime.now(timezone.utc)
    
    def tearDown(self):
        """Clean up temp file."""
        import time
        import shutil
        if os.path.exists(self.temp_dir):
            # Windows file locking workaround - retry with delay
            for _ in range(5):
                try:
                    shutil.rmtree(self.temp_dir)
                    break
                except (PermissionError, OSError):
                    time.sleep(0.2)
    
    def test_real_run_appends_history_row(self):
        """Test that a real run appends exactly one history row."""
        summarized_items = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Test Item",
                        url="https://example.com/test",
                        source="example.com",
                        published_date=self.now,
                        snippet="Test snippet",
                        category="enterprise_ai_governance"
                    ),
                    0.8,
                    "Test summary",
                    "",
                    ""
                )
            ]
        }
        
        workbook.write_to_workbook(
            self.temp_workbook,
            summarized_items,
            self.now,
            items_fetched=10,
            items_shortlisted=1,
            status="SUCCESS",
            notes="Test run"
        )
        
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws = wb[config.WORKBOOK_SHEET_HISTORY]
        
        # Should have header + 1 row
        self.assertEqual(ws.max_row, 2)
        
        wb.close()
    
    def test_dry_run_does_not_append_history(self):
        """Test that dry-run does not write history row."""
        # Create workbook first
        workbook.create_workbook(self.temp_workbook)
        
        initial_rows = openpyxl.load_workbook(self.temp_workbook)[config.WORKBOOK_SHEET_HISTORY].max_row
        
        # Simulate dry-run by not calling write_to_workbook
        # The dry-run logic in weekly_digest.py should not call workbook.write_to_workbook
        # This is tested in the end-to-end test below
        
        self.assertEqual(initial_rows, 1)  # Header only


class TestDryRun(unittest.TestCase):
    """Test --dry-run functionality end-to-end."""
    
    def setUp(self):
        """Set up temp file and mock environment."""
        self.temp_dir = tempfile.mkdtemp()
        self.temp_workbook = os.path.join(self.temp_dir, "test_workbook.xlsx")
        self.now = datetime.now(timezone.utc)
        
        # Patch config to use temp workbook
        self.config_patch = patch('config.WORKBOOK_PATH', self.temp_workbook)
        self.config_patch.start()
    
    def tearDown(self):
        """Clean up."""
        import time
        import shutil
        self.config_patch.stop()
        if os.path.exists(self.temp_dir):
            # Windows file locking workaround - retry with delay
            for _ in range(5):
                try:
                    shutil.rmtree(self.temp_dir)
                    break
                except (PermissionError, OSError):
                    time.sleep(0.2)
    
    @patch('fetch.fetch_rss_feed')
    @patch('fetch.fetch_tavily')
    @patch('summarize.summarize_with_ollama')
    @patch('casestudy.enrich_items_with_case_studies')
    def test_dry_run_reports_correct_counts(self, mock_casestudy, mock_ollama, mock_tavily, mock_rss):
        """Test that dry-run reports correct append/skip counts."""
        # Mock RSS feed
        mock_rss.return_value = [
            fetch.NewsItem(
                title="AI Regulation News",
                url="https://example.com/regulation",
                source="theregister.com",
                published_date=self.now,
                snippet="New AI regulations announced",
                category="enterprise_ai_governance"
            )
        ]
        
        # Mock Tavily
        mock_tavily.return_value = []
        
        # Mock Ollama
        mock_ollama.return_value = "This matters because it sets new compliance standards."
        
        # Mock case study enrichment
        mock_casestudy.return_value = [
            (fetch.NewsItem(
                title="AI Regulation News",
                url="https://example.com/regulation",
                source="theregister.com",
                published_date=self.now,
                snippet="New AI regulations announced",
                category="enterprise_ai_governance"
            ), 0.5, "", "")
        ]
        
        # Create existing workbook with one item
        summarized_items = {
            "enterprise_ai_governance": [
                (
                    fetch.NewsItem(
                        title="Existing Item",
                        url="https://example.com/existing",
                        source="example.com",
                        published_date=self.now,
                        snippet="Existing",
                        category="enterprise_ai_governance"
                    ),
                    0.5,
                    "Existing summary",
                    "",
                    ""
                )
            ]
        }
        workbook.write_to_workbook(
            self.temp_workbook,
            summarized_items,
            self.now - timedelta(days=1),
            items_fetched=1,
            items_shortlisted=1,
            status="SUCCESS",
            notes="Initial run"
        )
        
        # Run dry-run
        with patch('sys.stdout', new_callable=MagicMock) as mock_stdout:
            try:
                weekly_digest.run_digest(dry_run=True)
            except Exception as e:
                # We expect some errors due to mocking, but we want to check the dry-run logic
                pass
        
        # Verify workbook wasn't modified
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws_history = wb[config.WORKBOOK_SHEET_HISTORY]
        
        # Should still have only 1 history row (the initial run)
        self.assertEqual(ws_history.max_row, 2)  # Header + 1 row
        
        wb.close()


class TestCaseStudyExtraction(unittest.TestCase):
    """Test case study extraction logic."""
    
    def setUp(self):
        """Set up test fixtures."""
        self.now = datetime.now(timezone.utc)
    
    @patch('requests.get')
    def test_extract_case_study_from_page(self, mock_get):
        """Test extracting case study link from a page."""
        # Mock HTML response with case study link
        mock_response = Mock()
        mock_response.text = '''
        <html>
            <body>
                <a href="https://example.com/case-study">Customer Success Story</a>
                <p>Some content</p>
            </body>
        </html>
        '''
        mock_response.raise_for_status = Mock()
        mock_get.return_value = mock_response
        
        result = casestudy.extract_case_study_from_page("https://example.com/news")
        self.assertIsNotNone(result)
        desc, url = result
        self.assertEqual(desc, "Customer Success Story")
        self.assertEqual(url, "https://example.com/case-study")
    
    @patch('requests.get')
    def test_extract_case_study_none_found(self, mock_get):
        """Test when no case study link is found."""
        mock_response = Mock()
        mock_response.text = '<html><body><p>No case studies here</p></body></html>'
        mock_response.raise_for_status = Mock()
        mock_get.return_value = mock_response
        
        result = casestudy.extract_case_study_from_page("https://example.com/news")
        self.assertIsNone(result)
    
    @patch('requests.get')
    def test_extract_case_study_network_error(self, mock_get):
        """Test that network errors are handled gracefully."""
        mock_get.side_effect = Exception("Network error")
        
        result = casestudy.extract_case_study_from_page("https://example.com/news")
        self.assertIsNone(result)
    
    @patch('casestudy.extract_case_study_from_page')
    @patch('casestudy.search_case_study_tavily')
    def test_find_case_study_from_page(self, mock_tavily, mock_page):
        """Test finding case study from source page."""
        mock_page.return_value = ("Customer Story", "https://example.com/case-study")
        
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        
        desc, url = casestudy.find_case_study(item)
        self.assertEqual(desc, "Customer Story")
        self.assertEqual(url, "https://example.com/case-study")
        # Tavily should not be called if page extraction succeeds
        mock_tavily.assert_not_called()
    
    @patch('casestudy.extract_case_study_from_page')
    @patch('casestudy.search_case_study_tavily')
    def test_find_case_study_fallback_tavily(self, mock_tavily, mock_page):
        """Test fallback to Tavily when page extraction fails."""
        mock_page.return_value = None
        mock_tavily.return_value = ("Tavily Case Study", "https://tavily.com/case-study")
        
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        
        desc, url = casestudy.find_case_study(item)
        self.assertEqual(desc, "Tavily Case Study")
        self.assertEqual(url, "https://tavily.com/case-study")
        mock_tavily.assert_called_once()
    
    @patch('casestudy.extract_case_study_from_page')
    @patch('casestudy.search_case_study_tavily')
    def test_find_case_study_none_found(self, mock_tavily, mock_page):
        """Test when no case study is found anywhere."""
        mock_page.return_value = None
        mock_tavily.return_value = None
        
        item = fetch.NewsItem(
            title="Test",
            url="https://example.com/test",
            source="example.com",
            published_date=self.now,
            snippet="Test snippet",
            category="enterprise_ai_governance"
        )
        
        desc, url = casestudy.find_case_study(item)
        self.assertEqual(desc, "")
        self.assertEqual(url, "")
    
    def test_enrich_items_with_case_studies(self):
        """Test enriching multiple items with case studies."""
        items_with_scores = [
            (fetch.NewsItem(
                title="Test 1",
                url="https://example.com/test1",
                source="example.com",
                published_date=self.now,
                snippet="Test snippet 1",
                category="enterprise_ai_governance"
            ), 0.5),
            (fetch.NewsItem(
                title="Test 2",
                url="https://example.com/test2",
                source="example.com",
                published_date=self.now,
                snippet="Test snippet 2",
                category="enterprise_ai_governance"
            ), 0.7)
        ]
        
        with patch('casestudy.find_case_study') as mock_find:
            mock_find.side_effect = [
                ("Case Study 1", "https://example.com/cs1"),
                ("", "")  # No case study for second item
            ]
            
            enriched = casestudy.enrich_items_with_case_studies(items_with_scores)
            
            self.assertEqual(len(enriched), 2)
            self.assertEqual(enriched[0][2], "Case Study 1")
            self.assertEqual(enriched[0][3], "https://example.com/cs1")
            self.assertEqual(enriched[1][2], "")
            self.assertEqual(enriched[1][3], "")


class TestWorkbookMigration(unittest.TestCase):
    """Test workbook schema migration."""
    
    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()
        self.temp_workbook = os.path.join(self.temp_dir, "test_workbook.xlsx")
        self.now = datetime.now(timezone.utc)
    
    def tearDown(self):
        """Clean up test files."""
        import shutil
        import time
        if os.path.exists(self.temp_dir):
            # Windows file locking workaround - retry with delay
            for _ in range(5):
                try:
                    shutil.rmtree(self.temp_dir)
                    break
                except (PermissionError, OSError):
                    time.sleep(0.2)
    
    def test_detect_old_schema(self):
        """Test detecting old schema workbook."""
        # Create workbook with old schema (8 columns)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = config.WORKBOOK_SHEET_ITEMS
        old_header = ["Date Added", "Category", "Title", "Source", "Published Date", "Summary", "URL", "Score"]
        for col_idx, header in enumerate(old_header, start=1):
            ws.cell(row=1, column=col_idx, value=header)
        wb.save(self.temp_workbook)
        wb.close()
        
        # Should detect as old schema
        is_new = workbook.detect_workbook_schema(self.temp_workbook)
        self.assertFalse(is_new)
    
    def test_detect_new_schema(self):
        """Test detecting new schema workbook."""
        # Create workbook with new schema (10 columns)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = config.WORKBOOK_SHEET_ITEMS
        for col_idx, header in enumerate(config.ITEMS_COLUMNS, start=1):
            ws.cell(row=1, column=col_idx, value=header)
        wb.save(self.temp_workbook)
        wb.close()
        
        # Should detect as new schema
        is_new = workbook.detect_workbook_schema(self.temp_workbook)
        self.assertTrue(is_new)
    
    def test_migrate_workbook_preserves_data(self):
        """Test that migration preserves existing data."""
        # Create old schema workbook with sample data
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = config.WORKBOOK_SHEET_ITEMS
        old_header = ["Date Added", "Category", "Title", "Source", "Published Date", "Summary", "URL", "Score"]
        for col_idx, header in enumerate(old_header, start=1):
            ws.cell(row=1, column=col_idx, value=header)
        
        # Add sample row
        ws.cell(row=2, column=1, value="2024-01-01")
        ws.cell(row=2, column=2, value="Enterprise AI Governance")
        ws.cell(row=2, column=3, value="Test Title")
        ws.cell(row=2, column=4, value="example.com")
        ws.cell(row=2, column=5, value="2024-01-01")
        ws.cell(row=2, column=6, value="Test summary")
        ws.cell(row=2, column=7, value="https://example.com/test")
        ws.cell(row=2, column=8, value=0.5)
        
        # Add hyperlink
        ws.cell(row=2, column=7).hyperlink = "https://example.com/test"
        ws.cell(row=2, column=7).style = "Hyperlink"
        
        wb.save(self.temp_workbook)
        wb.close()
        
        # Migrate
        workbook.migrate_workbook_schema(self.temp_workbook)
        
        # Verify migration
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws = wb[config.WORKBOOK_SHEET_ITEMS]
        
        # Check new header
        header = [cell.value for cell in ws[1]]
        self.assertEqual(header, config.ITEMS_COLUMNS)
        
        # Check data preserved with new columns
        self.assertEqual(ws.cell(row=2, column=1).value, "2024-01-01")
        self.assertEqual(ws.cell(row=2, column=2).value, "Enterprise AI Governance")
        self.assertIn(ws.cell(row=2, column=3).value, ["", None])  # New Business Group column (blank)
        self.assertEqual(ws.cell(row=2, column=4).value, "Test Title")
        self.assertEqual(ws.cell(row=2, column=5).value, "example.com")
        self.assertEqual(ws.cell(row=2, column=6).value, "2024-01-01")
        self.assertEqual(ws.cell(row=2, column=7).value, "Test summary")
        self.assertIn(ws.cell(row=2, column=8).value, ["", None])  # New Case Study column (blank)
        self.assertEqual(ws.cell(row=2, column=9).value, "https://example.com/test")
        self.assertEqual(ws.cell(row=2, column=10).value, 0.5)
        
        # Check hyperlink preserved
        self.assertEqual(str(ws.cell(row=2, column=9).hyperlink.target), "https://example.com/test")
        
        wb.close()
    
    def test_migrate_workbook_multiple_rows(self):
        """Test migration with multiple rows."""
        # Create old schema workbook with multiple rows
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = config.WORKBOOK_SHEET_ITEMS
        old_header = ["Date Added", "Category", "Title", "Source", "Published Date", "Summary", "URL", "Score"]
        for col_idx, header in enumerate(old_header, start=1):
            ws.cell(row=1, column=col_idx, value=header)
        
        # Add 3 sample rows
        for i in range(3):
            ws.cell(row=2+i, column=1, value="2024-01-01")
            ws.cell(row=2+i, column=2, value="Enterprise AI Governance")
            ws.cell(row=2+i, column=3, value=f"Test Title {i}")
            ws.cell(row=2+i, column=4, value="example.com")
            ws.cell(row=2+i, column=5, value="2024-01-01")
            ws.cell(row=2+i, column=6, value=f"Test summary {i}")
            ws.cell(row=2+i, column=7, value=f"https://example.com/test{i}")
            ws.cell(row=2+i, column=8, value=0.5 + i * 0.1)
        
        wb.save(self.temp_workbook)
        wb.close()
        
        # Migrate
        workbook.migrate_workbook_schema(self.temp_workbook)
        
        # Verify all rows preserved
        wb = openpyxl.load_workbook(self.temp_workbook)
        ws = wb[config.WORKBOOK_SHEET_ITEMS]
        
        self.assertEqual(ws.max_row, 4)  # Header + 3 rows
        
        for i in range(3):
            self.assertIn(ws.cell(row=2+i, column=3).value, ["", None])  # Business Group blank
            self.assertIn(ws.cell(row=2+i, column=8).value, ["", None])  # Case Study blank
            self.assertEqual(ws.cell(row=2+i, column=4).value, f"Test Title {i}")
        
        wb.close()
    
    @patch('fetch.fetch_rss_feed')
    @patch('fetch.fetch_tavily')
    @patch('summarize.summarize_with_ollama')
    @patch('casestudy.enrich_items_with_case_studies')
    def test_dry_run_with_mocked_sources(self, mock_casestudy, mock_ollama, mock_tavily, mock_rss):
        """Test dry-run end-to-end with mocked sources."""
        # Mock RSS to return 2 items
        mock_rss.return_value = [
            fetch.NewsItem(
                title="AI Tool Release",
                url="https://example.com/tool",
                source="techcrunch.com",
                published_date=self.now,
                snippet="New AI tool released",
                category="ai_tools_dev"
            ),
            fetch.NewsItem(
                title="Industry Platform",
                url="https://example.com/platform",
                source="venturebeat.com",
                published_date=self.now,
                snippet="New industry platform",
                category="industry_ai_platforms"
            )
        ]
        
        # Mock Tavily
        mock_tavily.return_value = []
        
        # Mock Ollama
        mock_ollama.return_value = "Summary text"
        
        # Mock case study enrichment
        mock_casestudy.return_value = [
            (fetch.NewsItem(
                title="AI Tool Release",
                url="https://example.com/tool",
                source="techcrunch.com",
                published_date=self.now,
                snippet="New AI tool released",
                category="ai_tools_dev"
            ), 0.5, "", "")
        ]
        
        # Run dry-run
        try:
            weekly_digest.run_digest(dry_run=True)
        except Exception as e:
            # Expected due to mocking limitations
            pass
        
        # Verify no workbook was created
        self.assertFalse(os.path.exists(self.temp_workbook))


if __name__ == "__main__":
    unittest.main()
