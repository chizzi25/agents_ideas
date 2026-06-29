"""News fetching from RSS feeds and Tavily API.

Retrieves news for three categories, normalizes to NewsItem dataclass,
deduplicates by URL and near-identical titles, and filters to last 7 days.
"""

import logging
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from difflib import SequenceMatcher
from typing import List, Optional, Set
import feedparser
import requests
import config

logger = logging.getLogger(__name__)


@dataclass
class NewsItem:
    """Normalized news item from any source."""
    title: str
    url: str
    source: str
    published_date: Optional[datetime]
    snippet: str
    category: str
    business_group: Optional[str] = None  # For industry category, matched business group


def normalize_url(url: str) -> str:
    """Normalize URL for deduplication by removing trailing slashes and common query params."""
    url = url.strip().rstrip("/")
    # Remove common tracking parameters
    for param in ["utm_source", "utm_medium", "utm_campaign", "fbclid"]:
        url = url.split(f"{param}=")[0].rstrip("?&")
    return url.lower()


def titles_similar(title1: str, title2: str, threshold: float = None) -> bool:
    """Check if two titles are near-identical using SequenceMatcher."""
    if threshold is None:
        threshold = config.TITLE_SIMILARITY_THRESHOLD
    return SequenceMatcher(None, title1.lower(), title2.lower()).ratio() >= threshold


def is_duplicate(item: NewsItem, existing_urls: Set[str], existing_titles: List[str]) -> bool:
    """Check if item is duplicate by URL or near-identical title."""
    normalized_url = normalize_url(item.url)
    if normalized_url in existing_urls:
        return True
    for existing_title in existing_titles:
        if titles_similar(item.title, existing_title):
            return True
    return False


def fetch_rss_feed(feed_url: str, category: str) -> List[NewsItem]:
    """Fetch items from a single RSS feed."""
    items = []
    try:
        logger.debug(f"Fetching RSS feed: {feed_url}")
        feed = feedparser.parse(feed_url)
        
        if feed.bozo:
            logger.warning(f"RSS feed parsing error for {feed_url}: {feed.bozo_exception}")
            return items
        
        for entry in feed.entries:
            try:
                # Extract published date
                published = None
                if hasattr(entry, 'published_parsed') and entry.published_parsed:
                    published = datetime(*entry.published_parsed[:6], tzinfo=timezone.utc)
                elif hasattr(entry, 'updated_parsed') and entry.updated_parsed:
                    published = datetime(*entry.updated_parsed[:6], tzinfo=timezone.utc)
                
                # Extract URL
                url = entry.get('link', '')
                if not url:
                    continue
                
                # Extract title
                title = entry.get('title', 'No title')
                
                # Extract snippet/description
                snippet = entry.get('description', '')
                if hasattr(entry, 'summary'):
                    snippet = entry.summary
                # Strip HTML tags from snippet
                import re
                snippet = re.sub(r'<[^>]+>', '', snippet).strip()
                if len(snippet) > 500:
                    snippet = snippet[:500] + "..."
                
                # Extract source from URL
                from urllib.parse import urlparse
                parsed = urlparse(url)
                source = parsed.netloc
                
                items.append(NewsItem(
                    title=title,
                    url=url,
                    source=source,
                    published_date=published,
                    snippet=snippet,
                    category=category
                ))
            except Exception as e:
                logger.warning(f"Error parsing RSS entry from {feed_url}: {e}")
                continue
                
    except Exception as e:
        logger.error(f"Error fetching RSS feed {feed_url}: {e}")
    
    return items


def fetch_tavily(query: str, category: str, api_key: str, business_group: str = None) -> List[NewsItem]:
    """Fetch items from Tavily search API."""
    items = []
    if not api_key:
        logger.warning("TAVILY_API_KEY not set, skipping Tavily search")
        return items
    
    try:
        logger.debug(f"Fetching Tavily search for query: {query}")
        url = "https://api.tavily.com/search"
        headers = {"Content-Type": "application/json"}
        payload = {
            "api_key": api_key,
            "query": query,
            "max_results": config.TAVILY_MAX_RESULTS,
            "search_depth": "basic",
            "include_answer": False,
            "include_raw_content": False,
            "days": config.TAVILY_SEARCH_DAYS
        }
        
        response = requests.post(url, json=payload, headers=headers, timeout=30)
        response.raise_for_status()
        
        data = response.json()
        for result in data.get("results", []):
            try:
                # Extract published date if available
                published = None
                if "published_date" in result and result["published_date"]:
                    try:
                        published = datetime.fromisoformat(result["published_date"].replace('Z', '+00:00'))
                    except (ValueError, AttributeError):
                        pass
                
                # Extract source from URL
                from urllib.parse import urlparse
                parsed = urlparse(result.get("url", ""))
                source = parsed.netloc
                
                items.append(NewsItem(
                    title=result.get("title", "No title"),
                    url=result.get("url", ""),
                    source=source,
                    published_date=published,
                    snippet=result.get("content", "")[:500] if result.get("content") else "",
                    category=category,
                    business_group=business_group
                ))
            except Exception as e:
                logger.warning(f"Error parsing Tavily result: {e}")
                continue
                
    except requests.exceptions.RequestException as e:
        logger.error(f"Error fetching from Tavily API: {e}")
    except Exception as e:
        logger.error(f"Unexpected error with Tavily API: {e}")
    
    return items


def filter_by_age(items: List[NewsItem], days: int = None) -> List[NewsItem]:
    """Filter items to those published within the last N days."""
    if days is None:
        days = config.NEWS_AGE_DAYS
    cutoff = datetime.now(timezone.utc) - timedelta(days=days)
    
    filtered = []
    for item in items:
        if item.published_date and item.published_date >= cutoff:
            filtered.append(item)
        elif not item.published_date:
            # If no date, include it (better to include than miss)
            filtered.append(item)
    
    return filtered


def deduplicate_items(items: List[NewsItem]) -> List[NewsItem]:
    """Deduplicate items by URL and near-identical title."""
    seen_urls: Set[str] = set()
    seen_titles: List[str] = []
    unique_items = []
    
    for item in items:
        normalized_url = normalize_url(item.url)
        if normalized_url in seen_urls:
            logger.debug(f"Duplicate URL skipped: {item.url}")
            continue
        
        is_title_dup = False
        for existing_title in seen_titles:
            if titles_similar(item.title, existing_title):
                logger.debug(f"Similar title skipped: {item.title}")
                is_title_dup = True
                break
        
        if not is_title_dup:
            seen_urls.add(normalized_url)
            seen_titles.append(item.title)
            unique_items.append(item)
    
    return unique_items


def fetch_all_news() -> dict[str, List[NewsItem]]:
    """Fetch news from all sources for all categories.
    
    Returns:
        Dict mapping category_key to list of NewsItems
    """
    all_items = {category_key: [] for category_key in config.CATEGORIES.keys()}
    
    # Fetch from RSS feeds
    for category_key, feeds in config.RSS_FEEDS.items():
        for feed_url in feeds:
            items = fetch_rss_feed(feed_url, category_key)
            all_items[category_key].extend(items)
    
    # Fetch from Tavily API
    for category_key, category_config in config.CATEGORIES.items():
        if category_key == "industry_ai_platforms":
            # For industry category, generate queries per business group
            for group_name, keywords in config.INDUSTRY_GROUPS.items():
                for keyword in keywords:
                    query = f"AI {keyword} platform"
                    items = fetch_tavily(query, category_key, config.TAVILY_API_KEY, business_group=group_name)
                    all_items[category_key].extend(items)
        else:
            # For other categories, use existing queries
            for query in category_config.tavily_queries:
                items = fetch_tavily(query, category_key, config.TAVILY_API_KEY)
                all_items[category_key].extend(items)
    
    # Deduplicate and filter by age for each category
    for category_key in all_items:
        all_items[category_key] = deduplicate_items(all_items[category_key])
        all_items[category_key] = filter_by_age(all_items[category_key])
        
        logger.info(f"Category '{category_key}': {len(all_items[category_key])} items after dedup and age filter")
    
    return all_items
