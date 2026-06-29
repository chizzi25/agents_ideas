"""Case study sourcing for news items.

Attempts to find relevant case studies for shortlisted items.
First checks the item's source page for case study links,
then falls back to a targeted Tavily search if needed.
Never fabricates case studies - returns blank if none found.
"""

import logging
import re
from typing import Optional, Tuple
import requests
import config

logger = logging.getLogger(__name__)


def extract_case_study_from_page(url: str) -> Optional[Tuple[str, str]]:
    """Attempt to extract a case study link from the item's source page.
    
    Looks for links containing case study keywords like "case study",
    "customer story", "success story", etc.
    
    Args:
        url: The URL of the news item's source page
    
    Returns:
        Tuple of (description, url) if a case study link is found, None otherwise
    """
    case_study_keywords = [
        "case study", "case-study", "casestudy",
        "customer story", "customer-story",
        "success story", "success-story",
        "use case", "use-case"
    ]
    
    try:
        logger.debug(f"Checking page for case study links: {url}")
        response = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        response.raise_for_status()
        
        # Look for links with case study keywords in href or text
        # Simple regex to find <a> tags
        link_pattern = re.compile(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>([^<]+)</a>', re.IGNORECASE)
        matches = link_pattern.findall(response.text)
        
        for href, link_text in matches:
            href_lower = href.lower()
            text_lower = link_text.lower()
            
            # Check if link text or URL contains case study keywords
            for keyword in case_study_keywords:
                if keyword in href_lower or keyword in text_lower:
                    # Clean up the description
                    description = link_text.strip()
                    if not description or len(description) < 5:
                        description = "Case Study"
                    
                    # Handle relative URLs
                    if href.startswith("/"):
                        from urllib.parse import urljoin
                        href = urljoin(url, href)
                    elif not href.startswith("http"):
                        from urllib.parse import urljoin
                        href = urljoin(url, href)
                    
                    logger.info(f"Found case study link on page: {href}")
                    return (description, href)
        
        logger.debug(f"No case study links found on page: {url}")
        return None
        
    except requests.exceptions.RequestException as e:
        logger.warning(f"Failed to fetch page for case study extraction: {url} - {e}")
        return None
    except Exception as e:
        logger.warning(f"Error extracting case study from page: {url} - {e}")
        return None


def search_case_study_tavily(title: str, snippet: str, api_key: str) -> Optional[Tuple[str, str]]:
    """Search for a case study using Tavily API.
    
    Performs a targeted search combining the item topic with "case study".
    
    Args:
        title: The news item title
        snippet: The news item snippet
        api_key: Tavily API key
    
    Returns:
        Tuple of (description, url) if a credible case study is found, None otherwise
    """
    if not api_key:
        logger.warning("TAVILY_API_KEY not set, skipping case study search")
        return None
    
    # Create a search query focused on case studies
    # Use the first few words of title for relevance
    topic_words = " ".join(title.split()[:5])
    query = f"{topic_words} case study"
    
    try:
        logger.debug(f"Searching Tavily for case study: {query}")
        url = "https://api.tavily.com/search"
        headers = {"Content-Type": "application/json"}
        payload = {
            "api_key": api_key,
            "query": query,
            "max_results": 3,  # Only need a few results
            "search_depth": "basic",
            "include_answer": False,
            "include_raw_content": False,
            "days": 30  # Case studies from last 30 days
        }
        
        response = requests.post(url, json=payload, headers=headers, timeout=30)
        response.raise_for_status()
        
        data = response.json()
        results = data.get("results", [])
        
        if results:
            # Return the first result as the case study
            result = results[0]
            case_study_url = result.get("url", "")
            case_study_title = result.get("title", "Case Study")
            
            # Verify it looks like a case study (has case study keywords)
            case_study_keywords = ["case study", "customer story", "success story", "use case"]
            title_lower = case_study_title.lower()
            
            if any(keyword in title_lower for keyword in case_study_keywords):
                logger.info(f"Found case study via Tavily: {case_study_url}")
                return (case_study_title, case_study_url)
            else:
                logger.debug(f"Tavily result doesn't look like a case study: {case_study_title}")
        
        return None
        
    except requests.exceptions.RequestException as e:
        logger.warning(f"Failed to search Tavily for case study: {e}")
        return None
    except Exception as e:
        logger.warning(f"Error searching for case study: {e}")
        return None


def find_case_study(item) -> Tuple[str, str]:
    """Find a case study for a news item.
    
    First tries to extract from the item's source page,
    then falls back to Tavily search if nothing found.
    Never fabricates - returns empty strings if no credible case study found.
    
    Args:
        item: NewsItem object
    
    Returns:
        Tuple of (description, url) - both empty strings if no case study found
    """
    # Try extracting from source page first
    case_study = extract_case_study_from_page(item.url)
    if case_study:
        return case_study
    
    # Fall back to Tavily search
    case_study = search_case_study_tavily(item.title, item.snippet, config.TAVILY_API_KEY)
    if case_study:
        return case_study
    
    # No case study found - return empty strings
    logger.debug(f"No case study found for: {item.title}")
    return ("", "")


def enrich_items_with_case_studies(items_with_scores) -> list:
    """Enrich a list of (item, score) tuples with case studies.
    
    Args:
        items_with_scores: List of (NewsItem, score) tuples
    
    Returns:
        List of (NewsItem, score, case_study_description, case_study_url) tuples
    """
    enriched = []
    
    for item, score in items_with_scores:
        case_study_desc, case_study_url = find_case_study(item)
        enriched.append((item, score, case_study_desc, case_study_url))
    
    return enriched
