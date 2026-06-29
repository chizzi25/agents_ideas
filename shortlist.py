"""Deterministic scoring and shortlisting of news items.

Pure deterministic logic - NO LLM calls here.
Combines recency, source authority, and keyword relevance to score items.
"""

import logging
from datetime import datetime, timezone
from typing import List
import fetch
import config

logger = logging.getLogger(__name__)


def calculate_recency_score(item: fetch.NewsItem) -> float:
    """Calculate recency score: newer items get higher scores.
    
    Returns a value between 0 and 1, where 1 is most recent.
    """
    if not item.published_date:
        # If no date, give a neutral score
        return 0.5
    
    now = datetime.now(timezone.utc)
    age_days = (now - item.published_date).total_seconds() / 86400
    
    # Score decays over the NEWS_AGE_DAYS window
    # 0 days old = 1.0, NEWS_AGE_DAYS old = 0.0
    max_age = config.NEWS_AGE_DAYS
    if age_days <= 0:
        return 1.0
    elif age_days >= max_age:
        return 0.0
    else:
        return 1.0 - (age_days / max_age)


def calculate_authority_score(item: fetch.NewsItem) -> float:
    """Calculate authority score based on source reputation.
    
    Returns a value between 0 and 1 based on SOURCE_AUTHORITY weights.
    """
    authority = config.get_source_authority(item.source)
    # Normalize to 0-1 range (assuming max authority is 1.0)
    return min(authority, 1.0)


def calculate_keyword_relevance_score(item: fetch.NewsItem, category_key: str) -> float:
    """Calculate keyword relevance score for the item's category.
    
    Counts how many category keywords appear in title and snippet.
    For industry category, also matches against INDUSTRY_GROUPS keywords.
    Returns a value between 0 and 1.
    """
    if category_key not in config.CATEGORIES:
        return 0.0
    
    keywords = config.CATEGORIES[category_key].keywords
    if not keywords:
        return 0.0
    
    # Combine title and snippet for matching
    text = f"{item.title} {item.snippet}".lower()
    
    matches = 0
    for keyword in keywords:
        if keyword.lower() in text:
            matches += 1
    
    # For industry category, also check industry group keywords
    if category_key == "industry_ai_platforms":
        # Add matches from industry group keywords
        for group_name, group_keywords in config.INDUSTRY_GROUPS.items():
            for group_keyword in group_keywords:
                if group_keyword.lower() in text:
                    matches += 1
    
    # Normalize by total keywords (category + industry groups for industry category)
    total_keywords = len(keywords)
    if category_key == "industry_ai_platforms":
        # Count all industry group keywords
        for group_keywords in config.INDUSTRY_GROUPS.values():
            total_keywords += len(group_keywords)
    
    if total_keywords == 0:
        return 0.0
    
    # Score is proportion of keywords matched
    return matches / total_keywords


def match_business_group(item: fetch.NewsItem) -> str:
    """Match an item to a business group based on keywords.
    
    For industry category items, returns the business group name
    that best matches the item's title and snippet.
    Returns None if no match or not industry category.
    """
    if item.category != "industry_ai_platforms":
        return None
    
    text = f"{item.title} {item.snippet}".lower()
    
    # Find the group with the most keyword matches
    best_group = None
    best_matches = 0
    
    for group_name, group_keywords in config.INDUSTRY_GROUPS.items():
        matches = 0
        for keyword in group_keywords:
            if keyword.lower() in text:
                matches += 1
        
        if matches > best_matches:
            best_matches = matches
            best_group = group_name
    
    # Only return a group if there's at least one match
    return best_group if best_matches > 0 else None


def score(item: fetch.NewsItem) -> float:
    """Calculate overall score for a news item.
    
    Combines three factors using configurable weights:
    - Recency (newer = higher)
    - Source authority (weighted lookup table)
    - Keyword relevance per category
    
    Returns a float score between 0 and 1.
    """
    recency = calculate_recency_score(item)
    authority = calculate_authority_score(item)
    relevance = calculate_keyword_relevance_score(item, item.category)
    
    # Weighted combination
    total_score = (
        recency * config.RECENCY_WEIGHT +
        authority * config.AUTHORITY_WEIGHT +
        relevance * config.KEYWORD_RELEVANCE_WEIGHT
    )
    
    return total_score


def shortlist_items(items: List[fetch.NewsItem], n: int = None) -> List[tuple[fetch.NewsItem, float]]:
    """Shortlist top N items by score for a category.
    
    Args:
        items: List of NewsItems to score and rank
        n: Number of items to return (default from config)
    
    Returns:
        List of (NewsItem, score) tuples, sorted by score descending
    """
    if n is None:
        n = config.ITEMS_PER_CATEGORY
    
    # Score all items and tag business groups for industry category
    scored_items = []
    for item in items:
        item_score = score(item)
        # Tag business group for industry category items
        if item.category == "industry_ai_platforms":
            matched_group = match_business_group(item)
            # Update the item's business_group field
            item.business_group = matched_group
        scored_items.append((item, item_score))
    
    # Sort by score descending
    scored_items.sort(key=lambda x: x[1], reverse=True)
    
    # Return top N
    return scored_items[:n]


def shortlist_all_categories(all_items: dict[str, List[fetch.NewsItem]]) -> dict[str, List[tuple[fetch.NewsItem, float]]]:
    """Shortlist items for all categories.
    
    Args:
        all_items: Dict mapping category_key to list of NewsItems
    
    Returns:
        Dict mapping category_key to list of (NewsItem, score) tuples
    """
    shortlisted = {}
    
    for category_key, items in all_items.items():
        if not items:
            logger.warning(f"No items to shortlist for category '{category_key}'")
            shortlisted[category_key] = []
            continue
        
        category_shortlist = shortlist_items(items)
        shortlisted[category_key] = category_shortlist
        
        logger.info(
            f"Category '{category_key}': shortlisted {len(category_shortlist)} items "
            f"from {len(items)} total"
        )
        
        # Log scores for transparency
        for item, item_score in category_shortlist:
            logger.debug(
                f"  Score {item_score:.3f}: {item.title[:60]}... "
                f"(recency={calculate_recency_score(item):.2f}, "
                f"authority={calculate_authority_score(item):.2f}, "
                f"relevance={calculate_keyword_relevance_score(item, category_key):.2f})"
            )
    
    return shortlisted
