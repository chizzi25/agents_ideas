"""Summarization using local Ollama LLM.

For each shortlisted item, calls Ollama to produce a one-sentence
"why this matters" summary. Falls back to raw snippet if Ollama unavailable.
"""

import logging
from typing import List
import requests
import fetch
import config

logger = logging.getLogger(__name__)


def summarize_with_ollama(item: fetch.NewsItem) -> str:
    """Generate a one-sentence summary using local Ollama instance.
    
    Args:
        item: NewsItem to summarize
    
    Returns:
        One-sentence "why this matters" summary, or snippet if Ollama fails
    """
    prompt = (
        f"Title: {item.title}\n"
        f"Snippet: {item.snippet}\n\n"
        f"Provide a one-sentence summary explaining why this news matters. "
        f"Focus on the key insight or implication. Keep it under 50 words."
    )
    
    try:
        url = f"{config.OLLAMA_HOST}/api/generate"
        payload = {
            "model": config.OLLAMA_MODEL,
            "prompt": prompt,
            "stream": False,
            "options": {
                "temperature": 0.3,
                "num_predict": 100
            }
        }
        
        logger.debug(f"Calling Ollama for: {item.title[:50]}...")
        response = requests.post(url, json=payload, timeout=config.OLLAMA_TIMEOUT)
        response.raise_for_status()
        
        data = response.json()
        summary = data.get("response", "").strip()
        
        # Clean up the summary
        summary = summary.replace("\n", " ").strip()
        if len(summary) > 200:
            summary = summary[:200] + "..."
        
        if summary:
            logger.debug(f"Ollama summary: {summary}")
            return summary
        else:
            logger.warning("Ollama returned empty summary, using snippet")
            return item.snippet[:200] + "..." if len(item.snippet) > 200 else item.snippet
            
    except requests.exceptions.ConnectionError:
        logger.warning(f"Ollama not available at {config.OLLAMA_HOST}, using snippet")
        return item.snippet[:200] + "..." if len(item.snippet) > 200 else item.snippet
    except requests.exceptions.Timeout:
        logger.warning(f"Ollama request timed out after {config.OLLAMA_TIMEOUT}s, using snippet")
        return item.snippet[:200] + "..." if len(item.snippet) > 200 else item.snippet
    except requests.exceptions.RequestException as e:
        logger.warning(f"Ollama request failed: {e}, using snippet")
        return item.snippet[:200] + "..." if len(item.snippet) > 200 else item.snippet
    except Exception as e:
        logger.error(f"Unexpected error with Ollama: {e}, using snippet")
        return item.snippet[:200] + "..." if len(item.snippet) > 200 else item.snippet


def summarize_items(shortlisted: dict[str, List[tuple[fetch.NewsItem, float]]]) -> dict[str, List[tuple[fetch.NewsItem, float, str]]]:
    """Summarize all shortlisted items using Ollama.
    
    Args:
        shortlisted: Dict mapping category_key to list of (NewsItem, score) tuples
    
    Returns:
        Dict mapping category_key to list of (NewsItem, score, summary) tuples
    """
    summarized = {}
    
    for category_key, items_with_scores in shortlisted.items():
        summarized_items = []
        
        for item, score in items_with_scores:
            summary = summarize_with_ollama(item)
            summarized_items.append((item, score, summary))
            logger.debug(f"Summarized: {item.title[:50]}...")
        
        summarized[category_key] = summarized_items
        logger.info(f"Category '{category_key}': summarized {len(summarized_items)} items")
    
    return summarized
