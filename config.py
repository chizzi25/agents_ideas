"""Configuration and category definitions for AI Digest application.

All tunable parameters live here. Secrets are loaded from .env via python-dotenv.
"""

import os
from dataclasses import dataclass
from typing import Dict, List
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()


@dataclass
class CategoryConfig:
    """Configuration for a news category."""
    name: str
    keywords: List[str]
    tavily_queries: List[str]


# Category definitions with keywords and search queries
CATEGORIES: Dict[str, CategoryConfig] = {
    "enterprise_ai_governance": CategoryConfig(
        name="Enterprise AI Governance",
        keywords=[
            "regulation", "compliance", "risk", "policy", "frameworks",
            "governance", "ethics", "audit", "standards", "guidelines",
            "responsible AI", "AI safety", "regulatory", "compliance framework"
        ],
        tavily_queries=[
            "AI governance regulation compliance",
            "enterprise AI risk policy frameworks",
            "AI regulatory standards guidelines"
        ]
    ),
    "ai_tools_dev": CategoryConfig(
        name="AI Tools and Developer Technologies",
        keywords=[
            "new models", "dev tools", "frameworks", "SDK", "API",
            "libraries", "development", "programming", "integration",
            "model release", "tool launch", "developer platform"
        ],
        tavily_queries=[
            "new AI models release",
            "AI developer tools frameworks SDK",
            "AI programming libraries API"
        ]
    ),
    "industry_ai_platforms": CategoryConfig(
        name="Industry-Specific AI Platforms/Leaders",
        keywords=[
            "vertical AI", "industry-specific", "platform", "market leader",
            "healthcare AI", "finance AI", "legal AI", "manufacturing AI",
            "retail AI", "sector-specific", "enterprise platform"
        ],
        tavily_queries=[
            "vertical AI platforms industry specific",
            "AI market leaders healthcare finance legal",
            "enterprise AI platforms by industry"
        ]
    )
}


# Industry taxonomy for industry-specific AI platforms category
# Based on Sumitomo Corporation Europe business groups
INDUSTRY_GROUPS: Dict[str, List[str]] = {
    "Steel": [
        "metal products", "tubular products", "offshore wind monopiles",
        "railway products", "green steel", "decarbonisation solutions"
    ],
    "Automotive": [
        "vehicle distribution", "retail", "finance", "leasing",
        "mobility services", "parking", "EV subscriptions"
    ],
    "Mineral Resources": [
        "carbon products", "non-ferrous metals", "precious metals",
        "base metal recycling", "E-Scrap"
    ],
    "Chemical Solutions": [
        "petrochemicals", "plastics", "electronics", "agri business",
        "crop protection", "fertilizers", "life sciences", "pharmaceuticals", "cosmetics"
    ],
    "Lifestyle": [
        "agricultural products", "processed foods", "supermarkets",
        "fashion", "healthcare", "retail"
    ],
    "Energy Transformation": [
        "gas & power trading", "renewable energy", "offshore wind", "solar",
        "new energy", "hydrogen", "ammonia", "CCUS", "carbon management"
    ],
    "Cross Sector": [
        "lease", "commercial aviation", "aerospace", "defence",
        "ship", "maritime", "rail operations", "media", "digital",
        "SCSK Europe", "corporate venture capital", "CVC"
    ]
}


# RSS feed URLs for each category
RSS_FEEDS: Dict[str, List[str]] = {
    "enterprise_ai_governance": [
        "https://feeds.feedblitz.com/theregister/ai",
        "https://www.artificialintelligence-news.com/feed/",
    ],
    "ai_tools_dev": [
        "https://feeds.feedblitz.com/theregister/ai",
        "https://www.artificialintelligence-news.com/feed/",
    ],
    "industry_ai_platforms": [
        "https://feeds.feedblitz.com/theregister/ai",
        "https://www.artificialintelligence-news.com/feed/",
    ]
}


# Source authority weights (higher = more authoritative)
SOURCE_AUTHORITY: Dict[str, float] = {
    "theregister.com": 1.0,
    "artificialintelligence-news.com": 0.8,
    "techcrunch.com": 0.9,
    "venturebeat.com": 0.85,
    "wired.com": 0.9,
    "arxiv.org": 0.95,
    "openai.com": 1.0,
    "anthropic.com": 1.0,
    "googleblog.com": 0.9,
    "microsoft.com": 0.9,
    "meta.com": 0.85,
    "default": 0.5
}


# Scoring weights (named constants for easy tuning)
RECENCY_WEIGHT = 0.4
AUTHORITY_WEIGHT = 0.3
KEYWORD_RELEVANCE_WEIGHT = 0.3


# Number of items to shortlist per category
ITEMS_PER_CATEGORY = int(os.getenv("ITEMS_PER_CATEGORY", "5"))


# Deduplication threshold for near-identical titles (SequenceMatcher ratio)
TITLE_SIMILARITY_THRESHOLD = 0.85


# Time window for news items (days)
NEWS_AGE_DAYS = 7


# Ollama configuration
OLLAMA_HOST = os.getenv("OLLAMA_HOST", "http://localhost:11434")
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "llama3.1")
OLLAMA_TIMEOUT = int(os.getenv("OLLAMA_TIMEOUT", "30"))


# Tavily API configuration
TAVILY_API_KEY = os.getenv("TAVILY_API_KEY", "")
TAVILY_MAX_RESULTS = int(os.getenv("TAVILY_MAX_RESULTS", "10"))
TAVILY_SEARCH_DAYS = int(os.getenv("TAVILY_SEARCH_DAYS", "7"))


# Workbook configuration
WORKBOOK_PATH = os.getenv("WORKBOOK_PATH", "ai_digest.xlsx")
WORKBOOK_SHEET_ITEMS = "All Items"
WORKBOOK_SHEET_THIS_WEEK = "This Week"
WORKBOOK_SHEET_HISTORY = "Run History"


# Logging configuration
LOG_FILE = os.getenv("LOG_FILE", "ai_digest.log")
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO")
LOG_MAX_BYTES = int(os.getenv("LOG_MAX_BYTES", str(10 * 1024 * 1024)))  # 10MB
LOG_BACKUP_COUNT = int(os.getenv("LOG_BACKUP_COUNT", "5"))


# Column definitions for Items sheet
ITEMS_COLUMNS = [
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


# Column definitions for Run History sheet
HISTORY_COLUMNS = [
    "Run Timestamp",
    "Items Fetched",
    "Items Shortlisted",
    "New Items Added",
    "Duplicates Skipped",
    "Status",
    "Notes"
]


# Column widths (approximate character widths)
COLUMN_WIDTHS = {
    "Date Added": 20,
    "Category": 30,
    "Business Group": 25,
    "Title": 50,
    "Source": 25,
    "Published Date": 20,
    "Summary": 60,
    "Case Study": 40,
    "URL": 50,
    "Score": 10,
    "Run Timestamp": 25,
    "Items Fetched": 15,
    "Items Shortlisted": 18,
    "New Items Added": 16,
    "Duplicates Skipped": 18,
    "Status": 12,
    "Notes": 40
}


def get_source_authority(source: str) -> float:
    """Get authority weight for a source, falling back to default."""
    for domain, weight in SOURCE_AUTHORITY.items():
        if domain != "default" and domain in source.lower():
            return weight
    return SOURCE_AUTHORITY.get("default", 0.5)
