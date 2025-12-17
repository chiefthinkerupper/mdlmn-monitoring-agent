#!/usr/bin/env python3
"""
MDLMN Customer Complaint Monitoring Agent (RSS Version)
=======================================================

This script monitors Reddit communities for customer pain points using RSS feeds.
NO API APPROVAL REQUIRED - works immediately with public RSS feeds.

Features:
- Searches targeted subreddits for specific pain points via RSS
- Classifies complaints by persona (BDR, SDR, solopreneur, etc.)
- Scores findings by engagement and persona relevance
- Logs results to Excel with smart formatting
- Runs on autopilot (daily scheduled checks)

Limitations vs API version:
- Cannot retrieve comment text (only comment count)
- Search is less precise than API
- Rate limiting is informal (be respectful)

Usage:
    python monitoring_agent_rss.py

Author: Ralph Esposito
Created for: MDLMN customer research
License: MIT
"""

import feedparser
import re
import os
import time
from datetime import datetime, timedelta
from urllib.parse import quote_plus
from dataclasses import dataclass, field
from typing import List, Dict, Optional
import html

# Optional imports - graceful degradation
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

# Google Sheets support
try:
    import gspread
    from gspread.exceptions import SpreadsheetNotFound, WorksheetNotFound
    GSHEETS_AVAILABLE = True
except ImportError:
    GSHEETS_AVAILABLE = False


# =============================================================================
# CONFIGURATION
# =============================================================================

# Get the directory where this script is located
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTS_DIR = os.path.join(SCRIPT_DIR, "Reports")

# Ensure Reports directory exists
os.makedirs(REPORTS_DIR, exist_ok=True)

@dataclass
class Config:
    """Centralized configuration for the monitoring agent."""

    # Output file paths (relative to script directory)
    TRACKER_FILE: str = os.path.join(SCRIPT_DIR, "MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx")
    REPORT_FILE: str = os.path.join(REPORTS_DIR, f"monitoring_report_{datetime.now().strftime('%Y-%m-%d')}.txt")
    
    # Google Sheets settings
    USE_GOOGLE_SHEETS: bool = True  # Set to False to use Excel instead
    GOOGLE_SHEETS_NAME: str = "MDLMN_Customer_Complaint_Monitoring_Tracker"
    SERVICE_ACCOUNT_FILE: str = os.path.join(SCRIPT_DIR, "service_account.json")
    
    # Reddit RSS base URL
    REDDIT_BASE: str = "https://www.reddit.com"
    
    # Search terms organized by category
    SEARCH_TERMS: Dict[str, List[str]] = field(default_factory=lambda: {
        
        # =================================================================
        # PROBLEM-AWARE (People experiencing pain points)
        # =================================================================
        
        "privacy_boundaries": [
            "clients have my cell",
            "gave out my personal number",
            "customers texting me at night",
            "prospects calling my cell",
            "work calls on personal phone",
            "separate work personal number",
            "regret giving my number",
            "boundaries with clients",
            "hate giving out my cell",
            "customers have my personal number",
            "clients texting my personal",
            "need to separate work and personal",
            "don't want to give out my number",
        ],
        
        "workflow_friction": [
            "dialing all day",
            "manual dialing",
            "copying phone numbers",
            "hate cold calling",
            "faster way to dial",
            "dialing prospects",
            "copy paste phone numbers",
            "calling from spreadsheet",
        ],
        
        "cost_concerns": [
            "power dialer too expensive",
            "dialer for small team",
            "affordable phone system",
            "cheap business phone",
            "simple phone solution",
            "lightweight dialer",
            "too many sales tools",
        ],
        
        "professionalism": [
            "look more professional",
            "business number for freelance",
            "need a business line",
            "second phone line",
            "virtual number for business",
            "professional phone presence",
            "second line for work",
        ],
        
        # =================================================================
        # SOLUTION-SEEKING (People actively looking for tools)
        # =================================================================
        
        "chrome_extensions": [
            "Chrome extensions I use",
            "browser extensions for sales",
            "Chrome extensions for productivity",
            "favorite Chrome extensions",
            "must have extensions",
            "extensions for prospecting",
            "click to call extension",
            "phone number extension",
            "dialer extension",
            "sales extensions Chrome",
        ],
        
        "browser_calling": [
            "phone calls from browser",
            "calling from computer",
            "call from laptop",
            "make calls from Chrome",
            "VoIP in browser",
            "web browser phone calls",
            "transfer call to mobile",
            "calls ring on my phone",
            "forward calls to cell",
            "call on computer answer on phone",
            "desktop to mobile calling",
        ],
        
        "lightweight_crm": [
            "free CRM for calls",
            "track calls and clients",
            "simple CRM freelance",
            "CRM for solopreneur",
            "best free CRM",
            "lightweight CRM",
            "CRM recommendations",
            "CRM in Excel",
            "Google Sheets CRM",
            "Airtable for CRM",
            "Notion for CRM",
            "spreadsheet to track clients",
            "managing leads in spreadsheet",
        ],
        
        "tool_discovery": [
            "tech stack for SDR",
            "tools for cold outreach",
            "sales stack",
            "tools for freelancers",
            "what tools do you use",
            "BDR tech stack",
            "solopreneur tools",
            "sales tools recommendations",
        ],
        
        # =================================================================
        # COMPETITOR MONITORING
        # =================================================================
        
        "competitor_mentions": [
            "OpenPhone",
            "Grasshopper",
            "Google Voice",
            "Dialpad",
            "RingCentral",
            "Aircall",
            "JustCall",
            "CloudTalk",
            "Lusha",
            "Apollo.io",
            "Hunter.io",
            "Clearbit",
        ],
        
        "competitor_complaints": [
            "Google Voice problems",
            "Google Voice not working",
            "OpenPhone alternative",
            "Grasshopper issues",
            "hate my phone system",
            "RingCentral too expensive",
            "Dialpad alternative",
            "switching from Google Voice",
        ],
    })
    
    # Subreddits to monitor
    SUBREDDITS: List[str] = field(default_factory=lambda: [
        # Original
        "sales",
        "Entrepreneur",
        "smallbusiness",
        "freelance",
        "solopreneur",
        "startups",
        "realtors",
        "recruiting",
        "CustomerSuccess",
        # New additions
        "SaaS",
        "productivity",
        "chrome_extensions",
        "sidehustle",
        "b2bsales",
        "coldemail",
        "outbound",
    ])
    
    # Persona keywords for classification
    PERSONA_KEYWORDS: Dict[str, List[str]] = field(default_factory=lambda: {
        
        # Tier 1 - Primary targets
        "BDR": [
            "bdr",
            "business development",
            "cold calling",
            "outbound",
            "lead gen",
            "lead generation",
            "prospecting calls",
            "booking meetings",
        ],
        "SDR": [
            "sdr",
            "sales development",
            "prospecting",
            "qualifying leads",
            "outreach",
            "cold outreach",
            "pipeline",
        ],
        "Solo Entrepreneur": [
            "solopreneur",
            "solo entrepreneur",
            "one person business",
            "bootstrapping",
            "bootstrapped",
            "indie founder",
            "solo founder",
            "running my own business",
        ],
        "Freelancer": [
            "freelance",
            "freelancer",
            "independent contractor",
            "consulting",
            "consultant",
            "self employed",
            "1099",
            "contract work",
        ],
        "Customer Support": [
            "customer support",
            "customer service",
            "support agent",
            "help desk",
            "customer success",
            "csm",
            "account manager",
        ],
        
        # Tier 2 - Secondary targets
        "Sales Rep": [
            "account executive",
            "ae",
            "closing deals",
            "quota",
            "sales rep",
            "sales representative",
            "inside sales",
            "field sales",
        ],
        "Recruiter": [
            "recruiter",
            "recruiting",
            "talent acquisition",
            "headhunter",
            "sourcing candidates",
            "staffing",
            "hiring manager",
        ],
        "Real Estate": [
            "realtor",
            "real estate agent",
            "broker",
            "property",
            "listings",
            "showing homes",
            "real estate leads",
        ],
        "Small Business Owner": [
            "small business owner",
            "smb",
            "local business",
            "shop owner",
            "running a business",
            "my business",
            "business owner",
        ],
        
        # Tier 3 - Adjacent / opportunistic
        "Agency Owner": [
            "agency owner",
            "marketing agency",
            "digital agency",
            "creative agency",
            "agency life",
            "client calls",
        ],
        "SaaS Founder": [
            "saas founder",
            "saas startup",
            "building a saas",
            "micro saas",
            "b2b saas",
        ],
        "Side Hustler": [
            "side hustle",
            "side project",
            "part time business",
            "nights and weekends",
            "making extra money",
        ],
    })
    
    # Priority thresholds
    PRIORITY_THRESHOLDS: Dict[str, int] = field(default_factory=lambda: {
        "HIGH": 10,
        "MEDIUM": 5,
        "LOW": 0,
    })
    
    # Tier 1 personas (get priority boost)
    TIER_1_PERSONAS: List[str] = field(default_factory=lambda: [
        "BDR",
        "SDR",
        "Solo Entrepreneur",
        "Freelancer",
        "Customer Support",
        "Small Business Owner",
    ])
    
    # Request delay (seconds) - be respectful to Reddit
    REQUEST_DELAY: float = 2.0
    
    # Maximum posts to fetch per feed
    MAX_POSTS_PER_FEED: int = 25
    
    # Only include posts from last N days
    DAYS_BACK: int = 30


# =============================================================================
# RSS FEED PARSER
# =============================================================================

class RedditRSSMonitor:
    """Monitors Reddit via RSS feeds - no API authentication required."""
    
    def __init__(self, config: Config):
        self.config = config
        self.session_headers = {
            'User-Agent': 'MDLMN-Research-Bot/1.0 (RSS Reader for market research)'
        }
    
    def build_search_url(self, subreddit: str, query: str) -> str:
        """Build RSS search URL for a subreddit."""
        encoded_query = quote_plus(query)
        return f"{self.config.REDDIT_BASE}/r/{subreddit}/search.rss?q={encoded_query}&restrict_sr=on&sort=new&t=week"
    
    def build_new_posts_url(self, subreddit: str) -> str:
        """Build RSS URL for new posts in a subreddit."""
        return f"{self.config.REDDIT_BASE}/r/{subreddit}/new/.rss"
    
    def parse_feed(self, url: str) -> List[Dict]:
        """Parse an RSS feed and return structured post data."""
        posts = []
        
        try:
            # Add delay to be respectful
            time.sleep(self.config.REQUEST_DELAY)
            
            # Try using requests first for better control over headers
            try:
                import requests
                response = requests.get(url, headers={
                    'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
                }, timeout=10)
                
                if response.status_code == 200:
                    feed = feedparser.parse(response.content)
                else:
                    print(f"   HTTP {response.status_code} for {url}")
                    return posts
            except ImportError:
                # Fallback to feedparser with headers
                feed = feedparser.parse(url, request_headers={
                    'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36'
                })
            
            # Check for errors but don't fail completely
            if feed.bozo and not feed.entries:
                # Only warn if we got no entries
                return posts
            
            for entry in feed.entries[:self.config.MAX_POSTS_PER_FEED]:
                post = self._parse_entry(entry)
                if post and self._is_recent(post):
                    posts.append(post)
                    
        except Exception as e:
            print(f"  Error parsing feed: {e}")
        
        return posts
    
    def _parse_entry(self, entry) -> Optional[Dict]:
        """Parse a single RSS entry into structured data."""
        try:
            # Extract basic info
            title = entry.get('title', '')
            link = entry.get('link', '')
            
            # Extract content (may be in different fields)
            content = ''
            if hasattr(entry, 'content') and entry.content:
                content = entry.content[0].get('value', '')
            elif hasattr(entry, 'summary'):
                content = entry.summary
            
            # Clean HTML from content
            content = self._clean_html(content)
            
            # Extract author
            author = entry.get('author', entry.get('author_detail', {}).get('name', 'unknown'))
            if author.startswith('/u/'):
                author = author[3:]
            
            # Parse date
            published = entry.get('published_parsed') or entry.get('updated_parsed')
            if published:
                created_date = datetime(*published[:6])
            else:
                created_date = datetime.now()
            
            # Extract score and comments from content (Reddit includes this in RSS)
            score = self._extract_score(content)
            num_comments = self._extract_comments(content, link)
            
            # Extract subreddit from link
            subreddit = self._extract_subreddit(link)
            
            return {
                'platform': 'Reddit (RSS)',
                'subreddit': subreddit,
                'title': title,
                'text': content,
                'url': link,
                'author': author,
                'score': score,
                'num_comments': num_comments,
                'created_date': created_date,
            }
            
        except Exception as e:
            print(f"  Error parsing entry: {e}")
            return None
    
    def _clean_html(self, text: str) -> str:
        """Remove HTML tags and decode entities."""
        # Decode HTML entities
        text = html.unescape(text)
        # Remove HTML tags
        text = re.sub(r'<[^>]+>', ' ', text)
        # Clean up whitespace
        text = re.sub(r'\s+', ' ', text).strip()
        return text
    
    def _extract_score(self, content: str) -> int:
        """Extract score/upvotes from RSS content."""
        # Reddit RSS sometimes includes "submitted by X with Y points"
        match = re.search(r'(\d+)\s*points?', content, re.IGNORECASE)
        if match:
            return int(match.group(1))
        return 0
    
    def _extract_comments(self, content: str, url: str) -> int:
        """Extract comment count from RSS content or URL."""
        # Try to find in content
        match = re.search(r'(\d+)\s*comments?', content, re.IGNORECASE)
        if match:
            return int(match.group(1))
        return 0
    
    def _extract_subreddit(self, url: str) -> str:
        """Extract subreddit name from URL."""
        match = re.search(r'/r/([^/]+)', url)
        if match:
            return match.group(1)
        return 'unknown'
    
    def _is_recent(self, post: Dict) -> bool:
        """Check if post is within the configured time window."""
        cutoff = datetime.now() - timedelta(days=self.config.DAYS_BACK)
        return post['created_date'] > cutoff
    
    def search_subreddit(self, subreddit: str, query: str) -> List[Dict]:
        """Search a specific subreddit for posts matching a query."""
        url = self.build_search_url(subreddit, query)
        print(f"  Searching r/{subreddit} for '{query}'...")
        return self.parse_feed(url)
    
    def monitor_all(self) -> List[Dict]:
        """Monitor all configured subreddits with all search terms."""
        all_posts = []
        seen_urls = set()
        
        print("\n" + "="*60)
        print("MDLMN RSS MONITORING AGENT")
        print("="*60)
        print(f"Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"Subreddits: {len(self.config.SUBREDDITS)}")
        print(f"Search categories: {len(self.config.SEARCH_TERMS)}")
        print("="*60 + "\n")
        
        # Flatten search terms for local filtering
        all_search_terms = []
        term_to_category = {}
        for category, terms in self.config.SEARCH_TERMS.items():
            for term in terms:
                all_search_terms.append(term.lower())
                term_to_category[term.lower()] = category
        
        for subreddit in self.config.SUBREDDITS:
            print(f"\n📍 Fetching r/{subreddit}...")
            
            # Get new posts from subreddit
            url = self.build_new_posts_url(subreddit)
            posts = self.parse_feed(url)
            print(f"   Found {len(posts)} recent posts")
            
            # Filter posts that match our search terms
            for post in posts:
                if post['url'] in seen_urls:
                    continue
                    
                combined_text = f"{post['title']} {post['text']}".lower()
                
                # Check if post matches any search term
                for term in all_search_terms:
                    # Check for term or individual words from term
                    term_words = term.split()
                    if term in combined_text or all(word in combined_text for word in term_words):
                        post['search_term'] = term
                        post['pain_category'] = term_to_category[term]
                        all_posts.append(post)
                        seen_urls.add(post['url'])
                        print(f"   ✓ Match: '{term}' in '{post['title'][:50]}...'")
                        break  # Only match once per post
        
        print(f"\n✅ Monitoring complete. Found {len(all_posts)} matching posts.")
        return all_posts


# =============================================================================
# COMPLAINT CLASSIFIER
# =============================================================================

class ComplaintClassifier:
    """Classifies and scores complaints by persona and priority."""
    
    def __init__(self, config: Config):
        self.config = config
    
    def identify_persona(self, text: str) -> str:
        """Identify the most likely persona based on text content."""
        text_lower = text.lower()
        
        for persona, keywords in self.config.PERSONA_KEYWORDS.items():
            for keyword in keywords:
                if keyword.lower() in text_lower:
                    return persona
        
        return "Unknown"
    
    def calculate_priority(self, score: int, num_comments: int, persona: str, category: str = "") -> str:
        """Calculate priority based on persona, category, and engagement."""
        base_score = 0
        
        # Persona boost
        if persona in self.config.TIER_1_PERSONAS:
            base_score += 5
        elif persona != "Unknown":
            base_score += 2
        
        # Category boost (high-intent categories)
        high_intent_categories = [
            "competitor_complaints",
            "competitor_mentions",
            "browser_calling",
            "chrome_extensions",
            "privacy_boundaries",
        ]
        medium_intent_categories = [
            "lightweight_crm",
            "tool_discovery",
            "workflow_friction",
            "professionalism",
        ]
        
        if category in high_intent_categories:
            base_score += 4
        elif category in medium_intent_categories:
            base_score += 2
        
        # Engagement boost (if available from RSS)
        base_score += score + (num_comments * 2)
        
        # Determine priority
        if base_score >= 6:
            return "HIGH"
        elif base_score >= 3:
            return "MEDIUM"
        return "LOW"
    
    def extract_complaint(self, text: str, max_length: int = 200) -> str:
        """Extract and clean the complaint text."""
        # Remove URLs
        text = re.sub(r'http\S+', '', text)
        # Clean whitespace
        text = re.sub(r'\s+', ' ', text).strip()
        # Truncate if needed
        if len(text) > max_length:
            text = text[:max_length] + "..."
        return text
    
    def classify(self, post: Dict) -> Dict:
        """Classify a post and add metadata."""
        combined_text = f"{post['title']} {post['text']}"
        
        post['persona'] = self.identify_persona(combined_text)
        post['priority'] = self.calculate_priority(
            post['score'], 
            post['num_comments'], 
            post['persona'],
            post.get('pain_category', '')
        )
        post['complaint_summary'] = self.extract_complaint(combined_text)
        post['engagement_score'] = post['score'] + (post['num_comments'] * 2)
        
        return post


# =============================================================================
# EXCEL LOGGER
# =============================================================================

class ExcelLogger:
    """Logs findings to Excel with formatting."""
    
    def __init__(self, filepath: str):
        self.filepath = filepath
        self.workbook = None
        self.worksheet = None
        self.existing_urls = set()
    
    def initialize(self):
        """Initialize or load the Excel workbook."""
        if not EXCEL_AVAILABLE:
            print("Excel logging disabled (openpyxl not installed)")
            return False
            
        if os.path.exists(self.filepath):
            try:
                self.workbook = load_workbook(self.filepath)
                # Try to get existing sheet or create new one
                if "RSS Findings" in self.workbook.sheetnames:
                    self.worksheet = self.workbook["RSS Findings"]
                    # Load existing URLs for deduplication
                    self._load_existing_urls()
                else:
                    self.worksheet = self.workbook.create_sheet("RSS Findings")
                    self._setup_headers()
            except Exception as e:
                print(f"Error loading workbook: {e}")
                self._create_new_workbook()
        else:
            self._create_new_workbook()
        
        return True
    
    def _load_existing_urls(self):
        """Load existing URLs from spreadsheet for deduplication."""
        self.existing_urls = set()
        if not self.worksheet:
            return
        
        # URL is in column 4 (D)
        for row in range(2, self.worksheet.max_row + 1):  # Skip header row
            url = self.worksheet.cell(row=row, column=4).value
            if url:
                self.existing_urls.add(url)
        
        print(f"📋 Loaded {len(self.existing_urls)} existing URLs for deduplication")
    
    def is_duplicate(self, url: str) -> bool:
        """Check if a URL already exists in the spreadsheet."""
        return url in self.existing_urls
    
    def _create_new_workbook(self):
        """Create a new workbook with headers."""
        self.workbook = Workbook()
        self.worksheet = self.workbook.active
        self.worksheet.title = "RSS Findings"
        self._setup_headers()
    
    def _setup_headers(self):
        """Set up column headers with formatting."""
        headers = [
            "Date Found", "Platform", "Subreddit", "URL", "Pain Category",
            "Search Term", "Title", "Complaint Summary", "Persona", "Priority",
            "Score", "Comments", "Engagement", "Author", "Post Date", "Status"
        ]
        
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        
        for col, header in enumerate(headers, 1):
            cell = self.worksheet.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        
        # Set column widths
        widths = [12, 14, 12, 50, 18, 25, 50, 60, 18, 10, 8, 10, 12, 15, 12, 12]
        for col, width in enumerate(widths, 1):
            self.worksheet.column_dimensions[chr(64 + col) if col <= 26 else f"A{chr(64 + col - 26)}"].width = width
    
    def add_finding(self, finding: Dict) -> bool:
        """Add a finding to the Excel sheet. Returns True if added, False if duplicate."""
        if not self.worksheet:
            return False
        
        # Check for duplicate
        url = finding.get('url', '')
        if self.is_duplicate(url):
            return False
        
        # Find next empty row
        next_row = self.worksheet.max_row + 1
        
        # Prepare data
        row_data = [
            datetime.now().strftime("%Y-%m-%d"),
            finding.get('platform', 'Reddit (RSS)'),
            finding.get('subreddit', ''),
            url,
            finding.get('pain_category', ''),
            finding.get('search_term', ''),
            finding.get('title', '')[:100],
            finding.get('complaint_summary', ''),
            finding.get('persona', 'Unknown'),
            finding.get('priority', 'LOW'),
            finding.get('score', 0),
            finding.get('num_comments', 0),
            finding.get('engagement_score', 0),
            finding.get('author', ''),
            finding.get('created_date', datetime.now()).strftime("%Y-%m-%d"),
            "New",
        ]
        
        # Write data
        for col, value in enumerate(row_data, 1):
            cell = self.worksheet.cell(row=next_row, column=col, value=value)
            
            # Color code priority
            if col == 10:  # Priority column
                if value == "HIGH":
                    cell.fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
                elif value == "MEDIUM":
                    cell.fill = PatternFill(start_color="FFE66D", end_color="FFE66D", fill_type="solid")
                else:
                    cell.fill = PatternFill(start_color="95E1D3", end_color="95E1D3", fill_type="solid")
        
        # Add to existing URLs set to prevent duplicates within same run
        self.existing_urls.add(url)
        return True
    
    def save(self):
        """Save the workbook."""
        if self.workbook:
            try:
                self.workbook.save(self.filepath)
                print(f"✅ Saved to {self.filepath}")
            except Exception as e:
                print(f"Error saving workbook: {e}")


# =============================================================================
# GOOGLE SHEETS LOGGER
# =============================================================================

class GoogleSheetsLogger:
    """Logs findings to Google Sheets with deduplication."""
    
    def __init__(self, spreadsheet_name: str, service_account_file: str = "service_account.json"):
        self.spreadsheet_name = spreadsheet_name
        self.service_account_file = service_account_file
        self.worksheet_name = "RSS Findings"
        self.gc = None
        self.spreadsheet = None
        self.worksheet = None
        self.existing_urls = set()
    
    def initialize(self) -> bool:
        """Initialize connection to Google Sheets."""
        if not GSHEETS_AVAILABLE:
            print("❌ Google Sheets logging disabled (gspread not installed)")
            print("   Install with: pip install gspread")
            return False
        
        # Authenticate
        if not self._authenticate():
            return False
        
        # Get or create spreadsheet
        if not self._get_spreadsheet():
            return False
        
        # Get or create worksheet
        if not self._get_worksheet():
            return False
        
        # Load existing URLs for deduplication
        self._load_existing_urls()
        
        return True
    
    def _authenticate(self) -> bool:
        """Authenticate with Google using service account."""
        if not os.path.exists(self.service_account_file):
            print(f"❌ Service account file not found: {self.service_account_file}")
            return False
        
        try:
            self.gc = gspread.service_account(filename=self.service_account_file)
            print("✅ Authenticated with Google Sheets")
            return True
        except Exception as e:
            print(f"❌ Authentication failed: {e}")
            return False
    
    def _get_spreadsheet(self) -> bool:
        """Get existing spreadsheet."""
        try:
            self.spreadsheet = self.gc.open(self.spreadsheet_name)
            print(f"✅ Connected to spreadsheet: '{self.spreadsheet_name}'")
            return True
        except SpreadsheetNotFound:
            print(f"❌ Spreadsheet not found: '{self.spreadsheet_name}'")
            print("   Please create it in Google Sheets and share with service account.")
            return False
        except Exception as e:
            print(f"❌ Error accessing spreadsheet: {e}")
            return False
    
    def _get_worksheet(self) -> bool:
        """Get or create worksheet."""
        try:
            self.worksheet = self.spreadsheet.worksheet(self.worksheet_name)
            print(f"✅ Found worksheet: '{self.worksheet_name}'")
            return True
        except WorksheetNotFound:
            print(f"   Creating worksheet: '{self.worksheet_name}'...")
            try:
                self.worksheet = self.spreadsheet.add_worksheet(
                    title=self.worksheet_name, 
                    rows=1000, 
                    cols=20
                )
                self._setup_headers()
                print(f"✅ Created worksheet: '{self.worksheet_name}'")
                return True
            except Exception as e:
                print(f"❌ Failed to create worksheet: {e}")
                return False
    
    def _setup_headers(self):
        """Set up column headers."""
        headers = [
            "Date Found", "Platform", "Subreddit", "URL", "Pain Category",
            "Search Term", "Title", "Complaint Summary", "Persona", "Priority",
            "Score", "Comments", "Engagement", "Author", "Post Date", "Status"
        ]
        
        self.worksheet.update('A1:P1', [headers])
        
        # Format header row
        self.worksheet.format('A1:P1', {
            'textFormat': {'bold': True},
            'backgroundColor': {'red': 0.2, 'green': 0.4, 'blue': 0.6},
            'horizontalAlignment': 'CENTER'
        })
    
    def _load_existing_urls(self):
        """Load existing URLs for deduplication."""
        self.existing_urls = set()
        try:
            # Get all values from column D (URL column)
            url_column = self.worksheet.col_values(4)
            # Skip header row
            self.existing_urls = set(url_column[1:]) if len(url_column) > 1 else set()
            print(f"📋 Loaded {len(self.existing_urls)} existing URLs for deduplication")
        except Exception as e:
            print(f"⚠️  Failed to load existing URLs: {e}")
    
    def is_duplicate(self, url: str) -> bool:
        """Check if URL already exists."""
        return url in self.existing_urls
    
    def add_finding(self, finding: Dict) -> bool:
        """Add a finding to Google Sheets. Returns True if added, False if duplicate."""
        if not self.worksheet:
            return False
        
        # Check for duplicate
        url = finding.get('url', '')
        if self.is_duplicate(url):
            return False
        
        # Prepare row data
        row_data = [
            datetime.now().strftime("%Y-%m-%d"),
            finding.get('platform', 'Reddit (RSS)'),
            finding.get('subreddit', ''),
            url,
            finding.get('pain_category', ''),
            finding.get('search_term', ''),
            finding.get('title', '')[:100],
            finding.get('complaint_summary', ''),
            finding.get('persona', 'Unknown'),
            finding.get('priority', 'LOW'),
            str(finding.get('score', 0)),
            str(finding.get('num_comments', 0)),
            str(finding.get('engagement_score', 0)),
            finding.get('author', ''),
            finding.get('created_date', datetime.now()).strftime("%Y-%m-%d"),
            "New",
        ]
        
        try:
            self.worksheet.append_row(row_data, value_input_option='USER_ENTERED')
            # Add to existing URLs to prevent duplicates within same run
            self.existing_urls.add(url)
            return True
        except Exception as e:
            print(f"⚠️  Failed to add row: {e}")
            return False
    
    def save(self):
        """No-op for Google Sheets (auto-saves). Just print confirmation."""
        print(f"✅ Saved to Google Sheets: '{self.spreadsheet_name}'")


# =============================================================================
# MONITORING AGENT (ORCHESTRATOR)
# =============================================================================

class RSSMonitoringAgent:
    """Main orchestrator for the RSS monitoring process."""
    
    def __init__(self, config: Config = None):
        self.config = config or Config()
        self.monitor = RedditRSSMonitor(self.config)
        self.classifier = ComplaintClassifier(self.config)
    
    def run_daily_check(self) -> Dict:
        """Run the daily monitoring check."""
        print("\n" + "🚀 " + "="*56 + " 🚀")
        print("   MDLMN RSS MONITORING AGENT - DAILY CHECK")
        print("🚀 " + "="*56 + " 🚀\n")
        
        # Monitor all sources
        raw_findings = self.monitor.monitor_all()
        
        # Classify findings
        print("\n📊 Classifying findings...")
        classified_findings = []
        for finding in raw_findings:
            classified = self.classifier.classify(finding)
            classified_findings.append(classified)
        
        # Filter for quality (HIGH and MEDIUM only for report)
        quality_findings = [f for f in classified_findings if f['priority'] in ['HIGH', 'MEDIUM']]
        
        # Sort by engagement
        quality_findings.sort(key=lambda x: x['engagement_score'], reverse=True)
        
        # Log to spreadsheet (Google Sheets or Excel)
        print("\n📝 Logging to spreadsheet...")
        new_count = 0
        duplicate_count = 0
        
        # Try Google Sheets first if configured
        if self.config.USE_GOOGLE_SHEETS and GSHEETS_AVAILABLE:
            print("   Using Google Sheets...")
            logger = GoogleSheetsLogger(
                self.config.GOOGLE_SHEETS_NAME,
                self.config.SERVICE_ACCOUNT_FILE
            )
            if logger.initialize():
                for finding in classified_findings:
                    if logger.add_finding(finding):
                        new_count += 1
                    else:
                        duplicate_count += 1
                logger.save()
                print(f"   ✅ Added {new_count} new findings")
                print(f"   ⏭️  Skipped {duplicate_count} duplicates")
            else:
                print("   ⚠️  Google Sheets failed, falling back to Excel...")
                self.config.USE_GOOGLE_SHEETS = False
        
        # Fall back to Excel if Google Sheets not available/configured
        if not self.config.USE_GOOGLE_SHEETS or not GSHEETS_AVAILABLE:
            if EXCEL_AVAILABLE:
                print("   Using Excel...")
                logger = ExcelLogger(self.config.TRACKER_FILE)
                if logger.initialize():
                    for finding in classified_findings:
                        if logger.add_finding(finding):
                            new_count += 1
                        else:
                            duplicate_count += 1
                    logger.save()
                    print(f"   ✅ Added {new_count} new findings")
                    print(f"   ⏭️  Skipped {duplicate_count} duplicates")
            else:
                print("   ❌ No logging available (install gspread or openpyxl)")
        
        # Generate summary
        summary = {
            'total': len(classified_findings),
            'new': new_count,
            'duplicates': duplicate_count,
            'high': len([f for f in classified_findings if f['priority'] == 'HIGH']),
            'medium': len([f for f in classified_findings if f['priority'] == 'MEDIUM']),
            'low': len([f for f in classified_findings if f['priority'] == 'LOW']),
            'top_findings': quality_findings[:10],
            'by_subreddit': self._count_by_field(classified_findings, 'subreddit'),
            'by_persona': self._count_by_field(classified_findings, 'persona'),
            'by_category': self._count_by_field(classified_findings, 'pain_category'),
        }
        
        # Generate report
        self._generate_report(summary)
        
        return summary
    
    def _count_by_field(self, findings: List[Dict], field: str) -> Dict[str, int]:
        """Count findings by a specific field."""
        counts = {}
        for finding in findings:
            value = finding.get(field, 'Unknown')
            counts[value] = counts.get(value, 0) + 1
        return dict(sorted(counts.items(), key=lambda x: x[1], reverse=True))
    
    def _generate_report(self, summary: Dict):
        """Generate a text report of findings."""
        report_lines = [
            "=" * 60,
            "MDLMN CUSTOMER COMPLAINT MONITORING REPORT (RSS)",
            "=" * 60,
            f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            f"Method: Reddit RSS Feeds (No API Required)",
            "",
            "SUMMARY:",
            f"  Total findings: {summary['total']}",
            f"  New (added to spreadsheet): {summary.get('new', 'N/A')}",
            f"  Duplicates (skipped): {summary.get('duplicates', 'N/A')}",
            f"  High priority: {summary['high']}",
            f"  Medium priority: {summary['medium']}",
            f"  Low priority: {summary['low']}",
            "",
            "BY SUBREDDIT:",
        ]
        
        for subreddit, count in list(summary['by_subreddit'].items())[:5]:
            report_lines.append(f"  r/{subreddit}: {count}")
        
        report_lines.extend([
            "",
            "BY PERSONA:",
        ])
        
        for persona, count in list(summary['by_persona'].items())[:5]:
            report_lines.append(f"  {persona}: {count}")
        
        report_lines.extend([
            "",
            "BY PAIN CATEGORY:",
        ])
        
        for category, count in list(summary['by_category'].items())[:5]:
            report_lines.append(f"  {category}: {count}")
        
        report_lines.extend([
            "",
            "=" * 60,
            "TOP FINDINGS:",
            "=" * 60,
        ])
        
        for i, finding in enumerate(summary['top_findings'][:5], 1):
            report_lines.extend([
                "",
                f"{i}. [{finding['priority']}] r/{finding['subreddit']}",
                f"   Title: {finding['title'][:70]}...",
                f"   Persona: {finding['persona']}",
                f"   Engagement: {finding['engagement_score']} ({finding['score']} upvotes, {finding['num_comments']} comments)",
                f"   Category: {finding['pain_category']}",
                f"   URL: {finding['url']}",
            ])
        
        report_lines.extend([
            "",
            "=" * 60,
            "END OF REPORT",
            "=" * 60,
        ])
        
        report_text = "\n".join(report_lines)
        
        # Print to console
        print("\n" + report_text)
        
        # Save to file
        with open(self.config.REPORT_FILE, 'w') as f:
            f.write(report_text)
        
        print(f"\n📄 Report saved to: {self.config.REPORT_FILE}")


# =============================================================================
# MAIN ENTRY POINT
# =============================================================================

def main():
    """Main entry point for the RSS monitoring agent."""
    print("\n" + "="*60)
    print("MDLMN RSS MONITORING AGENT")
    print("No Reddit API Required - Uses Public RSS Feeds")
    print("="*60)
    
    # Check dependencies
    if not EXCEL_AVAILABLE:
        print("\n⚠️  Warning: openpyxl not installed.")
        print("   Excel logging will be disabled.")
        print("   Install with: pip install openpyxl")
    
    # Initialize and run
    config = Config()
    agent = RSSMonitoringAgent(config)
    
    try:
        summary = agent.run_daily_check()
        
        print("\n" + "="*60)
        print("✅ MONITORING COMPLETE")
        print("="*60)
        print(f"Total findings: {summary['total']}")
        print(f"High priority: {summary['high']}")
        print(f"Medium priority: {summary['medium']}")
        print(f"Check {config.TRACKER_FILE} for full details.")
        print("="*60 + "\n")
        
    except KeyboardInterrupt:
        print("\n\n⚠️ Monitoring interrupted by user.")
    except Exception as e:
        print(f"\n❌ Error during monitoring: {e}")
        raise


if __name__ == "__main__":
    main()
