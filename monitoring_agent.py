"""
MDLMN Customer Complaint Monitoring Agent
==========================================

Automated daily monitoring of customer complaints across multiple platforms.

Features:
- Reddit monitoring via PRAW (Reddit API)
- Twitter/X monitoring via tweepy
- LinkedIn monitoring (requires authentication)
- Automated logging to Excel tracker
- Daily summary reports
- Priority scoring based on engagement

Setup Requirements:
1. API credentials (see SETUP.md)
2. Python packages (see requirements.txt)
3. Environment variables for credentials
"""

import os
import re
from datetime import datetime, timedelta
from typing import List, Dict, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json

# ============================================================================
# CONFIGURATION
# ============================================================================

class Config:
    """Configuration for monitoring agent"""
    
    # Excel file path
    TRACKER_FILE = "MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx"
    
    # Search terms by pain point
    SEARCH_TERMS = {
        "Privacy Invasion": [
            "personal phone number clients",
            "personal cell prospects",
            "work life boundaries sales",
            "clients calling personal phone",
        ],
        "Workflow Efficiency": [
            "copy pasting phone numbers",
            "calling from Google Sheets",
            "dialing from Airtable",
            "click to call spreadsheet",
        ],
        "Budget Constraints": [
            "phone system too expensive",
            "can't afford RingCentral",
            "cheap business phone number",
            "phone system for solopreneur",
        ],
        "Work-Life Boundaries": [
            "clients calling nights weekends",
            "customers calling personal cell",
            "separate work personal phone",
        ],
        "Tool Compatibility": [
            "CRM calling doesn't work",
            "click to call LinkedIn",
            "universal dialer",
        ],
    }
    
    # Reddit subreddits to monitor
    REDDIT_SUBREDDITS = [
        "sales",
        "SaasSales", 
        "Entrepreneur",
        "freelance",
        "solopreneur",
        "BusinessDevelopment",
        "realtors",
        "recruiting",
        "CustomerSuccess",
    ]
    
    # Twitter hashtags to monitor
    TWITTER_HASHTAGS = [
        "#SalesTwitter",
        "#BDRLife",
        "#SDRLife",
        "#SalesTools",
        "#Entrepreneur",
    ]
    
    # Persona keywords for classification
    PERSONA_KEYWORDS = {
        "BDR": ["bdr", "business development", "cold calling", "prospect"],
        "SDR": ["sdr", "sales development", "lead qualification", "inbound"],
        "Sales Rep": ["account executive", "ae", "sales rep", "closing deals"],
        "Solo Entrepreneur": ["solopreneur", "solo entrepreneur", "freelancer", "independent"],
        "Customer Support Agent": ["customer support", "support agent", "helpdesk", "customer service"],
        "Recruiter": ["recruiter", "talent acquisition", "hiring", "headhunter"],
        "Real Estate Agent": ["real estate", "realtor", "property", "listings"],
        "Freelance Consultant": ["consultant", "consulting", "freelance consultant"],
    }
    
    # Priority scoring
    PRIORITY_THRESHOLDS = {
        "HIGH": {"min_score": 10, "min_engagement": 10},
        "MEDIUM": {"min_score": 5, "min_engagement": 3},
        "LOW": {"min_score": 0, "min_engagement": 0},
    }

# ============================================================================
# REDDIT MONITOR
# ============================================================================

class RedditMonitor:
    """Monitor Reddit for customer complaints"""
    
    def __init__(self, client_id: str, client_secret: str, user_agent: str):
        """
        Initialize Reddit monitor
        
        Args:
            client_id: Reddit API client ID
            client_secret: Reddit API client secret
            user_agent: Reddit API user agent
        """
        try:
            import praw
            self.reddit = praw.Reddit(
                client_id=client_id,
                client_secret=client_secret,
                user_agent=user_agent
            )
            self.enabled = True
        except ImportError:
            print("⚠️  PRAW not installed. Reddit monitoring disabled.")
            print("   Install with: pip install praw")
            self.enabled = False
        except Exception as e:
            print(f"⚠️  Reddit setup failed: {e}")
            self.enabled = False
    
    def search_subreddit(self, subreddit_name: str, query: str, days_back: int = 1) -> List[Dict]:
        """
        Search a subreddit for posts matching query
        
        Args:
            subreddit_name: Name of subreddit (without r/)
            query: Search query
            days_back: How many days back to search
            
        Returns:
            List of matching posts with metadata
        """
        if not self.enabled:
            return []
        
        results = []
        subreddit = self.reddit.subreddit(subreddit_name)
        cutoff_time = datetime.now() - timedelta(days=days_back)
        
        try:
            for submission in subreddit.search(query, time_filter='day', limit=10):
                created_date = datetime.fromtimestamp(submission.created_utc)
                
                if created_date < cutoff_time:
                    continue
                
                results.append({
                    'platform': 'Reddit',
                    'community': f'r/{subreddit_name}',
                    'url': f'https://reddit.com{submission.permalink}',
                    'title': submission.title,
                    'text': submission.selftext[:500],  # First 500 chars
                    'author': str(submission.author),
                    'score': submission.score,
                    'num_comments': submission.num_comments,
                    'created_date': created_date,
                })
        except Exception as e:
            print(f"Error searching r/{subreddit_name}: {e}")
        
        return results
    
    def monitor_all(self, search_terms: Dict[str, List[str]], subreddits: List[str]) -> List[Dict]:
        """
        Monitor all configured subreddits
        
        Args:
            search_terms: Dictionary of pain point categories to search terms
            subreddits: List of subreddit names to search
            
        Returns:
            All findings with pain point categories
        """
        all_findings = []
        
        for subreddit in subreddits:
            for pain_point, terms in search_terms.items():
                for term in terms:
                    results = self.search_subreddit(subreddit, term)
                    for result in results:
                        result['pain_point'] = pain_point
                        all_findings.append(result)
        
        return all_findings

# ============================================================================
# TWITTER MONITOR
# ============================================================================

class TwitterMonitor:
    """Monitor Twitter/X for customer complaints"""
    
    def __init__(self, bearer_token: str):
        """
        Initialize Twitter monitor
        
        Args:
            bearer_token: Twitter API v2 bearer token
        """
        try:
            import tweepy
            self.client = tweepy.Client(bearer_token=bearer_token)
            self.enabled = True
        except ImportError:
            print("⚠️  Tweepy not installed. Twitter monitoring disabled.")
            print("   Install with: pip install tweepy")
            self.enabled = False
        except Exception as e:
            print(f"⚠️  Twitter setup failed: {e}")
            self.enabled = False
    
    def search_tweets(self, query: str, max_results: int = 10) -> List[Dict]:
        """
        Search tweets matching query
        
        Args:
            query: Search query
            max_results: Maximum tweets to return
            
        Returns:
            List of matching tweets with metadata
        """
        if not self.enabled:
            return []
        
        results = []
        
        try:
            tweets = self.client.search_recent_tweets(
                query=query,
                max_results=max_results,
                tweet_fields=['created_at', 'public_metrics', 'author_id']
            )
            
            if tweets.data:
                for tweet in tweets.data:
                    results.append({
                        'platform': 'Twitter',
                        'community': 'General',
                        'url': f'https://twitter.com/user/status/{tweet.id}',
                        'text': tweet.text[:500],
                        'author': str(tweet.author_id),
                        'likes': tweet.public_metrics['like_count'],
                        'retweets': tweet.public_metrics['retweet_count'],
                        'replies': tweet.public_metrics['reply_count'],
                        'created_date': tweet.created_at,
                    })
        except Exception as e:
            print(f"Error searching Twitter: {e}")
        
        return results
    
    def monitor_all(self, search_terms: Dict[str, List[str]]) -> List[Dict]:
        """
        Monitor Twitter with all search terms
        
        Args:
            search_terms: Dictionary of pain point categories to search terms
            
        Returns:
            All findings with pain point categories
        """
        all_findings = []
        
        for pain_point, terms in search_terms.items():
            for term in terms:
                results = self.search_tweets(term)
                for result in results:
                    result['pain_point'] = pain_point
                    all_findings.append(result)
        
        return all_findings

# ============================================================================
# CLASSIFIER
# ============================================================================

class ComplaintClassifier:
    """Classify complaints by persona and priority"""
    
    @staticmethod
    def identify_persona(text: str, persona_keywords: Dict[str, List[str]]) -> str:
        """
        Identify persona from text based on keywords
        
        Args:
            text: Text to analyze
            persona_keywords: Dictionary of personas to keywords
            
        Returns:
            Most likely persona or "Unknown"
        """
        text_lower = text.lower()
        
        for persona, keywords in persona_keywords.items():
            for keyword in keywords:
                if keyword in text_lower:
                    return persona
        
        return "Unknown"
    
    @staticmethod
    def calculate_priority(engagement: Dict, persona: str) -> str:
        """
        Calculate priority based on engagement and persona
        
        Args:
            engagement: Dictionary with engagement metrics
            persona: Identified persona
            
        Returns:
            Priority level (HIGH/MEDIUM/LOW)
        """
        # Calculate engagement score
        score = 0
        
        # Reddit
        if 'score' in engagement:
            score += engagement['score']
        if 'num_comments' in engagement:
            score += engagement['num_comments'] * 2
        
        # Twitter
        if 'likes' in engagement:
            score += engagement['likes']
        if 'retweets' in engagement:
            score += engagement['retweets'] * 3
        if 'replies' in engagement:
            score += engagement['replies'] * 2
        
        # Boost for Tier 1 personas
        tier_1_personas = ["BDR", "SDR", "Solo Entrepreneur", "Customer Support Agent", "Freelance Consultant"]
        if persona in tier_1_personas:
            score *= 1.5
        
        # Determine priority
        if score >= Config.PRIORITY_THRESHOLDS["HIGH"]["min_score"]:
            return "HIGH"
        elif score >= Config.PRIORITY_THRESHOLDS["MEDIUM"]["min_score"]:
            return "MEDIUM"
        else:
            return "LOW"
    
    @staticmethod
    def extract_complaint(text: str, max_length: int = 200) -> str:
        """
        Extract the main complaint from text
        
        Args:
            text: Full text
            max_length: Maximum length of extracted complaint
            
        Returns:
            Cleaned complaint text
        """
        # Remove URLs
        text = re.sub(r'http\S+', '', text)
        
        # Remove excessive whitespace
        text = ' '.join(text.split())
        
        # Truncate if needed
        if len(text) > max_length:
            text = text[:max_length] + "..."
        
        return text

# ============================================================================
# EXCEL LOGGER
# ============================================================================

class ExcelLogger:
    """Log findings to Excel tracker"""
    
    def __init__(self, filepath: str):
        """
        Initialize Excel logger
        
        Args:
            filepath: Path to Excel tracker file
        """
        self.filepath = filepath
        
        if not os.path.exists(filepath):
            raise FileNotFoundError(f"Tracker file not found: {filepath}")
        
        self.wb = openpyxl.load_workbook(filepath)
        self.ws = self.wb['Tracking Log']
    
    def add_finding(self, finding: Dict):
        """
        Add a finding to the tracking log
        
        Args:
            finding: Dictionary with finding data
        """
        # Find next empty row
        next_row = self.ws.max_row + 1
        
        # Border style
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Prepare data
        data = [
            datetime.now().strftime("%Y-%m-%d"),  # Date Found
            finding.get('platform', ''),  # Source Platform
            finding.get('community', ''),  # Community/Group
            finding.get('url', ''),  # URL
            finding.get('pain_point', ''),  # Pain Point Category
            finding.get('complaint', ''),  # Specific Complaint
            finding.get('persona', 'Unknown'),  # Persona
            finding.get('priority', 'LOW'),  # Priority
            finding.get('engagement_summary', ''),  # Engagement Potential
            finding.get('author', ''),  # Username
            'Saved',  # Status
            'Auto-discovered by monitoring agent'  # Notes
        ]
        
        # Write data
        for col, value in enumerate(data, 1):
            cell = self.ws.cell(row=next_row, column=col, value=value)
            cell.border = border
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    
    def save(self):
        """Save the workbook"""
        self.wb.save(self.filepath)
        self.wb.close()

# ============================================================================
# MONITORING AGENT
# ============================================================================

class MonitoringAgent:
    """Main monitoring agent orchestrator"""
    
    def __init__(self):
        """Initialize monitoring agent"""
        self.config = Config()
        self.classifier = ComplaintClassifier()
        
        # Initialize monitors (will check for credentials)
        self.reddit = self._init_reddit()
        self.twitter = self._init_twitter()
    
    def _init_reddit(self) -> Optional[RedditMonitor]:
        """Initialize Reddit monitor if credentials available"""
        client_id = os.getenv('REDDIT_CLIENT_ID')
        client_secret = os.getenv('REDDIT_CLIENT_SECRET')
        user_agent = os.getenv('REDDIT_USER_AGENT', 'MDLMN Monitor v1.0')
        
        if client_id and client_secret:
            return RedditMonitor(client_id, client_secret, user_agent)
        else:
            print("⚠️  Reddit credentials not found in environment variables")
            return None
    
    def _init_twitter(self) -> Optional[TwitterMonitor]:
        """Initialize Twitter monitor if credentials available"""
        bearer_token = os.getenv('TWITTER_BEARER_TOKEN')
        
        if bearer_token:
            return TwitterMonitor(bearer_token)
        else:
            print("⚠️  Twitter credentials not found in environment variables")
            return None
    
    def process_finding(self, finding: Dict) -> Dict:
        """
        Process a raw finding and enrich with classification
        
        Args:
            finding: Raw finding from monitor
            
        Returns:
            Enriched finding with persona, priority, etc.
        """
        # Combine text fields for analysis
        full_text = finding.get('title', '') + ' ' + finding.get('text', '')
        
        # Identify persona
        persona = self.classifier.identify_persona(full_text, self.config.PERSONA_KEYWORDS)
        
        # Extract clean complaint
        complaint = self.classifier.extract_complaint(full_text)
        
        # Calculate engagement summary
        engagement_parts = []
        if 'score' in finding:
            engagement_parts.append(f"{finding['score']} upvotes")
        if 'num_comments' in finding:
            engagement_parts.append(f"{finding['num_comments']} comments")
        if 'likes' in finding:
            engagement_parts.append(f"{finding['likes']} likes")
        if 'retweets' in finding:
            engagement_parts.append(f"{finding['retweets']} retweets")
        
        engagement_summary = ", ".join(engagement_parts)
        
        # Calculate priority
        priority = self.classifier.calculate_priority(finding, persona)
        
        # Enrich finding
        finding.update({
            'persona': persona,
            'complaint': complaint,
            'engagement_summary': engagement_summary,
            'priority': priority,
        })
        
        return finding
    
    def run_daily_check(self) -> Dict:
        """
        Run daily monitoring check across all sources
        
        Returns:
            Summary of findings
        """
        print("🔍 Starting daily monitoring check...")
        print(f"⏰ {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        
        all_findings = []
        
        # Reddit monitoring
        if self.reddit and self.reddit.enabled:
            print("📱 Monitoring Reddit...")
            reddit_findings = self.reddit.monitor_all(
                self.config.SEARCH_TERMS,
                self.config.REDDIT_SUBREDDITS
            )
            all_findings.extend(reddit_findings)
            print(f"   Found {len(reddit_findings)} potential complaints\n")
        
        # Twitter monitoring
        if self.twitter and self.twitter.enabled:
            print("🐦 Monitoring Twitter...")
            twitter_findings = self.twitter.monitor_all(self.config.SEARCH_TERMS)
            all_findings.extend(twitter_findings)
            print(f"   Found {len(twitter_findings)} potential complaints\n")
        
        # Process and classify findings
        print("🤖 Processing and classifying findings...")
        processed_findings = [self.process_finding(f) for f in all_findings]
        
        # Filter for quality (only keep findings with engagement)
        quality_findings = [
            f for f in processed_findings 
            if f.get('priority') in ['HIGH', 'MEDIUM']
        ]
        
        print(f"   {len(quality_findings)} high/medium priority findings\n")
        
        # Generate summary
        summary = {
            'date': datetime.now().strftime('%Y-%m-%d'),
            'total_found': len(all_findings),
            'quality_findings': len(quality_findings),
            'high_priority': len([f for f in quality_findings if f['priority'] == 'HIGH']),
            'medium_priority': len([f for f in quality_findings if f['priority'] == 'MEDIUM']),
            'findings': quality_findings,
        }
        
        return summary
    
    def log_to_excel(self, findings: List[Dict], filepath: str):
        """
        Log findings to Excel tracker
        
        Args:
            findings: List of processed findings
            filepath: Path to Excel tracker file
        """
        if not findings:
            print("No findings to log")
            return
        
        print(f"📊 Logging {len(findings)} findings to Excel...")
        
        try:
            logger = ExcelLogger(filepath)
            
            for finding in findings:
                logger.add_finding(finding)
            
            logger.save()
            print("   ✅ Successfully logged to Excel\n")
        except Exception as e:
            print(f"   ❌ Error logging to Excel: {e}\n")
    
    def generate_report(self, summary: Dict) -> str:
        """
        Generate daily summary report
        
        Args:
            summary: Summary dictionary from run_daily_check
            
        Returns:
            Formatted report text
        """
        report = f"""
╔══════════════════════════════════════════════════════════╗
║         MDLMN DAILY MONITORING REPORT                   ║
║         {summary['date']}                                   ║
╚══════════════════════════════════════════════════════════╝

📊 SUMMARY
──────────────────────────────────────────────────────────
Total Mentions Found:        {summary['total_found']}
Quality Findings:            {summary['quality_findings']}
  • HIGH Priority:           {summary['high_priority']}
  • MEDIUM Priority:         {summary['medium_priority']}

🎯 TOP FINDINGS
──────────────────────────────────────────────────────────
"""
        
        # Add top 5 findings
        top_findings = sorted(
            summary['findings'],
            key=lambda x: 1 if x['priority'] == 'HIGH' else 2
        )[:5]
        
        for i, finding in enumerate(top_findings, 1):
            report += f"""
{i}. [{finding['priority']}] {finding['platform']} - {finding['community']}
   Persona: {finding['persona']}
   Pain Point: {finding['pain_point']}
   Engagement: {finding['engagement_summary']}
   URL: {finding['url'][:60]}...
"""
        
        report += f"""
──────────────────────────────────────────────────────────
Full details logged to Excel tracker
"""
        
        return report

# ============================================================================
# MAIN EXECUTION
# ============================================================================

def main():
    """Main execution function"""
    
    # Initialize agent
    agent = MonitoringAgent()
    
    # Run daily check
    summary = agent.run_daily_check()
    
    # Log to Excel
    agent.log_to_excel(
        summary['findings'],
        Config.TRACKER_FILE
    )
    
    # Generate and display report
    report = agent.generate_report(summary)
    print(report)
    
    # Save report to file
    report_filename = f"monitoring_report_{datetime.now().strftime('%Y%m%d')}.txt"
    with open(report_filename, 'w') as f:
        f.write(report)
    
    print(f"\n💾 Report saved to: {report_filename}")

if __name__ == "__main__":
    main()
