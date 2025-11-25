# MDLMN Customer Complaint Monitoring Agent
## Complete Setup Guide

---

## 📋 Overview

This automated agent monitors Reddit, Twitter, and other platforms daily for customer complaints that match MDLMN's value proposition. It automatically:
- Searches configured sources with specific keywords
- Classifies complaints by persona and pain point
- Scores priority based on engagement
- Logs findings to your Excel tracker
- Generates daily summary reports

**Time savings:** Replaces ~15-20 minutes of daily manual monitoring

---

## 🚀 Quick Start (5 Steps)

### Step 1: Install Python Dependencies

```bash
pip install -r requirements.txt
```

### Step 2: Get API Credentials

You need API credentials for the platforms you want to monitor:

#### **Reddit API (Recommended - Free)**
1. Go to https://www.reddit.com/prefs/apps
2. Click "Create App" or "Create Another App"
3. Fill in:
   - **Name:** MDLMN Monitor
   - **App type:** Select "script"
   - **Description:** Customer complaint monitoring
   - **About URL:** (leave blank)
   - **Redirect URI:** http://localhost:8080
4. Click "Create app"
5. Save these values:
   - **client_id:** The string under "personal use script"
   - **client_secret:** The "secret" value

#### **Twitter API (Optional - Requires Application)**
1. Go to https://developer.twitter.com/en/portal/dashboard
2. Create a new project and app
3. Under "Keys and Tokens", generate:
   - **Bearer Token** (this is what you need)
4. Note: Twitter API now requires approval and may have costs

**Recommendation:** Start with Reddit only (free, easy setup, best ROI)

### Step 3: Configure Environment Variables

Create a file named `.env` in the same directory as `monitoring_agent.py`:

```bash
# Reddit API Credentials
REDDIT_CLIENT_ID=your_client_id_here
REDDIT_CLIENT_SECRET=your_client_secret_here
REDDIT_USER_AGENT=MDLMN Monitor v1.0

# Twitter API Credentials (optional)
TWITTER_BEARER_TOKEN=your_bearer_token_here
```

**Security Note:** Never commit the `.env` file to version control!

### Step 4: Place Your Excel Tracker

Put your `MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx` file in the same directory as the agent scripts.

### Step 5: Run the Agent

```bash
python monitoring_agent.py
```

---

## ⏰ Automated Daily Runs

### Option A: Simple Schedule (Runs while computer is on)

Create `run_scheduler.py`:

```python
import schedule
import time
from monitoring_agent import main

# Run every day at 9:00 AM
schedule.every().day.at("09:00").do(main)

print("📅 Scheduler started. Agent will run daily at 9:00 AM")
print("   Press Ctrl+C to stop")

while True:
    schedule.run_pending()
    time.sleep(60)  # Check every minute
```

Run the scheduler:
```bash
python run_scheduler.py
```

Keep this terminal window open. The agent will run daily at 9 AM.

---

### Option B: Cron Job (Mac/Linux - Runs even when not logged in)

1. Open crontab editor:
```bash
crontab -e
```

2. Add this line (runs daily at 9 AM):
```bash
0 9 * * * cd /path/to/your/agent && python monitoring_agent.py >> monitor.log 2>&1
```

3. Save and exit

**Replace `/path/to/your/agent`** with actual path to your agent directory

---

### Option C: Task Scheduler (Windows)

1. Open **Task Scheduler**
2. Click "Create Basic Task"
3. Name: "MDLMN Monitor"
4. Trigger: Daily at 9:00 AM
5. Action: Start a Program
   - Program: `python` (or full path like `C:\Python311\python.exe`)
   - Arguments: `monitoring_agent.py`
   - Start in: (directory containing your agent)
6. Finish

---

## 📊 What Happens During a Run

```
🔍 Starting daily monitoring check...
⏰ 2024-01-20 09:00:00

📱 Monitoring Reddit...
   Checking r/sales...
   Checking r/Entrepreneur...
   Found 12 potential complaints

🐦 Monitoring Twitter...
   Found 5 potential complaints

🤖 Processing and classifying findings...
   8 high/medium priority findings

📊 Logging 8 findings to Excel...
   ✅ Successfully logged to Excel

╔══════════════════════════════════════════╗
║    MDLMN DAILY MONITORING REPORT        ║
║    2024-01-20                           ║
╚══════════════════════════════════════════╝

📊 SUMMARY
─────────────────────────────────────────
Total Mentions Found:        17
Quality Findings:            8
  • HIGH Priority:           3
  • MEDIUM Priority:         5

🎯 TOP FINDINGS
─────────────────────────────────────────
1. [HIGH] Reddit - r/sales
   Persona: BDR
   Pain Point: Privacy Invasion
   Engagement: 15 upvotes, 8 comments
   URL: https://reddit.com/r/sales/...

[... more findings ...]

💾 Report saved to: monitoring_report_20240120.txt
```

---

## 🎛️ Configuration Options

### Customize Search Terms

Edit `Config.SEARCH_TERMS` in `monitoring_agent.py`:

```python
SEARCH_TERMS = {
    "Privacy Invasion": [
        "personal phone number clients",
        "your custom search term here",
    ],
    # Add your own pain point categories...
}
```

### Customize Subreddits

Edit `Config.REDDIT_SUBREDDITS`:

```python
REDDIT_SUBREDDITS = [
    "sales",
    "your_target_subreddit",
]
```

### Adjust Priority Scoring

Edit `Config.PRIORITY_THRESHOLDS`:

```python
PRIORITY_THRESHOLDS = {
    "HIGH": {"min_score": 10, "min_engagement": 10},
    "MEDIUM": {"min_score": 5, "min_engagement": 3},
    "LOW": {"min_score": 0, "min_engagement": 0},
}
```

---

## 🔍 Monitoring Additional Platforms

### LinkedIn (Manual for now)

LinkedIn doesn't provide easy API access. Options:
1. **Manual monitoring** (still recommended for LinkedIn)
2. **Browser automation** with Selenium (advanced, see below)
3. **Third-party tools** like PhantomBuster (paid)

**Recommendation:** Keep LinkedIn as manual check 2x/week (best quality-to-effort ratio)

### Browser Automation for LinkedIn (Advanced)

If you want to automate LinkedIn:

```python
# Add to monitoring_agent.py
from selenium import webdriver
from selenium.webdriver.common.by import By

class LinkedInMonitor:
    def __init__(self, email, password):
        self.driver = webdriver.Chrome()
        self.login(email, password)
    
    def login(self, email, password):
        self.driver.get("https://www.linkedin.com/login")
        # ... authentication logic ...
    
    def search_posts(self, query):
        # ... search logic ...
        pass
```

**Warning:** This requires:
- Selenium setup
- Your LinkedIn credentials
- May violate LinkedIn ToS
- Maintenance when LinkedIn changes UI

---

## 📧 Email/Slack Notifications

### Add Email Notifications

```python
# Add to monitoring_agent.py
import smtplib
from email.mime.text import MIMEText

def send_email_report(summary, report_text):
    msg = MIMEText(report_text)
    msg['Subject'] = f"MDLMN Monitor: {summary['quality_findings']} findings"
    msg['From'] = 'your_email@gmail.com'
    msg['To'] = 'your_email@gmail.com'
    
    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
        smtp.login('your_email@gmail.com', 'your_app_password')
        smtp.send_message(msg)

# In main(), add:
send_email_report(summary, report)
```

### Add Slack Notifications

```python
# Install: pip install slack-sdk
from slack_sdk import WebClient

def send_slack_notification(summary):
    client = WebClient(token=os.getenv('SLACK_BOT_TOKEN'))
    
    client.chat_postMessage(
        channel='#mdlmn-monitoring',
        text=f"🔍 Daily Monitor: {summary['quality_findings']} findings ({summary['high_priority']} high priority)"
    )
```

---

## 🐛 Troubleshooting

### "PRAW not installed"
```bash
pip install praw
```

### "Tracker file not found"
Make sure `MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx` is in same directory as script.

### Reddit API "invalid credentials"
Double-check your `.env` file has correct `REDDIT_CLIENT_ID` and `REDDIT_CLIENT_SECRET`

### No findings returned
- Check if search terms are too specific
- Verify subreddits are active
- Try running manually to see error messages

### Rate limiting
APIs have rate limits:
- **Reddit:** ~60 requests per minute
- **Twitter:** Varies by tier (free tier very limited)

If you hit limits, the agent will skip that source and continue.

---

## 📁 File Structure

```
your-project/
├── monitoring_agent.py          # Main agent script
├── requirements.txt              # Python dependencies
├── SETUP.md                      # This file
├── .env                          # API credentials (don't commit!)
├── .gitignore                    # Ignore .env and reports
├── run_scheduler.py             # Optional: Automated scheduling
├── MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx  # Your tracker
└── monitoring_report_YYYYMMDD.txt  # Daily reports (auto-generated)
```

---

## 🎯 Best Practices

1. **Start with Reddit only** - Free, easy setup, best ROI
2. **Run for 1 week manually** - Verify it's finding quality results
3. **Adjust search terms** - Tune based on what you're finding
4. **Review findings weekly** - Agent saves time but human review essential
5. **Don't over-monitor** - Daily runs are plenty, more = diminishing returns
6. **Keep tracker backed up** - Excel file contains all your data

---

## 🔒 Security Notes

- **Never commit `.env` file** to version control
- **Use app-specific passwords** for email, not your main password
- **Limit API permissions** to read-only when possible
- **Review findings** before engaging with users

---

## 📈 Expected Results

After 1 week of daily runs, expect:
- **30-50 total findings** across Reddit
- **5-10 high priority** findings (Tier 1 personas, high engagement)
- **2-3 "gold threads"** perfect for launch day response

This replaces ~2 hours of manual monitoring per week.

---

## ❓ Support

**Common Questions:**

**Q: Do I need all the API credentials?**
A: No! Start with just Reddit (free, easy). Twitter is optional.

**Q: How much does this cost?**
A: Reddit API is free. Twitter API requires paid plan ($100+/month). Recommend Reddit-only.

**Q: Can I monitor LinkedIn?**
A: Not easily via API. Manual monitoring 2x/week still recommended for LinkedIn.

**Q: What if I want to monitor other platforms?**
A: You can extend the agent with custom scrapers. See "Monitoring Additional Platforms" section.

**Q: How do I stop the agent?**
A: Press Ctrl+C if running scheduler, or remove cron job/Task Scheduler entry.

---

## 🚀 Next Steps

1. ✅ Complete setup (Steps 1-5 above)
2. ✅ Run manually once to verify: `python monitoring_agent.py`
3. ✅ Set up automated daily runs (choose Option A, B, or C)
4. ✅ Review findings after first week
5. ✅ Tune search terms and configuration
6. ✅ Start building your launch target list!

**Questions?** Open an issue or reach out.

---

**Last Updated:** 2024-01-20
**Version:** 1.0
