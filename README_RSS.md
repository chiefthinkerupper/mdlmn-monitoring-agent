# MDLMN Monitoring Agent (RSS Version)

## 🚀 No Reddit API Approval Required!

This version uses Reddit's **public RSS feeds** instead of the API. Works immediately with no authentication or approval process.

---

## Quick Start (2 minutes)

### 1. Install dependencies
```bash
pip install feedparser openpyxl
```

### 2. Run it
```bash
python monitoring_agent_rss.py
```

That's it! No API keys, no authentication, no approval process.

---

## What It Does

- ✅ Searches subreddits for your keywords via RSS
- ✅ Gets post titles, content, scores, comment counts
- ✅ Classifies by persona (BDR, SDR, solopreneur, etc.)
- ✅ Scores by priority (HIGH/MEDIUM/LOW)
- ✅ Logs everything to Excel
- ✅ Generates daily reports

---

## RSS vs API Version

| Feature | RSS Version | API Version |
|---------|-------------|-------------|
| **Approval Required** | ❌ No | ✅ Yes |
| **Setup Time** | 2 minutes | Days/weeks |
| **Post Content** | ✅ Full text | ✅ Full text |
| **Upvotes/Score** | ✅ Yes | ✅ Yes |
| **Comment Count** | ✅ Yes | ✅ Yes |
| **Comment Text** | ❌ No | ✅ Yes |
| **User Profiles** | ❌ No | ✅ Yes |
| **Rate Limits** | Informal | 60/min strict |

**Bottom line:** RSS gives you 90% of the value with 0% of the approval hassle.

---

## Configuration

Edit the `Config` class in `monitoring_agent_rss.py`:

### Search Terms
```python
SEARCH_TERMS = {
    "privacy_invasion": [
        "personal phone number clients",
        "clients calling personal",
    ],
    "workflow_efficiency": [
        "click to call",
        "copy paste phone numbers",
    ],
    # Add your own categories and terms
}
```

### Subreddits
```python
SUBREDDITS = [
    "sales",
    "Entrepreneur",
    "freelance",
    # Add more subreddits
]
```

### Personas
```python
PERSONA_KEYWORDS = {
    "BDR": ["bdr", "business development", "cold calling"],
    "Solopreneur": ["solopreneur", "freelancer", "bootstrapping"],
    # Add your target personas
}
```

---

## Output Files

After running, you'll have:

1. **Excel Tracker:** `MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx`
   - All findings with full details
   - Color-coded by priority
   - Sortable and filterable

2. **Daily Report:** `monitoring_report_YYYY-MM-DD.txt`
   - Summary statistics
   - Top 5 findings
   - Breakdown by subreddit, persona, category

---

## Automation

### Option 1: Python Scheduler
```python
import schedule
import time
from monitoring_agent_rss import RSSMonitoringAgent, Config

def job():
    agent = RSSMonitoringAgent(Config())
    agent.run_daily_check()

schedule.every().day.at("09:00").do(job)

while True:
    schedule.run_pending()
    time.sleep(60)
```

### Option 2: Cron Job (Mac/Linux)
```bash
# Run daily at 9am
0 9 * * * cd /path/to/folder && python monitoring_agent_rss.py >> monitor.log 2>&1
```

### Option 3: Task Scheduler (Windows)
1. Open Task Scheduler
2. Create Basic Task
3. Set trigger: Daily at 9:00 AM
4. Action: Start a program
5. Program: `python`
6. Arguments: `monitoring_agent_rss.py`
7. Start in: Your script folder

---

## Example Output

```
============================================================
MDLMN CUSTOMER COMPLAINT MONITORING REPORT (RSS)
============================================================
Date: 2025-11-25 09:00:00
Method: Reddit RSS Feeds (No API Required)

SUMMARY:
  Total findings: 47
  High priority: 8
  Medium priority: 23
  Low priority: 16

BY SUBREDDIT:
  r/sales: 15
  r/Entrepreneur: 12
  r/freelance: 8

BY PERSONA:
  BDR: 11
  Solo Entrepreneur: 9
  Freelancer: 7

TOP FINDINGS:

1. [HIGH] r/sales
   Title: Anyone else tired of giving out their personal cell to...
   Persona: BDR
   Engagement: 47 (15 upvotes, 16 comments)
   URL: https://reddit.com/r/sales/...
```

---

## Tips

1. **Be respectful** - The script has a 2-second delay between requests. Don't reduce this.

2. **Start focused** - Begin with 3-4 subreddits and 5-10 search terms, then expand.

3. **Review weekly** - Check the Excel file every Friday to identify "gold threads."

4. **Look for patterns** - Which pain points get the most engagement? Which personas are most vocal?

5. **Don't post links** - This is for research only. Don't spam subreddits with your product.

---

## Limitations

- **No comment text** - You can see comment counts but not what people said. Click through to read manually.
- **Search precision** - RSS search is less precise than API search. You may get some false positives.
- **Rate limiting** - Be respectful. Running more than once per day won't help much.

---

## Troubleshooting

**"No module named 'feedparser'"**
```bash
pip install feedparser
```

**"No module named 'openpyxl'"**
```bash
pip install openpyxl
```

**No results found**
- Check your search terms (try broader terms)
- Make sure the subreddits are spelled correctly
- Some subreddits may have low activity

**Too many irrelevant results**
- Use more specific search terms
- Add quotes around phrases: `"personal phone number"`
- Reduce the number of search terms

---

## License

MIT License - Free to use, modify, and distribute.

---

## Why This Exists

Reddit rejected our API access request. Rather than wait and reapply, we built this RSS alternative that works immediately. 

The API version is still available (`monitoring_agent.py`) if you eventually get approval, but this RSS version handles 90% of use cases without any approval process.

**Sometimes the best solution is the one that works today.**
