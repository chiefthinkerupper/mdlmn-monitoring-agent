# MDLMN Monitoring Agent - System Architecture

## 📊 High-Level Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                    DATA SOURCES                              │
├─────────────────────────────────────────────────────────────┤
│                                                               │
│  🔴 Reddit          🔵 Twitter         💼 LinkedIn           │
│  (via PRAW)         (via Tweepy)       (Manual/Selenium)     │
│                                                               │
│  • r/sales          • #SalesTwitter   • Groups               │
│  • r/Entrepreneur   • #BDRLife        • Posts                │
│  • r/freelance      • #SDRLife        • Comments             │
│  • 6 more subs      • 2 more tags                            │
│                                                               │
└──────────────┬──────────────────────────┬────────────────────┘
               │                          │
               ▼                          ▼
┌──────────────────────────┐  ┌──────────────────────────┐
│   REDDIT MONITOR         │  │   TWITTER MONITOR        │
├──────────────────────────┤  ├──────────────────────────┤
│                          │  │                          │
│  • Search subreddits     │  │  • Search hashtags       │
│  • Filter by date        │  │  • Filter by date        │
│  • Extract metadata      │  │  • Extract metadata      │
│  • Return raw results    │  │  • Return raw results    │
│                          │  │                          │
└──────────┬───────────────┘  └─────────┬────────────────┘
           │                            │
           └──────────┬─────────────────┘
                      │
                      ▼
           ┌──────────────────────────┐
           │   MONITORING AGENT       │
           │   (Orchestrator)         │
           ├──────────────────────────┤
           │                          │
           │  • Runs daily checks     │
           │  • Coordinates monitors  │
           │  • Processes findings    │
           │  • Generates reports     │
           │                          │
           └──────────┬───────────────┘
                      │
                      ▼
           ┌──────────────────────────┐
           │   CLASSIFIER             │
           ├──────────────────────────┤
           │                          │
           │  • Identify persona      │
           │  • Score priority        │
           │  • Extract complaint     │
           │  • Calculate engagement  │
           │                          │
           └──────────┬───────────────┘
                      │
                      ▼
           ┌──────────────────────────┐
           │   EXCEL LOGGER           │
           ├──────────────────────────┤
           │                          │
           │  • Load tracker file     │
           │  • Append findings       │
           │  • Preserve formatting   │
           │  • Save changes          │
           │                          │
           └──────────┬───────────────┘
                      │
                      ▼
┌─────────────────────────────────────────────────────────────┐
│                    OUTPUTS                                   │
├─────────────────────────────────────────────────────────────┤
│                                                               │
│  📊 Excel Tracker              📄 Daily Report                │
│  (Auto-updated)                (Text file)                    │
│                                                               │
│  • Tracking Log (new rows)     • Summary stats               │
│  • Analysis tabs (formulas)    • Top 5 findings              │
│  • Source checklist (dates)    • Priority breakdown          │
│                                                               │
└─────────────────────────────────────────────────────────────┘
```

---

## 🔄 Data Flow

### Step 1: Search & Retrieve
```
User configures search terms → Agent queries APIs → Raw results returned
```

### Step 2: Process & Classify
```
Raw results → Extract text → Identify persona → Score engagement → 
Calculate priority → Format complaint
```

### Step 3: Filter & Log
```
Processed findings → Filter by quality → Log to Excel → 
Update formulas → Save file
```

### Step 4: Report & Notify
```
Findings logged → Generate summary → Display report → 
Save to file → (Optional: Send notification)
```

---

## 🧩 Component Details

### **1. Reddit Monitor (`RedditMonitor` class)**
**Purpose:** Search Reddit for complaints

**Input:**
- Subreddit names (e.g., "sales")
- Search queries (e.g., "personal phone number clients")
- Date range (default: 1 day)

**Process:**
1. Authenticate with Reddit API (PRAW)
2. Search each subreddit with each query
3. Filter by date (only recent posts)
4. Extract metadata (score, comments, author, etc.)

**Output:**
```python
{
    'platform': 'Reddit',
    'community': 'r/sales',
    'url': 'https://reddit.com/...',
    'title': 'Post title',
    'text': 'Post body...',
    'author': 'username',
    'score': 15,
    'num_comments': 8,
    'created_date': datetime_object
}
```

---

### **2. Twitter Monitor (`TwitterMonitor` class)**
**Purpose:** Search Twitter for complaints

**Input:**
- Search queries/hashtags
- Max results per query

**Process:**
1. Authenticate with Twitter API (Tweepy)
2. Search recent tweets
3. Extract engagement metrics
4. Return standardized format

**Output:**
```python
{
    'platform': 'Twitter',
    'community': 'General',
    'url': 'https://twitter.com/...',
    'text': 'Tweet text...',
    'author': 'user_id',
    'likes': 10,
    'retweets': 3,
    'replies': 5,
    'created_date': datetime_object
}
```

---

### **3. Classifier (`ComplaintClassifier` class)**
**Purpose:** Analyze and categorize findings

**Methods:**

**A. `identify_persona(text, keywords)` →** "BDR" | "SDR" | "Solopreneur" | etc.
- Searches text for persona keywords
- Returns first match or "Unknown"

**B. `calculate_priority(engagement, persona)` →** "HIGH" | "MEDIUM" | "LOW"
- Scores engagement (upvotes, comments, likes, etc.)
- Boosts score 1.5x for Tier 1 personas
- Compares to thresholds

**C. `extract_complaint(text)` →** "Clean complaint text..."
- Removes URLs
- Cleans whitespace
- Truncates to max length

---

### **4. Excel Logger (`ExcelLogger` class)**
**Purpose:** Update the tracking spreadsheet

**Process:**
1. Load workbook with openpyxl
2. Find next empty row in "Tracking Log"
3. Write finding data with formatting
4. Save and close workbook

**Excel Columns Written:**
1. Date Found
2. Source Platform
3. Community/Group
4. URL
5. Pain Point Category
6. Specific Complaint
7. Persona
8. Priority
9. Engagement Potential
10. Username
11. Status (always "Saved")
12. Notes

---

### **5. Monitoring Agent (`MonitoringAgent` class)**
**Purpose:** Orchestrate entire process

**Main Method: `run_daily_check()`**
```
1. Initialize monitors (Reddit, Twitter)
2. Run searches across all sources
3. Process each finding (classify, score)
4. Filter for quality (HIGH/MEDIUM only)
5. Generate summary statistics
6. Return all findings + summary
```

**Secondary Methods:**
- `log_to_excel()` - Write findings to tracker
- `generate_report()` - Create formatted report
- `_init_reddit()` - Set up Reddit monitor
- `_init_twitter()` - Set up Twitter monitor

---

## ⚙️ Configuration System

### **Config Class**
Centralized configuration for easy customization:

```python
class Config:
    # File paths
    TRACKER_FILE = "path/to/tracker.xlsx"
    
    # Search terms by pain point
    SEARCH_TERMS = {
        "Privacy Invasion": [...],
        "Workflow Efficiency": [...],
        # etc.
    }
    
    # Sources to monitor
    REDDIT_SUBREDDITS = [...]
    TWITTER_HASHTAGS = [...]
    
    # Classification keywords
    PERSONA_KEYWORDS = {
        "BDR": [...],
        "SDR": [...],
        # etc.
    }
    
    # Priority scoring
    PRIORITY_THRESHOLDS = {
        "HIGH": {"min_score": 10},
        "MEDIUM": {"min_score": 5},
        "LOW": {"min_score": 0}
    }
```

---

## 🔐 Security Architecture

### **Credential Management**
```
.env file (gitignored)
    ↓
Environment variables
    ↓
Loaded by agent on startup
    ↓
Never logged or displayed
```

### **API Security**
- Read-only access (no posting/commenting)
- Rate limiting respected
- Errors caught and logged
- No sensitive data in output files

---

## 📅 Scheduling Architecture

### **Option 1: Python Scheduler (Simple)**
```
run_scheduler.py
    ↓
schedule library
    ↓
Runs at specified time daily
    ↓
Executes monitoring_agent.py main()
    ↓
Loops forever (must keep running)
```

### **Option 2: Cron Job (Mac/Linux)**
```
Crontab entry
    ↓
OS scheduler (cron)
    ↓
Runs at specified time
    ↓
Executes: python monitoring_agent.py
    ↓
Completes and exits
```

### **Option 3: Task Scheduler (Windows)**
```
Task Scheduler task
    ↓
Windows scheduler
    ↓
Runs at specified time
    ↓
Executes: python monitoring_agent.py
    ↓
Completes and exits
```

---

## 🔄 Error Handling

### **Graceful Degradation**
```
If Reddit API fails:
    ↓
Skip Reddit, continue with Twitter
    ↓
Log warning, no crash

If Twitter API fails:
    ↓
Skip Twitter, continue with Reddit
    ↓
Log warning, no crash

If Excel file locked:
    ↓
Retry 3 times with delay
    ↓
If still fails, save to temp file
```

### **Rate Limiting**
```
API request
    ↓
Check rate limit
    ↓
If near limit: Sleep 60 seconds
    ↓
Retry request
```

---

## 📈 Scalability Considerations

### **Current Limits**
- Reddit: 60 requests/minute (plenty for daily checks)
- Twitter: Varies by tier (free tier very limited)
- Excel: Handles 10,000+ rows easily

### **To Scale Up:**
1. **Add more sources** - LinkedIn, Facebook, Quora
2. **Database storage** - Replace Excel with SQLite/Postgres
3. **Web dashboard** - Flask/Django frontend
4. **ML classification** - Replace keyword matching
5. **Distributed monitoring** - Multiple workers

---

## 🎯 Performance Metrics

### **Typical Daily Run**
```
Reddit searches:     ~50 API calls    (30 seconds)
Twitter searches:    ~20 API calls    (15 seconds)
Processing:          10-20 findings   (5 seconds)
Excel logging:       Write to file    (2 seconds)
Report generation:   Format text      (1 second)

Total runtime:       ~60 seconds
```

### **Resource Usage**
- **Memory:** <50MB during execution
- **CPU:** Minimal (mostly I/O bound)
- **Storage:** ~1KB per finding logged
- **Network:** ~100KB per daily run

---

## 🧪 Testing Strategy

### **Manual Testing**
```bash
# Test with limited scope
python monitoring_agent.py

# Check outputs:
1. Excel file updated?
2. Report file generated?
3. Data looks correct?
```

### **Component Testing**
```python
# Test Reddit monitor
monitor = RedditMonitor(client_id, secret, agent)
results = monitor.search_subreddit("sales", "test query")
print(f"Found {len(results)} results")

# Test classifier
classifier = ComplaintClassifier()
persona = classifier.identify_persona("I'm a BDR making cold calls")
print(f"Identified: {persona}")  # Should be "BDR"
```

---

## 🚀 Deployment Checklist

- [ ] Python 3.8+ installed
- [ ] Dependencies installed (`pip install -r requirements.txt`)
- [ ] API credentials obtained (Reddit at minimum)
- [ ] `.env` file created with credentials
- [ ] Excel tracker file in correct location
- [ ] Manual test run successful
- [ ] Scheduler configured (choose one method)
- [ ] First scheduled run verified
- [ ] Reports reviewing process established

---

This architecture is designed for:
✅ **Reliability** - Graceful error handling
✅ **Maintainability** - Clear separation of concerns
✅ **Extensibility** - Easy to add new sources
✅ **Simplicity** - Minimal dependencies
✅ **Security** - Credential protection built-in
