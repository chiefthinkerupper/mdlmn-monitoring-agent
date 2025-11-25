# ✅ MDLMN Monitoring Agent - Quick Start Checklist

Use this checklist to get your monitoring agent up and running in 10 minutes.

---

## 📋 Pre-Setup (One-Time)

### ☐ Install Python 3.8+
```bash
python --version
# Should show 3.8 or higher
```

### ☐ Install Dependencies
```bash
pip install -r requirements.txt
```

**Expected output:** Successfully installed praw, tweepy, openpyxl, python-dotenv, schedule

---

## 🔑 Get API Credentials (10 Minutes)

### ☐ Reddit API Credentials (REQUIRED - Free)

**Time:** 5 minutes

1. Go to: https://www.reddit.com/prefs/apps
2. Scroll to bottom → Click "create another app..."
3. Fill in form:
   - **name:** MDLMN Monitor
   - **Select:** script
   - **description:** Customer complaint monitoring
   - **redirect uri:** http://localhost:8080
4. Click "create app"
5. **Save these:**
   - ✏️ **client_id:** (under "personal use script" - 14 characters)
   - ✏️ **client_secret:** (labeled "secret" - 27 characters)

---

### ☐ Twitter API Credentials (OPTIONAL - Paid)

**Time:** 15-30 minutes + approval wait

**Cost:** $100+/month for API access

**Recommendation:** **Skip Twitter for now.** Reddit alone provides excellent ROI.

If you still want Twitter:
1. Go to: https://developer.twitter.com/en/portal/dashboard
2. Apply for API access (requires approval)
3. Create project and app
4. Generate Bearer Token

---

## ⚙️ Configuration (2 Minutes)

### ☐ Create .env File

```bash
# Copy template
cp .env.template .env
```

### ☐ Edit .env with Your Credentials

Open `.env` in text editor and fill in:

```bash
REDDIT_CLIENT_ID=paste_your_14_char_id_here
REDDIT_CLIENT_SECRET=paste_your_27_char_secret_here
REDDIT_USER_AGENT=MDLMN Monitor v1.0

# Leave Twitter blank for now
TWITTER_BEARER_TOKEN=
```

**Save the file.**

---

### ☐ Verify Excel Tracker Location

Make sure `MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx` is in the same folder as your scripts.

```bash
ls -la
# Should see the .xlsx file listed
```

---

## 🧪 Test Run (2 Minutes)

### ☐ Run First Manual Check

```bash
python monitoring_agent.py
```

**Expected output:**
```
🔍 Starting daily monitoring check...
📱 Monitoring Reddit...
   Found X potential complaints
🤖 Processing and classifying findings...
📊 Logging to Excel...
   ✅ Successfully logged to Excel
```

---

### ☐ Verify Results

**Check 1: Excel file updated**
- Open `MDLMN_Customer_Complaint_Monitoring_Tracker.xlsx`
- Go to "Tracking Log" tab
- Should see new rows added with today's date

**Check 2: Report generated**
- Look for file: `monitoring_report_YYYYMMDD.txt`
- Open it - should show summary and findings

---

## 🤖 Set Up Automation (3 Minutes)

Choose ONE method:

---

### Option A: Python Scheduler (Easiest - Keep Terminal Open)

```bash
python run_scheduler.py
```

**What you'll see:**
```
📅 Scheduled to run EVERY DAY at 09:00
🖥️  Keep this window open
⏹️  Press Ctrl+C to stop
```

**Keep this terminal window open.** Agent runs daily at 9 AM.

**Pros:** Easy, cross-platform, see output
**Cons:** Must keep terminal open

---

### Option B: Cron Job (Mac/Linux - Runs in Background)

```bash
# Open crontab editor
crontab -e

# Add this line (press 'i' to insert)
0 9 * * * cd /full/path/to/agent && python monitoring_agent.py >> monitor.log 2>&1

# Save and exit (press Esc, then type :wq, press Enter)
```

**Replace `/full/path/to/agent`** with actual path. Find it with:
```bash
pwd
```

**Pros:** Runs in background, survives restarts
**Cons:** Mac/Linux only, less visible

---

### Option C: Task Scheduler (Windows - Runs in Background)

1. Open **Task Scheduler** (search in Start menu)
2. Click "Create Basic Task"
3. **Name:** MDLMN Monitor
4. **Trigger:** Daily
5. **Time:** 9:00 AM
6. **Action:** Start a program
   - **Program:** `python` or `C:\Python311\python.exe`
   - **Arguments:** `monitoring_agent.py`
   - **Start in:** (folder containing agent)
7. Click **Finish**

**Pros:** Runs in background, survives restarts
**Cons:** Windows only, harder to debug

---

## ✅ Verification (1 Minute)

### ☐ Wait for First Scheduled Run

**If using scheduler:**
- Check terminal next day at 9 AM
- Should see output

**If using cron/Task Scheduler:**
- Check next day after 9 AM
- Open Excel tracker
- Should see new findings dated today

---

### ☐ Review First Week Results (Friday)

After first week:
- Open Excel tracker
- Go to "Weekly Review" tab
- Fill in summary:
  - Total Findings: (count from Tracking Log)
  - High Priority: (filter Tracking Log)
  - Key Insights: (patterns you notice)

---

## 🎯 You're Done!

### What happens now:

**Daily (Automatic):**
- 9:00 AM: Agent runs
- Searches Reddit (and Twitter if enabled)
- Finds complaints
- Logs to Excel
- Generates report

**Weekly (You do):**
- Friday: Review "Weekly Review" tab
- Note patterns and insights
- Mark high-priority threads for launch

**Monthly (You do):**
- Review top personas
- Adjust search terms if needed
- Plan engagement strategy

---

## 📊 Expected Results

### After 1 Week:
- ✅ 30-50 findings logged
- ✅ 5-10 high priority
- ✅ 2-3 "gold threads" identified

### After 1 Month:
- ✅ 150-200 findings
- ✅ 25-40 high priority
- ✅ 10-15 launch targets
- ✅ Clear patterns on which pain points resonate

---

## 🐛 Troubleshooting

### "Module not found" errors
```bash
pip install -r requirements.txt
```

### "Reddit authentication failed"
- Check `.env` file has correct credentials
- Verify no extra spaces in `.env`
- Check Reddit app type is "script"

### "Excel file not found"
- Verify tracker.xlsx is in same folder
- Check filename matches exactly

### No findings returned
- Normal if checking multiple times per day
- Try different/broader search terms
- Check subreddits are active

### Scheduler not running
- Verify time format (24-hour: "09:00" not "9:00 AM")
- For cron: Check with `crontab -l`
- For Task Scheduler: Check task history

---

## 🆘 Need Help?

1. **Read SETUP.md** - Has detailed troubleshooting
2. **Check ARCHITECTURE.md** - Understand how it works
3. **Review code comments** - monitoring_agent.py is well-documented

---

## 🚀 Next Steps

Once everything is working:

1. ✅ Let it run for 1 week
2. ✅ Review results Friday
3. ✅ Tune search terms based on quality
4. ✅ Start marking launch targets
5. ✅ Build engagement strategy

---

## 💡 Pro Tips

**Tip 1:** Start with Reddit only (Twitter is expensive)

**Tip 2:** Review findings once weekly, not daily (batch efficiency)

**Tip 3:** Focus on HIGH priority findings (Tier 1 personas + 10+ engagement)

**Tip 4:** Look for threads with "I have this exact problem" replies

**Tip 5:** Save "gold threads" (10+ comments asking for solutions) for launch day

---

**Time to Complete Checklist:** ~15 minutes

**Time Saved Per Week:** ~2 hours

**ROI:** Massive 🚀

---

☐ **Mark this box when you're fully set up and running!**

Congratulations - you've automated your customer complaint monitoring! 🎉
