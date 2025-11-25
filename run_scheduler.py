"""
MDLMN Monitoring Agent Scheduler
=================================

Simple scheduler that runs the monitoring agent daily at a specified time.

Usage:
    python run_scheduler.py

The agent will run every day at 9:00 AM (configurable below).
Keep this script running in a terminal or set it up as a system service.
"""

import schedule
import time
from datetime import datetime
from monitoring_agent import MonitoringAgent
import os

# ============================================================================
# CONFIGURATION
# ============================================================================

# Time to run daily (24-hour format)
RUN_TIME = "09:00"

# Optional: Run on specific days only (empty list = every day)
# Example: ["monday", "wednesday", "friday"] for MWF only
RUN_DAYS = []  # Empty = every day

# ============================================================================
# SCHEDULER
# ============================================================================

def run_monitoring_job():
    """Execute the monitoring agent"""
    print(f"\n{'='*60}")
    print(f"🚀 Starting scheduled monitoring run")
    print(f"⏰ {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"{'='*60}\n")
    
    try:
        # Initialize and run agent
        agent = MonitoringAgent()
        summary = agent.run_daily_check()
        
        # Log to Excel
        agent.log_to_excel(
            summary['findings'],
            agent.config.TRACKER_FILE
        )
        
        # Generate and display report
        report = agent.generate_report(summary)
        print(report)
        
        # Save report to file
        report_filename = f"monitoring_report_{datetime.now().strftime('%Y%m%d')}.txt"
        with open(report_filename, 'w') as f:
            f.write(report)
        
        print(f"\n💾 Report saved to: {report_filename}")
        print(f"✅ Monitoring run completed successfully\n")
        
    except Exception as e:
        print(f"\n❌ Error during monitoring run: {e}\n")
        # Could add email notification here for errors


def schedule_jobs():
    """Set up the schedule"""
    
    if not RUN_DAYS:
        # Run every day
        schedule.every().day.at(RUN_TIME).do(run_monitoring_job)
        print(f"📅 Scheduled to run EVERY DAY at {RUN_TIME}")
    else:
        # Run on specific days only
        day_functions = {
            "monday": schedule.every().monday,
            "tuesday": schedule.every().tuesday,
            "wednesday": schedule.every().wednesday,
            "thursday": schedule.every().thursday,
            "friday": schedule.every().friday,
            "saturday": schedule.every().saturday,
            "sunday": schedule.every().sunday,
        }
        
        for day in RUN_DAYS:
            day_lower = day.lower()
            if day_lower in day_functions:
                day_functions[day_lower].at(RUN_TIME).do(run_monitoring_job)
        
        print(f"📅 Scheduled to run on {', '.join(RUN_DAYS).upper()} at {RUN_TIME}")
    
    print(f"🖥️  Keep this window open for scheduler to run")
    print(f"⏹️  Press Ctrl+C to stop the scheduler\n")


def main():
    """Main scheduler loop"""
    
    print("\n" + "="*60)
    print("  MDLMN CUSTOMER COMPLAINT MONITORING SCHEDULER")
    print("="*60 + "\n")
    
    # Check if .env file exists
    if not os.path.exists('.env'):
        print("⚠️  WARNING: .env file not found!")
        print("   Create a .env file with your API credentials")
        print("   See SETUP.md for instructions\n")
    
    # Set up schedule
    schedule_jobs()
    
    # Show next run time
    next_run = schedule.next_run()
    if next_run:
        print(f"⏭️  Next run scheduled for: {next_run.strftime('%Y-%m-%d %H:%M:%S')}\n")
    
    # Optional: Run immediately on start (uncomment if desired)
    # print("🚀 Running initial check now...\n")
    # run_monitoring_job()
    
    # Main loop
    try:
        while True:
            schedule.run_pending()
            time.sleep(60)  # Check every minute
            
    except KeyboardInterrupt:
        print("\n\n🛑 Scheduler stopped by user")
        print("   Monitoring agent will not run until scheduler is restarted\n")


if __name__ == "__main__":
    main()
