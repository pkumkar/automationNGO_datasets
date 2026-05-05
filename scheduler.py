"""
scheduler.py — Bonus: run the lead collection pipeline every 24 hours.

Usage:
    pip install schedule
    python scheduler.py
"""
import time, logging
import schedule

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")

try:
    from lead_collector import run
except ImportError:
    raise SystemExit("Run this from the same folder as lead_collector.py")


def job():
    from datetime import datetime
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    out   = f"ngo_leads_{stamp}.xlsx"
    logging.info(f"Scheduled run starting → {out}")
    run(output_path=out)
    logging.info("Scheduled run complete.")


# Run immediately on start, then every 24 hours
job()
schedule.every(24).hours.do(job)

logging.info("Scheduler running. Press Ctrl+C to stop.")
while True:
    schedule.run_pending()
    time.sleep(60)
