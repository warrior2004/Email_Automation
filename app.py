import time
from email_processor import (
    check_reply_queue,
    update_reply_status_in_sheet,
    remove_excluded_email_rows_from_sheet
)
import imaplib

INTERVAL_SECONDS = 60 * 60 * 1  # Run every 1 hour

if __name__ == "__main__":
    print("Email Worker Started...")

    while True:
        try:
            print("\n=== JOB START ===")

            # 1. Process new emails
            results = check_reply_queue()
            print(f"New emails processed: {len(results)}")

            # 2. Update reply status of existing emails
            update_reply_status_in_sheet()
            print("Reply status update completed.")

            current_month_name = 'DECEMBER' # Replace with actual dynamic logic if needed
            remove_excluded_email_rows_from_sheet(current_month_name)

            print("=== JOB DONE, WAITING... ===")
        
        except Exception as e:
            print(f"Error in worker: {str(e)}")

        # Wait before next cycle
        time.sleep(INTERVAL_SECONDS)
