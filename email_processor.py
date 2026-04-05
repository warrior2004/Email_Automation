import time
import json
import urllib.request
import imaplib
import email
import re
from typing import List, Dict, Any, Optional
from email.policy import default
import gspread
from gspread import Worksheet
from google.oauth2.service_account import Credentials
from gspread.exceptions import SpreadsheetNotFound, APIError
import os
from exclusion import EMAILS_TO_EXCLUDE
from dotenv import load_dotenv
import math
from email import policy
from email.utils import parseaddr


load_dotenv()

# --- CONFIGURATION ---
# NOTE: Replace these placeholders with your actual values!

IMAP_HOST = os.getenv("HOST")
IMAP_USER = os.getenv("EMAIL")
IMAP_PASSWORD = os.getenv("PASSWORD")

# Google Sheets Details
SHEET_ID = "1tsa50n8RvwPzsiPJAxpQ3cFmcFGRgCNTB8IYvh8lQkc"
CREDENTIALS_FILE = "credentials.json"
SHEET_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# Processing Settings
MAX_EMAILS_TO_PROCESS = 100
LLM_PROCESSED_FLAG = 'LLMSUMMARIZED'

# --- GLOBAL VARIABLES ---
spreadsheet = None # Will hold the gspread spreadsheet object
client = None      # Will hold the gspread client

# --- OLLAMA CONFIGURATION ---
OLLAMA_HOST = "http://localhost:11434" # Default Ollama API endpoint
OLLAMA_MODEL = "llama3.2:latest" 

# --- 1. GOOGLE SHEETS AUTHENTICATION AND SETUP (Enhanced Debugging) ---

def initialize_sheets_client():
    """Initializes and returns the authenticated gspread client and spreadsheet object."""
    global spreadsheet, client
    
    if spreadsheet:
        return # Already initialized

    print("--- Sheets Setup ---")
    try:
        # 1. Try to load credentials file
        try:
            creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
            client = gspread.authorize(creds)
        except FileNotFoundError:
            print(f"Sheets Writer Critical Error: **{CREDENTIALS_FILE}** not found.")
            print("Please ensure the service account JSON file is in the correct directory.")
            raise
        
        # 2. Try to open the spreadsheet
        try:
            spreadsheet = client.open_by_key(SHEET_ID)
            print("Sheets Writer: Successfully authenticated with Google.")
        except SpreadsheetNotFound:
            print(f"Sheets Writer Critical Error: Spreadsheet with ID **{SHEET_ID}** was not found.")
            print(f"ACTION: Check if the ID is correct: {SHEET_URL}")
            raise
        except APIError as api_e:
            if 'permissionDenied' in str(api_e):
                print("Sheets Writer Critical Error: **Permission Denied.**")
                print("ACTION: Ensure the service account email (from credentials.json) has **Editor** access to the Google Sheet.")
            else:
                print(f"Sheets Writer Critical Error: API Error during sheet opening. Details: {api_e}")
            raise
        
    except Exception as auth_e:
        print(f"\nSheets Writer Critical Error: Final authentication failure. {auth_e}")
        spreadsheet = None 
        client = None

# Run initialization immediately
initialize_sheets_client()

# --- 2. GOOGLE SHEETS WRITE FUNCTION ---

def write_email_data_to_sheet(processed_emails: List[Dict[str, str]]) -> bool:
    """
    Writes processed email data to the specified Google Sheet using the gspread library.
    """
    if not processed_emails:
        print("Sheets Writer: No new data to write.")
        return True
    
    if not spreadsheet:
        print("Sheets Writer Error: Spreadsheet object is not initialized (Authentication failed earlier).")
        return False

    try:
        # Select the first worksheet (index 0, usually "Sheet1")
        worksheet: Worksheet = spreadsheet.worksheet("DECEMBER")
        
        # Define the expected headers (columns)
        headers = ['Message_ID','Email_Client_Link', 'From', 'Date', 'Subject', 'Replied_To_Status', 'Summary']
        
        # Prepare data rows (list of lists)
        data_rows = []
        for email_data in processed_emails:
            # Get the value for each header. Use empty string '' if key is missing.
            row = [email_data.get(h, '') for h in headers]
            data_rows.append(row)

        # --- ACTUAL GSPREAD WRITE OPERATION ---
        worksheet.append_rows(
            data_rows, 
            value_input_option='USER_ENTERED'
        )
        
        print(f"Sheets Writer: Successfully **appended** {len(data_rows)} row(s) to the Google Sheet.")
        print(f"Sheets URL: {SHEET_URL}")
        
        return True

    except APIError as api_error:
        print(f"Sheets Writer Error (API): Google API returned an error. Check Quota or Permissions. Details: {api_error}")
        return False
    except gspread.exceptions.WorksheetNotFound:
        print("Sheets Writer Error: Could not find the default worksheet (Sheet1 or index 0).")
        return False
    except Exception as e:
        print(f"Sheets Writer Error (General): Failed to write data to Google Sheets. {e}")
        return False

# --- 3. OLLAMA API AND EMAIL UTILITY FUNCTIONS (OLLAMA IMPLEMENTATION) ---

def call_ollama_api(payload: Dict[str, Any], max_retries: int = 2) -> Optional[Dict[str, Any]]:
    """Handles the synchronous network request to the local Ollama API."""
    api_url = f"{OLLAMA_HOST}/api/generate"
    
    headers = {'Content-Type': 'application/json'}
    data = json.dumps(payload).encode('utf-8')

    for attempt in range(max_retries):
        try:
            req = urllib.request.Request(api_url, data=data, headers=headers, method='POST')
            # Set a long timeout (120s) for local LLM inference
            with urllib.request.urlopen(req, timeout=1800) as response: 
                if response.status != 200:
                    error_details = response.read().decode(errors='ignore')
                    raise Exception(f"HTTP Error: {response.status}. Details: {error_details[:100]}...")
                
                return json.loads(response.read().decode())
        except urllib.error.URLError as url_e:
            if "Connection refused" in str(url_e):
                print(f"Ollama Connection Error: Is Ollama running at {OLLAMA_HOST}? Details: {url_e}")
            else:
                print(f"Ollama API Error: {url_e}")
            return None 
        except Exception as e:
            if attempt < max_retries - 1:
                wait_time = 2 ** attempt
                print(f"Ollama Request failed. Retrying in {wait_time}s...")
                time.sleep(wait_time)
            else:
                print(f"Ollama Request failed after {max_retries} attempts. Final Error: {e}")
                return None
    return None


def extract_latest_message(body: str) -> str:
    """
    Truncates the email body to keep only the newest message 
    by removing quoted text/replies.
    """
    if not body:
        return ""

    # Common delimiters that signal the start of a thread history
    delimiters = [
        r"(?i)^on\s+.*wrote:.*",               # On [Date], [Name] wrote:
        r"(?i)^from:.*",                       # From: [Name] [mailto:...]
        r"^-+Original Message-+$",             # ---Original Message---
        r"^-+ Forwarded message -+$",          # --- Forwarded message ---
        r"________________________________",   # Outlook style separator
        r"Sent from my iPhone",                # Signature cleanup (optional)
        r"Sent from my Galaxy",
    ]

    lines = body.splitlines()
    latest_content = []

    for line in lines:
        # Check if this line matches any of our 'thread start' markers
        if any(re.match(pattern, line.strip()) for pattern in delimiters):
            break
        latest_content.append(line)

    # Join lines back together and strip whitespace
    clean_body = "\n".join(latest_content).strip()
    
    # Fallback: if cleaning results in nothing, return the original
    return clean_body if clean_body else body

def generate_email_summary(email_body: str) -> Optional[str]:
    """Generates a summary of ONLY the latest email in a thread."""
    
    # --- STEP 1: CLEAN THE BODY ---
    latest_only = extract_latest_message(email_body)
    
    # --- STEP 2: REVISED PROMPT ---
    system_prompt = (
        "You are an expert email analyst. Summarize only the LATEST message provided. "
        "Ignore any historical context or previous replies. "
        "Output must include:\n"
        "**KEY POINTS:** (Bullet points of essential facts/steps)\n"
        "Constraint: Total response under 80 words."
    )
    
    full_prompt = (
        f"INSTRUCTION: {system_prompt}\n\n"
        f"LATEST EMAIL CONTENT:\n{latest_only}\n\n"
        f"SUMMARY:"
    )

    payload = {
        "model": OLLAMA_MODEL,
        "prompt": full_prompt,
        "stream": False,
        "options": {
            "temperature": 0.1,
            "top_p": 0.9,
            "max_tokens": 50, 
            "num_ctx": 2048
        }
    }
    
    result = call_ollama_api(payload)
    
    if result and result.get('response'):
        return result['response'].replace("SUMMARY:", "").strip()
    
    return None


def get_email_body(msg: email.message.Message) -> str:
    """Extracts the plain text body from an email message. Prioritizes text/plain over text/html."""
    html_body = ""

    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            cdisp = part.get('Content-Disposition')
            
            if cdisp or not ctype.startswith('text/'):
                continue

            try:
                payload = part.get_payload(decode=True).decode(
                    part.get_content_charset() or 'utf-8', 
                    errors='replace'
                )
            except Exception:
                continue 

            if ctype == 'text/plain':
                return payload.strip()
            
            elif ctype == 'text/html':
                html_body = payload.strip()
        
        if html_body:
             return html_body

    # Fallback for single-part emails
    try:
        if msg.get_content_type().startswith('text/'):
             return msg.get_payload(decode=True).decode(
                 msg.get_content_charset() or 'utf-8', 
                 errors='replace'
             ).strip()
    except Exception:
        pass
        
    return "Could not decode email body."

def color_rows_green_batch(spreadsheet, worksheet, row_numbers):
    """Colors specific physical row numbers green in one API call."""
    if not row_numbers:
        return
    sheet_id = worksheet._properties["sheetId"]
    requests = []
    for row_num in row_numbers:
        requests.append({
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": row_num - 1,
                    "endRowIndex": row_num,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": {"red": 0.85, "green": 1.0, "blue": 0.85}
                    }
                },
                "fields": "userEnteredFormat.backgroundColor"
            }
        })
    try:
        spreadsheet.batch_update({"requests": requests})
    except Exception as e:
        print(f"Coloring error: {e}")

def color_row_green(worksheet: Worksheet, row_number: int):
    """
    Colors the entire row green in Google Sheets using a batch update.
    This changes the background color of the specified row.
    """
    try:
        # Define the RGB color for a light green background
        green_color = {
            "red": 0.85,
            "green": 1.0,
            "blue": 0.85
        }

        # Create the formatting request
        request = {
            "repeatCell": {
                "range": {
                    "sheetId": worksheet._properties["sheetId"],
                    "startRowIndex": row_number - 1, # 0-based indexing
                    "endRowIndex": row_number,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": green_color
                    }
                },
                "fields": "userEnteredFormat.backgroundColor"
            }
        }

        # Execute the update via the spreadsheet object
        spreadsheet.batch_update({"requests": [request]})
        print(f"  → Row {row_number} background set to green.")
    
    except Exception as e:
        print(f"Error coloring row {row_number}: {e}")

def update_reply_status_in_sheet():
    """
    Updates 'Replied_To_Status' in Google Sheets by checking if ANY message
    in the Gmail thread was sent by the authenticated user.
    Fully corrected and stable version.
    """

    print("\n=== Updating Reply Status in Google Sheet ===")

    if not spreadsheet:
        print("Error: Spreadsheet not initialized.")
        return

    # Load sheet
    try:
        worksheet: Worksheet = spreadsheet.worksheet("DECEMBER")
        all_rows = worksheet.get_all_records()[500:517] # Adjust range as needed for testing
    except Exception as e:
        print("Error reading sheet:", e)
        return

    # Validate headers
    try:
        headers = worksheet.row_values(1)
        msgid_col = headers.index("Message_ID") + 1
        status_col = headers.index("Replied_To_Status") + 1
    except:
        print("Required headers ('Message_ID', 'Replied_To_Status') missing.")
        return

    # Connect IMAP
    try:
        imap = imaplib.IMAP4_SSL(IMAP_HOST)
        imap.login(IMAP_USER, IMAP_PASSWORD)
        imap.select('"[Gmail]/All Mail"')  # Includes Sent Mail
    except Exception as e:
        print("IMAP Login Error:", e)
        return

    updates = []

    import re
    from email.utils import parseaddr
    from email import policy

    my_addresses = {
        IMAP_USER.lower(),
        IMAP_USER.lower().replace("gmail.com", "googlemail.com")
    }

    # ----------------------
    # MAIN LOOP
    # ----------------------
    for row_idx, row in enumerate(all_rows, start=500): # Adjust start index based on actual sheet range 

        msg_id = row.get("Message_ID")
        status = row.get("Replied_To_Status", "")

        if not msg_id or status == "Yes":
            continue

        print(f"\nChecking Message-ID: {msg_id}")

        # Gmail requires angle brackets
        if not msg_id.startswith("<"):
            msg_id = f"<{msg_id}>"

        # 1) Find original email
        typ, res = imap.search(None, f'HEADER Message-ID "{msg_id}"')

        if typ != "OK" or not res[0]:
            print("  Original email not found.")
            continue

        original_uid = res[0].split()[0]

        # 2) Fetch X-GM-THRID safely
        typ, data = imap.fetch(original_uid, "(X-GM-THRID)")
        if typ != "OK":
            print("  Could not fetch X-GM-THRID.")
            continue

        # Extract X-GM-THRID from ANY IMAP format
        raw = None
        parts = data[0]

        # Gmail may return: bytes OR list OR tuple → normalize
        if isinstance(parts, (list, tuple)):
            parts = [p for p in parts if isinstance(p, bytes)]
        else:
            parts = [parts] if isinstance(parts, bytes) else []

        # Now search for X-GM-THRID inside bytes
        for part in parts:
            text = part.decode(errors="ignore")
            if "X-GM-THRID" in text:
                raw = text
                break

        if not raw:
            print("  X-GM-THRID not found in:", data)
            continue

        # Correct regex
        match = re.search(r"X-GM-THRID\s+(\d+)", raw)
        if not match:
            print("  Could not parse Thread ID from:", raw)
            continue

        thread_id = match.group(1)
        print(f"  Thread ID: {thread_id}")

        # 3) Fetch complete thread
        typ, thread_search = imap.search(None, "X-GM-THRID", thread_id)
        if typ != "OK":
            print("  Cannot fetch thread messages.")
            continue

        thread_uids = thread_search[0].split()

        replied = False

        # 4) Check if YOU are the sender of any message in this thread
        for uid in thread_uids:

            typ, msg_data = imap.fetch(uid, "(RFC822)")
            if typ != "OK":
                continue

            msg = email.message_from_bytes(msg_data[0][1], policy=policy.default)
            sender = parseaddr(msg.get("From", ""))[1].lower()

            if sender in my_addresses:
                replied = True
                print("  ✔ You replied to this email.")
                break

        if replied:
            updates.append((row_idx, "Yes"))
        else:
            print("  ✘ No reply found in this thread.")

    # ----------------------
    # UPDATE SHEET
    # ----------------------
    for row, val in updates:
        worksheet.update_cell(row, status_col, val)

        if val == "Yes":
            color_row_green(worksheet, row)

    print("\n=== Reply status update complete. ===")



# def update_reply_status_in_sheet():
#     print("\n=== Updating Reply Status (Fixed Row Logic) ===")

#     if not spreadsheet:
#         print("Error: Spreadsheet not initialized.")
#         return

#     try:
#         worksheet = spreadsheet.sheet1
#         # Use get_all_values instead of get_all_records for strict row-to-index mapping
#         # This includes every row, even if empty, so the index is ALWAYS accurate.
#         data = worksheet.get_all_values() 
#         headers = data[0]
#         rows = data[1:] # Everything after header

#         msgid_col_idx = headers.index("Message_ID")
#         status_col_idx = headers.index("Replied_To_Status")
        
#         status_col_letter = chr(65 + status_col_idx) # Convert index to column letter (e.g., 'C')

#         total_rows = len(rows)
#         chunk_size = 5 
#         total_chunks = math.ceil(total_rows / chunk_size)

#         print(f"Total rows to check: {total_rows}")

#         for chunk_index in range(total_chunks):
#             start_idx = chunk_index * chunk_size
#             end_idx = min(start_idx + chunk_size, total_rows)
            
#             # PHYSICAL row numbers for logging
#             # (Index + 2 because rows are 0-indexed and we skip header)
#             print(f"\n--- Chunk {chunk_index+1}: Physical Rows {start_idx+2} to {end_idx+1} ---")
            
#             chunk = rows[start_idx:end_idx]
#             rows_to_green = []
            
#             imap = None
#             try:
#                 imap = imaplib.IMAP4_SSL(IMAP_HOST)
#                 imap.login(IMAP_USER, IMAP_PASSWORD)
#                 imap.select('"[Gmail]/All Mail"')
#                 my_addresses = {IMAP_USER.lower(), IMAP_USER.lower().replace("gmail.com", "googlemail.com")}

#                 for offset, row_values in enumerate(chunk):
#                     # CALCULATE EXACT PHYSICAL ROW
#                     physical_row_num = start_idx + offset + 2 
                    
#                     msg_id = row_values[msgid_col_idx].strip()
#                     status = row_values[status_col_idx].strip()

#                     if not msg_id or status == "Yes":
#                         continue

#                     print(f"  Checking Row {physical_row_num} (ID: {msg_id[:15]}...)")

#                     if not msg_id.startswith("<"):
#                         msg_id = f"<{msg_id}>"

#                     # IMAP Logic
#                     typ, res = imap.search(None, f'HEADER Message-ID "{msg_id}"')
#                     if typ != "OK" or not res or not res[0]: continue

#                     original_uid = res[0].split()[0]
#                     typ, data_fetch = imap.fetch(original_uid, "(X-GM-THRID)")
                    
#                     raw = None
#                     for part in (data_fetch[0] if isinstance(data_fetch[0], list) else [data_fetch[0]]):
#                         if isinstance(part, bytes):
#                             text = part.decode(errors="ignore")
#                             if "X-GM-THRID" in text:
#                                 raw = text
#                                 break
                    
#                     if not raw: continue
#                     match = re.search(r"X-GM-THRID\s+(\d+)", raw)
#                     if not match: continue
                    
#                     thread_id = match.group(1)
#                     typ, thread_search = imap.search(None, "X-GM-THRID", thread_id)
                    
#                     replied = False
#                     if typ == "OK" and thread_search[0]:
#                         for uid in thread_search[0].split():
#                             typ, m_data = imap.fetch(uid, "(RFC822)")
#                             if typ == "OK":
#                                 msg = email.message_from_bytes(m_data[0][1], policy=policy.default)
#                                 sender = parseaddr(msg.get("From", ""))[1].lower()
#                                 if sender in my_addresses:
#                                     replied = True
#                                     break
                    
#                     if replied:
#                         print(f"    ✔ Reply Found for Row {physical_row_num}")
#                         # Update cell immediately for the status
#                         worksheet.update_cell(physical_row_num, status_col_idx + 1, "Yes")
#                         rows_to_green.append(physical_row_num)

#             finally:
#                 if imap:
#                     imap.logout()

#             # Apply batch coloring for this chunk
#             if rows_to_green:
#                 color_rows_green_batch(spreadsheet, worksheet, rows_to_green)

#             if chunk_index < total_chunks - 1:
#                 print("Waiting 30s...")
#                 time.sleep(30)

#     except Exception as e:
#         print(f"Critical Error: {e}")

#     print("\n=== Update Complete ===")







# --- 4. MAIN PROCESSING FUNCTION ---

def check_reply_queue() -> List[Dict[str, str]]:
    """
    Connects to IMAP, retrieves unsummarized emails, generates summaries, 
    and writes the data to Google Sheets.
    """
    
    if not all([IMAP_HOST, IMAP_USER, IMAP_PASSWORD]):
        print("Configuration missing. Cannot proceed.")
        return [{'error': 'Missing IMAP host/credentials or API key configuration details.'}]

    email_data_list = []
    imap = None
    processed_count = 0
    print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] Checking inbox for UNPROCESSED emails...")

    try:
        # 1. Connect and Log in
        imap = imaplib.IMAP4_SSL(IMAP_HOST)
        imap.login(IMAP_USER, IMAP_PASSWORD)
        imap.select('"[Gmail]/All Mail"')
        # imap.select("INBOX")

        # 2. Search for messages that DO NOT have the LLM_PROCESSED_FLAG.
        #search_query = 'X-GM-LABELS "\\\\Important" NOT KEYWORD "LLMSUMMARIZED"'
        base_query = 'X-GM-LABELS "\\\\Inbox" SINCE 20-Nov-2025 NOT KEYWORD "LLMSUMMARIZED"'

        # --- NEW: Append Sender Exclusions ---
        exclusion_query = ""
        if EMAILS_TO_EXCLUDE:
            print(f"Applying filter: Excluding {len(EMAILS_TO_EXCLUDE)} senders.")
            for email_addr in EMAILS_TO_EXCLUDE:
                # IMAP search uses the format 'NOT FROM "email@domain.com"'
                # Note: The entire NOT FROM part must be enclosed in quotes when passed to imap.search()
                exclusion_query += f' NOT FROM "{email_addr}"'

        # The entire search string must be treated as one single argument to imap.search
        search_query = base_query + exclusion_query.upper()

        tmp, messages = imap.search(None, search_query) 
        
        message_ids = messages[0].split()

        if not message_ids:
            print("Status: No new or unsummarized messages found in the inbox.")
            return []

        # Get the first N message IDs (oldest first)
        process_ids = message_ids[:MAX_EMAILS_TO_PROCESS]
        print(f"Status: Found {len(message_ids)} unsummarized emails. Processing first {len(process_ids)}.")

        # 3. Iterate through the selected emails
        for mail_id in process_ids:
        # Fetch FLAGS + RFC822 + X-GM-THRID
            tmp, data = imap.fetch(mail_id, '(FLAGS RFC822 X-GM-THRID)')
            
            if not data or isinstance(data[0], bytes):
                print(f"Error fetching email ID {mail_id.decode(errors='ignore')}: {data}")
                continue
                
            flag_string = data[0][0].decode('utf-8')
            raw_email = data[0][1] 

            msgid_match = re.search(r'X-GM-MSGID (\d+)', flag_string)
            gmail_msgid = msgid_match.group(1) if msgid_match else None
            
            is_replied = bool(re.search(r'\\answered', flag_string, re.IGNORECASE))
            msg = email.message_from_bytes(raw_email, policy=default)
            reply_status = 'Yes' if is_replied else 'No'

            # Get the body and attempt to generate the summary
            email_body = get_email_body(msg)
            
            summary_text = generate_email_summary(email_body)

            raw_date = msg.get('Date')

            
            parsed = email.utils.parsedate_to_datetime(raw_date)
            clean_date = parsed.strftime("%A, %B %d, %Y")  # GSheets-friendly format


            
            if summary_text:
                # 3.5 SUCCESS: Store the custom flag on the message to prevent reprocessing
                imap.store(mail_id, '+FLAGS', f'({LLM_PROCESSED_FLAG})')
                
                decoded_mail_id = mail_id.decode(errors='ignore')
                
                # Extract the Message-ID header (the unique identifier)
                # Fallback to IMAP sequence ID if Message-ID header is missing
                unique_message_id = msg.get('Message-ID', decoded_mail_id)
                
                # Clean the Message ID for better search query formatting
                cleaned_id = unique_message_id.strip('<> ')
                
                #  ------- NEW: Reliable Gmail link -------
                if gmail_msgid:
                    gmail_url = f"https://mail.google.com/mail/u/0/#inbox/{gmail_msgid}"
                else:
                    gmail_url = f"https://mail.google.com/mail/u/0/#search/rfc822msgid%3A{cleaned_id}"

                data_row = {
                    # Provides a clear instruction for the user in the sheet.
                    'Message_ID': cleaned_id,
                    'Email_Client_Link': gmail_url, 
                    'From': msg.get('From', 'N/A (Header Missing)'),
                    'Date': clean_date,
                    'Subject': msg.get('Subject', 'No Subject'),
                    'Replied_To_Status': reply_status,
                    'Summary': summary_text 
                }
                email_data_list.append(data_row)
                processed_count += 1

                
                # Write data immediately after processing each email (useful for small batches)
                write_email_data_to_sheet([data_row])

            else:
                # API call failed, so we don't mark the email.
                print(f"-> Failed to summarize email ID {mail_id.decode(errors='ignore')}. Skipping marking.")
                
        # 4. Final write is unnecessary if we write after each email, but kept for safety/consistency
        # if email_data_list:
        #     write_email_data_to_sheet(email_data_list)
        
        # 5. Return the processed data list 
        return email_data_list

    except imaplib.IMAP4.error as e:
        error_message = f"IMAP Error (Auth/Connection): {e}. Check HOST, USER, and PASSWORD."
        print(error_message)
        return [{'error': error_message}]
        
    except Exception as e:
        error_message = f"An unexpected error occurred: {e}. Check network or general configuration."
        print(error_message)
        return [{'error': error_message}]

    finally:
        # 6. Disconnect
        if imap:
            try:
                imap.close()
                imap.logout()
            except Exception as disconnect_e:
                print(f"Warning: Error during IMAP disconnection: {disconnect_e}")
                pass


def remove_excluded_email_rows_from_sheet(sheet_name: str):
    """
    Reads the specified worksheet, finds rows where the 'From' field matches 
    an address in EMAILS_TO_EXCLUDE, and deletes those rows in reverse order 
    using the older, compatible gspread method.
    
    Args:
        sheet_name (str): The name of the worksheet (e.g., 'DECEMBER').
    """
    print(f"\n=== Starting Cleanup: Removing Excluded Emails from '{sheet_name}' ===")
    
    if not spreadsheet:
        print("Cleanup Error: Spreadsheet object is not initialized.")
        return

    try:
        worksheet: Worksheet = spreadsheet.worksheet(sheet_name)
    except gspread.exceptions.WorksheetNotFound:
        print(f"Cleanup Error: Worksheet '{sheet_name}' not found. Skipping cleanup.")
        return
        
    try:
        # 1. Get all data (excluding header) and headers
        # Use get_all_records() for easy column access by header name
        all_records = worksheet.get_all_records()
        
        # 2. Prepare for exclusion matching
        # Normalize the exclusion list: extract just the email address and convert to lowercase
        normalized_exclusions = set()
        
        # Regex to extract the email address from strings like "Name <email@domain.com>"
        email_pattern = re.compile(r'<(.+?)>')
        
        for item in EMAILS_TO_EXCLUDE:
            # Try to match the angle-bracket format first
            match = email_pattern.search(item)
            if match:
                email_address = match.group(1).strip()
            else:
                # If no angle brackets, assume the item is just the email address
                email_address = item.strip()
            
            normalized_exclusions.add(email_address.lower())

        
        # 3. Identify rows to delete
        rows_to_delete_indices = []
        HEADER_OFFSET = 1  # Assuming row 1 is the header row
        
        for record_index, record in enumerate(all_records):
            
            # The 'From' column might contain "Name <email@domain.com>"
            from_field = record.get('From', '')
            
            # Use the same regex to extract the email from the 'From' field
            match = email_pattern.search(from_field)
            if match:
                sender_email = match.group(1).lower()
            else:
                # If no angle brackets, assume the whole string is the email
                sender_email = from_field.lower().strip()
            
            # Check if the extracted sender is in our exclusion set
            if sender_email in normalized_exclusions:
                # Calculate the 1-based sheet row number: 
                # Record Index (0-based) + Header Offset (1) + 1 (for 1-based index)
                sheet_row_number = record_index + 2 
                rows_to_delete_indices.append(sheet_row_number)

        
        if not rows_to_delete_indices:
            print("Cleanup Status: No rows found matching the exclusion list.")
            return

        print(f"Cleanup Status: Found {len(rows_to_delete_indices)} rows to delete.")
        
        # 4. Delete rows in reverse order
        # CRITICAL: Reversing the list ensures indices do not shift during deletion
        rows_to_delete_indices.sort(reverse=True)
        
        for row_num in rows_to_delete_indices:
            # --- CRITICAL CHANGE FOR OLDER GSPREAD VERSIONS ---
            # Using delete_rows(index) which deletes a single row starting at index
            worksheet.delete_rows(row_num)
            # --------------------------------------------------
            print(f"  → Deleted sheet row {row_num}")
            
        print("Cleanup Complete: All excluded emails have been removed.")

    except Exception as e:
        print(f"Cleanup Error (General): Failed to process or delete rows. Details: {e}")

# --- DEMO CALL ---
if __name__ == "__main__":
    print(f"Starting Email Processor with Ollama Model: {OLLAMA_MODEL} at {OLLAMA_HOST}...")
    
    # 1. Process new, unsummarized emails
    new_results = check_reply_queue()

    # 2. Check for replies on previously summarized emails
    print("\nStarting Reply Status Update Check...")
    update_reply_status_in_sheet()
    
    print("\n--- Final Summary ---")
    if new_results and isinstance(new_results[0], dict) and 'error' in new_results[0]:
        print(f"Workflow failed: {new_results[0]['error']}")
    elif not new_results:
        print("No new emails were processed.")
    else:
        print(f"Successfully processed {len(new_results)} new emails.")

