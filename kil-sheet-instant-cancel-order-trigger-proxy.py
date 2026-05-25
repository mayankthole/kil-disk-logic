from kiteconnect import KiteConnect
from kiteconnect.exceptions import KiteException, TokenException
import os
import time
from datetime import datetime
from urllib.parse import quote
import requests
import pytz
import gspread
from google.oauth2.service_account import Credentials
from dotenv import load_dotenv, dotenv_values
import warnings

# Keep logs clean
warnings.filterwarnings("ignore", category=DeprecationWarning)

# Indian timezone
IST = pytz.timezone("Asia/Kolkata")


def get_indian_time():
    """Current IST datetime."""
    return datetime.now(IST)


def get_indian_timestamp():
    """Current IST timestamp as YYYY-MM-DD HH:MM:SS."""
    return get_indian_time().strftime("%Y-%m-%d %H:%M:%S")


def get_indian_time_log():
    """Current IST time as HH:MM:SS for logs."""
    return get_indian_time().strftime("%H:%M:%S")


# Google Sheets scopes
scopes = ["https://www.googleapis.com/auth/spreadsheets"]

# Load environment variables from .env if present
load_dotenv()

# Single dict for config: .env file first, then fill gaps from OS env (Cloud Run console vars)
_env_values = dict(dotenv_values() or {})
for _k in (
    "SHEET_ID",
    "OXYLABS_PROXY_HOST",
    "OXYLABS_PROXY_PORT",
    "OXYLABS_PROXY_USER",
    "OXYLABS_PROXY_PASSWORD",
):
    if not (_env_values.get(_k) or "").strip():
        _v = (os.environ.get(_k) or "").strip()
        if _v:
            _env_values[_k] = _v


SHEET_ID = _env_values.get("SHEET_ID")
if not SHEET_ID:
    print("SHEET_ID is not set in .env. Please create a .env file with SHEET_ID=<your_sheet_id>.")
    raise SystemExit(1)


def get_oxylabs_proxies():
    """
    Same proxy dict as KiteConnect — all HTTPS to api.kite.trade must go through this.
    Uses module _env_values (same snapshot as SHEET_ID). Required keys, no defaults:
    OXYLABS_PROXY_HOST, OXYLABS_PROXY_PORT, OXYLABS_PROXY_USER, OXYLABS_PROXY_PASSWORD.
    """
    host = (_env_values.get("OXYLABS_PROXY_HOST") or "").strip()
    port = (_env_values.get("OXYLABS_PROXY_PORT") or "").strip()
    user = (_env_values.get("OXYLABS_PROXY_USER") or "").strip()
    password = (_env_values.get("OXYLABS_PROXY_PASSWORD") or "").strip()
    missing = [
        name
        for name, val in (
            ("OXYLABS_PROXY_HOST", host),
            ("OXYLABS_PROXY_PORT", port),
            ("OXYLABS_PROXY_USER", user),
            ("OXYLABS_PROXY_PASSWORD", password),
        )
        if not val
    ]
    if missing:
        raise RuntimeError("Add to .env (no defaults): " + ", ".join(missing))
    auth = f"{quote(user, safe='')}:{quote(password, safe='')}"
    proxy_url = f"http://{auth}@{host}:{port}"
    return {"http": proxy_url, "https": proxy_url}


try:
    _kite_proxies = get_oxylabs_proxies()
except RuntimeError as e:
    print(str(e))
    raise SystemExit(1)


def get_credentials_from_sheet():
    """
    Get API credentials and access token from Google Sheet 'Info'.
    Same logic as in kil-disk-place-limit-order-and-update-in-sheet.py.
    """
    try:
        creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
        client = gspread.authorize(creds)

        spreadsheet = client.open_by_key(SHEET_ID)
        info_sheet = spreadsheet.worksheet("Info")

        api_key = info_sheet.acell("B1").value  # api_key
        api_secret = info_sheet.acell("B2").value  # api_secret
        access_token = info_sheet.acell("B3").value  # access_token

        print("Successfully loaded credentials from Google Sheet")
        return api_key, api_secret, access_token

    except Exception as e:
        print(f"Error reading from Google Sheet: {e}")
        print("Please ensure you have:")
        print("1. service_account.json file in the same directory")
        print(f"2. Google Sheet with ID '{SHEET_ID}' with 'Info' sheet")
        print("3. API credentials in B1, B2, and access token in B3")
        return None, None, None


def check_order_status(kite, order_id):
    """
    Check the latest status for an order.
    Same logic as in the main script, to keep status text consistent.
    """
    try:
        order_history = kite.order_history(order_id)
        if order_history and len(order_history) > 0:

            def get_timestamp(status_item):
                ts = status_item.get("exchange_timestamp", "")
                if ts:
                    try:
                        return datetime.strptime(ts, "%Y-%m-%d %H:%M:%S")
                    except Exception:
                        return datetime.min
                return datetime.min

            sorted_history = sorted(order_history, key=get_timestamp, reverse=False)
            latest_status = sorted_history[-1]

            status = latest_status.get("status", "UNKNOWN")
            filled_quantity = latest_status.get("filled_quantity", 0)
            pending_quantity = latest_status.get("pending_quantity", 0)

            if status == "COMPLETE":
                return f"COMPLETE ({filled_quantity} filled)"
            elif status == "OPEN" and pending_quantity > 0:
                return f"OPEN PENDING ({pending_quantity} pending)"
            elif status == "OPEN":
                return "OPEN"
            elif status == "CANCELLED":
                return "CANCELLED"
            elif status == "REJECTED":
                return "REJECTED"
            else:
                return status

        return None
    except Exception as e:
        print(f"Error checking order status for {order_id}: {e}")
        return None


def cancel_marked_open_orders(kite, sheet_id):
    """
    Cancel orders marked for cancellation in column M ("Yes") where:
    - Column H contains "OPEN PENDING"
    - Column G has an order_id
    - Column AA is empty (not already processed)
    """
    try:
        print(f"[{get_indian_time_log()}] Processing cancellations for marked open orders...", flush=True)
        creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
        client = gspread.authorize(creds)
        spreadsheet = client.open_by_key(sheet_id)
        sheet = spreadsheet.worksheet("Actions")

        rows = sheet.get_all_values()
        if len(rows) <= 1:
            print("No data rows found for cancellations.", flush=True)
            return "No data rows"

        updates = []
        cancelled = 0
        skipped = 0
        errors = 0
        cancelled_symbols = []

        for idx in range(1, len(rows)):
            row = rows[idx]
            symbol = (row[0] or "").strip() if len(row) > 0 else ""
            order_id = (row[6] or "").strip() if len(row) > 6 else ""
            order_status = (row[7] or "").strip().upper() if len(row) > 7 else ""
            cancel_flag = (row[12] or "").strip().upper() if len(row) > 12 else ""
            # Column AA is index 26 (0-based)
            cancel_status_aa = (row[26] or "").strip() if len(row) > 26 else ""

            if cancel_flag == "YES" and "OPEN PENDING" in order_status and order_id and not cancel_status_aa:
                try:
                    kite.cancel_order(kite.VARIETY_REGULAR, order_id)
                    row_num = idx + 1
                    updates.append({"range": f"AA{row_num}", "values": [["CANCEL_REQUESTED"]]})
                    cancelled += 1
                    if symbol:
                        cancelled_symbols.append(symbol)
                except Exception as e:
                    print(f"Cancel error for order {order_id}: {e}")
                    row_num = idx + 1
                    updates.append({"range": f"AA{row_num}", "values": [["CANCEL_ERROR"]]})
                    errors += 1
                time.sleep(0.25)
            else:
                skipped += 1

        if updates:
            try:
                sheet.batch_update(updates)
                print(f"Applied {len(updates)} cancellation status updates in batch.")
            except Exception as e:
                print(f"Batch cancellation update error: {e}")

        if cancelled_symbols:
            instruments_str = ", ".join(sorted(set(cancelled_symbols)))
            result = (
                f"cancelled={cancelled}, errors={errors}, skipped={skipped}, "
                f"instruments=[{instruments_str}]"
            )
        else:
            result = f"cancelled={cancelled}, errors={errors}, skipped={skipped}, instruments=[]"
        print(f"Cancellation processing done: {result}", flush=True)
        return result
    except Exception as e:
        print(f"cancel_marked_open_orders error: {e}", flush=True)
        return f"Error: {e}"


def update_order_statuses(kite, sheet_id):
    """
    Check and update order statuses for all orders with action_status = "Order_Placed".
    Copy of the logic from the main script, so this trigger behaves the same.
    """
    try:
        print(f"[{get_indian_time_log()}] Checking order statuses...", flush=True)
        creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
        client = gspread.authorize(creds)
        spreadsheet = client.open_by_key(sheet_id)
        sheet = spreadsheet.worksheet("Actions")

        rows = sheet.get_all_values()
        if len(rows) <= 1:
            print("No data rows found for status update.", flush=True)
            return "No data rows found"

        updated_count = 0
        error_count = 0
        skipped_terminal_count = 0
        status_updates = []

        for idx in range(1, len(rows)):
            row = rows[idx]

            action_status = (row[3] or "").strip().upper() if len(row) > 3 else ""
            order_id = (row[6] or "").strip() if len(row) > 6 else ""
            current_order_status = (row[7] or "").strip().upper() if len(row) > 7 else ""

            terminal_states = ["COMPLETE", "CANCELLED", "REJECTED"]

            if (
                action_status == "ORDER_PLACED"
                and order_id
                and not any(ts in current_order_status for ts in terminal_states)
            ):
                try:
                    # Only refresh status; no auto-modification logic in this cancel trigger.
                    status = check_order_status(kite, order_id)
                    if status:
                        row_num = idx + 1
                        timestamp = get_indian_timestamp()
                        status_updates.append({"range": f"H{row_num}:I{row_num}", "values": [[status, timestamp]]})
                        updated_count += 1
                    else:
                        print(f"Could not get status for order {order_id}")
                        error_count += 1

                except Exception as e:
                    print(f"Error updating status for order {order_id}: {e}")
                    error_count += 1

                time.sleep(0.5)
            elif (
                action_status == "ORDER_PLACED"
                and order_id
                and any(ts in current_order_status for ts in terminal_states)
            ):
                skipped_terminal_count += 1

        if status_updates:
            try:
                sheet.batch_update(status_updates)
                print(f"Applied {len(status_updates)} status updates in batch.")
            except Exception as e:
                print(f"Batch status update error: {e}")

        result = (
            f"status_updated={updated_count}, errors={error_count}, "
            f"skipped_terminal={skipped_terminal_count}"
        )
        print(f"Status update cycle done: {result}", flush=True)
        return result

    except Exception as e:
        print(f"update_order_statuses error: {e}", flush=True)
        return f"Error: {e}"


def cancel_order(request):
    """
    Google Cloud Functions HTTP entry point for fast cancellation.

    Function entry point (in GCP console / gcloud):
        cancel_order

    Behaviour:
        - Loads credentials from Info sheet
        - KiteConnect via Oxylabs (OXYLABS_* in .env / Cloud Run env), same as place-order proxy script
        - Runs cancel_marked_open_orders
        - Immediately refreshes statuses with update_order_statuses
        - Returns a plain-text HTTP response (503 proxy / 401 token / 502 Kite on profile errors)
    """
    try:
        print(f"[{get_indian_time_log()}] Starting Cancel-Only HTTP trigger...", flush=True)
        load_dotenv()

        api_key, api_secret, access_token = get_credentials_from_sheet()
        if not api_key or not api_secret:
            msg = "Failed to load API credentials."
            print(msg)
            return (msg, 500, {"Content-Type": "text/plain; charset=utf-8"})

        # Same Oxylabs tunnel as kil-disk-place-limit-order-and-update-in-sheet-add-proxy.py
        kite = KiteConnect(api_key=api_key, proxies=_kite_proxies, timeout=60)

        if access_token:
            try:
                kite.set_access_token(access_token)
                kite.profile()
                print(f"[{get_indian_time_log()}] Using access token from Google Sheet.")
            except requests.exceptions.RequestException as e:
                msg = (
                    f"Zerodha API unreachable via Oxylabs proxy (check OXYLABS_* credentials, "
                    f"host/port, firewall, or proxy status). Details: {e!s}"
                )
                print(f"[{get_indian_time_log()}] {msg}", flush=True)
                return (msg, 503, {"Content-Type": "text/plain; charset=utf-8"})
            except TokenException as e:
                print(f"[{get_indian_time_log()}] Token error: {e}", flush=True)
                return (
                    f"Access token invalid or expired (refresh B3 in Sheet). Kite: {e!s}",
                    401,
                    {"Content-Type": "text/plain; charset=utf-8"},
                )
            except KiteException as e:
                print(f"[{get_indian_time_log()}] Kite API error on profile: {e}", flush=True)
                return (
                    f"Kite API error: [{e.code}] {e!s}",
                    502,
                    {"Content-Type": "text/plain; charset=utf-8"},
                )
        else:
            msg = "No access token available in Info sheet (B3)."
            print(msg)
            return (msg, 500, {"Content-Type": "text/plain; charset=utf-8"})

        cancel_result = cancel_marked_open_orders(kite, SHEET_ID)
        status_result = update_order_statuses(kite, SHEET_ID)

        # Info row 34: A = label, B = last cancel-trigger time (below fixed margin block)
        try:
            creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
            client = gspread.authorize(creds)
            spreadsheet = client.open_by_key(SHEET_ID)
            ws_info = spreadsheet.worksheet("Info")  # will raise if Info does not exist
            ws_info.update(
                "A34:B34",
                [["cancel order status", get_indian_timestamp()]],
            )
        except Exception as e:
            print(f"Info A34:B34 cancel status row write error: {e}")

        # Build a clearer, multiline summary message
        response_time = get_indian_timestamp()
        msg_lines = [
            f"\u2705 Cancel trigger completed at {response_time} (IST).",
            "",
            f"- Cancel summary: {cancel_result}",
            f"- Status summary: {status_result}",
        ]
        msg = "\n".join(msg_lines)
        print(f"[{get_indian_time_log()}] Cancel-Only HTTP trigger completed:\n{msg}", flush=True)
        # Explicitly set UTF-8 charset so the ✅ emoji renders correctly
        return (msg, 200, {"Content-Type": "text/plain; charset=utf-8"})

    except Exception as e:
        error_time = get_indian_timestamp()
        err = f"[{error_time}] Error in cancel_order HTTP trigger: {e}"
        print(err)
        return (err, 500, {"Content-Type": "text/plain; charset=utf-8"})


def main():
    """
    Lightweight trigger script:
    - Loads credentials from Info sheet
    - Initializes Kite with access token
    - Runs cancel_marked_open_orders
    - Then immediately refreshes statuses with update_order_statuses

    Usage:
        python kil-disk-cancel-order-trigger.py
    """
    print(f"[{get_indian_time_log()}] Starting Cancel-Only trigger run...", flush=True)

    api_key, api_secret, access_token = get_credentials_from_sheet()
    if not api_key or not api_secret:
        print("Failed to load API credentials. Exiting...")
        return

    kite = KiteConnect(api_key=api_key, proxies=_kite_proxies, timeout=60)

    def _session_ok() -> bool:
        if not access_token:
            return False
        try:
            kite.set_access_token(access_token)
            kite.profile()
            print(f"[{get_indian_time_log()}] Using access token from Google Sheet.")
            return True
        except requests.exceptions.RequestException as e:
            print(
                "Zerodha API unreachable via Oxylabs proxy (check OXYLABS_*). "
                f"Details: {e}"
            )
            return False
        except (TokenException, KiteException) as e:
            print(f"Kite session error (check Sheet Info → B3): {e}")
            return False

    if not _session_ok():
        print(
            "No valid Kite session. Update Sheet Info → B3 with a fresh access token, then run again.",
            flush=True,
        )
        return

    cancel_result = cancel_marked_open_orders(kite, SHEET_ID)
    status_result = update_order_statuses(kite, SHEET_ID)

    # Info row 34: A = label, B = last cancel-trigger time
    try:
        creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
        client = gspread.authorize(creds)
        spreadsheet = client.open_by_key(SHEET_ID)
        ws_info = spreadsheet.worksheet("Info")  # will raise if Info does not exist
        ws_info.update(
            "A34:B34",
            [["cancel order status", get_indian_timestamp()]],
        )
    except Exception as e:
        print(f"Info A34:B34 cancel status row write error: {e}")

    final_result = f"Cancel: {cancel_result} | Status: {status_result}"
    print(f"[{get_indian_time_log()}] Cancel-Only trigger run completed: {final_result}", flush=True)


if __name__ == "__main__":
    main()


