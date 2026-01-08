import telebot
import pandas as pd
import json
import os
import shutil
import uuid
import requests
import asyncio
import aiohttp
import threading
import time
import random
import string
from datetime import datetime
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

# Initialize bot
TOKEN = "8564619628:AAEFvSvmIpkoMOAZb195SVy_1z-qylpwjHY"
bot = telebot.TeleBot(TOKEN, parse_mode=None)

# File paths
EXCEL_FILE = 'results.xlsx'
ALL_RESULTS_FOLDER = 'all_results'
EXCEL_LOCK_FILE = 'results.xlsx.lock'
USERS_FILE = 'users.json'
ADMIN_FILE = 'admin.json'
SUBADMINS_FILE = 'subadmins.json'
PROCESSED_ACCOUNTS_FILE = 'processed_accounts.json'
FILES_FOLDER = 'uploaded_files'
WORK_FOLDER = 'work_files'
RULES_FILE = 'rules.json'
PENDING_FILE = 'pending.json'
UID_CHECK_FILE = 'uid_check_results.json'
COOLDOWN_FILE = 'cooldown.json'
USER_LIMITS_FILE = 'user_limits.json'
TAKEN_FILE = 'taken_accounts.json'
USER_CHECK_RESULTS_FILE = 'user_check_results.json'
SYSTEM_STATUS_FILE = 'system_status.json'
MAILS_FILE = 'mails.json'
AGENTS_FILE = 'agents.json'
PROCESSED_MAILS_FILE = 'processed_mails.json'

# Admin credentials
ADMIN_PASSWORD = "n"
ADMIN_USERNAME = "@nhossain123"

# User counter
USER_COUNTER_FILE = 'user_counter.json'

# Excel styling
HEADER_FILL = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
CONFIRMED_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
SUSPENDED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
C_SUSPENDED_FILL = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
ISSUE_FILL = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
TAKEN_FILL = PatternFill(start_color="00B0F0", end_color="00B0F0", fill_type="solid")
CELL_FONT = Font(name="Calibri", size=11)
BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

# Store user states
user_states = {}
admin_sessions = {}
work_sessions = {}
username_to_id = {}
account_data_store = {}
subadmin_sessions = {}
uid_check_queue = []
uid_check_results = {}
cooldown_timers = {}
user_check_in_progress = {}
agent_sessions = {}
current_mail_store = {}

# Default cooldown time
DEFAULT_COOLDOWN = 5
CHECK_INTERVAL = 0.5

# ========== INITIALIZATION ==========

def init_files():
    os.makedirs(FILES_FOLDER, exist_ok=True)
    os.makedirs(WORK_FOLDER, exist_ok=True)
    os.makedirs(ALL_RESULTS_FOLDER, exist_ok=True)
    
    if not os.path.exists(EXCEL_FILE):
        create_excel_with_styling()
    
    if not os.path.exists(USERS_FILE):
        with open(USERS_FILE, 'w') as f:
            json.dump({"users": {}, "username_mapping": {}, "banned": []}, f)
    
    if not os.path.exists(ADMIN_FILE):
        with open(ADMIN_FILE, 'w') as f:
            json.dump({"password": ADMIN_PASSWORD}, f)
    
    if not os.path.exists(SUBADMINS_FILE):
        with open(SUBADMINS_FILE, 'w') as f:
            json.dump({"subadmins": {}}, f)
    
    if not os.path.exists(PROCESSED_ACCOUNTS_FILE):
        with open(PROCESSED_ACCOUNTS_FILE, 'w') as f:
            json.dump({"processed": []}, f, indent=4)
    
    if not os.path.exists(RULES_FILE):
        with open(RULES_FILE, 'w') as f:
            json.dump({"rules": "Default Rules:\n1. Process accounts in order\n2. Don't skip accounts\n3. Click Cancel to stop anytime"}, f, indent=4)
    
    if not os.path.exists(PENDING_FILE):
        with open(PENDING_FILE, 'w') as f:
            json.dump({"pending": []}, f, indent=4)
    
    if not os.path.exists(USER_COUNTER_FILE):
        with open(USER_COUNTER_FILE, 'w') as f:
            json.dump({"counter": 0}, f, indent=4)
    
    if not os.path.exists(UID_CHECK_FILE):
        with open(UID_CHECK_FILE, 'w') as f:
            json.dump({}, f, indent=4)
    
    if not os.path.exists(COOLDOWN_FILE):
        with open(COOLDOWN_FILE, 'w') as f:
            json.dump({"cooldown_seconds": DEFAULT_COOLDOWN}, f, indent=4)
    
    if not os.path.exists(USER_LIMITS_FILE):
        with open(USER_LIMITS_FILE, 'w') as f:
            json.dump({}, f, indent=4)
    
    if not os.path.exists(TAKEN_FILE):
        with open(TAKEN_FILE, 'w') as f:
            json.dump({"taken_rows": []}, f, indent=4)
    
    if not os.path.exists(USER_CHECK_RESULTS_FILE):
        with open(USER_CHECK_RESULTS_FILE, 'w') as f:
            json.dump({}, f, indent=4)
    
    if not os.path.exists(SYSTEM_STATUS_FILE):
        with open(SYSTEM_STATUS_FILE, 'w') as f:
            json.dump({
                "work_enabled": True,
                "off_notice": "⚠️ System is temporarily offline for maintenance. Please try again later.",
                "on_notice": "✅ System is now online and working normally."
            }, f, indent=4)
    
    if not os.path.exists(MAILS_FILE):
        with open(MAILS_FILE, 'w') as f:
            json.dump({"mails": []}, f, indent=4)
    
    if not os.path.exists(PROCESSED_MAILS_FILE):
        with open(PROCESSED_MAILS_FILE, 'w') as f:
            json.dump({"processed_mails": []}, f, indent=4)
    
    if not os.path.exists(AGENTS_FILE):
        with open(AGENTS_FILE, 'w') as f:
            json.dump({
                "agents": {},
                "last_user_numbers": {}  # Changed from agent_counter to last_user_numbers
            }, f, indent=4)
    
    load_username_mapping()
    load_uid_check_results()
    start_background_uid_checker()

# ========== EXCEL FUNCTIONS ==========

def create_excel_with_styling():
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Results"
        
        headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp', 'Taken']
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER
        
        column_widths = {
            'A': 50, 'B': 20, 'C': 20, 'D': 20, 'E': 15, 
            'F': 15, 'G': 25, 'H': 15
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
        
        wb.save(EXCEL_FILE)
        print("✅ Excel file created/cleared successfully")
        return True
    except Exception as e:
        print(f"❌ Error creating Excel: {e}")
        return False

def save_excel_with_lock(wb, max_retries=5, retry_delay=0.1):
    for attempt in range(max_retries):
        try:
            if os.path.exists(EXCEL_LOCK_FILE):
                try:
                    os.remove(EXCEL_LOCK_FILE)
                except:
                    pass
            
            wb.save(EXCEL_FILE)
            return True
            
        except PermissionError as e:
            print(f"Excel save attempt {attempt + 1} failed: PermissionError - {e}")
            if attempt < max_retries - 1:
                time.sleep(retry_delay * (attempt + 1))
            else:
                try:
                    temp_file = EXCEL_FILE + '.temp'
                    wb.save(temp_file)
                    if os.path.exists(EXCEL_FILE):
                        os.remove(EXCEL_FILE)
                    os.rename(temp_file, EXCEL_FILE)
                    return True
                except Exception as e2:
                    print(f"Failed to save with temp file: {e2}")
                    return False
        except Exception as e:
            print(f"Excel save attempt {attempt + 1} failed: {e}")
            time.sleep(retry_delay)
    
    return False

def save_to_excel(full_input, username, password, processor, user_code, status):
    try:
        time.sleep(0.1)
        
        wb = None
        if os.path.exists(EXCEL_FILE) and os.path.getsize(EXCEL_FILE) > 0:
            try:
                wb = load_workbook(EXCEL_FILE)
                ws = wb.active
                
                if ws.max_row == 0 or ws.cell(row=1, column=1).value is None:
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Results"
                    
                    headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp', 'Taken']
                    for col_num, header in enumerate(headers, 1):
                        cell = ws.cell(row=1, column=col_num, value=header)
                        cell.fill = HEADER_FILL
                        cell.font = HEADER_FONT
                        cell.alignment = ALIGN_CENTER
                        cell.border = BORDER
            except Exception as e:
                print(f"Error loading workbook, creating new: {e}")
                wb = Workbook()
                ws = wb.active
                ws.title = "Results"
                
                headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp', 'Taken']
                for col_num, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col_num, value=header)
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.alignment = ALIGN_CENTER
                    cell.border = BORDER
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Results"
            
            headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp', 'Taken']
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num, value=header)
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = ALIGN_CENTER
                cell.border = BORDER
        
        next_row = ws.max_row + 1
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        data = [
            str(full_input),
            str(username),
            str(password),
            str(processor),
            str(user_code),
            str(status),
            str(timestamp),
            ""
        ]
        
        for col_num, value in enumerate(data, 1):
            cell = ws.cell(row=next_row, column=col_num, value=value)
            cell.font = CELL_FONT
            cell.border = BORDER
            cell.alignment = ALIGN_LEFT if col_num in [1, 7] else ALIGN_CENTER
            
            if col_num == 6:
                status_lower = str(status).lower()
                if status_lower == "confirmed":
                    cell.fill = CONFIRMED_FILL
                    cell.font = Font(color="006100", bold=True)
                elif status_lower == "suspended":
                    cell.fill = SUSPENDED_FILL
                    cell.font = Font(color="9C0006", bold=True)
                elif "c.suspended" in status_lower or "c_suspended" in status_lower:
                    cell.fill = C_SUSPENDED_FILL
                    cell.font = Font(color="7F6000", bold=True)
                elif "issue" in status_lower:
                    cell.fill = ISSUE_FILL
                    cell.font = Font(color="FFFFFF", bold=True)
        
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 100)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        if save_excel_with_lock(wb):
            print(f"✅ Excel saved successfully: {username} - {status}")
            return True
        else:
            print("❌ Failed to save Excel with lock, trying fallback...")
            return save_to_excel_fallback(full_input, username, password, processor, user_code, status)
            
    except Exception as e:
        print(f"❌ Error in save_to_excel: {e}")
        return save_to_excel_fallback(full_input, username, password, processor, user_code, status)

def save_to_excel_fallback(full_input, username, password, processor, user_code, status):
    try:
        new_data = {
            'Input': full_input,
            'Username': username,
            'Password': password,
            'Processor': processor,
            'User Code': user_code,
            'Status': status,
            'Timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'Taken': ""
        }
        
        existing_data = []
        if os.path.exists(EXCEL_FILE):
            try:
                df_existing = pd.read_excel(EXCEL_FILE)
                existing_data = df_existing.to_dict('records')
            except:
                pass
        
        existing_data.append(new_data)
        df = pd.DataFrame(existing_data)
        
        temp_file = EXCEL_FILE + '.temp'
        df.to_excel(temp_file, index=False, engine='openpyxl')
        
        if os.path.exists(EXCEL_FILE):
            try:
                os.remove(EXCEL_FILE)
            except:
                pass
        
        os.rename(temp_file, EXCEL_FILE)
        
        print(f"✅ Excel saved via fallback: {username} - {status}")
        return True
        
    except Exception as e:
        print(f"❌ Error in fallback Excel save: {e}")
        return False

# ========== JSON FUNCTIONS ==========

def load_json(file_path):
    try:
        with open(file_path, 'r') as f:
            return json.load(f)
    except:
        return {}

def save_json(file_path, data):
    try:
        with open(file_path, 'w') as f:
            json.dump(data, f, indent=4)
        return True
    except:
        return False

# ========== USER MANAGEMENT ==========

def load_username_mapping():
    global username_to_id
    users_data = load_json(USERS_FILE)
    username_to_id = users_data.get("username_mapping", {})
    return username_to_id

def save_username_mapping():
    users_data = load_json(USERS_FILE)
    users_data["username_mapping"] = username_to_id
    save_json(USERS_FILE, users_data)

def update_username_mapping(user_id, username):
    global username_to_id
    if username and username not in ['', 'None', None]:
        username_to_id[username.lower()] = user_id
        save_username_mapping()

def get_user_id_from_username(username):
    return username_to_id.get(username.lower())

def is_user_banned(user_id):
    users_data = load_json(USERS_FILE)
    return user_id in users_data.get("banned", [])

def is_user_approved(user_id):
    users_data = load_json(USERS_FILE)
    return user_id in users_data.get("users", {})

def has_pending_approval(user_id):
    pending_data = load_json(PENDING_FILE)
    return any(pending["user_id"] == user_id for pending in pending_data.get("pending", []))

def add_pending_approval(user_id, username, agent_code=None):
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    
    if not any(pending["user_id"] == user_id for pending in pending_list):
        pending_list.append({
            "user_id": user_id,
            "username": username,
            "agent_code": agent_code,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        })
        pending_data["pending"] = pending_list
        save_json(PENDING_FILE, pending_data)
        return True
    return False

def get_pending_approvals():
    pending_data = load_json(PENDING_FILE)
    return pending_data.get("pending", [])

def get_pending_approvals_for_agent(agent_code):
    pending_data = load_json(PENDING_FILE)
    agent_pending = []
    
    for pending in pending_data.get("pending", []):
        if pending.get("agent_code") == agent_code:
            agent_pending.append(pending)
    
    return agent_pending

def approve_user(user_id):
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    pending_list = [p for p in pending_list if p["user_id"] != user_id]
    pending_data["pending"] = pending_list
    save_json(PENDING_FILE, pending_data)
    return True

def approve_all_pending():
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    pending_data["pending"] = []
    save_json(PENDING_FILE, pending_data)
    return [p["user_id"] for p in pending_list]

def get_next_user_code():
    counter_data = load_json(USER_COUNTER_FILE)
    counter = counter_data.get("counter", 0) + 1
    counter_data["counter"] = counter
    save_json(USER_COUNTER_FILE, counter_data)
    return f"u-{counter}"

def get_user_code(user_id):
    users_data = load_json(USERS_FILE)
    if user_id in users_data.get("users", {}):
        return users_data["users"][user_id].get("user_code")
    return None

def remove_user(username):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    users_data = load_json(USERS_FILE)
    
    if user_id in users_data.get("users", {}):
        del users_data["users"][user_id]
    
    if username.lower() in users_data.get("username_mapping", {}):
        del users_data["username_mapping"][username.lower()]
    
    if user_id in users_data.get("banned", []):
        users_data["banned"].remove(user_id)
    
    save_json(USERS_FILE, users_data)
    return True, user_id

def get_user_id_from_user_code(user_code):
    users_data = load_json(USERS_FILE)
    for user_id, user_info in users_data.get("users", {}).items():
        if user_info.get("user_code") == user_code:
            return user_id
    return None

def get_user_by_code(user_code):
    user_id = get_user_id_from_user_code(user_code)
    if user_id:
        return get_user_stats(user_id)
    return None

# ========== ADMIN FUNCTIONS ==========

def get_admin_password():
    try:
        admin_data = load_json(ADMIN_FILE)
        return admin_data.get("password", ADMIN_PASSWORD)
    except:
        return ADMIN_PASSWORD

def update_admin_password(new_password):
    admin_data = {"password": new_password}
    save_json(ADMIN_FILE, admin_data)
    return True

def is_admin(user_id):
    return admin_sessions.get(str(user_id), False)

def is_subadmin(user_id):
    if subadmin_sessions.get(str(user_id)):
        return True
    
    subadmins_data = load_json(SUBADMINS_FILE)
    return str(user_id) in subadmins_data.get("subadmins", {})

def get_all_admins():
    result = {
        "main_admin": [],
        "sub_admins": []
    }
    
    for user_id, is_logged_in in admin_sessions.items():
        if is_logged_in:
            users_data = load_json(USERS_FILE)
            username = users_data.get("users", {}).get(user_id, {}).get("username", "Unknown")
            result["main_admin"].append({
                "user_id": user_id,
                "username": username
            })
    
    subadmins_data = load_json(SUBADMINS_FILE)
    for user_id, info in subadmins_data.get("subadmins", {}).items():
        result["sub_admins"].append({
            "user_id": user_id,
            "username": info.get("username", "Unknown"),
            "created_at": info.get("created_at", "Unknown"),
            "is_logged_in": user_id in subadmin_sessions
        })
    
    return result

# ========== ACCOUNT PROCESSING ==========

def is_account_processed(username):
    try:
        processed_data = load_json(PROCESSED_ACCOUNTS_FILE)
        return username in processed_data["processed"]
    except:
        return False

def mark_account_processed(username):
    try:
        processed_data = load_json(PROCESSED_ACCOUNTS_FILE)
        if username not in processed_data["processed"]:
            processed_data["processed"].append(username)
            save_json(PROCESSED_ACCOUNTS_FILE, processed_data)
        return True
    except:
        return False

def update_user_stats(user_id, username, user_code, action):
    users_data = load_json(USERS_FILE)
    
    if "users" not in users_data:
        users_data["users"] = {}
    
    if user_id not in users_data["users"]:
        users_data["users"][user_id] = {
            "username": username,
            "user_code": user_code,
            "confirmed": 0,
            "suspended": 0,
            "c_suspended": 0,
            "issue": 0,
            "total": 0
        }
    
    if action == "confirm":
        users_data["users"][user_id]["confirmed"] = users_data["users"][user_id].get("confirmed", 0) + 1
    elif action == "suspend":
        users_data["users"][user_id]["suspended"] = users_data["users"][user_id].get("suspended", 0) + 1
    elif action == "c_suspend":
        users_data["users"][user_id]["c_suspended"] = users_data["users"][user_id].get("c_suspended", 0) + 1
    elif action == "issue":
        users_data["users"][user_id]["issue"] = users_data["users"][user_id].get("issue", 0) + 1
    
    users_data["users"][user_id]["total"] = users_data["users"][user_id].get("total", 0) + 1
    
    if username:
        users_data["users"][user_id]["username"] = username
    if user_code:
        users_data["users"][user_id]["user_code"] = user_code
    
    save_json(USERS_FILE, users_data)
    return users_data["users"][user_id]

def get_user_stats(user_id):
    users_data = load_json(USERS_FILE)
    if "users" in users_data and user_id in users_data["users"]:
        return users_data["users"][user_id]
    return None

def reset_user_stats(username, keep_type=None, full_reset=False):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    try:
        users_data = load_json(USERS_FILE)
        
        if "users" not in users_data or user_id not in users_data["users"]:
            return False, "User not found in database"
        
        if full_reset:
            users_data["users"][user_id]["confirmed"] = 0
            users_data["users"][user_id]["suspended"] = 0
            users_data["users"][user_id]["c_suspended"] = 0
            users_data["users"][user_id]["issue"] = 0
            users_data["users"][user_id]["total"] = 0
            
            remove_user_from_excel(username)
            
            save_json(USERS_FILE, users_data)
            return True, f"Reset ALL stats and data for @{username}"
        
        if keep_type is None:
            users_data["users"][user_id]["confirmed"] = 0
            users_data["users"][user_id]["suspended"] = 0
            users_data["users"][user_id]["c_suspended"] = 0
            users_data["users"][user_id]["issue"] = 0
            users_data["users"][user_id]["total"] = 0
            
            remove_user_from_excel(username)
            
            save_json(USERS_FILE, users_data)
            return True, f"Reset all stats for @{username}"
        
        else:
            keep_type = keep_type.lower()
            
            if keep_type == "live" or keep_type == "confirmed":
                value_to_keep = users_data["users"][user_id]["confirmed"]
            elif keep_type == "suspended":
                value_to_keep = users_data["users"][user_id]["suspended"]
            elif keep_type == "c_suspended":
                value_to_keep = users_data["users"][user_id]["c_suspended"]
            elif keep_type == "issue":
                value_to_keep = users_data["users"][user_id]["issue"]
            else:
                return False, f"Invalid keep type. Use: live, suspended, c_suspended, or issue"
            
            users_data["users"][user_id]["confirmed"] = 0
            users_data["users"][user_id]["suspended"] = 0
            users_data["users"][user_id]["c_suspended"] = 0
            users_data["users"][user_id]["issue"] = 0
            
            if keep_type == "live" or keep_type == "confirmed":
                users_data["users"][user_id]["confirmed"] = value_to_keep
            elif keep_type == "suspended":
                users_data["users"][user_id]["suspended"] = value_to_keep
            elif keep_type == "c_suspended":
                users_data["users"][user_id]["c_suspended"] = value_to_keep
            elif keep_type == "issue":
                users_data["users"][user_id]["issue"] = value_to_keep
            
            users_data["users"][user_id]["total"] = (
                users_data["users"][user_id]["confirmed"] +
                users_data["users"][user_id]["suspended"] +
                users_data["users"][user_id]["c_suspended"] +
                users_data["users"][user_id]["issue"]
            )
            
            if keep_type == "confirmed":
                keep_only_user_status_in_excel(username, "confirmed")
            elif keep_type == "suspended":
                keep_only_user_status_in_excel(username, "suspended")
            elif keep_type == "c_suspended":
                keep_only_user_status_in_excel(username, "c.suspended")
            elif keep_type == "issue":
                keep_only_user_status_in_excel(username, "issue")
            
            save_json(USERS_FILE, users_data)
            return True, f"Reset stats for @{username}, kept only {keep_type} ({value_to_keep})"
    
    except Exception as e:
        print(f"Error resetting user stats: {e}")
        return False, str(e)

def reset_all_stats(full_reset=False):
    users_data = load_json(USERS_FILE)
    if "users" in users_data:
        for user_id in users_data["users"]:
            users_data["users"][user_id]["confirmed"] = 0
            users_data["users"][user_id]["suspended"] = 0
            users_data["users"][user_id]["c_suspended"] = 0
            users_data["users"][user_id]["issue"] = 0
            users_data["users"][user_id]["total"] = 0
        
        save_json(USERS_FILE, users_data)
    
    try:
        create_excel_with_styling()
        print("✅ Excel file cleared during stats reset")
        return True
    except Exception as e:
        print(f"❌ Error clearing Excel during stats reset: {e}")
        return False

def remove_user_from_excel(username):
    try:
        if not os.path.exists(EXCEL_FILE):
            return False, "Excel file not found"
        
        user_id = get_user_id_from_username(username.lower())
        if not user_id:
            return False, "User not found"
        
        user_code = get_user_code(user_id)
        if not user_code:
            return False, "User code not found"
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        rows_to_delete = []
        for row in range(2, ws.max_row + 1):
            processor_code = ws.cell(row=row, column=5).value
            if processor_code == user_code:
                rows_to_delete.append(row)
        
        for row in sorted(rows_to_delete, reverse=True):
            ws.delete_rows(row)
        
        wb.save(EXCEL_FILE)
        
        return True, f"Removed {len(rows_to_delete)} rows for user @{username}"
        
    except Exception as e:
        print(f"Error removing user from Excel: {e}")
        return False, str(e)

def keep_only_user_status_in_excel(username, status_to_keep):
    try:
        if not os.path.exists(EXCEL_FILE):
            return False, "Excel file not found"
        
        user_id = get_user_id_from_username(username.lower())
        if not user_id:
            return False, "User not found"
        
        user_code = get_user_code(user_id)
        if not user_code:
            return False, "User code not found"
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        rows_to_delete = []
        for row in range(2, ws.max_row + 1):
            processor_code = ws.cell(row=row, column=5).value
            status = ws.cell(row=row, column=6).value
            
            if processor_code == user_code:
                if not status or status_to_keep.lower() not in str(status).lower():
                    rows_to_delete.append(row)
        
        for row in sorted(rows_to_delete, reverse=True):
            ws.delete_rows(row)
        
        wb.save(EXCEL_FILE)
        
        return True, f"Kept only '{status_to_keep}' entries for user @{username}, removed {len(rows_to_delete)} other rows"
        
    except Exception as e:
        print(f"Error keeping user status in Excel: {e}")
        return False, str(e)

# ========== UID CHECKING ==========

async def check_uid_live_async(uid):
    try:
        uid_first_part = uid.split("|")[0].strip()
        url = f"https://graph.facebook.com/{uid_first_part}/picture?redirect=false"
        
        async with aiohttp.ClientSession() as session:
            async with session.get(url, timeout=10) as response:
                if response.status == 200:
                    data = await response.json()
                    return data.get("data", {}).get("height") is not None
                else:
                    return False
    except:
        return False

def check_uid_live_sync(uid):
    try:
        uid_first_part = uid.split("|")[0].strip()
        url = f"https://graph.facebook.com/{uid_first_part}/picture?redirect=false"
        
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            return data.get("data", {}).get("height") is not None
        else:
            return False
    except:
        return False

def load_uid_check_results():
    global uid_check_results
    try:
        uid_check_results = load_json(UID_CHECK_FILE)
    except:
        uid_check_results = {}

def save_uid_check_results():
    save_json(UID_CHECK_FILE, uid_check_results)

def background_uid_checker():
    while True:
        try:
            if uid_check_queue:
                uid, account_id, callback_data = uid_check_queue.pop(0)
                
                is_live = check_uid_live_sync(uid)
                
                uid_check_results[account_id] = {
                    'is_live': is_live,
                    'checked_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    'uid': uid
                }
                
                save_uid_check_results()
            
            time.sleep(0.5)
            
        except Exception as e:
            print(f"Error in background UID checker: {e}")
            time.sleep(1)

def start_background_uid_checker():
    thread = threading.Thread(target=background_uid_checker, daemon=True)
    thread.start()

def add_uid_to_check_queue(uid, account_id, callback_data=None):
    uid_check_queue.append((uid, account_id, callback_data))

def get_uid_check_result(account_id):
    return uid_check_results.get(account_id)

def check_uid_with_interval(uid):
    time.sleep(CHECK_INTERVAL)
    return check_uid_live_sync(uid)

# ========== RULES ==========

def get_rules():
    try:
        rules_data = load_json(RULES_FILE)
        return rules_data.get("rules", "No rules set yet.")
    except:
        return "No rules set yet."

def set_rules(new_rules):
    rules_data = {"rules": new_rules}
    save_json(RULES_FILE, rules_data)
    return True

# ========== COOLDOWN ==========

def get_cooldown_time():
    try:
        cooldown_data = load_json(COOLDOWN_FILE)
        return cooldown_data.get("cooldown_seconds", DEFAULT_COOLDOWN)
    except:
        return DEFAULT_COOLDOWN

def set_cooldown_time(seconds):
    try:
        if seconds < 0:
            seconds = 0
        cooldown_data = {"cooldown_seconds": seconds}
        save_json(COOLDOWN_FILE, cooldown_data)
        return True
    except:
        return False

def is_user_in_cooldown(user_id):
    if user_id in cooldown_timers:
        remaining = cooldown_timers[user_id] - time.time()
        if remaining > 0:
            return True, remaining
    return False, 0

def start_cooldown(user_id):
    cooldown_time = get_cooldown_time()
    if cooldown_time > 0:
        cooldown_timers[user_id] = time.time() + cooldown_time
        return True
    return False

# ========== USER LIMITS ==========

def get_user_limit(user_id):
    try:
        limits_data = load_json(USER_LIMITS_FILE)
        return limits_data.get(str(user_id), 0)
    except:
        return 0

def set_user_limit(username, limit):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    try:
        limits_data = load_json(USER_LIMITS_FILE)
        limits_data[str(user_id)] = int(limit)
        save_json(USER_LIMITS_FILE, limits_data)
        return True, user_id
    except:
        return False, "Error setting limit"

def check_user_limit(user_id):
    limit = get_user_limit(user_id)
    if limit == 0:
        return False, 0
    
    user_stats = get_user_stats(user_id)
    if not user_stats:
        return False, 0
    
    processed_count = user_stats.get("total", 0)
    remaining = max(0, limit - processed_count)
    
    if processed_count >= limit:
        return True, remaining
    return False, remaining

# ========== TAKEN SYSTEM ==========

def mark_taken_in_excel():
    try:
        if not os.path.exists(EXCEL_FILE):
            return False, "Excel file not found"
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        taken_rows = []
        for row in range(2, ws.max_row + 1):
            status = ws.cell(row=row, column=6).value
            taken_status = ws.cell(row=row, column=8).value
            
            if status and "confirmed" in str(status).lower() and not taken_status:
                ws.cell(row=row, column=8, value="Taken")
                taken_cell = ws.cell(row=row, column=8)
                taken_cell.fill = TAKEN_FILL
                taken_cell.font = Font(color="FFFFFF", bold=True)
                taken_cell.alignment = ALIGN_CENTER
                
                username = ws.cell(row=row, column=2).value
                processor = ws.cell(row=row, column=4).value
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                taken_rows.append({
                    'row': row,
                    'username': username,
                    'processor': processor,
                    'marked_at': timestamp
                })
        
        taken_data = load_json(TAKEN_FILE)
        existing_rows = taken_data.get("taken_rows", [])
        existing_rows.extend(taken_rows)
        taken_data["taken_rows"] = existing_rows
        save_json(TAKEN_FILE, taken_data)
        
        wb.save(EXCEL_FILE)
        
        return True, len(taken_rows)
        
    except Exception as e:
        print(f"Error marking taken accounts: {e}")
        return False, str(e)

def get_taken_info():
    try:
        if not os.path.exists(EXCEL_FILE):
            return {"total_confirmed": 0, "taken": 0, "fresh": 0}
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        total_confirmed = 0
        total_taken = 0
        total_fresh = 0
        
        for row in range(2, ws.max_row + 1):
            status = ws.cell(row=row, column=6).value
            taken_status = ws.cell(row=row, column=8).value
            
            if status and "confirmed" in str(status).lower():
                total_confirmed += 1
                if taken_status:
                    total_taken += 1
                else:
                    total_fresh += 1
        
        return {
            "total_confirmed": total_confirmed,
            "taken": total_taken,
            "fresh": total_fresh
        }
        
    except:
        return {"total_confirmed": 0, "taken": 0, "fresh": 0}

# ========== CHECK SYSTEM ==========

def check_user_accounts(username):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    try:
        if not os.path.exists(EXCEL_FILE):
            return False, "Excel file not found"
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        user_code = get_user_code(user_id)
        if not user_code:
            return False, "User code not found"
        
        user_accounts = []
        for row in range(2, ws.max_row + 1):
            processor_code = ws.cell(row=row, column=5).value
            status = ws.cell(row=row, column=6).value
            username_col = ws.cell(row=row, column=2).value
            
            if processor_code == user_code and status and "confirmed" in str(status).lower():
                user_accounts.append({
                    'row': row,
                    'username': username_col,
                    'status': status
                })
        
        if not user_accounts:
            return False, "No confirmed accounts found for this user"
        
        return True, user_accounts
        
    except Exception as e:
        print(f"Error getting user accounts: {e}")
        return False, str(e)

def check_user_accounts_background(username, chat_id, message_id, update_stats=False):
    try:
        success, result = check_user_accounts(username)
        
        if not success:
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text=f"❌ Error: {result}"
            )
            return
        
        user_accounts = result
        total_accounts = len(user_accounts)
        
        user_id = get_user_id_from_username(username.lower())
        user_stats = get_user_stats(user_id)
        original_confirmed = user_stats.get("confirmed", 0) if user_stats else 0
        
        message = bot.edit_message_text(
            chat_id=chat_id,
            message_id=message_id,
            text=f"🔍 Checking @{username}'s accounts...\n\n"
                 f"📊 Total accounts to check: {total_accounts}\n"
                 f"✅ Originally confirmed: {original_confirmed}\n"
                 f"⏰ Interval: {CHECK_INTERVAL} seconds per account\n"
                 f"⏳ Estimated time: {total_accounts * CHECK_INTERVAL:.1f} seconds\n\n"
                 f"📈 Progress: 0/{total_accounts} (0%)\n"
                 f"✅ Live: 0 | ❌ Dead: 0"
        )
        
        live_count = 0
        dead_count = 0
        checked_accounts = []
        
        for i, account in enumerate(user_accounts, 1):
            uid = account['username']
            
            is_live = check_uid_with_interval(uid)
            
            checked_accounts.append({
                'uid': uid,
                'is_live': is_live,
                'original_status': account['status']
            })
            
            if is_live:
                live_count += 1
            else:
                dead_count += 1
            
            progress_percent = (i / total_accounts) * 100
            
            try:
                bot.edit_message_text(
                    chat_id=chat_id,
                    message_id=message_id,
                    text=f"🔍 Checking @{username}'s accounts...\n\n"
                         f"📊 Total accounts to check: {total_accounts}\n"
                         f"✅ Originally confirmed: {original_confirmed}\n"
                         f"⏰ Interval: {CHECK_INTERVAL} seconds per account\n\n"
                         f"📈 Progress: {i}/{total_accounts} ({progress_percent:.1f}%)\n"
                         f"✅ Live: {live_count} | ❌ Dead: {dead_count}\n\n"
                         f"🔍 Last checked: {uid[:15]}... - {'✅ LIVE' if is_live else '❌ DEAD'}"
                )
            except:
                pass
        
        check_data = load_json(USER_CHECK_RESULTS_FILE)
        check_data[username] = {
            'checked_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'total_checked': total_accounts,
            'live_count': live_count,
            'dead_count': dead_count,
            'original_confirmed': original_confirmed,
            'accounts': checked_accounts
        }
        save_json(USER_CHECK_RESULTS_FILE, check_data)
        
        result_text = f"""
✅ Check Complete!

👤 User: @{username}
📅 Checked at: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

📊 Results:
✅ Originally confirmed: {original_confirmed}
✅ Live accounts: {live_count}
❌ Dead accounts: {dead_count}

📈 Accuracy: {(live_count / total_accounts * 100) if total_accounts > 0 else 0:.1f}%

💡 Note:
Live accounts are still working
Dead accounts are suspended/banned
        """
        
        if update_stats:
            if live_count != original_confirmed:
                keyboard = InlineKeyboardMarkup()
                keyboard.row(
                    InlineKeyboardButton(f"✅ Update to {live_count} confirmed", callback_data=f"update_stats_{username}_{live_count}"),
                    InlineKeyboardButton("❌ Keep original stats", callback_data=f"keep_stats_{username}")
                )
                
                result_text += f"\n\n⚠️ Difference found!\nOriginal: {original_confirmed} confirmed\nLive: {live_count} accounts\n\nDo you want to update user's confirmed count?"
                
                bot.edit_message_text(
                    chat_id=chat_id,
                    message_id=message_id,
                    text=result_text,
                    reply_markup=keyboard
                )
            else:
                result_text += f"\n\n✅ No difference found. Stats are accurate."
                bot.edit_message_text(
                    chat_id=chat_id,
                    message_id=message_id,
                    text=result_text
                )
        else:
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text=result_text
            )
        
    except Exception as e:
        print(f"Error in background check: {e}")
        bot.edit_message_text(
            chat_id=chat_id,
            message_id=message_id,
            text=f"❌ Error during check: {str(e)}"
        )

def update_user_stats_after_check(username, new_confirmed):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    try:
        users_data = load_json(USERS_FILE)
        
        if "users" not in users_data or user_id not in users_data["users"]:
            return False, "User stats not found"
        
        current_stats = users_data["users"][user_id]
        original_confirmed = current_stats.get("confirmed", 0)
        original_total = current_stats.get("total", 0)
        
        difference = new_confirmed - original_confirmed
        
        users_data["users"][user_id]["confirmed"] = new_confirmed
        users_data["users"][user_id]["total"] = original_total + difference
        
        if difference < 0:
            users_data["users"][user_id]["suspended"] = current_stats.get("suspended", 0) + abs(difference)
        
        save_json(USERS_FILE, users_data)
        
        try:
            bot.send_message(
                user_id,
                f"📢 Account Check Update\n\n"
                f"Your accounts have been checked by admin.\n"
                f"✅ Original confirmed: {original_confirmed}\n"
                f"✅ New confirmed: {new_confirmed}\n"
                f"📊 Difference: {difference}\n\n"
                f"Your statistics have been updated accordingly."
            )
        except:
            pass
        
        return True, {
            "username": username,
            "original_confirmed": original_confirmed,
            "new_confirmed": new_confirmed,
            "difference": difference
        }
        
    except Exception as e:
        print(f"Error updating user stats: {e}")
        return False, str(e)

def check_all_users_background(chat_id, message_id, update_stats=False):
    try:
        users_data = load_json(USERS_FILE)
        all_users = users_data.get("users", {})
        
        if not all_users:
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text="❌ No users found to check."
            )
            return
        
        total_users = len(all_users)
        message = bot.edit_message_text(
            chat_id=chat_id,
            message_id=message_id,
            text=f"🔍 Checking ALL users' accounts...\n\n"
                 f"👥 Total users: {total_users}\n"
                 f"⏰ Interval: {CHECK_INTERVAL} seconds per account\n"
                 f"⏳ This may take a while...\n\n"
                 f"📈 Progress: 0/{total_users} (0%)\n"
                 f"✅ Live: 0 | ❌ Dead: 0"
        )
        
        all_results = []
        user_index = 0
        
        for user_id, user_info in all_users.items():
            user_index += 1
            username = user_info.get("username", "Unknown")
            user_code = user_info.get("user_code", "Unknown")
            original_confirmed = user_info.get("confirmed", 0)
            
            if original_confirmed == 0:
                continue
            
            success, accounts = check_user_accounts(username)
            if not success:
                continue
            
            user_accounts = accounts if success else []
            live_count = 0
            dead_count = 0
            
            for account in user_accounts:
                uid = account['username']
                is_live = check_uid_with_interval(uid)
                if is_live:
                    live_count += 1
                else:
                    dead_count += 1
            
            all_results.append({
                'username': username,
                'user_code': user_code,
                'original_confirmed': original_confirmed,
                'live_count': live_count,
                'dead_count': dead_count,
                'total_checked': len(user_accounts)
            })
            
            progress_percent = (user_index / total_users) * 100
            total_live = sum(r['live_count'] for r in all_results)
            total_dead = sum(r['dead_count'] for r in all_results)
            
            try:
                bot.edit_message_text(
                    chat_id=chat_id,
                    message_id=message_id,
                    text=f"🔍 Checking ALL users' accounts...\n\n"
                         f"👥 Total users: {total_users}\n"
                         f"⏰ Interval: {CHECK_INTERVAL} seconds per account\n\n"
                         f"📈 Progress: {user_index}/{total_users} ({progress_percent:.1f}%)\n"
                         f"✅ Total Live: {total_live} | ❌ Total Dead: {total_dead}\n\n"
                         f"🔍 Last checked: @{username} ({user_code})"
                )
            except:
                pass
        
        total_differences = []
        for result in all_results:
            if result['live_count'] != result['original_confirmed']:
                total_differences.append(result)
        
        result_text = f"""
✅ All Users Check Complete!

📅 Checked at: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

📊 Summary:
👥 Total Users Checked: {len(all_results)}
✅ Total Live Accounts: {sum(r['live_count'] for r in all_results)}
❌ Total Dead Accounts: {sum(r['dead_count'] for r in all_results)}
⚠️ Users with Differences: {len(total_differences)}
        """
        
        if total_differences and update_stats:
            result_text += "\n\n📋 Users with differences:\n"
            for i, diff in enumerate(total_differences[:10]):
                result_text += f"{i+1}. @{diff['username']} ({diff['user_code']})\n"
                result_text += f"   Original: {diff['original_confirmed']} | Live: {diff['live_count']}\n"
            
            if len(total_differences) > 10:
                result_text += f"\n... and {len(total_differences) - 10} more users"
            
            keyboard = InlineKeyboardMarkup()
            keyboard.row(
                InlineKeyboardButton("✅ Update All Statistics", callback_data="update_all_stats"),
                InlineKeyboardButton("📋 View Details", callback_data="view_all_details")
            )
            
            check_data = load_json(USER_CHECK_RESULTS_FILE)
            check_data["all_users_check"] = {
                'checked_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'results': all_results,
                'differences': total_differences
            }
            save_json(USER_CHECK_RESULTS_FILE, check_data)
            
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text=result_text,
                reply_markup=keyboard
            )
        else:
            result_text += "\n\n✅ All statistics are accurate!"
            bot.edit_message_text(
                chat_id=chat_id,
                message_id=message_id,
                text=result_text
            )
        
    except Exception as e:
        print(f"Error in check all users: {e}")
        bot.edit_message_text(
            chat_id=chat_id,
            message_id=message_id,
            text=f"❌ Error during check: {str(e)}"
        )

# ========== SYSTEM STATUS ==========

def get_system_status():
    try:
        return load_json(SYSTEM_STATUS_FILE)
    except:
        return {"work_enabled": True, "off_notice": "", "on_notice": ""}

def save_system_status(status_data):
    return save_json(SYSTEM_STATUS_FILE, status_data)

def is_work_enabled():
    status = get_system_status()
    return status.get("work_enabled", True)

def enable_work():
    status = get_system_status()
    status["work_enabled"] = True
    save_system_status(status)
    return True

def disable_work():
    status = get_system_status()
    status["work_enabled"] = False
    save_system_status(status)
    return True

def set_off_notice(notice):
    status = get_system_status()
    status["off_notice"] = notice
    save_system_status(status)
    return True

def set_on_notice(notice):
    status = get_system_status()
    status["on_notice"] = notice
    save_system_status(status)
    return True

def get_off_notice():
    status = get_system_status()
    return status.get("off_notice", "⚠️ System is temporarily offline for maintenance. Please try again later.")

def get_on_notice():
    status = get_system_status()
    return status.get("on_notice", "✅ System is now online and working normally.")

# ========== MAIL SYSTEM ==========

def load_mails():
    try:
        with open(MAILS_FILE, 'r') as f:
            data = json.load(f)
            if 'mails' not in data:
                data['mails'] = []
            return data
    except:
        return {"mails": []}

def save_mails(mails_data):
    try:
        with open(MAILS_FILE, 'w') as f:
            json.dump(mails_data, f, indent=4)
        return True
    except:
        return False

def load_processed_mails():
    try:
        with open(PROCESSED_MAILS_FILE, 'r') as f:
            return json.load(f)
    except:
        return {"processed_mails": []}

def save_processed_mails(processed_mails_data):
    try:
        with open(PROCESSED_MAILS_FILE, 'w') as f:
            json.dump(processed_mails_data, f, indent=4)
        return True
    except:
        return False

def get_available_mail():
    mails_data = load_mails()
    processed_mails_data = load_processed_mails()
    
    available_mails = []
    for mail in mails_data.get("mails", []):
        if mail not in processed_mails_data.get("processed_mails", []):
            available_mails.append(mail)
    
    if available_mails:
        selected_mail = random.choice(available_mails)
        mark_mail_as_used(selected_mail)
        return selected_mail
    return None

def mark_mail_as_used(mail):
    processed_mails_data = load_processed_mails()
    if mail not in processed_mails_data.get("processed_mails", []):
        processed_mails_data["processed_mails"].append(mail)
        save_processed_mails(processed_mails_data)

def unmark_mail_as_used(mail):
    processed_mails_data = load_processed_mails()
    if mail in processed_mails_data.get("processed_mails", []):
        processed_mails_data["processed_mails"].remove(mail)
        save_processed_mails(processed_mails_data)

def add_mails_from_text(text):
    try:
        lines = [line.strip() for line in text.split('\n') if line.strip()]
        
        mails_data = load_mails()
        existing_mails = set(mails_data.get("mails", []))
        
        new_mails = []
        for line in lines:
            if '@' in line:
                email = line.strip()
                if email not in existing_mails:
                    mails_data["mails"].append(email)
                    new_mails.append(email)
        
        save_mails(mails_data)
        return True, len(new_mails), new_mails[:10]
    except Exception as e:
        print(f"Error adding mails: {e}")
        return False, str(e), []

def get_mail_stats():
    mails_data = load_mails()
    total_mails = len(mails_data.get("mails", []))
    
    processed_mails_data = load_processed_mails()
    used_mails = len(processed_mails_data.get("processed_mails", []))
    available_mails = total_mails - used_mails
    
    return {
        "total": total_mails,
        "available": available_mails
    }

# ========== AGENT SYSTEM ==========

def load_agents():
    try:
        with open(AGENTS_FILE, 'r') as f:
            return json.load(f)
    except:
        return {"agents": {}, "last_user_numbers": {}}

def save_agents(agents_data):
    try:
        with open(AGENTS_FILE, 'w') as f:
            json.dump(agents_data, f, indent=4)
        return True
    except:
        return False

def is_agent(user_id):
    return user_id in agent_sessions

def is_agent_code_valid(agent_code):
    agents_data = load_agents()
    return agent_code in agents_data.get("agents", {})

def get_agent_by_code(agent_code):
    agents_data = load_agents()
    return agents_data.get("agents", {}).get(agent_code)

def get_agent_by_user_id(user_id):
    agents_data = load_agents()
    for agent_code, agent_info in agents_data.get("agents", {}).items():
        if agent_info.get("user_id") == user_id:
            return agent_code, agent_info
    return None, None

def add_agent(agent_code, pin, user_id=None, username=None):
    agents_data = load_agents()
    
    if agent_code in agents_data.get("agents", {}):
        return False, "Agent code already exists"
    
    if len(str(pin)) < 2 or len(str(pin)) > 4:
        return False, "Pin must be 2-4 digits"
    
    agents_data["agents"][agent_code] = {
        "pin": str(pin),
        "user_id": user_id,
        "username": username,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "users": [],
        "total_processed": 0,
        "confirmed": 0,
        "suspended": 0,
        "c_suspended": 0,
        "issue": 0
    }
    
    if "last_user_numbers" not in agents_data:
        agents_data["last_user_numbers"] = {}
    
    if agent_code not in agents_data["last_user_numbers"]:
        agents_data["last_user_numbers"][agent_code] = 0
    
    save_agents(agents_data)
    return True, agent_code

def remove_agent(agent_code):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return False, "Agent not found"
    
    agent_info = agents_data["agents"][agent_code]
    user_id = agent_info.get("user_id")
    
    del agents_data["agents"][agent_code]
    
    if agent_code in agents_data.get("last_user_numbers", {}):
        del agents_data["last_user_numbers"][agent_code]
    
    save_agents(agents_data)
    
    if user_id in agent_sessions:
        del agent_sessions[user_id]
    
    return True, user_id

# FIXED: This function now properly generates sequential user codes
def get_next_user_code_for_agent(agent_code):
    agents_data = load_agents()
    
    if "last_user_numbers" not in agents_data:
        agents_data["last_user_numbers"] = {}
    
    if agent_code not in agents_data["last_user_numbers"]:
        agents_data["last_user_numbers"][agent_code] = 0
    
    # Increment the user number
    agents_data["last_user_numbers"][agent_code] += 1
    user_number = agents_data["last_user_numbers"][agent_code]
    
    # Format with leading zeros (e.g., 01, 02, ...)
    formatted_number = f"{user_number:02d}"
    
    save_agents(agents_data)
    
    return f"{agent_code}-{formatted_number}"

# FIXED: Added function to get existing users under an agent to avoid duplicates
def get_existing_user_numbers_for_agent(agent_code):
    """Get all existing user numbers for an agent"""
    users_data = load_json(USERS_FILE)
    existing_numbers = []
    
    for user_id, user_info in users_data.get("users", {}).items():
        user_code = user_info.get("user_code", "")
        if user_code.startswith(f"{agent_code}-"):
            try:
                # Extract number part (e.g., "nn-01" -> "01" -> 1)
                num_part = user_code.split("-")[-1]
                existing_numbers.append(int(num_part))
            except:
                pass
    
    return sorted(existing_numbers)

def add_user_to_agent(agent_code, user_id, username):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return False, "Agent not found"
    
    users_data = load_json(USERS_FILE)
    if user_id in users_data.get("users", {}):
        existing_user_code = users_data["users"][user_id].get("user_code", "")
        if existing_user_code and '-' in existing_user_code:
            existing_agent = existing_user_code.split('-')[0]
            if existing_agent != agent_code:
                return False, f"User already belongs to agent {existing_agent}"
    
    # Get existing user numbers to find the next available number
    existing_numbers = get_existing_user_numbers_for_agent(agent_code)
    
    if existing_numbers:
        # Find the next available number
        next_number = 1
        while next_number in existing_numbers:
            next_number += 1
        user_number = next_number
    else:
        user_number = 1
    
    # Format the user number with leading zeros
    formatted_number = f"{user_number:02d}"
    user_code = f"{agent_code}-{formatted_number}"
    
    # Update the last_user_numbers in agents data
    if "last_user_numbers" not in agents_data:
        agents_data["last_user_numbers"] = {}
    
    if agent_code not in agents_data["last_user_numbers"]:
        agents_data["last_user_numbers"][agent_code] = 0
    
    # Update the counter if needed
    if user_number > agents_data["last_user_numbers"][agent_code]:
        agents_data["last_user_numbers"][agent_code] = user_number
    
    # Add user to agent's users list
    if user_id not in agents_data["agents"][agent_code]["users"]:
        agents_data["agents"][agent_code]["users"].append(user_id)
    
    save_agents(agents_data)
    
    if "users" not in users_data:
        users_data["users"] = {}
    
    if user_id not in users_data["users"]:
        users_data["users"][user_id] = {
            "username": username,
            "user_code": user_code,
            "confirmed": 0,
            "suspended": 0,
            "c_suspended": 0,
            "issue": 0,
            "total": 0
        }
    else:
        users_data["users"][user_id]["user_code"] = user_code
    
    save_json(USERS_FILE, users_data)
    
    return True, user_code

def get_agent_users(agent_code):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return []
    
    return agents_data["agents"][agent_code].get("users", [])

def update_agent_stats(agent_code, action):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return False
    
    agent_info = agents_data["agents"][agent_code]
    
    if action == "confirm":
        agent_info["confirmed"] = agent_info.get("confirmed", 0) + 1
    elif action == "suspend":
        agent_info["suspended"] = agent_info.get("suspended", 0) + 1
    elif action == "c_suspend":
        agent_info["c_suspended"] = agent_info.get("c_suspended", 0) + 1
    elif action == "issue":
        agent_info["issue"] = agent_info.get("issue", 0) + 1
    
    agent_info["total_processed"] = agent_info.get("total_processed", 0) + 1
    
    agents_data["agents"][agent_code] = agent_info
    save_agents(agents_data)
    return True

def get_agent_stats(agent_code):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return None
    
    # Get user count
    users_data = load_json(USERS_FILE)
    user_count = 0
    user_codes = []
    
    for user_id, user_info in users_data.get("users", {}).items():
        user_code = user_info.get("user_code", "")
        if user_code.startswith(f"{agent_code}-"):
            user_count += 1
            user_codes.append(user_code)
    
    return {
        "agent_code": agent_code,
        "username": agents_data["agents"][agent_code].get("username"),
        "total_users": user_count,
        "total_processed": agents_data["agents"][agent_code].get("total_processed", 0),
        "confirmed": agents_data["agents"][agent_code].get("confirmed", 0),
        "suspended": agents_data["agents"][agent_code].get("suspended", 0),
        "c_suspended": agents_data["agents"][agent_code].get("c_suspended", 0),
        "issue": agents_data["agents"][agent_code].get("issue", 0),
        "created_at": agents_data["agents"][agent_code].get("created_at"),
        "user_codes": sorted(user_codes)
    }

def get_all_agents_stats():
    agents_data = load_agents()
    agents_list = []
    
    for agent_code, agent_info in agents_data.get("agents", {}).items():
        stats = get_agent_stats(agent_code)
        if stats:
            agents_list.append(stats)
    
    return agents_list

def change_agent_pin(agent_code, new_pin):
    agents_data = load_agents()
    
    if agent_code not in agents_data.get("agents", {}):
        return False, "Agent not found"
    
    if len(str(new_pin)) < 2 or len(str(new_pin)) > 4:
        return False, "Pin must be 2-4 digits"
    
    agents_data["agents"][agent_code]["pin"] = str(new_pin)
    save_agents(agents_data)
    return True, "Pin changed successfully"

def get_agent_code_from_user_code(user_code):
    if '-' in user_code:
        return user_code.split('-')[0]
    return None

# ========== PERMANENT RESULTS ==========

def save_permanent_results():
    try:
        if not os.path.exists(EXCEL_FILE) or os.path.getsize(EXCEL_FILE) < 1024:
            return False, "No data available to save"
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"all_results_{timestamp}.xlsx"
        filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
        
        shutil.copy2(EXCEL_FILE, filepath)
        
        try:
            df = pd.read_excel(EXCEL_FILE)
            record_count = len(df)
        except:
            record_count = 0
        
        return True, {
            "filename": filename,
            "filepath": filepath,
            "records": record_count,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
    except Exception as e:
        print(f"❌ Error saving permanent results: {e}")
        return False, str(e)

def list_permanent_results():
    try:
        files = [f for f in os.listdir(ALL_RESULTS_FOLDER) if f.endswith('.xlsx')]
        files.sort(reverse=True)
        
        result_files = []
        for filename in files:
            filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
            file_size = os.path.getsize(filepath)
            created_time = datetime.fromtimestamp(os.path.getctime(filepath)).strftime("%Y-%m-%d %H:%M:%S")
            
            timestamp_str = filename.replace("all_results_", "").replace(".xlsx", "")
            
            result_files.append({
                "filename": filename,
                "filepath": filepath,
                "size": file_size,
                "created": created_time,
                "timestamp": timestamp_str
            })
        
        return result_files
    except Exception as e:
        print(f"❌ Error listing permanent results: {e}")
        return []

# ========== EDIT USER STATS ==========

def edit_user_stats(username, field, value):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    try:
        users_data = load_json(USERS_FILE)
        
        if "users" not in users_data or user_id not in users_data["users"]:
            return False, "User not found in database"
        
        valid_fields = ["confirmed", "suspended", "c_suspended", "issue", "total"]
        field_lower = field.lower()
        
        if field_lower not in valid_fields:
            return False, f"Invalid field. Valid fields are: {', '.join(valid_fields)}"
        
        try:
            new_value = int(value)
            if new_value < 0:
                return False, "Value cannot be negative"
        except ValueError:
            return False, "Value must be a number"
        
        users_data["users"][user_id][field_lower] = new_value
        
        save_json(USERS_FILE, users_data)
        
        return True, f"Updated @{username}'s {field} to {new_value}"
        
    except Exception as e:
        print(f"Error editing user stats: {e}")
        return False, str(e)

# ========== STOCK COMMAND ==========

@bot.message_handler(commands=['stock'])
def stock_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    # Get mail stats
    mail_stats = get_mail_stats()
    
    # Get account files stats
    account_files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
    total_accounts = 0
    processed_accounts = 0
    available_accounts = 0
    
    for filename in account_files:
        filepath = os.path.join(FILES_FOLDER, filename)
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                lines = [line.strip() for line in f if line.strip()]
                total_accounts += len(lines)
                
                # Count processed accounts
                for line in lines:
                    parts = line.split('|')
                    if len(parts) >= 2:
                        account_username = parts[0].strip()
                        if is_account_processed(account_username):
                            processed_accounts += 1
        except:
            pass
    
    available_accounts = total_accounts - processed_accounts
    
    # Get processed accounts data
    processed_data = load_json(PROCESSED_ACCOUNTS_FILE)
    processed_list = processed_data.get("processed", [])
    
    response = """
📦 BOT STOCK STATUS
═══════════════════════════

📧 EMAIL STOCK:
"""
    
    response += f"✅ Available Emails: {mail_stats['available']}\n"
    
    response += "\n👤 ACCOUNT STOCK:\n"
    
    if account_files:
        response += f"📂 Files: {len(account_files)}\n"
        response += f"📊 Total Accounts: {total_accounts}\n"
        response += f"✅ Available: {available_accounts}\n"
        response += f"📊 Processed: {processed_accounts}\n"
        
        if processed_accounts > 0:
            response += f"📈 Processing Rate: {(processed_accounts/total_accounts*100):.1f}%\n"
        
        response += "\n📁 Account Files:\n"
        for filename in account_files[:5]:
            filepath = os.path.join(FILES_FOLDER, filename)
            size_kb = os.path.getsize(filepath) / 1024
            created = datetime.fromtimestamp(os.path.getctime(filepath)).strftime("%m-%d %H:%M")
            response += f"• {filename} ({size_kb:.1f} KB, {created})\n"
        
        if len(account_files) > 5:
            response += f"... and {len(account_files) - 5} more files\n"
    else:
        response += "❌ No account files uploaded\n"
    
    response += "\n📊 SYSTEM STATUS:\n"
    
    system_status = get_system_status()
    work_enabled = system_status.get("work_enabled", True)
    response += f"🔌 Work System: {'🟢 ONLINE' if work_enabled else '🔴 OFFLINE'}\n"
    
    cooldown_time = get_cooldown_time()
    response += f"⏰ Cooldown: {cooldown_time} seconds\n"
    
    users_data = load_json(USERS_FILE)
    total_users = len(users_data.get("users", {}))
    pending_users = len(get_pending_approvals())
    response += f"👥 Users: {total_users} approved, {pending_users} pending\n"
    
    taken_info = get_taken_info()
    response += f"🔵 Taken Accounts: {taken_info.get('taken', 0)}\n"
    response += f"🟢 Fresh Accounts: {taken_info.get('fresh', 0)}\n"
    
    bot.send_message(message.chat.id, response)

# ========== COMMANDS ==========

# Start command
@bot.message_handler(commands=['start'])
def start(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if user_id in user_states:
        del user_states[user_id]
    
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if not is_user_approved(user_id):
        if has_pending_approval(user_id):
            bot.send_message(message.chat.id, 
                           "⏳ Your approval request is pending.\n"
                           "Please wait for admin/agent approval.")
            return
        
        bot.send_message(message.chat.id,
                        "🔒 Approval Required\n\n"
                        "You need approval to use this bot.\n"
                        "Please enter your agent code:")
        
        user_states[user_id] = {
            'step': 'awaiting_agent_code',
            'username': username
        }
        return
    
    welcome_msg = """
ACCOUNT MANAGER BOT

👋 Welcome to the ultimate account processing system!

📋 Use /help to see available commands

💼 Use /work to start processing accounts

🔒 Secure | Efficient | Reliable
    """
    
    bot.send_message(message.chat.id, welcome_msg)

# Agent code handler
@bot.message_handler(func=lambda message: str(message.from_user.id) in user_states and 
                     user_states[str(message.from_user.id)]['step'] == 'awaiting_agent_code')
def handle_agent_code_input(message):
    user_id = str(message.from_user.id)
    state = user_states[user_id]
    agent_code = message.text.strip()
    
    if not is_agent_code_valid(agent_code):
        bot.send_message(message.chat.id,
                        "❌ Invalid agent code.\n\n"
                        "Please enter a valid agent code or contact admin.")
        return
    
    success, user_code = add_user_to_agent(agent_code, user_id, state['username'])
    
    if success:
        add_pending_approval(user_id, state['username'], agent_code)
        
        del user_states[user_id]
        
        agent_info = get_agent_by_code(agent_code)
        if agent_info and agent_info.get("user_id"):
            try:
                bot.send_message(
                    agent_info["user_id"],
                    f"📝 New Approval Request\n\n"
                    f"👤 User: @{state['username']}\n"
                    f"🆔 ID: {user_id}\n"
                    f"🔢 Agent Code: {agent_code}\n"
                    f"🔢 User Code: {user_code}"
                )
            except:
                pass
        
        users_data = load_json(USERS_FILE)
        for uid in users_data.get("users", {}):
            if is_admin(uid) or is_subadmin(uid):
                try:
                    bot.send_message(uid,
                                   f"📝 New Approval Request\n\n"
                                   f"👤 User: @{state['username']}\n"
                                   f"🆔 ID: {user_id}\n"
                                   f"🔢 Agent Code: {agent_code}\n"
                                   f"🔢 User Code: {user_code}")
                except:
                    pass
        
        bot.send_message(message.chat.id,
                        "✅ Approval request sent!\n\n"
                        f"Agent Code: {agent_code}\n"
                        f"Your Code: {user_code}\n\n"
                        "Please wait for agent/admin approval.")
    else:
        bot.send_message(message.chat.id, f"❌ Error: {user_code}")

# Work command - FIXED: Now shows correct mail stats and handles no mail situation better
@bot.message_handler(commands=['work'])
def work_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "User"
    
    if is_agent(user_id):
        bot.send_message(message.chat.id, "❌ Agents cannot process accounts. Use /stats to see your users.")
        return
    
    if username != "User":
        update_username_mapping(user_id, username)
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if not is_work_enabled():
        off_notice = get_off_notice()
        bot.send_message(message.chat.id, off_notice)
        return
    
    if not is_user_approved(user_id):
        if has_pending_approval(user_id):
            bot.send_message(message.chat.id, 
                           "⏳ Your approval request is pending.\n"
                           "Please wait for admin/agent approval.")
            return
        
        bot.send_message(message.chat.id,
                        "🔒 Approval Required\n\n"
                        "You need approval to use this bot.\n"
                        "Please enter your agent code:")
        
        user_states[user_id] = {
            'step': 'awaiting_agent_code',
            'username': username
        }
        return
    
    limit_reached, remaining = check_user_limit(user_id)
    if limit_reached:
        limit = get_user_limit(user_id)
        bot.send_message(message.chat.id,
                        f"🚫 Work Limit Reached!\n\n"
                        f"You have reached your work limit of {limit} accounts.\n"
                        f"Please contact admin to increase your limit.\n\n"
                        f"Your stats: {remaining} accounts remaining (0)")
        return
    
    files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
    if not files:
        bot.send_message(message.chat.id, 
                         "❌ No accounts file found. Please contact admin to upload files.")
        return
    
    latest_file = max(files, key=lambda f: os.path.getctime(os.path.join(FILES_FOLDER, f)))
    filepath = os.path.join(FILES_FOLDER, latest_file)
    
    # Read all lines from the file
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            all_lines = [line.strip() for line in f if line.strip()]
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Error reading file: {e}")
        return
    
    if not all_lines:
        bot.send_message(message.chat.id, "❌ The account file is empty.")
        return
    
    unprocessed_lines = []
    processed_count = 0
    
    for line in all_lines:
        parts = line.split('|')
        if len(parts) >= 2:
            account_username = parts[0].strip()
            if not is_account_processed(account_username):
                unprocessed_lines.append(line)
            else:
                processed_count += 1
    
    if not unprocessed_lines:
        bot.send_message(message.chat.id, 
                         f"📭 No unprocessed accounts found.\n\n"
                         f"📊 File: {latest_file}\n"
                         f"📋 Total lines: {len(all_lines)}\n"
                         f"✅ Processed: {processed_count}\n"
                         f"❌ All accounts in the file have been processed.\n\n"
                         f"Please upload a new accounts file.")
        return
    
    user_code = get_user_code(user_id) or "Unknown"
    
    work_sessions[user_id] = {
        'filepath': filepath,
        'lines': unprocessed_lines,
        'current_index': 0,
        'processed_count': 0,
        'username': username,
        'user_code': user_code,
        'filename': latest_file
    }
    
    rules = get_rules()
    cooldown_time = get_cooldown_time()
    limit = get_user_limit(user_id)
    user_stats = get_user_stats(user_id)
    processed = user_stats.get("total", 0) if user_stats else 0
    
    mail_stats = get_mail_stats()
    
    instructions = f"""
💼 WORK MODE

👤 Worker: @{username}
🔢 User Code: {user_code}
📄 File: {latest_file}

📋 Rules:
{rules}

📊 Available in file: {len(unprocessed_lines)} accounts
📈 Total in file: {len(all_lines)} accounts
📊 Already processed: {processed_count} accounts

📧 Email Status:
✅ Available Mails: {mail_stats['available']}

⏰ Cooldown: {cooldown_time} seconds per account

📈 Your Stats:
✅ Processed: {processed} accounts
{'🚫 Limit: ' + str(limit) + ' accounts' if limit > 0 else '✅ No limit'}
{'📊 Remaining: ' + str(remaining) + ' accounts' if limit > 0 else ''}

Ready to start processing?
    """
    
    keyboard = InlineKeyboardMarkup()
    keyboard.row(
        InlineKeyboardButton("🚀 Start Working", callback_data="work_start"),
        InlineKeyboardButton("❌ Cancel", callback_data="work_cancel")
    )
    
    bot.send_message(message.chat.id, instructions, reply_markup=keyboard)

def show_next_account(chat_id, user_id):
    if user_id not in work_sessions:
        return
    
    session = work_sessions[user_id]
    current_index = session['current_index']
    
    if current_index >= len(session['lines']):
        filename = session.get('filename', 'accounts.txt')
        bot.send_message(chat_id,
                        f"✅ All Accounts Processed!\n\n"
                        f"📄 File: {filename}\n"
                        f"📊 Statistics:\n"
                        f"- Total processed this session: {session['processed_count']}\n"
                        f"- Remaining in file: 0\n\n"
                        f"📋 Use /work again to process more accounts.")
        
        del work_sessions[user_id]
        return
    
    line = session['lines'][current_index]
    parts = line.split('|')
    
    if len(parts) >= 2:
        username = parts[0].strip()
        password = parts[1].strip()
        full_input = line
        
        # Check for available mail
        mail_entry = get_available_mail()
        
        if not mail_entry:
            # No mail available - pause the session and inform user
            bot.send_message(chat_id, 
                           "❌ No emails available!\n\n"
                           f"📧 Available Mails: 0\n\n"
                           "Tell admin to add more emails using /addmail command.\n\n"
                           "Your work session has been paused. Use /work again when emails are available.")
            
            # Clear any pending cooldown
            if user_id in cooldown_timers:
                del cooldown_timers[user_id]
            
            # Remove work session so user can start fresh when mails are available
            if user_id in work_sessions:
                del work_sessions[user_id]
            
            return
        
        mail_text = f"\n📧 Email:\n<code>{mail_entry}</code>\n"
        mail_data = f"Email: {mail_entry}"
        
        account_id = str(uuid.uuid4())[:8]
        
        account_data_store[account_id] = {
            'username': username,
            'password': password,
            'full_input': full_input,
            'user_id': user_id,
            'line_index': current_index,
            'user_code': session['user_code'],
            'start_time': time.time(),
            'mail': mail_entry,
            'mail_data': mail_data
        }
        
        current_mail_store[user_id] = mail_entry
        
        add_uid_to_check_queue(username, account_id)
        
        message_text = f"""
🔢 Account {current_index + 1} of {len(session['lines'])}

📋 Account Details:
"""
        
        message_text += f"\n👤 Username:\n<code>{username}</code>\n"
        message_text += f"\n🔑 Password:\n<code>{password}</code>\n"
        message_text += mail_text
        
        message_text += "\nChoose an action:"
        
        cooldown_time = get_cooldown_time()
        
        if cooldown_time > 0:
            message_text += f"\n\n⏰ Cooldown: {cooldown_time} seconds (please verify account before submitting)"
        
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton("✅ Confirm", callback_data=f"confirm_{account_id}"),
            InlineKeyboardButton("❌ Suspend", callback_data=f"suspend_{account_id}")
        )
        keyboard.row(
            InlineKeyboardButton("⚠️ Issue", callback_data=f"issue_{account_id}"),
            InlineKeyboardButton("📧 Change Mail", callback_data=f"change_mail_{account_id}")
        )
        keyboard.row(
            InlineKeyboardButton("🚫 Cancel Session", callback_data="work_cancel_current")
        )
        
        start_cooldown(user_id)
        
        bot.send_message(chat_id, message_text, 
                        reply_markup=keyboard,
                        parse_mode='HTML')

# FIXED: Change Mail button handler - now properly replaces the email instead of appending
@bot.callback_query_handler(func=lambda call: call.data.startswith('change_mail_'))
def handle_change_mail(call):
    user_id = str(call.from_user.id)
    account_id = call.data.replace('change_mail_', '')
    
    if account_id in account_data_store and account_data_store[account_id]['user_id'] == user_id:
        old_mail = account_data_store[account_id].get('mail')
        
        # Unmark the old email as used so it can be reused
        if old_mail:
            unmark_mail_as_used(old_mail)
        
        # Get a new email
        new_mail = get_available_mail()
        if not new_mail:
            bot.answer_callback_query(call.id, "❌ No more mails available. Tell admin to add more emails.")
            return
        
        # Update the account data with new mail
        account_data_store[account_id]['mail'] = new_mail
        account_data_store[account_id]['mail_data'] = f"Email: {new_mail}"
        
        current_mail_store[user_id] = new_mail
        
        # Parse the message text to replace only the email part
        original_text = call.message.text
        
        # Find and replace the email line
        lines = original_text.split('\n')
        new_lines = []
        email_found = False
        
        for line in lines:
            if '📧 Email:' in line and not email_found:
                # Replace the entire email section
                new_lines.append(f"📧 Email:\n<code>{new_mail}</code>")
                email_found = True
            elif '<code>' in line and old_mail and old_mail in line and not email_found:
                # Skip the old mail line
                continue
            elif '<code>' in line and line.startswith('<code>'):
                # Check if this is the email line by looking at context
                if '📧 Email:' in lines[lines.index(line)-1] if line in lines else False:
                    # Skip this old email line
                    continue
                else:
                    new_lines.append(line)
            else:
                new_lines.append(line)
        
        # If we didn't find the email line in the expected format, rebuild the message
        if not email_found:
            new_lines = []
            for line in lines:
                if line.strip().startswith('<code>') and '@' in line and 'edu-buet.online' in line:
                    # Replace this line with new email
                    new_lines.append(f"<code>{new_mail}</code>")
                else:
                    new_lines.append(line)
        
        new_text = '\n'.join(new_lines)
        
        try:
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=new_text,
                reply_markup=call.message.reply_markup,
                parse_mode='HTML'
            )
            bot.answer_callback_query(call.id, "✅ Email changed successfully")
        except Exception as e:
            print(f"Error updating message: {e}")
            bot.answer_callback_query(call.id, "❌ Error updating message")
    else:
        bot.answer_callback_query(call.id, "❌ Account not found")

# Work callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('work_'))
def handle_work_callback(call):
    user_id = str(call.from_user.id)
    action = call.data.split('_')[1]
    
    if action == "start":
        if user_id in work_sessions:
            show_next_account(call.message.chat.id, user_id)
            bot.answer_callback_query(call.id, "Starting work...")
        else:
            bot.answer_callback_query(call.id, "❌ Work session not found")
    
    elif action == "cancel":
        if user_id in work_sessions:
            # If there's a current mail, unmark it as used
            if user_id in current_mail_store:
                current_mail = current_mail_store[user_id]
                unmark_mail_as_used(current_mail)
                del current_mail_store[user_id]
            
            del work_sessions[user_id]
        
        if user_id in cooldown_timers:
            del cooldown_timers[user_id]
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text="❌ Work session cancelled."
        )
        bot.answer_callback_query(call.id, "Work cancelled")

# Account processing callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('confirm_') or 
                     call.data.startswith('suspend_') or call.data.startswith('issue_'))
def handle_account_callback(call):
    user_id = str(call.from_user.id)
    
    if not call.data:
        bot.answer_callback_query(call.id, "❌ Invalid callback data")
        return
    
    parts = call.data.split('_')
    if len(parts) < 2:
        bot.answer_callback_query(call.id, "❌ Invalid callback data")
        return
    
    action = parts[0]
    account_id = parts[1]
    
    in_cooldown, remaining = is_user_in_cooldown(user_id)
    if in_cooldown:
        bot.answer_callback_query(call.id, f"⏰ Please wait {int(remaining)} more seconds to submit")
        return
    
    process_account_now(call, account_id, action)

def process_account_now(call, account_id, action):
    user_id = str(call.from_user.id)
    
    data = account_data_store.get(account_id)
    if not data:
        bot.answer_callback_query(call.id, "❌ Account data not found")
        return
    
    if data['user_id'] != user_id:
        bot.answer_callback_query(call.id, "❌ This account is not assigned to you")
        return
    
    username = data['username']
    password = data['password']
    full_input = data['full_input']
    line_index = data['line_index']
    user_code = data['user_code']
    mail_entry = data.get('mail', '')
    mail_data = data.get('mail_data', '')
    
    if user_id not in work_sessions:
        bot.answer_callback_query(call.id, "❌ Work session not found")
        return
    
    if is_account_processed(username):
        bot.answer_callback_query(call.id, "❌ This account was already processed by someone else!")
        
        # Unmark the mail as used since account wasn't processed
        if mail_entry:
            unmark_mail_as_used(mail_entry)
        
        work_sessions[user_id]['current_index'] += 1
        show_next_account(call.message.chat.id, user_id)
        return
    
    uid_check_result = get_uid_check_result(account_id)
    
    if action == "confirm" and uid_check_result:
        if uid_check_result.get('is_live'):
            status = "Confirmed"
            final_action = "confirm"
        else:
            status = "Suspended"
            final_action = "suspend"
    elif action == "suspend":
        status = "Suspended"
        final_action = "suspend"
    elif action == "issue":
        status = "Issue"
        final_action = "issue"
    else:
        status = "Confirmed"
        final_action = "confirm"
    
    mark_account_processed(username)
    
    if mail_entry:
        full_input_with_mail = f"{full_input} | {mail_data}"
    else:
        full_input_with_mail = full_input
    
    session = work_sessions[user_id]
    processor_name = session.get('username', 'User')
    
    user_stats = update_user_stats(user_id, processor_name, user_code, final_action)
    
    agent_code = get_agent_code_from_user_code(user_code)
    if agent_code:
        update_agent_stats(agent_code, final_action)
    
    excel_saved = save_to_excel(full_input_with_mail, username, password, processor_name, user_code, status)
    
    if not excel_saved:
        print(f"❌ WARNING: Failed to save {username} to Excel")
    
    work_sessions[user_id]['current_index'] = line_index + 1
    work_sessions[user_id]['processed_count'] += 1
    
    if uid_check_result and action == "confirm":
        live_status = "✅ LIVE" if uid_check_result.get('is_live') else "❌ DEAD"
        new_text = call.message.text + f"\n\n🔍 UID Check: {live_status}\n✅ Status: {status}"
    else:
        new_text = call.message.text + f"\n\n✅ Status: {status}"
    
    try:
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=new_text,
            parse_mode='HTML'
        )
    except:
        pass
    
    if account_id in account_data_store:
        del account_data_store[account_id]
    
    if user_id in current_mail_store:
        del current_mail_store[user_id]
    
    bot.answer_callback_query(call.id, f"Marked as {status}")
    
    limit_reached, remaining = check_user_limit(user_id)
    if limit_reached:
        limit = get_user_limit(user_id)
        bot.send_message(call.message.chat.id,
                        f"🚫 Work Limit Reached!\n\n"
                        f"You have reached your work limit of {limit} accounts.\n"
                        f"Please contact admin to increase your limit.")
        
        if user_id in work_sessions:
            del work_sessions[user_id]
        
        if user_id in cooldown_timers:
            del cooldown_timers[user_id]
        return
    
    time.sleep(0.5)
    show_next_account(call.message.chat.id, user_id)

@bot.callback_query_handler(func=lambda call: call.data == 'work_cancel_current')
def handle_cancel_current(call):
    user_id = str(call.from_user.id)
    
    if user_id in work_sessions:
        # If there's a current mail, unmark it as used
        if user_id in current_mail_store:
            current_mail = current_mail_store[user_id]
            unmark_mail_as_used(current_mail)
        
        del work_sessions[user_id]
    
    account_ids_to_remove = []
    for account_id, data in account_data_store.items():
        if data['user_id'] == user_id:
            # Unmark any mail associated with this account
            if data.get('mail'):
                unmark_mail_as_used(data['mail'])
            account_ids_to_remove.append(account_id)
    
    for account_id in account_ids_to_remove:
        del account_data_store[account_id]
    
    if user_id in cooldown_timers:
        del cooldown_timers[user_id]
    
    if user_id in current_mail_store:
        del current_mail_store[user_id]
    
    bot.edit_message_text(
        chat_id=call.message.chat.id,
        message_id=call.message.message_id,
        text="❌ Work session cancelled."
    )
    bot.answer_callback_query(call.id, "Session cancelled")

# Check command
@bot.message_handler(commands=['check'])
def check_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins/agents only.")
        return
    
    command = message.text.replace('/check', '').strip()
    
    if not command:
        bot.send_message(message.chat.id,
                        "🔍 Check User Accounts\n\n"
                        "Usage:\n"
                        "/check @username          - Check by username\n"
                        "/check user-code         - Check by user code\n"
                        "/check all              - Check ALL users\n\n"
                        "Examples:\n"
                        "/check nhossain123      - Check by username\n"
                        "/check u-123            - Check by user code\n"
                        "/check all              - Check all users")
        return
    
    if command.lower() == 'all':
        msg = bot.send_message(
            message.chat.id,
            f"🔍 Starting check for ALL users...\n\n"
            f"⏰ This may take a while.\n"
            f"Interval: {CHECK_INTERVAL} seconds per account\n\n"
            f"Preparing to check all users..."
        )
        
        thread = threading.Thread(
            target=check_all_users_background,
            args=(message.chat.id, msg.message_id, True)
        )
        thread.start()
        return
    
    if ('-' in command or command[0].isalpha()) and not command.startswith('@'):
        user_info = get_user_by_code(command)
        if not user_info:
            bot.send_message(message.chat.id, f"❌ User with code '{command}' not found.")
            return
        
        username = user_info.get('username', 'Unknown')
    else:
        username = command.replace('@', '').strip()
    
    target_user_id = get_user_id_from_username(username.lower())
    if not target_user_id:
        bot.send_message(message.chat.id, f"❌ User @{username} not found.")
        return
    
    msg = bot.send_message(
        message.chat.id,
        f"🔍 Starting check for @{username}...\n\n"
        f"⏰ Please wait, this may take a while.\n"
        f"Interval: {CHECK_INTERVAL} seconds per account\n\n"
        f"Preparing to check user's confirmed accounts..."
    )
    
    thread = threading.Thread(
        target=check_user_accounts_background,
        args=(username, message.chat.id, msg.message_id, True)
    )
    thread.start()

# Check callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('update_stats_') or 
                     call.data.startswith('keep_stats_') or call.data == 'update_all_stats' or 
                     call.data == 'view_all_details')
def handle_update_stats_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    if call.data.startswith('update_stats_'):
        parts = call.data.split('_')
        if len(parts) >= 4:
            username = parts[2]
            new_confirmed = int(parts[3])
            
            success, result = update_user_stats_after_check(username, new_confirmed)
            
            if success:
                bot.edit_message_text(
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    text=f"✅ Statistics updated for @{username}!\n\n"
                         f"New confirmed count: {new_confirmed}\n"
                         f"Difference: {result['difference']}"
                )
            else:
                bot.edit_message_text(
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    text=f"❌ Error updating stats: {result}"
                )
    
    elif call.data.startswith('keep_stats_'):
        parts = call.data.split('_')
        if len(parts) >= 3:
            username = parts[2]
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=f"✅ Kept original statistics for @{username}"
            )
    
    elif call.data == "update_all_stats":
        check_data = load_json(USER_CHECK_RESULTS_FILE)
        all_check = check_data.get("all_users_check", {})
        
        if not all_check:
            bot.answer_callback_query(call.id, "No check data found")
            return
        
        updated_count = 0
        failed_count = 0
        
        for diff in all_check.get("differences", []):
            success, result = update_user_stats_after_check(diff['username'], diff['live_count'])
            if success:
                updated_count += 1
            else:
                failed_count += 1
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=f"✅ Bulk Update Complete!\n\n"
                 f"Updated: {updated_count} users\n"
                 f"Failed: {failed_count} users\n\n"
                 f"All statistics have been synchronized."
        )
    
    elif call.data == "view_all_details":
        check_data = load_json(USER_CHECK_RESULTS_FILE)
        all_check = check_data.get("all_users_check", {})
        
        if not all_check:
            bot.answer_callback_query(call.id, "No check data found")
            return
        
        details_text = "📋 Detailed Check Results:\n\n"
        for i, result in enumerate(all_check.get("results", [])):
            details_text += f"{i+1}. @{result['username']} ({result['user_code']})\n"
            details_text += f"   Original: {result['original_confirmed']} | Live: {result['live_count']} | Dead: {result['dead_count']}\n"
            details_text += f"   Accuracy: {(result['live_count']/result['total_checked']*100) if result['total_checked'] > 0 else 0:.1f}%\n\n"
        
        if len(details_text) > 4000:
            parts = [details_text[i:i+4000] for i in range(0, len(details_text), 4000)]
            for part in parts:
                bot.send_message(call.message.chat.id, part)
        else:
            bot.send_message(call.message.chat.id, details_text)
        
        bot.answer_callback_query(call.id, "Details sent")
    
    bot.answer_callback_query(call.id)

# Agent commands
@bot.message_handler(commands=['agent'])
def agent_login_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if is_agent(user_id):
        bot.send_message(message.chat.id, "✅ You are already logged in as agent!")
        return
    
    parts = message.text.replace('/agent', '').strip().split()
    if len(parts) < 2:
        bot.send_message(message.chat.id,
                        "🔐 Agent Login\n\n"
                        "Usage:\n"
                        "/agent username pin\n\n"
                        "Example:\n"
                        "/agent mm 1234")
        return
    
    agent_code = parts[0].strip()
    pin = parts[1].strip()
    
    agent_info = get_agent_by_code(agent_code)
    if not agent_info:
        bot.send_message(message.chat.id, "❌ Invalid agent code.")
        return
    
    if agent_info.get("pin") != pin:
        bot.send_message(message.chat.id, "❌ Invalid pin.")
        return
    
    agent_sessions[user_id] = {
        'agent_code': agent_code,
        'username': username,
        'login_time': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    
    if not agent_info.get("user_id"):
        agents_data = load_agents()
        agents_data["agents"][agent_code]["user_id"] = user_id
        agents_data["agents"][agent_code]["username"] = username
        save_agents(agents_data)
    
    bot.send_message(message.chat.id,
                    f"✅ Agent Login Successful!\n\n"
                    f"👤 Agent Code: {agent_code}\n"
                    f"📛 Username: @{username}\n\n"
                    f"You now have agent privileges.\n"
                    f"Use /help to see available commands.")

@bot.message_handler(commands=['changepin'])
def change_pin_command(message):
    user_id = str(message.from_user.id)
    
    if not is_agent(user_id):
        bot.send_message(message.chat.id, "❌ You must be logged in as agent to use this command.")
        return
    
    agent_code = agent_sessions[user_id]['agent_code']
    
    new_pin = message.text.replace('/changepin', '').strip()
    if not new_pin:
        bot.send_message(message.chat.id,
                        "🔐 Change Agent Pin\n\n"
                        "Usage:\n"
                        "/changepin new_pin\n\n"
                        "Example:\n"
                        "/changepin 5678\n\n"
                        "Note: Pin must be 2-4 digits")
        return
    
    success, result = change_agent_pin(agent_code, new_pin)
    
    if success:
        bot.send_message(message.chat.id, f"✅ Pin changed successfully to: {new_pin}")
    else:
        bot.send_message(message.chat.id, f"❌ Error: {result}")

@bot.message_handler(commands=['agentstats'])
def agent_stats_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    agents_stats = get_all_agents_stats()
    
    if not agents_stats:
        bot.send_message(message.chat.id, "📭 No agents found.")
        return
    
    response = "📊 Agent Statistics\n\n"
    
    total_processed = 0
    total_users = 0
    total_confirmed = 0
    total_suspended = 0
    total_c_suspended = 0
    total_issue = 0
    
    for stats in agents_stats:
        response += f"🔢 Agent Code: {stats['agent_code']}\n"
        response += f"👤 Username: @{stats['username'] or 'Not linked'}\n"
        response += f"📅 Created: {stats['created_at']}\n"
        response += f"👥 Total Users: {stats['total_users']}\n"
        response += f"📊 Processed: {stats['total_processed']}\n"
        response += f"✅ Confirmed: {stats['confirmed']}\n"
        response += f"❌ Suspended: {stats['suspended']}\n"
        response += f"🟡 C.Suspended: {stats['c_suspended']}\n"
        response += f"⚠️ Issue: {stats['issue']}\n"
        response += f"📈 Success Rate: {(stats['confirmed']/stats['total_processed']*100) if stats['total_processed'] > 0 else 0:.1f}%\n\n"
        
        total_processed += stats['total_processed']
        total_users += stats['total_users']
        total_confirmed += stats['confirmed']
        total_suspended += stats['suspended']
        total_c_suspended += stats['c_suspended']
        total_issue += stats['issue']
    
    response += f"📈 Overall Summary:\n"
    response += f"👥 Total Agents: {len(agents_stats)}\n"
    response += f"👤 Total Users: {total_users}\n"
    response += f"📊 Total Processed: {total_processed}\n"
    response += f"✅ Total Confirmed: {total_confirmed}\n"
    response += f"❌ Total Suspended: {total_suspended}\n"
    response += f"🟡 Total C.Suspended: {total_c_suspended}\n"
    response += f"⚠️ Total Issue: {total_issue}\n"
    response += f"📈 Overall Success Rate: {(total_confirmed/total_processed*100) if total_processed > 0 else 0:.1f}%"
    
    bot.send_message(message.chat.id, response)

# New: Agent-specific allstats command
@bot.message_handler(commands=['mystats'])
def mystats_command(message):
    user_id = str(message.from_user.id)
    
    if not is_agent(user_id):
        bot.send_message(message.chat.id, "❌ You must be logged in as agent to use this command.")
        return
    
    agent_code = agent_sessions[user_id]['agent_code']
    
    users_data = load_json(USERS_FILE)
    agent_users = []
    
    for user_id_str, user_info in users_data.get("users", {}).items():
        user_code = user_info.get('user_code', '')
        if user_code.startswith(f"{agent_code}-"):
            agent_users.append({
                'user_id': user_id_str,
                'username': user_info.get('username', 'Unknown'),
                'user_code': user_code,
                'confirmed': user_info.get('confirmed', 0),
                'suspended': user_info.get('suspended', 0),
                'c_suspended': user_info.get('c_suspended', 0),
                'issue': user_info.get('issue', 0),
                'total': user_info.get('total', 0)
            })
    
    if not agent_users:
        bot.send_message(message.chat.id, "📭 No users found under your agent code.")
        return
    
    response = f"📊 Agent: {agent_code}\n\n"
    
    total_confirmed = 0
    total_suspended = 0
    total_c_suspended = 0
    total_issue = 0
    total_all = 0
    
    agent_users.sort(key=lambda x: x['user_code'])
    
    for user in agent_users:
        response += f"✅ {user['user_code']} (@{user['username']})\n"
        response += f"   ✅ {user['confirmed']} | ❌ {user['suspended']} | 🟡 {user['c_suspended']} | ⚠️ {user['issue']} | 📊 {user['total']}\n\n"
        
        total_confirmed += user['confirmed']
        total_suspended += user['suspended']
        total_c_suspended += user['c_suspended']
        total_issue += user['issue']
        total_all += user['total']
    
    response += f"📊 Agent Totals:\n"
    response += f"✅ Total Confirmed: {total_confirmed}\n"
    response += f"❌ Total Suspended: {total_suspended}\n"
    response += f"🟡 Total C.Suspended: {total_c_suspended}\n"
    response += f"⚠️ Total Issue: {total_issue}\n"
    response += f"📊 Total Processed: {total_all}"
    
    bot.send_message(message.chat.id, response)

@bot.message_handler(commands=['rmvagent'])
def rmvagent_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    agent_code = message.text.replace('/rmvagent', '').strip()
    if not agent_code:
        bot.send_message(message.chat.id,
                        "🚫 Remove Agent\n\n"
                        "Usage:\n"
                        "/rmvagent agent_code\n\n"
                        "Example:\n"
                        "/rmvagent mm")
        return
    
    success, result = remove_agent(agent_code)
    
    if success:
        bot.send_message(message.chat.id, f"✅ Agent '{agent_code}' removed successfully.")
        
        if result:
            try:
                bot.send_message(result, 
                               "⚠️ Your agent privileges have been removed.\n\n"
                               "You are no longer an agent.")
            except:
                pass
    else:
        bot.send_message(message.chat.id, f"❌ Error: {result}")

# Add agent command
@bot.message_handler(commands=['addagent'])
def addagent_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    parts = message.text.replace('/addagent', '').strip().split()
    if len(parts) < 2:
        bot.send_message(message.chat.id,
                        "👥 Add Agent\n\n"
                        "Usage:\n"
                        "/addagent agent_code pin\n\n"
                        "Example:\n"
                        "/addagent mm 1234\n\n"
                        "Note:\n"
                        "• Agent code: 1-3 characters\n"
                        "• Pin: 2-4 digits")
        return
    
    agent_code = parts[0].strip()
    pin = parts[1].strip()
    
    if len(agent_code) < 1 or len(agent_code) > 3:
        bot.send_message(message.chat.id, "❌ Agent code must be 1-3 characters.")
        return
    
    success, result = add_agent(agent_code, pin)
    
    if success:
        bot.send_message(message.chat.id, 
                        f"✅ Agent added successfully!\n\n"
                        f"🔢 Agent Code: {agent_code}\n"
                        f"🔐 Pin: {pin}\n\n"
                        f"Users can now register with agent code: {agent_code}")
    else:
        bot.send_message(message.chat.id, f"❌ Error: {result}")

# Add mail command - FIXED
@bot.message_handler(commands=['addmail'])
def addmail_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    text = message.text.replace('/addmail', '').strip()
    
    if text:
        success, result, sample_mails = add_mails_from_text(text)
        
        if success:
            mail_stats = get_mail_stats()
            response = f"✅ Mails added successfully!\n\n"
            response += f"📊 Added: {result} new emails\n"
            response += f"✅ Available Mails: {mail_stats['available']}\n\n"
            
            if sample_mails:
                response += f"📋 Sample of added emails:\n"
                for mail in sample_mails:
                    response += f"• {mail}\n"
            
            bot.send_message(message.chat.id, response)
        else:
            bot.send_message(message.chat.id, f"❌ Error adding mails: {result}")
    else:
        bot.send_message(message.chat.id, 
                         "📧 Add Emails\n\n"
                         "Please send me emails (one per line):\n\n"
                         "Example:\n"
                         "wjj47@edu-buet.online\n"
                         "8i568xmis@edu-buet.online\n"
                         "p39gug@edu-buet.online\n\n"
                         "Just paste your emails and send them.\n"
                         "Each email will be used only once during work.\n\n"
                         "Send /cancel to cancel.")
        
        user_states[user_id] = {'step': 'awaiting_mails'}

# Handle mail text input
@bot.message_handler(func=lambda message: str(message.from_user.id) in user_states and 
                     user_states[str(message.from_user.id)]['step'] == 'awaiting_mails')
def handle_mails_input(message):
    user_id = str(message.from_user.id)
    text = message.text.strip()
    
    if text.lower() == '/cancel':
        del user_states[user_id]
        bot.send_message(message.chat.id, "❌ Mail addition cancelled.")
        return
    
    success, result, sample_mails = add_mails_from_text(text)
    
    if success:
        mail_stats = get_mail_stats()
        response = f"✅ Emails added successfully!\n\n"
        response += f"📊 Added: {result} new emails\n"
        response += f"✅ Available Mails: {mail_stats['available']}\n\n"
        
        if sample_mails:
            response += f"📋 Sample of added emails:\n"
            for mail in sample_mails:
                response += f"• {mail}\n"
        
        bot.send_message(message.chat.id, response)
    else:
        bot.send_message(message.chat.id, f"❌ Error adding emails: {result}")
    
    if user_id in user_states:
        del user_states[user_id]

# Clearupload command
@bot.message_handler(commands=['clearupload'])
def clearupload_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    command = message.text.replace('/clearupload', '').strip()
    
    if not command:
        files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
        
        if not files:
            bot.send_message(message.chat.id, "📭 No uploaded files found.")
            return
        
        response = "📁 Uploaded Files:\n\n"
        account_files = []
        mail_files = []
        
        for filename in files:
            filepath = os.path.join(FILES_FOLDER, filename)
            size_kb = os.path.getsize(filepath) / 1024
            created = datetime.fromtimestamp(os.path.getctime(filepath)).strftime("%Y-%m-%d %H:%M:%S")
            
            if 'accounts' in filename.lower():
                account_files.append((filename, size_kb, created))
            elif 'mails' in filename.lower():
                mail_files.append((filename, size_kb, created))
            else:
                account_files.append((filename, size_kb, created))
        
        if account_files:
            response += "📄 Account Files:\n"
            for filename, size_kb, created in account_files:
                response += f"• {filename} ({size_kb:.1f} KB, {created})\n"
            response += "\n"
        
        if mail_files:
            response += "📧 Mail Files:\n"
            for filename, size_kb, created in mail_files:
                response += f"• {filename} ({size_kb:.1f} KB, {created})\n"
            response += "\n"
        
        response += f"📊 Total: {len(files)} files\n\n"
        response += "Usage:\n"
        response += "/clearupload all - Delete all files\n"
        response += "/clearupload account - Delete all account files\n"
        response += "/clearupload mail - Delete all mail files\n"
        response += "/clearupload filename.txt - Delete specific file"
        
        bot.send_message(message.chat.id, response)
        return
    
    if command.lower() == 'all':
        try:
            files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
            file_count = len(files)
            
            for filename in files:
                filepath = os.path.join(FILES_FOLDER, filename)
                os.remove(filepath)
            
            bot.send_message(message.chat.id, f"✅ Deleted all {file_count} uploaded files.")
        
        except Exception as e:
            bot.send_message(message.chat.id, f"❌ Error deleting files: {str(e)}")
    
    elif command.lower() == 'account':
        try:
            files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt') and 'accounts' in f.lower()]
            file_count = len(files)
            
            for filename in files:
                filepath = os.path.join(FILES_FOLDER, filename)
                os.remove(filepath)
            
            bot.send_message(message.chat.id, f"✅ Deleted {file_count} account files.")
        
        except Exception as e:
            bot.send_message(message.chat.id, f"❌ Error deleting account files: {str(e)}")
    
    elif command.lower() == 'mail':
        try:
            files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt') and 'mails' in f.lower()]
            file_count = len(files)
            
            for filename in files:
                filepath = os.path.join(FILES_FOLDER, filename)
                os.remove(filepath)
            
            bot.send_message(message.chat.id, f"✅ Deleted {file_count} mail files.")
        
        except Exception as e:
            bot.send_message(message.chat.id, f"❌ Error deleting mail files: {str(e)}")
    
    else:
        filename = command
        filepath = os.path.join(FILES_FOLDER, filename)
        
        if os.path.exists(filepath):
            try:
                os.remove(filepath)
                bot.send_message(message.chat.id, f"✅ Deleted file: {filename}")
            except Exception as e:
                bot.send_message(message.chat.id, f"❌ Error deleting file: {str(e)}")
        else:
            bot.send_message(message.chat.id, f"❌ File not found: {filename}")

# Pending command
@bot.message_handler(commands=['pending'])
def pending_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins/agents only.")
        return
    
    if is_agent(user_id):
        agent_code = agent_sessions[user_id]['agent_code']
        pending_list = get_pending_approvals_for_agent(agent_code)
    else:
        pending_list = get_pending_approvals()
    
    if not pending_list:
        bot.send_message(message.chat.id, "✅ No pending approvals.")
        return
    
    pending_text = "Pending Approvals:\n\n"
    for i, pending in enumerate(pending_list, 1):
        pending_text += f"{i}. 👤 @{pending['username']}\n"
        pending_text += f"   🆔 {pending['user_id']}\n"
        pending_text += f"   🔢 Code: {pending.get('user_code', 'N/A')}\n"
        pending_text += f"   👥 Agent: {pending.get('agent_code', 'N/A')}\n"
        pending_text += f"   ⏰ {pending['timestamp']}\n\n"
    
    keyboard = InlineKeyboardMarkup()
    
    for i, pending in enumerate(pending_list, 1):
        if is_agent(user_id):
            if pending.get('agent_code') == agent_sessions[user_id]['agent_code']:
                keyboard.row(
                    InlineKeyboardButton(f"✅ Approve @{pending['username']}", callback_data=f"approve_{pending['user_id']}"),
                    InlineKeyboardButton(f"❌ Reject @{pending['username']}", callback_data=f"reject_{pending['user_id']}")
                )
        else:
            keyboard.row(
                InlineKeyboardButton(f"✅ Approve @{pending['username']}", callback_data=f"approve_{pending['user_id']}"),
                InlineKeyboardButton(f"❌ Reject @{pending['username']}", callback_data=f"reject_{pending['user_id']}")
            )
    
    bot.send_message(message.chat.id, pending_text, reply_markup=keyboard)

# Approval callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('approve_'))
def handle_approval_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    action = call.data.split('_')[1]
    
    if action == "all":
        approved_user_ids = approve_all_pending()
        
        if not approved_user_ids:
            bot.answer_callback_query(call.id, "No pending approvals")
            return
        
        approved_count = 0
        for target_user_id in approved_user_ids:
            pending_list = get_pending_approvals()
            username = "Unknown"
            agent_code = None
            for pending in pending_list:
                if pending["user_id"] == target_user_id:
                    username = pending["username"]
                    agent_code = pending.get("agent_code")
                    break
            
            if agent_code:
                success, user_code = add_user_to_agent(agent_code, target_user_id, username)
                if not success:
                    user_code = get_next_user_code()
            else:
                user_code = get_next_user_code()
            
            users_data = load_json(USERS_FILE)
            users_data.setdefault("users", {})[target_user_id] = {
                "username": username,
                "user_code": user_code,
                "confirmed": 0,
                "suspended": 0,
                "c_suspended": 0,
                "issue": 0,
                "total": 0
            }
            save_json(USERS_FILE, users_data)
            
            try:
                bot.send_message(target_user_id, 
                               f"🎉 Your approval has been granted!\n\n"
                               f"Your user code: {user_code}\n"
                               f"You can now use /work to start processing accounts.")
            except:
                pass
            
            approved_count += 1
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=f"✅ {approved_count} users approved successfully!"
        )
        bot.answer_callback_query(call.id, f"Approved {approved_count} users")
    
    else:
        target_user_id = action
        
        pending_list = get_pending_approvals()
        username = "Unknown"
        agent_code = None
        for pending in pending_list:
            if pending["user_id"] == target_user_id:
                username = pending["username"]
                agent_code = pending.get("agent_code")
                break
        
        if is_agent(user_id):
            if agent_code != agent_sessions[user_id]['agent_code']:
                bot.answer_callback_query(call.id, "❌ You can only approve your own users")
                return
        
        if approve_user(target_user_id):
            if agent_code:
                success, user_code = add_user_to_agent(agent_code, target_user_id, username)
                if not success:
                    user_code = get_next_user_code()
            else:
                user_code = get_next_user_code()
            
            users_data = load_json(USERS_FILE)
            users_data.setdefault("users", {})[target_user_id] = {
                "username": username,
                "user_code": user_code,
                "confirmed": 0,
                "suspended": 0,
                "c_suspended": 0,
                "issue": 0,
                "total": 0
            }
            save_json(USERS_FILE, users_data)
            
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=f"✅ User @{username} approved with code: {user_code}"
            )
            bot.answer_callback_query(call.id, f"Approved @{username}")
            
            try:
                bot.send_message(target_user_id, 
                               f"🎉 Your approval has been granted!\n\n"
                               f"Your user code: {user_code}\n"
                               f"You can now use /work to start processing accounts.")
            except:
                pass
        else:
            bot.answer_callback_query(call.id, "User not found in pending list")

# Reject callback
@bot.callback_query_handler(func=lambda call: call.data.startswith('reject_'))
def handle_reject_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    target_user_id = call.data.split('_')[1]
    
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    
    rejected_user = None
    for pending in pending_list:
        if pending["user_id"] == target_user_id:
            rejected_user = pending
            break
    
    if rejected_user:
        if is_agent(user_id):
            agent_code = agent_sessions[user_id]['agent_code']
            if rejected_user.get('agent_code') != agent_code:
                bot.answer_callback_query(call.id, "❌ You can only reject your own users")
                return
        
        pending_list = [p for p in pending_list if p["user_id"] != target_user_id]
        pending_data["pending"] = pending_list
        save_json(PENDING_FILE, pending_data)
        
        try:
            bot.send_message(target_user_id,
                           "❌ Your approval request has been rejected.\n\n"
                           "Please contact your agent/admin for more information.")
        except:
            pass
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=f"❌ User @{rejected_user['username']} has been rejected."
        )
        bot.answer_callback_query(call.id, "User rejected")
    else:
        bot.answer_callback_query(call.id, "User not found in pending list")

# Stats command
@bot.message_handler(commands=['stats'])
def stats_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if is_agent(user_id):
        show_agent_stats(message)
    else:
        show_user_stats(message)

def show_agent_stats(message):
    user_id = str(message.from_user.id)
    agent_code = agent_sessions[user_id]['agent_code']
    
    agent_stats = get_agent_stats(agent_code)
    if not agent_stats:
        bot.send_message(message.chat.id, "❌ Agent stats not found.")
        return
    
    users_data = load_json(USERS_FILE)
    agent_users = []
    
    for user_id_str, user_info in users_data.get("users", {}).items():
        user_code = user_info.get('user_code', '')
        if user_code.startswith(f"{agent_code}-"):
            agent_users.append({
                'user_id': user_id_str,
                'username': user_info.get('username', 'Unknown'),
                'user_code': user_code,
                'confirmed': user_info.get('confirmed', 0),
                'suspended': user_info.get('suspended', 0),
                'c_suspended': user_info.get('c_suspended', 0),
                'issue': user_info.get('issue', 0),
                'total': user_info.get('total', 0)
            })
    
    stats_text = f"""
📊 AGENT STATS

👤 Agent Info:
🔢 Agent Code: {agent_code}
📛 Username: @{agent_stats['username'] or 'Not linked'}
📅 Created: {agent_stats['created_at']}

📈 Overall Performance:
👥 Total Users: {agent_stats['total_users']}
📊 Total Processed: {agent_stats['total_processed']}
✅ Confirmed: {agent_stats['confirmed']}
❌ Suspended: {agent_stats['suspended']}
🟡 C.Suspended: {agent_stats['c_suspended']}
⚠️ Issue: {agent_stats['issue']}
📈 Success Rate: {(agent_stats['confirmed']/agent_stats['total_processed']*100) if agent_stats['total_processed'] > 0 else 0:.1f}%
    """
    
    if agent_users:
        stats_text += "\n\n📋 Your Users:\n"
        for i, user in enumerate(agent_users[:10]):
            stats_text += f"{i+1}. @{user['username']} ({user['user_code']})\n"
            stats_text += f"   ✅ {user['confirmed']} | ❌ {user['suspended']} | 🟡 {user['c_suspended']} | ⚠️ {user['issue']} | 📊 {user['total']}\n"
        
        if len(agent_users) > 10:
            stats_text += f"\n... and {len(agent_users) - 10} more users"
    
    bot.send_message(message.chat.id, stats_text)

def show_user_stats(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if not is_user_approved(user_id):
        bot.send_message(message.chat.id, "❌ You need approval to use this bot.")
        return
    
    user_stats = get_user_stats(user_id)
    
    if user_stats:
        total = user_stats.get('total', 0)
        confirmed = user_stats.get('confirmed', 0)
        suspended = user_stats.get('suspended', 0)
        c_suspended = user_stats.get('c_suspended', 0)
        issue = user_stats.get('issue', 0)
        user_code = user_stats.get('user_code', 'Unknown')
        
        success_rate = 0
        if total > 0:
            success_rate = (confirmed / total) * 100
        
        limit = get_user_limit(user_id)
        remaining = max(0, limit - total) if limit > 0 else "∞"
        
        stats_text = f"""
📊 YOUR STATS

👤 User Info:
🔢 User Code: {user_code}
📛 Username: @{user_stats.get('username', username)}
🆔 User ID: {user_id}

📈 Performance:
✅ Confirmed: {confirmed}
❌ Suspended: {suspended}
🟡 C.Suspended: {c_suspended}
⚠️ Issue: {issue}
📊 Total Processed: {total}

📈 Success Rate: {success_rate:.1f}%

{'🚫 Work Limit: ' + str(limit) + ' accounts' if limit > 0 else '✅ No work limit'}
{'📊 Remaining: ' + str(remaining) + ' accounts' if limit > 0 else ''}
        """
    else:
        stats_text = f"""
📊 YOUR STATS

👤 User Info:
📛 Username: @{username}
🆔 User ID: {user_id}

📈 Performance:
✅ Confirmed: 0
❌ Suspended: 0
🟡 C.Suspended: 0
⚠️ Issue: 0
📊 Total Processed: 0

💡 Note: 
You haven't processed any accounts yet.
Use /work to start processing.
        """
    
    bot.send_message(message.chat.id, stats_text)

# ========== OTHER COMMANDS FROM ORIGINAL CODE ==========

# Help command (updated with /stock command)
@bot.message_handler(commands=['help'])
def help_command(message):
    user_id = str(message.from_user.id)
    
    if is_admin(user_id):
        help_text = """
Main Admin Menu

📁 File Management:
/upload - Upload accounts file
/export - Download results Excel
/deleteall - Delete all uploaded files
/clearupload - Manage uploaded files (account/mail/all)
/addmail - Add emails (paste text)
/stock - Show email & account stock status

📊 Statistics:
/allstats - Show all user statistics
/resetstats - Reset user statistics (with options)
/agentstats - Show agent statistics
/mystats - Show stats of users under agent (for agents)

🔍 Account Checking:
/check @username - Check user's confirmed accounts
/check user-code - Check by user code
/check all - Check ALL users

👥 User Management:
/pending - Show pending approvals
/rmvuser @username - Remove user
/limit @username limit - Set user work limit
/edit @username field value - Edit user stats

👥 Agent Management:
/addagent agent_code pin - Add new agent
/rmvagent agent_code - Remove agent
/agentstats - Show all agent statistics

🔧 Admin Management:
/changepassword newpass - Change password
/set_cooldown seconds - Set processing cooldown

📢 Broadcast:
/broadcast message - Broadcast to users

⚙️ Settings:
/setrules - Set work rules

🔌 System Control:
/off - Turn off work system
/on - Turn on work system
/setoffnotice - Set offline notice
/setonnotice - Set online notice

🔄 System:
/cancel - Cancel current operation
/logout - Logout from admin
/help - Show this menu

🆕 FEATURES:
/taken - Mark confirmed accounts as taken

📧 Mail System:
/addmail - Add emails (paste text)
Emails are automatically assigned during work

🔄 Reset Stats (Advanced):
/resetstats @username - Reset user's stats
/resetstats @username full - Reset ALL user data
/resetstats @username -live - Keep only live accounts
/resetstats @username -suspended - Keep only suspended
/resetstats @username -issue - Keep only issue accounts
/resetstats all - Reset all users' stats
/resetstats all full - Reset ALL users' data

Tip: Commands with @username need parameters
Example: /rmvuser @username
        """
    elif is_subadmin(user_id) or subadmin_sessions.get(user_id):
        help_text = """
Sub-Admin Menu

📁 File Management:
/upload - Upload accounts file
/export - Download results Excel

📊 Statistics:
/allstats - Show all user statistics

🔍 Account Checking:
/check @username - Check user's confirmed accounts
/check user-code - Check by user code
/check all - Check ALL users

👥 User Management:
/pending - Show pending approvals
/rmvuser @username - Remove user
/set_cooldown seconds - Set processing cooldown

🆕 FEATURES:
/taken - Mark confirmed accounts as taken

📢 Broadcast:
/broadcast message - Broadcast to users

🔄 Reset Stats:
/resetstats @username - Reset user's stats
/resetstats @username full - Reset ALL user data
/resetstats @username -live - Keep only live accounts
/resetstats @username -suspended - Keep only suspended
/resetstats @username -issue - Keep only issue accounts

🔄 System:
/cancel - Cancel current operation
/slogout - Logout from sub-admin
/help - Show this menu

Tip: Commands with @username need parameters
Example: /rmvuser @username
        """
    elif is_agent(user_id):
        help_text = """
Agent Menu

📊 Statistics:
/stats - Show your agent statistics
/mystats - Show stats of all users under your agent
/check @username - Check user's confirmed accounts
/check user-code - Check by user code
/check all - Check ALL your users

👥 User Management:
/pending - Show your pending approvals
/rmvuser (usercode) - Remove a user from your agent

🔧 Agent Management:
/changepin new_pin - Change your agent pin

🔄 System:
/cancel - Cancel current operation
/logout - Logout from agent
/help - Show this menu

Note: Agents cannot use /work command
        """
    else:
        help_text = """
User Commands

💼 Work Commands:
/work - Start processing accounts
/stats - Check your statistics

🆘 Support:
/admin - Contact admin for help
/cancel - Cancel current operation
/help - Show this menu

Note: You need approval to use /work
        """
    
    bot.send_message(message.chat.id, help_text)

# Admin contact
@bot.message_handler(commands=['admin'])
def admin_command(message):
    system_status = get_system_status()
    work_enabled = system_status.get("work_enabled", True)
    system_status_text = "🟢 ONLINE" if work_enabled else "🔴 OFFLINE"
    
    admin_info = f"""
Admin Contact

📧 Main Admin: {ADMIN_USERNAME}
👥 Sub-Admins: Contact main admin

📞 Need Help? 
Contact the admin directly for:
- Account issues
- Technical problems
- Approval requests
- General inquiries

💼 Bot Features:
✅ Facebook account processing
📊 Detailed statistics tracking
🔒 Secure and reliable system
👥 Multi-user support
📁 Excel export capabilities

🆕 Features:
📋 Copyable username/password/email in work
🔵 Taken system for tracking accounts
🔍 Account checking system
📈 User work limits
✏️ Edit user statistics
🔌 System on/off control
📢 Custom on/off notices
📧 Mail system with auto-assignment
👥 Agent system with hierarchical structure

📊 System Status: {system_status_text}
{'✅ Work system is enabled' if work_enabled else '⚠️ Work system is temporarily disabled'}
    """
    
    bot.send_message(message.chat.id, admin_info)

# Login command for main admin
@bot.message_handler(commands=['login'])
def login_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if is_admin(user_id) or subadmin_sessions.get(user_id):
        bot.send_message(message.chat.id, "✅ You are already logged in!")
        return
    
    password = message.text.replace('/login', '').strip()
    admin_password = get_admin_password()
    
    if password == admin_password:
        admin_sessions[user_id] = True
        bot.send_message(message.chat.id, 
                        "✅ Admin Login Successful!\n\n"
                        "You are now logged in as main admin.")
        return
    
    if password:
        bot.send_message(message.chat.id, "❌ Invalid password. Use /slogin for sub-admin login.")
    else:
        bot.send_message(message.chat.id, 
                        "🔐 Login Options:\n\n"
                        "👑 Main Admin:\n"
                        "/login password\n\n"
                        "👥 Sub-Admin:\n"
                        "/slogin password")

# Subadmin login command
@bot.message_handler(commands=['slogin'])
def slogin_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if subadmin_sessions.get(user_id):
        bot.send_message(message.chat.id, "✅ You are already logged in as sub-admin!")
        return
    
    password = message.text.replace('/slogin', '').strip()
    if not password:
        bot.send_message(message.chat.id, 
                        "🔐 Sub-Admin Login\n\n"
                        "Usage:\n"
                        "/slogin password")
        return
    
    subadmins_data = load_json(SUBADMINS_FILE)
    subadmin_info = subadmins_data.get("subadmins", {}).get(user_id)
    
    if subadmin_info and subadmin_info.get("password") == password:
        subadmin_sessions[user_id] = True
        bot.send_message(message.chat.id,
                        "✅ Sub-Admin Login Successful!\n\n"
                        "You now have admin privileges (except changing main settings).")
    else:
        bot.send_message(message.chat.id, "❌ Invalid sub-admin credentials.")

# Remove user command
@bot.message_handler(commands=['rmvuser'])
def rmvuser_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id) or is_agent(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins/agents only.")
        return
    
    identifier = message.text.replace('/rmvuser', '').strip()
    if not identifier:
        if is_agent(user_id):
            bot.send_message(message.chat.id, 
                            "Usage:\n"
                            "/rmvuser usercode\n\n"
                            "Example:\n"
                            "/rmvuser mm-01")
        else:
            bot.send_message(message.chat.id, 
                            "Usage:\n"
                            "/rmvuser @username\n\n"
                            "Example:\n"
                            "/rmvuser nhossain123")
        return
    
    if '-' in identifier:
        user_code = identifier
        users_data = load_json(USERS_FILE)
        target_user_id = None
        username = None
        
        for uid, user_info in users_data.get("users", {}).items():
            if user_info.get('user_code') == user_code:
                target_user_id = uid
                username = user_info.get('username')
                break
        
        if not target_user_id:
            bot.send_message(message.chat.id, f"❌ User with code '{user_code}' not found.")
            return
        
        if is_agent(user_id):
            agent_code = get_agent_code_from_user_code(user_code)
            if agent_code != agent_sessions[user_id]['agent_code']:
                bot.send_message(message.chat.id, "❌ You can only remove your own users.")
                return
        
        success, result = remove_user(username)
        
        if success:
            bot.send_message(message.chat.id, f"✅ User @{username} removed from database.")
            
            try:
                bot.send_message(target_user_id, 
                               "⚠️ Your account has been removed from the system.\n\n"
                               "You will need to apply for approval again to use the bot.")
            except:
                pass
        else:
            bot.send_message(message.chat.id, f"❌ {result}")
    else:
        username = identifier.replace('@', '').strip()
        
        if is_agent(user_id):
            bot.send_message(message.chat.id, "❌ Agents must use user code to remove users. Use: /rmvuser usercode")
            return
        
        success, result = remove_user(username)
        
        if success:
            bot.send_message(message.chat.id, f"✅ User @{username} removed from database.")
            
            try:
                bot.send_message(result, 
                               "⚠️ Your account has been removed from the system.\n\n"
                               "You will need to apply for approval again to use the bot.")
            except:
                pass
        else:
            bot.send_message(message.chat.id, f"❌ {result}")

# Upload command (accounts file)
@bot.message_handler(content_types=['document'])
def handle_document(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        return
    
    if message.document:
        file_info = bot.get_file(message.document.file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        
        filename = message.document.file_name
        
        if not filename.endswith('.txt'):
            bot.reply_to(message, "❌ Please upload a .txt file")
            return
        
        filepath = os.path.join(FILES_FOLDER, filename)
        
        with open(filepath, 'wb') as new_file:
            new_file.write(downloaded_file)
        
        with open(filepath, 'r', encoding='utf-8') as f:
            lines = [line.strip() for line in f if line.strip()]
        
        bot.reply_to(message, 
                     f"✅ File uploaded successfully!\n"
                     f"📄 Filename: {filename}\n"
                     f"📊 Accounts: {len(lines)} lines\n"
                     f"📍 Saved to: {FILES_FOLDER}/")

@bot.message_handler(commands=['upload'])
def upload_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    bot.send_message(message.chat.id, 
                     "📁 Upload Accounts File\n\n"
                     "Please send me a .txt file with accounts.\n"
                     "Format:\n"
                     "username|password|cookie_data\n\n"
                     "(One account per line)\n\n"
                     "Each line will be processed individually.")

# Export command
@bot.message_handler(commands=['export'])
def export_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    if not os.path.exists(EXCEL_FILE):
        bot.send_message(message.chat.id, "❌ No results file found yet.")
        return
    
    try:
        file_size = os.path.getsize(EXCEL_FILE)
        if file_size < 1024:
            bot.send_message(message.chat.id, "📭 Excel file is empty. No data to show.")
            return
            
        try:
            df = pd.read_excel(EXCEL_FILE)
            record_count = len(df)
        except:
            record_count = 0
        
        taken_info = get_taken_info()
        
        with open(EXCEL_FILE, 'rb') as f:
            bot.send_document(message.chat.id, f, 
                            caption=f"📊 Results Excel File\n\n"
                                   f"📄 Current working file\n"
                                   f"📊 Records: {record_count} accounts\n"
                                   f"✅ Confirmed: Green background\n"
                                   f"❌ Suspended: Red background\n"
                                   f"🟡 C.Suspended: Yellow background\n"
                                   f"⚠️ Issue: Purple background\n"
                                   f"🔵 Taken: Blue background\n"
                                   f"📋 Full cookies in Input column\n"
                                   f"👤 User Code column added\n\n"
                                   f"🆕 Feature Stats:\n"
                                   f"🔵 Taken: {taken_info.get('taken', 0)}\n"
                                   f"🟢 Fresh: {taken_info.get('fresh', 0)}")
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Error sending file: {str(e)}")

# Allresult command
@bot.message_handler(commands=['allresult'])
def allresult_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    success, result = save_permanent_results()
    
    if success:
        filename = result["filename"]
        records = result["records"]
        timestamp = result["timestamp"]
        
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton("📥 Download Permanent File", callback_data=f"download_allresult_{filename}"),
            InlineKeyboardButton("📋 List All Files", callback_data="list_allresults")
        )
        
        response = f"""
✅ Successfully saved permanent results!

📁 File Details:
📄 Filename: {filename}
📊 Records: {records} accounts
⏰ Timestamp: {timestamp}

💾 Storage:
📍 Folder: all_results/
🔒 Status: Permanent (won't be deleted)

📋 Total Files: {len(list_permanent_results())}

Note: 
This file contains ALL processed accounts
and will NOT be deleted by /resetstats
        """
        
        bot.send_message(message.chat.id, response, reply_markup=keyboard)
    else:
        bot.send_message(message.chat.id, f"❌ Error saving permanent results: {result}")

# Handle allresult callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('download_allresult_') or call.data == 'list_allresults')
def handle_allresult_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    if call.data.startswith('download_allresult_'):
        filename = call.data.replace('download_allresult_', '')
        filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
        
        if os.path.exists(filepath):
            try:
                with open(filepath, 'rb') as f:
                    bot.send_document(call.message.chat.id, f, 
                                    caption=f"📊 Permanent Results File\n📄 {filename}\n🔒 Permanent storage")
                bot.answer_callback_query(call.id, "✅ File sent!")
            except Exception as e:
                bot.answer_callback_query(call.id, f"❌ Error: {str(e)}")
        else:
            bot.answer_callback_query(call.id, "❌ File not found")
    
    elif call.data == 'list_allresults':
        files = list_permanent_results()
        
        if not files:
            bot.answer_callback_query(call.id, "No permanent files found")
            bot.send_message(call.message.chat.id, "📭 No permanent result files found.")
            return
        
        response = "📋 Permanent Result Files:\n\n"
        keyboard = InlineKeyboardMarkup()
        
        for i, file_info in enumerate(files[:10]):
            filename = file_info["filename"]
            size_kb = file_info["size"] / 1024
            created = file_info["created"]
            
            response += f"{i+1}. {filename}\n"
            response += f"   📏 Size: {size_kb:.1f} KB\n"
            response += f"   📅 Created: {created}\n\n"
            
            keyboard.row(InlineKeyboardButton(f"📥 {filename}", callback_data=f"download_allresult_{filename}"))
        
        if len(files) > 10:
            response += f"\n📁 ... and {len(files) - 10} more files"
        
        response += f"\n💾 Total: {len(files)} permanent files"
        
        bot.send_message(call.message.chat.id, response, reply_markup=keyboard)
        bot.answer_callback_query(call.id, f"Found {len(files)} files")

# Broadcast command
@bot.message_handler(commands=['broadcast'])
def broadcast_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    text = message.text.replace('/broadcast', '').strip()
    if not text:
        bot.send_message(message.chat.id, 
                        "📢 Broadcast Message\n\n"
                        "Usage:\n"
                        "/broadcast your message here\n\n"
                        "Example:\n"
                        "/broadcast Server maintenance at 10 PM")
        return
    
    users_data = load_json(USERS_FILE)
    user_ids = list(users_data.get("users", {}).keys())
    
    success = 0
    failed = 0
    
    bot.send_message(message.chat.id, f"📢 Broadcasting to {len(user_ids)} users...")
    
    for uid in user_ids:
        try:
            bot.send_message(uid, f"📢 Announcement:\n\n{text}")
            success += 1
        except:
            failed += 1
    
    bot.send_message(message.chat.id, 
                     f"✅ Broadcast complete!\n"
                     f"✓ Sent to: {success} users\n"
                     f"✗ Failed: {failed}")

# Change password command
@bot.message_handler(commands=['changepassword'])
def changepassword_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    new_password = message.text.replace('/changepassword', '').strip()
    if not new_password:
        bot.send_message(message.chat.id, 
                        "🔐 Change Admin Password\n\n"
                        "Usage:\n"
                        "/changepassword new_password\n\n"
                        "Example:\n"
                        "/changepassword MyNewPass123")
        return
    
    if len(new_password) < 1:
        bot.send_message(message.chat.id, "❌ Password must be at least 1 character long.")
        return
    
    if update_admin_password(new_password):
        bot.send_message(message.chat.id, f"✅ Admin password has been changed to: {new_password}")
    else:
        bot.send_message(message.chat.id, "❌ Error changing password.")

# Delete all files command
@bot.message_handler(commands=['deleteall'])
def deleteall_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    try:
        file_count = 0
        if os.path.exists(FILES_FOLDER):
            file_count = len([f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')])
        
        if os.path.exists(FILES_FOLDER):
            shutil.rmtree(FILES_FOLDER)
            os.makedirs(FILES_FOLDER, exist_ok=True)
        
        with open(PROCESSED_ACCOUNTS_FILE, 'w') as f:
            json.dump({"processed": []}, f, indent=4)
        
        work_sessions.clear()
        account_data_store.clear()
        cooldown_timers.clear()
        
        bot.send_message(message.chat.id, f"✅ Successfully deleted {file_count} uploaded files and cleared processed accounts list.")
        
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Error deleting files: {str(e)}")

# Cancel command
@bot.message_handler(commands=['cancel'])
def cancel_command(message):
    user_id = str(message.from_user.id)
    
    if user_id in user_states:
        del user_states[user_id]
    
    if user_id in work_sessions:
        # If there's a current mail, unmark it as used
        if user_id in current_mail_store:
            current_mail = current_mail_store[user_id]
            unmark_mail_as_used(current_mail)
        
        del work_sessions[user_id]
    
    account_ids_to_remove = []
    for account_id, data in account_data_store.items():
        if data['user_id'] == user_id:
            # Unmark any mail associated with this account
            if data.get('mail'):
                unmark_mail_as_used(data['mail'])
            account_ids_to_remove.append(account_id)
    
    for account_id in account_ids_to_remove:
        del account_data_store[account_id]
    
    if user_id in cooldown_timers:
        del cooldown_timers[user_id]
    
    if user_id in current_mail_store:
        del current_mail_store[user_id]
    
    bot.send_message(message.chat.id,
                    "✅ All operations cancelled!\n\n"
                    "You have been returned to the main menu.\n"
                    "Use /start to begin again.")

# Logout command
@bot.message_handler(commands=['logout'])
def logout_command(message):
    user_id = str(message.from_user.id)
    
    if is_admin(user_id):
        admin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from admin session.")
    elif subadmin_sessions.get(user_id):
        subadmin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from sub-admin session.")
    elif is_agent(user_id):
        agent_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from agent session.")
    else:
        bot.send_message(message.chat.id, "ℹ️ You are not logged in.")

# Subadmin logout
@bot.message_handler(commands=['slogout'])
def slogout_command(message):
    user_id = str(message.from_user.id)
    
    if subadmin_sessions.get(user_id):
        subadmin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from sub-admin session.")
    else:
        bot.send_message(message.chat.id, "ℹ️ You are not logged in as sub-admin.")

# Set cooldown command
@bot.message_handler(commands=['set_cooldown'])
def set_cooldown_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    try:
        seconds = int(message.text.replace('/set_cooldown', '').strip())
        if seconds < 0:
            seconds = 0
        
        if set_cooldown_time(seconds):
            current_cooldown = get_cooldown_time()
            if seconds == 0:
                bot.send_message(message.chat.id, f"✅ Cooldown has been disabled (0 seconds)")
            else:
                bot.send_message(message.chat.id, f"✅ Cooldown set to {seconds} seconds")
    
    except ValueError:
        current_cooldown = get_cooldown_time()
        bot.send_message(message.chat.id, 
                        f"Current Cooldown: {current_cooldown} seconds\n\n"
                        "Usage:\n"
                        "/set_cooldown seconds\n\n"
                        "Examples:\n"
                        "/set_cooldown 5  (5 seconds cooldown)\n"
                        "/set_cooldown 0  (disable cooldown)\n"
                        "/set_cooldown 10 (10 seconds cooldown)")

# System status commands
@bot.message_handler(commands=['off'])
def off_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    if disable_work():
        off_notice = get_off_notice()
        
        users_data = load_json(USERS_FILE)
        user_ids = list(users_data.get("users", {}).keys())
        
        success = 0
        failed = 0
        
        for uid in user_ids:
            try:
                bot.send_message(uid, off_notice)
                success += 1
            except:
                failed += 1
        
        response = f"""
🔴 SYSTEM TURNED OFF

{off_notice}

📢 Broadcast Status:
✅ Sent to: {success} users
❌ Failed: {failed} users

💡 Users will not be able to use /work command until system is turned back on.
        """
        
        bot.send_message(message.chat.id, response)
    else:
        bot.send_message(message.chat.id, "❌ Error turning off system")

@bot.message_handler(commands=['on'])
def on_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    if enable_work():
        on_notice = get_on_notice()
        
        users_data = load_json(USERS_FILE)
        user_ids = list(users_data.get("users", {}).keys())
        
        success = 0
        failed = 0
        
        for uid in user_ids:
            try:
                bot.send_message(uid, on_notice)
                success += 1
            except:
                failed += 1
        
        response = f"""
🟢 SYSTEM TURNED ON

{on_notice}

📢 Broadcast Status:
✅ Sent to: {success} users
❌ Failed: {failed} users

💡 Users can now use /work command again.
        """
        
        bot.send_message(message.chat.id, response)
    else:
        bot.send_message(message.chat.id, "❌ Error turning on system")

@bot.message_handler(commands=['setoffnotice'])
def setoffnotice_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    notice = message.text.replace('/setoffnotice', '').strip()
    
    if not notice:
        current_notice = get_off_notice()
        bot.send_message(message.chat.id,
                        f"🔴 Current Offline Notice:\n\n{current_notice}\n\n"
                        "Usage: /setoffnotice your notice message here\n\n"
                        "Example: /setoffnotice ⚠️ System maintenance in progress. Please wait.")
        return
    
    if set_off_notice(notice):
        bot.send_message(message.chat.id, f"✅ Offline notice set:\n\n{notice}")
    else:
        bot.send_message(message.chat.id, "❌ Error setting offline notice")

@bot.message_handler(commands=['setonnotice'])
def setonnotice_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    notice = message.text.replace('/setonnotice', '').strip()
    
    if not notice:
        current_notice = get_on_notice()
        bot.send_message(message.chat.id,
                        f"🟢 Current Online Notice:\n\n{current_notice}\n\n"
                        "Usage: /setonnotice your notice message here\n\n"
                        "Example: /setonnotice ✅ System is back online! You can start working now.")
        return
    
    if set_on_notice(notice):
        bot.send_message(message.chat.id, f"✅ Online notice set:\n\n{notice}")
    else:
        bot.send_message(message.chat.id, "❌ Error setting online notice")

# Set rules command
@bot.message_handler(commands=['setrules'])
def setrules_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    if user_id in user_states:
        del user_states[user_id]
    
    current_rules = get_rules()
    
    bot.send_message(message.chat.id,
                     f"📋 Current Rules:\n\n{current_rules}\n\n"
                     "Please send the new rules (you can use multiple lines):\n"
                     "Or send /cancel to cancel.")
    
    user_states[user_id] = {'step': 'awaiting_rules'}

# Handle rules input
@bot.message_handler(func=lambda message: str(message.from_user.id) in user_states and 
                     user_states[str(message.from_user.id)]['step'] == 'awaiting_rules')
def handle_rules_input(message):
    user_id = str(message.from_user.id)
    new_rules = message.text.strip()
    
    if new_rules.lower() == '/cancel':
        del user_states[user_id]
        bot.send_message(message.chat.id, "❌ Rules update cancelled.")
        return
    
    if not new_rules:
        bot.send_message(message.chat.id, "❌ Rules cannot be empty. Please try /setrules again or /cancel to cancel.")
        return
    
    if set_rules(new_rules):
        bot.send_message(message.chat.id, "✅ Rules have been updated successfully!")
    else:
        bot.send_message(message.chat.id, "❌ Error saving rules.")
    
    if user_id in user_states:
        del user_states[user_id]

# Resetstats command
@bot.message_handler(commands=['resetstats'])
def resetstats_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    command = message.text.replace('/resetstats', '').strip()
    
    if not command:
        help_text = """
🔄 Reset Statistics - Help

📊 Emojis Legend:
✅ Confirmed (Live accounts)
❌ Suspended accounts
🟡 C.Suspended accounts
⚠️ Issue accounts
📊 Total processed accounts

Usage:
/resetstats @username           - Reset user stats
/resetstats @username full      - Reset ALL user data
/resetstats @username -live     - Reset stats, keep only LIVE accounts
/resetstats @username -suspended - Reset stats, keep only SUSPENDED accounts
/resetstats @username -c_suspended - Reset stats, keep only C.SUSPENDED accounts
/resetstats @username -issue    - Reset stats, keep only ISSUE accounts
/resetstats all                - Reset ALL user stats
/resetstats all full           - Reset ALL user stats

📝 Examples:
/resetstats nhossain123          - Reset stats for @nhossain123
/resetstats nhossain123 full     - Reset ALL data for @nhossain123
/resetstats nhossain123 -live    - Keep only live accounts, remove others
/resetstats nhossain123 -suspended - Keep only suspended accounts
/resetstats nhossain123 -issue   - Keep only issue accounts
/resetstats all                 - Reset all users' stats
/resetstats all full            - Reset ALL data for all users

⚠️ Warnings:
- Use 'full' to also clear Excel data
- This action cannot be undone!
        """
        bot.send_message(message.chat.id, help_text)
        return
    
    parts = command.split()
    
    if parts[0].lower() == 'all':
        full_reset = len(parts) > 1 and parts[1].lower() == 'full'
        
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton(f"✅ Yes, Reset All", callback_data=f"reset_all_{'full' if full_reset else 'normal'}"),
            InlineKeyboardButton("❌ No, Cancel", callback_data="reset_cancel")
        )
        
        reset_type = "FULL (including Excel data)" if full_reset else "NORMAL (stats only)"
        
        bot.send_message(message.chat.id,
                         f"⚠️ Reset ALL User Statistics\n\n"
                         f"Reset Type: {reset_type}\n\n"
                         f"This will reset ALL user statistics:\n"
                         f"- ✅ Confirmed counts\n"
                         f"- ❌ Suspended counts\n"
                         f"- 🟡 C.Suspended counts\n"
                         f"- ⚠️ Issue counts\n"
                         f"- 📈 Total processed\n"
                         f"- 📊 Excel file will be cleared\n\n"
                         f"This action cannot be undone!\n\n"
                         f"Are you sure you want to reset all statistics?",
                         reply_markup=keyboard)
        return
    
    username = parts[0].replace('@', '').strip()
    
    target_user_id = get_user_id_from_username(username.lower())
    if not target_user_id:
        bot.send_message(message.chat.id, f"❌ User @{username} not found.")
        return
    
    full_reset = len(parts) > 1 and parts[1].lower() == 'full'
    
    keep_types = []
    for part in parts[1:]:
        if part.startswith('-') and part[1:].lower() != 'full':
            keep_type = part[1:].lower()
            if keep_type in ['live', 'confirmed', 'suspended', 'c_suspended', 'c.suspended', 'issue']:
                if keep_type in ['live', 'confirmed']:
                    keep_types.append('confirmed')
                elif keep_type == 'c.suspended':
                    keep_types.append('c_suspended')
                else:
                    keep_types.append(keep_type)
    
    if full_reset:
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton(f"✅ Reset ALL Data", callback_data=f"reset_user_{username}_full"),
            InlineKeyboardButton("❌ Cancel", callback_data="reset_cancel")
        )
        
        bot.send_message(message.chat.id,
                         f"⚠️ FULL Reset User Data\n\n"
                         f"👤 User: @{username}\n\n"
                         f"This will reset ALL data for this user:\n"
                         f"- ✅ Confirmed counts\n"
                         f"- ❌ Suspended counts\n"
                         f"- 🟡 C.Suspended counts\n"
                         f"- ⚠️ Issue counts\n"
                         f"- 📈 Total processed\n"
                         f"- 📊 Excel entries will be removed\n\n"
                         f"This action cannot be undone!\n\n"
                         f"Are you sure?",
                         reply_markup=keyboard)
    
    elif not keep_types:
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton(f"✅ Reset @{username}'s Stats", callback_data=f"reset_user_{username}_all"),
            InlineKeyboardButton("❌ Cancel", callback_data="reset_cancel")
        )
        
        bot.send_message(message.chat.id,
                         f"⚠️ Reset User Statistics\n\n"
                         f"👤 User: @{username}\n\n"
                         f"This will reset ALL statistics for this user:\n"
                         f"- ✅ Confirmed counts\n"
                         f"- ❌ Suspended counts\n"
                         f"- 🟡 C.Suspended counts\n"
                         f"- ⚠️ Issue counts\n"
                         f"- 📈 Total processed\n"
                         f"- 📊 Excel entries will be removed\n\n"
                         f"This action cannot be undone!\n\n"
                         f"Are you sure?",
                         reply_markup=keyboard)
    
    elif len(keep_types) == 1:
        keep_type = keep_types[0]
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton(f"✅ Reset, Keep {keep_type}", callback_data=f"reset_user_{username}_{keep_type}"),
            InlineKeyboardButton("❌ Cancel", callback_data="reset_cancel")
        )
        
        bot.send_message(message.chat.id,
                         f"⚠️ Reset User Statistics\n\n"
                         f"👤 User: @{username}\n"
                         f"💾 Keep: {keep_type} accounts\n\n"
                         f"This will reset ALL statistics except {keep_type} accounts:\n"
                         f"- Will keep only {keep_type} accounts\n"
                         f"- Remove all other account types\n"
                         f"- Update Excel file accordingly\n\n"
                         f"This action cannot be undone!\n\n"
                         f"Are you sure?",
                         reply_markup=keyboard)
    
    else:
        keep_types_str = ', '.join(keep_types)
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton(f"✅ Reset, Keep Selected", callback_data=f"reset_user_{username}_multiple"),
            InlineKeyboardButton("❌ Cancel", callback_data="reset_cancel")
        )
        
        bot.send_message(message.chat.id,
                         f"⚠️ Reset User Statistics\n\n"
                         f"👤 User: @{username}\n"
                         f"💾 Keep: {keep_types_str}\n\n"
                         f"This will reset statistics, keeping only:\n"
                         f"- {keep_types_str} accounts\n"
                         f"- Remove all other account types\n"
                         f"- Update Excel file accordingly\n\n"
                         f"This action cannot be undone!\n\n"
                         f"Are you sure?",
                         reply_markup=keyboard)
        
        user_states[user_id] = {
            'step': 'reset_user_multiple',
            'username': username,
            'keep_types': keep_types
        }

# Reset callback handler
@bot.callback_query_handler(func=lambda call: call.data.startswith('reset_'))
def handle_reset_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    if call.data == "reset_cancel":
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text="❌ Statistics reset cancelled."
        )
        bot.answer_callback_query(call.id, "Cancelled")
        return
    
    elif call.data.startswith("reset_all_"):
        parts = call.data.split('_')
        full_reset = parts[2] == 'full' if len(parts) > 2 else False
        
        if reset_all_stats(full_reset=full_reset):
            reset_type = "FULL (including Excel data)" if full_reset else "NORMAL (stats only)"
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=f"✅ All user statistics have been reset ({reset_type}) AND Excel file has been cleared!"
            )
        else:
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text="❌ Error resetting statistics.")
        bot.answer_callback_query(call.id)
    
    elif call.data.startswith("reset_user_"):
        parts = call.data.split('_')
        if len(parts) >= 4:
            username = parts[2]
            reset_type = parts[3] if len(parts) > 3 else "all"
            
            if reset_type == "full":
                success, result = reset_user_stats(username, full_reset=True)
                
                if success:
                    response = f"""
✅ FULL Reset Complete!

👤 User: @{username}
✅ Reset ALL data including:
  - ✅ Confirmed: 0
  - ❌ Suspended: 0
  - 🟡 C.Suspended: 0
  - ⚠️ Issue: 0
  - 📊 Total: 0
  - 📊 Excel data: Removed all entries
                    """
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=response
                    )
                else:
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=f"❌ Error: {result}"
                    )
            
            elif reset_type == "all":
                success, result = reset_user_stats(username)
                
                if success:
                    response = f"""
✅ Reset Complete!

👤 User: @{username}
✅ Statistics reset to zero:
  - ✅ Confirmed: 0
  - ❌ Suspended: 0
  - 🟡 C.Suspended: 0
  - ⚠️ Issue: 0
  - 📊 Total: 0
                    """
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=response
                    )
                else:
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=f"❌ Error: {result}"
                    )
            
            elif reset_type == "multiple":
                if user_id in user_states and user_states[user_id]['step'] == 'reset_user_multiple':
                    keep_types = user_states[user_id].get('keep_types', [])
                    
                    success, result = reset_user_stats(username, keep_type="confirmed" if 'confirmed' in keep_types else None)
                    
                    if success:
                        response = f"✅ Reset stats for @{username}, keeping: {', '.join(keep_types)}\n"
                        response += "⚠️ Note: Complex filtering requires manual Excel cleanup"
                        
                        bot.edit_message_text(
                            chat_id=call.message.chat.id,
                            message_id=call.message.message_id,
                            text=response
                        )
                    else:
                        bot.edit_message_text(
                            chat_id=call.message.chat.id,
                            message_id=call.message.message_id,
                            text=f"❌ Error: {result}"
                        )
                    
                    if user_id in user_states:
                        del user_states[user_id]
            
            else:
                success, result = reset_user_stats(username, reset_type)
                
                if success:
                    response = f"""
✅ Reset Complete!

👤 User: @{username}
✅ Statistics reset, kept only {reset_type} accounts
                    """
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=response
                    )
                else:
                    bot.edit_message_text(
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        text=f"❌ Error: {result}"
                    )
            
            bot.answer_callback_query(call.id)

# Taken command
@bot.message_handler(commands=['taken'])
def taken_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    success, result = mark_taken_in_excel()
    
    if success:
        taken_count = result
        taken_info = get_taken_info()
        
        response = f"""
✅ Taken System

📊 Marking Results:
✅ Marked as Taken: {taken_count} accounts

📈 Current Status:
✅ Total Confirmed: {taken_info['total_confirmed']}
🔵 Taken: {taken_info['taken']}
🟢 Fresh: {taken_info['fresh']}

💡 Note:
Taken accounts are marked with blue color
in Excel file. Use /export to download updated file.
        """
        bot.send_message(message.chat.id, response)
    else:
        bot.send_message(message.chat.id, f"❌ Error: {result}")

# Edit command
@bot.message_handler(commands=['edit'])
def edit_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    command = message.text.replace('/edit', '').strip()
    
    if not command:
        bot.send_message(message.chat.id,
                        "📝 Edit User Statistics\n\n"
                        "Usage:\n"
                        "/edit @username field value\n\n"
                        "Available Fields:\n"
                        "• confirmed    - Confirmed accounts\n"
                        "• suspended    - Suspended accounts\n"
                        "• c_suspended  - C.Suspended accounts\n"
                        "• issue        - Issue accounts\n"
                        "• total        - Total accounts (auto-calculated)\n\n"
                        "Examples:\n"
                        "/edit nhossain123 confirmed 50\n"
                        "/edit nhossain123 suspended 10\n"
                        "/edit nhossain123 total 100")
        return
    
    parts = command.split()
    if len(parts) < 3:
        bot.send_message(message.chat.id, "❌ Invalid format. Use: /edit @username field value")
        return
    
    username = parts[0].replace('@', '').strip()
    field = parts[1].strip()
    value = parts[2].strip()
    
    success, result = edit_user_stats(username, field, value)
    
    if success:
        user_id_target = get_user_id_from_username(username.lower())
        user_stats = get_user_stats(user_id_target)
        
        if user_stats:
            response = f"""
✅ Statistics Updated Successfully!

{result}

📊 Updated Stats for @{username}:
✅ Confirmed: {user_stats.get('confirmed', 0)}
❌ Suspended: {user_stats.get('suspended', 0)}
🟡 C.Suspended: {user_stats.get('c_suspended', 0)}
⚠️ Issue: {user_stats.get('issue', 0)}
📊 Total: {user_stats.get('total', 0)}
            """
        else:
            response = f"✅ {result}"
        
        bot.send_message(message.chat.id, response)
    else:
        bot.send_message(message.chat.id, f"❌ Error: {result}")

# Limit command
@bot.message_handler(commands=['limit'])
def limit_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    command = message.text.replace('/limit', '').strip()
    
    if not command:
        limits_data = load_json(USER_LIMITS_FILE)
        
        if not limits_data:
            bot.send_message(message.chat.id, "📊 No user limits set yet.")
            return
        
        response = "📊 User Work Limits:\n\n"
        for uid, limit in limits_data.items():
            users_data = load_json(USERS_FILE)
            username = "Unknown"
            if uid in users_data.get("users", {}):
                username = users_data["users"][uid].get("username", "Unknown")
            
            user_stats = get_user_stats(uid)
            processed = user_stats.get("total", 0) if user_stats else 0
            
            status = "✅ Active" if limit == 0 or processed < limit else "🚫 Limit Reached"
            remaining = max(0, limit - processed) if limit > 0 else "∞"
            
            response += f"👤 @{username}\n"
            response += f"   🔢 Limit: {limit if limit > 0 else 'No limit'}\n"
            response += f"   📊 Processed: {processed}\n"
            response += f"   📈 Remaining: {remaining}\n"
            response += f"   🔄 Status: {status}\n\n"
        
        response += "\n💡 Usage: /limit @username limit (0 for no limit)"
        bot.send_message(message.chat.id, response)
        return
    
    parts = command.split()
    if len(parts) < 2:
        bot.send_message(message.chat.id,
                        "📝 Set User Work Limit\n\n"
                        "Usage:\n"
                        "/limit @username limit\n\n"
                        "Examples:\n"
                        "/limit nhossain123 10  - Limit to 10 accounts\n"
                        "/limit nhossain123 0   - Remove limit\n\n"
                        "Note: 0 means no limit")
        return
    
    username = parts[0].replace('@', '').strip()
    
    try:
        limit = int(parts[1].strip())
        if limit < 0:
            bot.send_message(message.chat.id, "❌ Limit cannot be negative")
            return
        
        success, result = set_user_limit(username, limit)
        
        if success:
            user_id_target = result
            
            user_stats = get_user_stats(user_id_target)
            processed = user_stats.get("total", 0) if user_stats else 0
            
            if limit == 0:
                response = f"""
✅ User Limit Updated!

👤 User: @{username}
🚫 Limit: Removed (No limit)
📊 Currently Processed: {processed}
✅ User can now process unlimited accounts
                """
            else:
                remaining = max(0, limit - processed)
                response = f"""
✅ User Limit Updated!

👤 User: @{username}
🔢 New Limit: {limit} accounts
📊 Currently Processed: {processed}
📈 Remaining: {remaining} accounts
⏳ Status: {'🚫 Limit Reached' if processed >= limit else '✅ Active'}
                """
            
            bot.send_message(message.chat.id, response)
            
            try:
                if limit == 0:
                    bot.send_message(user_id_target, 
                                   f"🎉 Your work limit has been removed!\n"
                                   f"You can now process unlimited accounts.")
                else:
                    bot.send_message(user_id_target,
                                   f"📢 Work Limit Updated\n\n"
                                   f"Your new work limit: {limit} accounts\n"
                                   f"Currently processed: {processed}\n"
                                   f"Remaining: {remaining}\n\n"
                                   f"Once you reach {limit} accounts, "
                                   f"you won't be able to process more.")
            except:
                pass
        else:
            bot.send_message(message.chat.id, f"❌ Error: {result}")
    
    except ValueError:
        bot.send_message(message.chat.id, "❌ Limit must be a number")

# Allstats command
@bot.message_handler(commands=['allstats'])
def allstats_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    users_data = load_json(USERS_FILE)
    users_dict = users_data.get("users", {})
    
    if not users_dict:
        bot.send_message(message.chat.id, "❌ No users found.")
        return
    
    users_by_agent = {}
    agentless_users = []
    
    for uid, stats in users_dict.items():
        user_code = stats.get('user_code', 'Unknown')
        if '-' in user_code:
            agent_code = user_code.split('-')[0]
            if agent_code not in users_by_agent:
                users_by_agent[agent_code] = []
            users_by_agent[agent_code].append((uid, stats))
        else:
            agentless_users.append((uid, stats))
    
    users_list = []
    total_confirmed = 0
    total_suspended = 0
    total_c_suspended = 0
    total_issue = 0
    total_all = 0
    banned_users = []
    pending_approvals_count = len(get_pending_approvals())
    
    for agent_code, agent_users in users_by_agent.items():
        agent_users.sort(key=lambda x: x[1].get('user_code', ''))
        
        for uid, stats in agent_users:
            username = stats.get('username', 'Unknown')
            user_code = stats.get('user_code', 'Unknown')
            confirmed = stats.get('confirmed', 0)
            suspended = stats.get('suspended', 0)
            c_suspended = stats.get('c_suspended', 0)
            issue = stats.get('issue', 0)
            total = stats.get('total', 0)
            
            is_banned = uid in users_data.get("banned", [])
            status_symbol = "🚫" if is_banned else "✅"
            
            limit = get_user_limit(uid)
            limit_text = f" | 🚫 Limit: {limit}" if limit > 0 else ""
            
            user_entry = f"{status_symbol} {user_code} (@{username})\n"
            user_entry += f"   ✅ {confirmed} | ❌ {suspended} | 🟡 {c_suspended} | ⚠️ {issue} | 📊 {total}"
            
            user_entry += limit_text
            
            users_list.append(user_entry)
            
            if is_banned:
                banned_users.append(f"@{username}")
            
            total_confirmed += confirmed
            total_suspended += suspended
            total_c_suspended += c_suspended
            total_issue += issue
            total_all += total
    
    for uid, stats in agentless_users:
        username = stats.get('username', 'Unknown')
        user_code = stats.get('user_code', 'Unknown')
        confirmed = stats.get('confirmed', 0)
        suspended = stats.get('suspended', 0)
        c_suspended = stats.get('c_suspended', 0)
        issue = stats.get('issue', 0)
        total = stats.get('total', 0)
        
        is_banned = uid in users_data.get("banned", [])
        status_symbol = "🚫" if is_banned else "✅"
        
        limit = get_user_limit(uid)
        limit_text = f" | 🚫 Limit: {limit}" if limit > 0 else ""
        
        user_entry = f"{status_symbol} {user_code} (@{username})\n"
        user_entry += f"   ✅ {confirmed} | ❌ {suspended} | 🟡 {c_suspended} | ⚠️ {issue} | 📊 {total}"
        
        user_entry += limit_text
        
        users_list.append(user_entry)
        
        if is_banned:
            banned_users.append(f"@{username}")
        
        total_confirmed += confirmed
        total_suspended += suspended
        total_c_suspended += c_suspended
        total_issue += issue
        total_all += total
    
    cooldown_time = get_cooldown_time()
    
    taken_info = get_taken_info()
    
    system_status = get_system_status()
    work_enabled = system_status.get("work_enabled", True)
    system_status_text = "🟢 ONLINE" if work_enabled else "🔴 OFFLINE"
    
    mail_stats = get_mail_stats()
    
    agents_stats = get_all_agents_stats()
    
    summary = f"""
📊 ALL USER STATS

📈 Emojis Legend:
✅ Confirmed/Live accounts
❌ Suspended accounts  
🟡 C.Suspended accounts
⚠️ Issue accounts
📊 Total processed accounts
🚫 User limit
✅ Active user
🚫 Banned user

👥 User Overview:
✅ Approved Users: {len(users_dict)}
⏳ Pending Approvals: {pending_approvals_count}
✅ Active Users: {len(users_dict) - len(banned_users)}
🚫 Banned Users: {len(banned_users)}
👥 Agents: {len(agents_stats)}

📈 Total Performance:
✅ Total Confirmed: {total_confirmed}
❌ Total Suspended: {total_suspended}
🟡 Total C.Suspended: {total_c_suspended}
⚠️ Total Issue: {total_issue}
📊 Total Processed: {total_all}

🆕 Feature Stats:
🔵 Taken Accounts: {taken_info.get('taken', 0)}
🟢 Fresh Accounts: {taken_info.get('fresh', 0)}
📧 Available Mails: {mail_stats['available']}

⏰ System Settings:
Cooldown: {cooldown_time} seconds
🔍 Check Interval: {CHECK_INTERVAL} seconds
🔌 System Status: {system_status_text}
    """
    
    if banned_users:
        summary += f"\n\n🚫 Banned Users:\n" + "\n".join(banned_users[:10])
        if len(banned_users) > 10:
            summary += f"\n... and {len(banned_users) - 10} more"
    
    bot.send_message(message.chat.id, summary)
    
    if agents_stats:
        agent_summary = "\n📊 Agent Summary:\n"
        for agent in agents_stats:
            agent_summary += f"🔢 {agent['agent_code']}: {agent['total_users']} users, {agent['total_processed']} processed\n"
        
        bot.send_message(message.chat.id, agent_summary)
    
    user_stats_text = "📋 Individual User Stats (Grouped by Agent):\n\n"
    for i, user_stat in enumerate(users_list):
        if len(user_stats_text + user_stat + "\n\n") > 4000:
            bot.send_message(message.chat.id, user_stats_text)
            user_stats_text = ""
        user_stats_text += user_stat + "\n\n"
    
    if user_stats_text:
        bot.send_message(message.chat.id, user_stats_text)

# ========== MAIN ==========

if __name__ == "__main__":
    print("🚀 Bot is starting...")
    print(f"🔐 Default admin password: {get_admin_password()}")
    print(f"👑 Admin username: {ADMIN_USERNAME}")
    init_files()
    print("📁 Data files initialized")
    print("📂 Folders created")
    print(f"📊 Loaded {len(username_to_id)} username mappings")
    print("🎨 Excel styling initialized")
    print("📋 Rules system initialized")
    print("👥 Approval system initialized")
    print("🔍 Background UID checker started")
    print("👨‍💼 Sub-admin system initialized")
    print("💾 All results folder created")
    print(f"⏰ Cooldown system initialized: {get_cooldown_time()} seconds")
    
    system_status = get_system_status()
    work_enabled = system_status.get("work_enabled", True)
    print(f"🔌 System status: {'🟢 ONLINE' if work_enabled else '🔴 OFFLINE'}")
    
    print("🆕 Features initialized:")
    print("   📋 Copyable username/password/email in work")
    print("   🔵 Taken system")
    print("   🔍 Account checking system")
    print("   📈 User work limits")
    print("   ✏️ Edit user statistics")
    print("   🔌 System on/off control")
    print("   📢 Custom on/off notices")
    print("   📧 Mail system with auto-assignment")
    print("   👥 Agent system with hierarchical structure")
    print("   🔍 Enhanced check command (username/code/all)")
    print("   📊 Agent statistics and management")
    print(f"   🔍 Check interval: {CHECK_INTERVAL} seconds")
    print("   🗑️  Clearupload command for file management")
    print("   📦 /stock command added")
    
    if os.path.exists(EXCEL_FILE):
        print(f"📊 Excel file exists: {EXCEL_FILE} ({os.path.getsize(EXCEL_FILE)} bytes)")
    else:
        print("❌ Excel file not created!")
    
    print("🔄 Deleting any existing webhook...")
    try:
        bot.delete_webhook()
        print("✅ Webhook deleted successfully")
        time.sleep(1)
    except Exception as e:
        print(f"⚠️ Could not delete webhook: {e}")
    
    print("🤖 Bot is running...")
    
    while True:
        try:
            bot.polling(none_stop=True, interval=2, timeout=30)
        except Exception as e:
            print(f"❌ Bot error: {e}")
            print("🔄 Restarting bot in 10 seconds...")
            time.sleep(10)