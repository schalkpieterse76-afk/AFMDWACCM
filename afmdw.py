#!/usr/bin/env python3
"""
AFMDW Accommodation Management System - Version 16 COMPLETE
Air Force Museum Development Wing
Swartkop Air Force Base, South Africa

COMPLETE FEATURES:
- Custom AFMDW logo on Login, Main GUI, Jobcard UI, and PDFs
- Special Booking Checkbox (meals included in special rate)
- Bucanneer Buildings (84 beds across 9 buildings)
- Bungalow Numbers (48 beds across 16 units)
- Tented Accommodation with custom rates
- 50 Man Tab support
- Live room availability with period filtering
- DEFECT badges for rooms with open jobcards
- Dropdown calendars for all date fields
- Digital clock with safety checks
- Calendar widget
- Complete email system with keyring
- PDF generation with custom logo
- Jobcard management with logo
- User management
- Monthly reports
- Import/Export

ALL FIXES APPLIED:
- Custom AFMDW logo integration
- Safe attribute access in availability refresh
- Improved date range overlap logic
- Enhanced error handling in logo creation
- Better date validation and type checking
- Email attachment safety checks
- Container initialization safety
"""

import os
import sys
import json
import csv
import uuid
import re
import hashlib
import smtplib
import ssl
import base64
import io
from datetime import datetime, date, timedelta
from typing import Dict, List, Optional, Any, Tuple
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

# Optional imports
try:
    from tkcalendar import Calendar, DateEntry
except ImportError:
    Calendar = None
    DateEntry = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
except ImportError:
    Workbook = None
    Font = None
    PatternFill = None
    Alignment = None
    Border = None
    Side = None
    BarChart = None
    Reference = None

try:
    from reportlab.pdfgen import canvas as pdf_canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.platypus import Image as RLImage
except ImportError:
    pdf_canvas = None
    A4 = None
    ImageReader = None
    RLImage = None

try:
    from PIL import Image, ImageTk, ImageDraw
except ImportError:
    Image = None
    ImageTk = None
    ImageDraw = None

try:
    import keyring
    KEYRING_AVAILABLE = True
except ImportError:
    KEYRING_AVAILABLE = False


# ===== CONSTANTS =====
BEDS_PER_ROOMTYPE = {
    "Rooivalk A-Class": 3,
    "Impala Class-A": 3,
    "Hercules B-Class": 4,
    "Bosbok B-Class": 4,
    "Puma B-Class": 4,
    "Augusta B-Class": 4,
    "Grippen C-Class": 9,
    "Hawk C-Class": 9,
    "Bucanneer": 84,
    "Havard": 2,
    "Mirage": 4,
    "Bungalow": 48,
    "50 Man Tab": 50,
    "Tented Accommodation": 0
}

ROOM_TO_CLASS = {
    "Rooivalk A-Class": "A",
    "Impala Class-A": "A",
    "Hercules B-Class": "B",
    "Bosbok B-Class": "B",
    "Puma B-Class": "B",
    "Augusta B-Class": "B",
    "Grippen C-Class": "C",
    "Hawk C-Class": "C",
    "Bucanneer": "Other",
    "Havard": "Other",
    "Mirage": "Other",
    "Bungalow": "Other",
    "50 Man Tab": "Other",
    "Tented Accommodation": "Tented"
}

TARIFFS = {
    "normal": {
        "A": {"with_meals": 170.0, "without": 160.0},
        "B": {"with_meals": 148.0, "without": 138.0},
        "C": {"with_meals": 117.0, "without": 107.0},
        "Other": {"with_meals": 31.0, "without": 21.0},
        "Tented": {"with_meals": 0.0, "without": 0.0}
    },
    "sport": {
        "A": {"with_meals": 218.0, "without": 160.0},
        "B": {"with_meals": 195.0, "without": 138.0},
        "C": {"with_meals": 165.0, "without": 107.0},
        "Other": {"with_meals": 21.0, "without": 21.0},
        "standard": {"with_meals": 79.0, "without": 21.0},
        "Tented": {"with_meals": 0.0, "without": 0.0}
    }
}

SPOUSE_PER_DAY_WITH_MEALS = 31.0
SPOUSE_PER_DAY_WITHOUT_MEALS = 21.0
SPECIAL_REQUEST_PRICE_SPORT_GROUP = 58.0
CARAVAN_STAND_PRICE = 21.0
CASUAL_BREAKFAST_PRICE = 37.0

BUCANNEER_NUMBERS = [
    "30A", "30B", "33A", "33B", "34A", "34B", "35A", "35B", "36B"
]

BUNGALOW_NUMBERS = [
    "1", "2", "3", "4", "5", "6", "7", "8",
    "9", "10", "11", "12", "13", "14", "15", "16"
]

# File paths
BOOKINGS_DIR = os.path.join(os.getcwd(), "data")
BOOKINGS_FILE = os.path.join(BOOKINGS_DIR, "bookings.json")
BOOKED_OUT_FILE = os.path.join(BOOKINGS_DIR, "booked_out.json")
USERS_FILE = os.path.join(BOOKINGS_DIR, "users.json")
EMAIL_CONFIG_FILE = os.path.join(BOOKINGS_DIR, "email_config.json")
EMAIL_LOG_FILE = os.path.join(BOOKINGS_DIR, "email_log.json")
JOBCARDS_FILE = os.path.join(BOOKINGS_DIR, "jobcards.json")
JOBCARD_CATS_FILE = os.path.join(BOOKINGS_DIR, "jobcard_categories.json")
REPORTS_DIR = os.path.join(os.getcwd(), "reports")
LOGO_PATH = os.path.join(os.getcwd(), "resources", "afmdw_logo.png")
LOGO_SMALL_PATH = os.path.join(os.getcwd(), "resources", "afmdw_logo_small.png")

os.makedirs(BOOKINGS_DIR, exist_ok=True)
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(os.path.join(os.getcwd(), "resources"), exist_ok=True)

DEFAULT_EMAIL_CONFIG = {
    "outgoing": {"host": "smtp.gmail.com", "port": 465, "use_ssl": True, "auth_required": True},
    "incoming": {"host": "imap.gmail.com", "port": 993, "use_ssl": True, "protocol": "imap"},
    "username": "",
    "password": "",
    "from_address": "",
    "use_same_credentials_for_outgoing": True,
    "notifications": {
        "success": "Mail sent successfully to {recipient}",
        "failure": "Mail send failed to {recipient}: {error}",
        "bookout_window_days": 2
    }
}


# ===== LOGO CREATION AND MANAGEMENT =====
def create_afmdw_logo():
    """Create AFMDW logo files from default design"""
    try:
        if not Image or not ImageDraw:
            return False
        
        # Create resources directory
        os.makedirs(os.path.dirname(LOGO_PATH), exist_ok=True)
        
        # Only create if doesn't exist
        if not os.path.exists(LOGO_PATH):
            # Create default AFMDW-style shield logo
            img = Image.new('RGBA', (400, 400), color=(255, 255, 255, 0))
            draw = ImageDraw.Draw(img)
            
            # Shield shape (blue background)
            shield_points = [
                (50, 100), (200, 50), (350, 100),
                (350, 250), (200, 380), (50, 250)
            ]
            draw.polygon(shield_points, fill='#003366', outline='#B8860B')
            
            # White quill/pen symbol (simplified)
            draw.line([(150, 120), (180, 280)], fill='white', width=12)
            draw.line([(180, 280), (220, 280)], fill='white', width=12)
            
            # Motto banner
            draw.rectangle([(70, 320), (330, 360)], fill='#B8860B', outline='#003366')
            
            # Save main logo
            img.save(LOGO_PATH, 'PNG')
            
            # Create small version (100x100)
            img_small = img.resize((100, 100), Image.Resampling.LANCZOS)
            img_small.save(LOGO_SMALL_PATH, 'PNG')
            
            print("✓ AFMDW logos created successfully")
        
        return True
        
    except Exception as e:
        print(f"⚠ Could not create logo: {e}")
        return False


def get_logo_image(size='large'):
    """Get logo as PIL Image object"""
    try:
        if not Image:
            return None
        
        logo_path = LOGO_PATH if size == 'large' else LOGO_SMALL_PATH
        
        if os.path.exists(logo_path):
            return Image.open(logo_path)
        else:
            create_afmdw_logo()
            if os.path.exists(logo_path):
                return Image.open(logo_path)
        
        return None
    except:
        return None


# ===== UTILITY FUNCTIONS =====
def load_json(path: str, default=None):
    """Load JSON file with error handling"""
    if default is None:
        default = []
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"Warning: Could not load {path}: {e}")
        return default


def save_json(path: str, data):
    """Save JSON file with error handling"""
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        return True
    except Exception as e:
        print(f"Error saving {path}: {e}")
        return False


def hash_password(password: str) -> str:
    """Hash password using SHA-256"""
    return hashlib.sha256(password.encode('utf-8')).hexdigest()


def is_valid_email_address(email: str) -> bool:
    """Validate email address format"""
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(pattern, email) is not None


def open_file(path: str):
    """Open file with system default application"""
    try:
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')
    except Exception as e:
        print(f"Error opening file: {e}")


def print_file(path: str):
    """Print file (platform-specific)"""
    try:
        if sys.platform == "win32":
            os.startfile(path, "print")
        elif sys.platform == "darwin":
            os.system(f'lpr "{path}"')
        else:
            os.system(f'lpr "{path}"')
    except Exception as e:
        print(f"Error printing file: {e}")


def keyring_get_password(username: str, service: str) -> Optional[str]:
    """Get password from system keyring"""
    if not KEYRING_AVAILABLE:
        return None
    try:
        return keyring.get_password(service, username)
    except Exception:
        return None


def keyring_set_password(username: str, service: str, password: str) -> bool:
    """Set password in system keyring"""
    if not KEYRING_AVAILABLE:
        return False
    try:
        keyring.set_password(service, username, password)
        return True
    except Exception:
        return False


def _normalize_addresses(addr_str: str) -> List[str]:
    """Normalize email addresses from comma/semicolon separated string"""
    if not addr_str:
        return []
    cleaned = addr_str.replace(";", ",")
    return [a.strip() for a in cleaned.split(",") if a.strip()]


def send_email_and_log(email_config: dict, from_addr: Optional[str], to_list: List[str],
                       cc_list: List[str], bcc_list: List[str], subject: str, body: str,
                       attachments: List[str], booking_id: Optional[str], sent_by: str) -> Tuple[bool, Optional[str]]:
    """Send email and log the result"""
    all_recipients = to_list + cc_list + bcc_list
    
    try:
        msg = MIMEMultipart()
        msg["From"] = from_addr or email_config.get("from_address") or email_config.get("username")
        msg["To"] = ", ".join(to_list)
        if cc_list:
            msg["Cc"] = ", ".join(cc_list)
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain"))
        
        for attach_path in attachments:
            if os.path.exists(attach_path):
                try:
                    with open(attach_path, "rb") as f:
                        part = MIMEBase("application", "octet-stream")
                        part.set_payload(f.read())
                    encoders.encode_base64(part)
                    part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(attach_path)}")
                    msg.attach(part)
                except Exception:
                    pass
        
        cfg = email_config.get("outgoing", {})
        username = email_config.get("username", "")
        password = email_config.get("password", "")
        
        if not password and KEYRING_AVAILABLE:
            password = keyring_get_password(username, cfg.get("host", ""))
        
        context = ssl.create_default_context()
        
        if cfg.get("use_ssl", True):
            with smtplib.SMTP_SSL(cfg.get("host"), cfg.get("port", 465), context=context) as server:
                if cfg.get("auth_required", True):
                    server.login(username, password)
                server.sendmail(msg["From"], all_recipients, msg.as_string())
        else:
            with smtplib.SMTP(cfg.get("host"), cfg.get("port", 587)) as server:
                server.starttls(context=context)
                if cfg.get("auth_required", True):
                    server.login(username, password)
                server.sendmail(msg["From"], all_recipients, msg.as_string())
        
        log_entry = {
            "timestamp": datetime.utcnow().isoformat(),
            "booking_id": booking_id,
            "from": msg["From"],
            "to": to_list,
            "cc": cc_list,
            "bcc": bcc_list,
            "subject": subject,
            "status": "success",
            "sent_by": sent_by
        }
        
        log_data = load_json(EMAIL_LOG_FILE, [])
        log_data.append(log_entry)
        save_json(EMAIL_LOG_FILE, log_data)
        
        return True, None
    except Exception as e:
        log_entry = {
            "timestamp": datetime.utcnow().isoformat(),
            "booking_id": booking_id,
            "from": from_addr or email_config.get("from_address"),
            "to": to_list,
            "cc": cc_list,
            "bcc": bcc_list,
            "subject": subject,
            "status": "failure",
            "error": str(e),
            "sent_by": sent_by
        }
        
        log_data = load_json(EMAIL_LOG_FILE, [])
        log_data.append(log_entry)
        save_json(EMAIL_LOG_FILE, log_data)
        
        return False, str(e)


# ===== PDF GENERATION WITH CUSTOM LOGO =====
def generate_booking_pdf_form(booking: dict, charge_info: dict, output_path: str):
    """
    Generates a booking PDF with CUSTOM AFMDW LOGO and branding
    Includes support for Tented Accommodation, Bucanneer buildings, and SPECIAL BOOKING CHECKBOX
    """
    if not pdf_canvas:
        raise RuntimeError("reportlab not installed")
    
    c = pdf_canvas.Canvas(output_path, pagesize=A4)
    width, height = A4
    
    # ===== HEADER WITH CUSTOM AFMDW LOGO =====
    logo_added = False
    
    # Try to add custom AFMDW logo
    if os.path.exists(LOGO_PATH) and ImageReader:
        try:
            c.drawImage(
                LOGO_PATH,
                width - 130,
                height - 130,
                width=100,
                height=100,
                preserveAspectRatio=True,
                mask='auto'
            )
            logo_added = True
        except Exception as e:
            print(f"Logo error: {e}")
    
    # AFMDW Header Text (Left side)
    c.setFillColorRGB(0, 0.2, 0.6)  # SAAF Blue
    c.setFont("Helvetica-Bold", 20)
    c.drawString(50, height - 50, "AFMDW")
    
    c.setFont("Helvetica", 12)
    c.drawString(50, height - 70, "Air Force Museum Development Wing")
    
    c.setFont("Helvetica-Oblique", 9)
    c.setFillColorRGB(0.85, 0.65, 0.13)  # Gold
    c.drawString(50, height - 85, "Semper Alta Pete - Always Aim High")
    
    # Reset color
    c.setFillColorRGB(0, 0, 0)
    
    # Horizontal line
    c.setStrokeColorRGB(0, 0.2, 0.6)
    c.setLineWidth(2)
    c.line(50, height - 95, width - 50, height - 95)
    
    # Document title
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, height - 120, "ACCOMMODATION BOOKING CONFIRMATION")
    
    y = height - 160
    
    # ===== GUEST INFORMATION =====
    c.setFont("Helvetica-Bold", 12)
    c.setFillColorRGB(0, 0.2, 0.6)
    c.drawString(50, y, "GUEST INFORMATION")
    c.setFillColorRGB(0, 0, 0)
    y -= 5
    c.setLineWidth(1)
    c.line(50, y, 250, y)
    y -= 20
    
    c.setFont("Helvetica", 10)
    guest_fields = [
        ("Name", "name"),
        ("Force No", "force_no"),
        ("Authority No", "authority_number"),
        ("Unit", "unit"),
        ("Rank", "rank"),
        ("Phone", "phone"),
        ("Email", "email")
    ]
    
    for label, key in guest_fields:
        c.drawString(50, y, f"{label}:")
        c.drawString(150, y, str(booking.get(key, '')))
        y -= 18
    
    y -= 10
    
    # ===== BOOKING DETAILS =====
    c.setFont("Helvetica-Bold", 12)
    c.setFillColorRGB(0, 0.2, 0.6)
    c.drawString(50, y, "BOOKING DETAILS")
    c.setFillColorRGB(0, 0, 0)
    y -= 5
    c.line(50, y, 250, y)
    y -= 20
    
    c.setFont("Helvetica", 10)
    
    room_type = booking.get('room_type', '')
    
    # SPECIAL BOOKING CHECKBOX DISPLAY - MEALS INCLUDED
    if booking.get('special_booking_enabled', False):
        c.drawString(50, y, "Room Type:")
        c.drawString(200, y, room_type)
        y -= 18
        c.setFont("Helvetica-Bold", 10)
        c.drawString(50, y, "Special Booking:")
        c.setFont("Helvetica", 10)
        c.drawString(200, y, "YES (Custom Rate)")
        y -= 18
        special_rate = booking.get('special_booking_rate', 0)
        if special_rate:
            c.setFont("Helvetica-Bold", 10)
            c.drawString(50, y, "Rate:")
            c.setFont("Helvetica", 10)
            c.drawString(200, y, f"R{special_rate:.2f} per night")
            y -= 18
            c.drawString(50, y, "Meals:")
            c.setFont("Helvetica-Bold", 10)
            c.drawString(200, y, "INCLUDED in special rate")
            c.setFont("Helvetica", 10)
            y -= 18
    
    # TENTED ACCOMMODATION DISPLAY
    elif room_type == 'Tented Accommodation' or booking.get('special_request') == 'Tented accommodation':
        c.drawString(50, y, "Accommodation Type:")
        c.drawString(200, y, "Tented Accommodation")
        y -= 18
        tented_rate = booking.get('tented_rate_per_person_per_day', 0)
        if tented_rate:
            c.setFont("Helvetica-Bold", 10)
            c.drawString(50, y, "Rate:")
            c.setFont("Helvetica", 10)
            c.drawString(200, y, f"R{tented_rate:.2f} per person per day")
            y -= 18
    
    # STANDARD ROOM TYPES
    else:
        c.drawString(50, y, "Room Type:")
        c.drawString(200, y, room_type)
        y -= 18
        
        # BUCANNEER NUMBER DISPLAY
        if room_type == 'Bucanneer':
            c.drawString(50, y, "Bucanneer Building:")
            c.drawString(200, y, booking.get('bucanneer_number', 'N/A'))
            y -= 18
        
        # BUNGALOW NUMBER DISPLAY
        if room_type == 'Bungalow':
            c.drawString(50, y, "Bungalow Number:")
            c.drawString(200, y, booking.get('bungalow_number', 'N/A'))
            y -= 18
    
    booking_details = [
        ("From", booking.get('from_date', '')),
        ("To", booking.get('to_date', '')),
        ("Days", str(charge_info.get('days', 0))),
        ("Occupants", str(booking.get('occupants', 0))),
        ("Spouse", "Yes" if booking.get('spouse', False) else "No")
    ]
    
    for label, value in booking_details:
        c.drawString(50, y, f"{label}:")
        c.drawString(200, y, value)
        y -= 18
    
    if booking.get('spouse', False):
        meals_text = "With meals (R31/day)" if booking.get('spouse_meals_option') == "with_meals" else "Without meals (R21/day)"
        c.drawString(50, y, "Spouse Meals:")
        c.drawString(200, y, meals_text)
        y -= 18
    
    if booking.get("casual_breakfast", False):
        c.drawString(50, y, "Casual breakfast:")
        c.drawString(200, y, f"R{CASUAL_BREAKFAST_PRICE:.2f}/person/day")
        y -= 18
    
    # Only show meals option for non-special booking
    if not booking.get('special_booking_enabled', False):
        c.drawString(50, y, "Meals Included:")
        c.drawString(200, y, "Yes" if booking.get('meals', True) else "No")
        y -= 18
    
    c.drawString(50, y, "Context:")
    c.drawString(200, y, booking.get('context', 'normal').title())
    y -= 30
    
    # ===== CHARGES =====
    c.setFont("Helvetica-Bold", 12)
    c.setFillColorRGB(0, 0.2, 0.6)
    c.drawString(50, y, "CHARGES")
    c.setFillColorRGB(0, 0, 0)
    y -= 5
    c.line(50, y, 250, y)
    y -= 20
    
    c.setFont("Helvetica", 10)
    
    # SPECIAL BOOKING CHECKBOX CHARGES
    if booking.get('special_booking_enabled', False):
        if booking.get('special_booking_rate'):
            c.drawString(50, y, "Special rate per night:")
            c.drawString(300, y, f"R{booking.get('special_booking_rate', 0):.2f}")
            y -= 18
    
    # TENTED ACCOMMODATION CHARGES
    elif room_type == 'Tented Accommodation' or booking.get('special_request') == 'Tented accommodation':
        if booking.get('tented_rate_per_person_per_day'):
            c.drawString(50, y, "Tented rate per person per day:")
            c.drawString(300, y, f"R{booking.get('tented_rate_per_person_per_day', 0):.2f}")
            y -= 18
    
    # STANDARD CHARGES
    else:
        c.drawString(50, y, "Per person per day (base):")
        c.drawString(300, y, f"R{charge_info.get('per_person_per_day', 0):.2f}")
        y -= 18
    
    if charge_info.get('casual_breakfast_per_person', 0) > 0:
        c.drawString(50, y, "Casual breakfast per person/day:")
        c.drawString(300, y, f"R{charge_info.get('casual_breakfast_per_person', 0):.2f}")
        y -= 18
    
    if charge_info.get('sport_charge_mode'):
        mode_text = "per group" if charge_info['sport_charge_mode'] == 'per_group' else "per person"
        rate = charge_info.get('special_per_booking_per_day' if charge_info['sport_charge_mode'] == 'per_group' else 'special_per_person_extra', 0)
        c.drawString(50, y, f"Sport Standard Rate ({mode_text}):")
        c.drawString(300, y, f"R{rate:.2f}/day")
        y -= 18
    
    if booking.get('spouse', False):
        c.drawString(50, y, "Spouse per day:")
        c.drawString(300, y, f"R{charge_info.get('spouse_per_day', 0):.2f}")
        y -= 18
    
    if charge_info.get('diet_total_per_day', 0) > 0:
        c.drawString(50, y, f"Diet per day (x{charge_info.get('diet_recipients', 0)}):")
        c.drawString(300, y, f"R{charge_info.get('diet_total_per_day', 0):.2f}")
        y -= 18
    
    y -= 10
    
    # ===== TOTAL =====
    c.setFillColorRGB(0, 0.2, 0.6)
    c.setFont("Helvetica-Bold", 14)
    c.drawString(50, y, "TOTAL AMOUNT:")
    c.drawString(300, y, f"R {charge_info.get('total_stay', 0):.2f}")
    
    # ===== FOOTER WITH LOGO REFERENCE =====
    c.setFillColorRGB(0.5, 0.5, 0.5)
    c.setFont("Helvetica", 8)
    footer_y = 50
    c.drawString(50, footer_y, "Air Force Museum Development Wing • Swartkop Air Force Base • South Africa")
    c.drawString(50, footer_y - 12, "Email: domainadmin@afmdw.co.za • Website: www.afmdw.co.za")
    c.drawString(50, footer_y - 24, "Semper Alta Pete - Always Aim High")
    
    c.save()


def generate_jobcard_pdf(jobcard: dict, output_path: str):
    """Generate jobcard PDF with CUSTOM LOGO"""
    if not pdf_canvas:
        raise RuntimeError("reportlab not installed")
    
    c = pdf_canvas.Canvas(output_path, pagesize=A4)
    width, height = A4
    
    # ===== HEADER WITH CUSTOM AFMDW LOGO =====
    if os.path.exists(LOGO_PATH) and ImageReader:
        try:
            c.drawImage(
                LOGO_PATH,
                width - 130,
                height - 130,
                width=100,
                height=100,
                preserveAspectRatio=True,
                mask='auto'
            )
        except Exception:
            pass
    
    # Header
    c.setFont("Helvetica-Bold", 16)
    c.setFillColorRGB(0, 0.2, 0.6)
    c.drawString(50, height - 50, "AFMDW JOBCARD")
    
    c.setFont("Helvetica", 10)
    c.setFillColorRGB(0, 0, 0)
    y = height - 100
    
    fields = [
        ("Jobcard Number", "jobcard_number"),
        ("Room Type", "room_type"),
        ("Created At", "created_at"),
        ("Force No", "force_no"),
        ("Rank", "rank"),
        ("Fault Category", "fault_category"),
        ("Fault Description", "fault_description"),
        ("Recipient Name", "recipient_name"),
        ("Recipient Force No", "recipient_force_no"),
        ("Recipient Rank", "recipient_rank"),
        ("Status", lambda j: "Open" if j.get("open", False) else "Closed")
    ]
    
    for label, key in fields:
        c.drawString(50, y, f"{label}:")
        if callable(key):
            value = key(jobcard)
        else:
            value = str(jobcard.get(key, ''))
        c.drawString(200, y, value)
        y -= 20
    
    c.save()


# ===== SIGNATURE CANVAS =====
class SignatureCanvas(tk.Canvas):
    def __init__(self, parent, width=300, height=100, bg="white"):
        super().__init__(parent, width=width, height=height, bg=bg, relief="sunken", borderwidth=2)
        self.bind("<B1-Motion>", self.draw)
        self.bind("<ButtonRelease-1>", lambda e: None)
        self.old_x = None
        self.old_y = None
        self.signature_data = []

    def draw(self, event):
        if self.old_x and self.old_y:
            self.create_line(self.old_x, self.old_y, event.x, event.y, width=2, fill="blue", capstyle="round", smooth=True)
            self.signature_data.append((self.old_x, self.old_y, event.x, event.y))
        self.old_x = event.x
        self.old_y = event.y

    def clear(self):
        self.delete("all")
        self.signature_data = []
        self.old_x = None
        self.old_y = None

    def get_signature(self):
        return self.signature_data


# ===== JOBCARD MANAGER =====
class JobcardManager:
    def __init__(self):
        self.jobcards: List[dict] = load_json(JOBCARDS_FILE, [])
        self.fault_categories: List[str] = load_json(JOBCARD_CATS_FILE, [
            "Plumbing", "Electrical", "HVAC", "Structural", "Furniture", "Painting", "Flooring", "Other"
        ])

    def persist(self):
        save_json(JOBCARDS_FILE, self.jobcards)
        save_json(JOBCARD_CATS_FILE, self.fault_categories)

    def create_jobcard(self, data: dict) -> dict:
        jc_id = str(uuid.uuid4())
        jc_num = f"JC-{datetime.now().strftime('%Y%m%d')}-{len(self.jobcards) + 1:04d}"
        jc = {
            "id": jc_id,
            "jobcard_number": jc_num,
            "room_type": data.get("room_type", ""),
            "reignited": data.get("reignited", False),
            "reignited_by_name": data.get("reignited_by_name", ""),
            "force_no": data.get("force_no", ""),
            "rank": data.get("rank", ""),
            "fault_category": data.get("fault_category", ""),
            "created_at": data.get("created_at", datetime.utcnow().isoformat()),
            "closed_at": data.get("closed_at"),
            "due_date": data.get("due_date", ""),
            "fault_description": data.get("fault_description", ""),
            "recipient_name": data.get("recipient_name", ""),
            "recipient_force_no": data.get("recipient_force_no", ""),
            "recipient_rank": data.get("recipient_rank", ""),
            "signed_off": data.get("signed_off", False),
            "signed_off_by": data.get("signed_off_by", ""),
            "open": data.get("open", True)
        }
        self.jobcards.append(jc)
        self.persist()
        return jc

    def update_jobcard(self, jc_id: str, data: dict) -> bool:
        for jc in self.jobcards:
            if jc.get("id") == jc_id:
                jc.update(data)
                self.persist()
                return True
        return False

    def get_jobcard(self, jc_id: str) -> Optional[dict]:
        for jc in self.jobcards:
            if jc.get("id") == jc_id:
                return jc
        return None

    def close_jobcard(self, jc_id: str, closed_at: Optional[str] = None) -> bool:
        for jc in self.jobcards:
            if jc.get("id") == jc_id:
                jc["open"] = False
                jc["closed_at"] = closed_at or datetime.utcnow().isoformat()
                self.persist()
                return True
        return False

    def add_fault_category(self, category: str) -> bool:
        if category and category not in self.fault_categories:
            self.fault_categories.append(category)
            self.persist()
            return True
        return False

    def rooms_with_open_jobcards(self) -> List[str]:
        rooms = set()
        for jc in self.jobcards:
            if jc.get("open", False):
                room = jc.get("room_type", "").lower()
                if room:
                    rooms.add(room)
        return list(rooms)

    def get_jobcards_for_room_month(self, room_type: str, year: int, month: int) -> List[dict]:
        results = []
        for jc in self.jobcards:
            if jc.get("room_type") != room_type:
                continue
            try:
                created = datetime.fromisoformat(jc.get("created_at", ""))
                if created.year == year and created.month == month:
                    results.append(jc)
            except Exception:
                continue
        return results

    def generate_monthly_reports(self, year: int, month: int) -> Dict[str, str]:
        reports = {}
        for room_type in BEDS_PER_ROOMTYPE.keys():
            jobcards = self.get_jobcards_for_room_month(room_type, year, month)
            if not jobcards:
                continue
            
            filename = f"jobcard_report_{room_type.replace(' ', '_')}_{year}_{month:02d}.txt"
            filepath = os.path.join(REPORTS_DIR, filename)
            
            with open(filepath, "w", encoding="utf-8") as f:
                f.write(f"JOBCARD REPORT - {room_type}\n")
                f.write(f"Period: {year}-{month:02d}\n")
                f.write("=" * 70 + "\n\n")
                
                for jc in jobcards:
                    f.write(f"Jobcard: {jc.get('jobcard_number', 'N/A')}\n")
                    f.write(f"Created: {jc.get('created_at', 'N/A')[:10]}\n")
                    f.write(f"Category: {jc.get('fault_category', 'N/A')}\n")
                    f.write(f"Description: {jc.get('fault_description', 'N/A')}\n")
                    f.write(f"Status: {'Open' if jc.get('open') else 'Closed'}\n")
                    f.write("-" * 70 + "\n\n")
            
            reports[room_type] = filepath
        
        return reports
# ===== JOBCARD MANAGER UI WITH CUSTOM LOGO =====
class JobcardManagerUI:
    def __init__(self, parent, jobcard_mgr: JobcardManager, on_change_callback=None):
        self.parent = parent
        self.mgr = jobcard_mgr
        self.on_change_callback = on_change_callback
        self.win = None
        self.selected_id = None
        self.sig_canvas = None

    def show(self):
        if self.win and tk.Toplevel.winfo_exists(self.win):
            self.win.lift()
            return
        
        self.win = tk.Toplevel(self.parent)
        self.win.title("AFMDW Jobcard Management")
        self.win.geometry("1400x850")
        
        # ===== HEADER WITH CUSTOM AFMDW LOGO =====
        header = ttk.Frame(self.win, relief="raised", borderwidth=2)
        header.pack(fill="x", padx=5, pady=5)
        
        # Logo section (left)
        logo_frame = ttk.Frame(header)
        logo_frame.pack(side="left", padx=10, pady=5)
        
        # Try to display custom AFMDW logo
        logo_displayed = False
        if Image and ImageTk:
            logo_img = get_logo_image('small')
            if logo_img:
                try:
                    logo_img = logo_img.resize((60, 60), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(logo_frame, image=photo)
                    logo_label.image = photo  # Keep reference
                    logo_label.pack()
                    logo_displayed = True
                except Exception as e:
                    print(f"Logo display error: {e}")
        
        if not logo_displayed:
            ttk.Label(logo_frame, text="🛡️", font=("Arial", 40)).pack()
        
        # Title section (center)
        title_frame = ttk.Frame(header)
        title_frame.pack(side="left", expand=True, fill="x", padx=20)
        
        ttk.Label(title_frame, text="AFMDW Jobcard Management", 
                 font=("Helvetica", 16, "bold"), foreground="#003366").pack()
        ttk.Label(title_frame, text="Air Force Museum Development Wing", 
                 font=("Helvetica", 9)).pack()
        ttk.Label(title_frame, text="Semper Alta Pete - Always Aim High", 
                 font=("Helvetica", 8, "italic"), foreground="#B8860B").pack()
        
        # Main container
        main_container = ttk.Frame(self.win)
        main_container.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Left side - form
        left_frame = ttk.LabelFrame(main_container, text="Jobcard Form", padding=10)
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 5))
        
        # Right side - list
        right_frame = ttk.LabelFrame(main_container, text="Jobcards List", padding=10)
        right_frame.pack(side="right", fill="both", expand=True, padx=(5, 0))
        
        # Build form
        self._build_form(left_frame)
        
        # Build list
        self._build_list(right_frame)

    def _build_form(self, parent):
        form = ttk.Frame(parent)
        form.pack(fill="both", expand=True)
        
        row = 0
        
        # Jobcard Number (read-only)
        ttk.Label(form, text="Jobcard Number:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.jc_number_var = tk.StringVar()
        ttk.Entry(form, textvariable=self.jc_number_var, state="readonly", width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Room Type
        ttk.Label(form, text="Room Type:*").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.jc_room_var = tk.StringVar()
        room_cb = ttk.Combobox(form, textvariable=self.jc_room_var, values=list(BEDS_PER_ROOMTYPE.keys()), width=28)
        room_cb.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Reignited checkbox
        self.reignited_var = tk.BooleanVar()
        ttk.Checkbutton(form, text="Reignited (recurring fault)", variable=self.reignited_var, command=self._on_reignited_toggle).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Reignited by (conditional)
        ttk.Label(form, text="Reignited By:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.reignited_by_var = tk.StringVar()
        self.reignited_by_entry = ttk.Entry(form, textvariable=self.reignited_by_var, width=30, state="disabled")
        self.reignited_by_entry.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Force No
        ttk.Label(form, text="Force No:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.jc_force_no = tk.StringVar()
        ttk.Entry(form, textvariable=self.jc_force_no, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Rank
        ttk.Label(form, text="Rank:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.jc_rank = tk.StringVar()
        ttk.Entry(form, textvariable=self.jc_rank, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Fault Category
        ttk.Label(form, text="Fault Category:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.jc_fault_cat = tk.StringVar()
        self.jc_fault_cb = ttk.Combobox(form, textvariable=self.jc_fault_cat, values=self.mgr.fault_categories, width=28)
        self.jc_fault_cb.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        ttk.Button(form, text="Add Category", command=self.add_fault_category).grid(row=row, column=2, sticky="w", padx=5, pady=5)
        row += 1
        
        # Created Date
        ttk.Label(form, text="Created:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        if DateEntry:
            self.jc_created = DateEntry(form, width=28, date_pattern="yyyy-mm-dd")
            self.jc_created.set_date(date.today())
            self.jc_created.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        else:
            self.jc_created = tk.StringVar(value=date.today().isoformat())
            ttk.Entry(form, textvariable=self.jc_created, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Closed checkbox
        self.closed_checkbox_var = tk.BooleanVar()
        ttk.Checkbutton(form, text="Closed", variable=self.closed_checkbox_var, command=self._on_closed_toggle).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Closed Date (conditional)
        ttk.Label(form, text="Closed At:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        if DateEntry:
            self.jc_closed = DateEntry(form, width=28, date_pattern="yyyy-mm-dd")
            self.jc_closed.grid(row=row, column=1, sticky="w", padx=5, pady=5)
            self.jc_closed.config(state="disabled")
        else:
            self.jc_closed_var = tk.StringVar()
            self.jc_closed_entry = ttk.Entry(form, textvariable=self.jc_closed_var, width=30, state="disabled")
            self.jc_closed_entry.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Due Date
        ttk.Label(form, text="Due Date:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        if DateEntry:
            self.jc_due = DateEntry(form, width=28, date_pattern="yyyy-mm-dd")
            self.jc_due.grid(row=row, column=1, sticky="w", padx=5, pady=5)
        else:
            self.jc_due = tk.StringVar()
            ttk.Entry(form, textvariable=self.jc_due, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Fault Description
        ttk.Label(form, text="Fault Description:").grid(row=row, column=0, sticky="ne", padx=5, pady=5)
        self.jc_fault_text = tk.Text(form, width=40, height=5, wrap="word")
        self.jc_fault_text.grid(row=row, column=1, columnspan=2, sticky="w", padx=5, pady=5)
        row += 1
        
        # Recipient Name
        ttk.Label(form, text="Recipient Name:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.rec_name = tk.StringVar()
        ttk.Entry(form, textvariable=self.rec_name, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Recipient Force No
        ttk.Label(form, text="Recipient Force No:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.rec_force = tk.StringVar()
        ttk.Entry(form, textvariable=self.rec_force, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Recipient Rank
        ttk.Label(form, text="Recipient Rank:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.rec_rank = tk.StringVar()
        ttk.Entry(form, textvariable=self.rec_rank, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Signed Off checkbox
        self.signed_off_var = tk.BooleanVar()
        ttk.Checkbutton(form, text="Signed Off", variable=self.signed_off_var).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Signed Off By
        ttk.Label(form, text="Signed Off By:").grid(row=row, column=0, sticky="e", padx=5, pady=5)
        self.signed_off_by = tk.StringVar()
        ttk.Entry(form, textvariable=self.signed_off_by, width=30).grid(row=row, column=1, sticky="w", padx=5, pady=5)
        row += 1
        
        # Signature Canvas
        ttk.Label(form, text="Signature:").grid(row=row, column=0, sticky="ne", padx=5, pady=5)
        sig_frame = ttk.Frame(form)
        sig_frame.grid(row=row, column=1, columnspan=2, sticky="w", padx=5, pady=5)
        
        self.sig_canvas = SignatureCanvas(sig_frame, width=300, height=100)
        self.sig_canvas.pack()
        
        ttk.Button(sig_frame, text="Clear Signature", command=lambda: self.sig_canvas.clear()).pack(pady=5)
        row += 1
        
        # Action buttons
        btn_frame = ttk.Frame(form)
        btn_frame.grid(row=row, column=0, columnspan=3, pady=20)
        
        ttk.Button(btn_frame, text="Save", command=self.save_jobcard).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="New", command=self.new_jobcard).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Delete", command=self.delete_selected).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Close Jobcard", command=self.close_selected).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Generate PDF", command=self.open_pdf_selected).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Print", command=self.print_selected).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Monthly Report", command=self.monthly_report_dialog).pack(side="left", padx=5)

    def _on_reignited_toggle(self):
        if self.reignited_var.get():
            self.reignited_by_entry.config(state="normal")
        else:
            self.reignited_by_entry.config(state="disabled")
            self.reignited_by_var.set("")

    def _on_closed_toggle(self):
        if self.closed_checkbox_var.get():
            if DateEntry:
                self.jc_closed.config(state="normal")
                self.jc_closed.set_date(date.today())
            else:
                self.jc_closed_entry.config(state="normal")
                self.jc_closed_var.set(date.today().isoformat())
        else:
            if DateEntry:
                self.jc_closed.config(state="disabled")
            else:
                self.jc_closed_entry.config(state="disabled")
                self.jc_closed_var.set("")

    def _build_list(self, parent):
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill="both", expand=True)
        
        columns = ("Number", "Room", "Category", "Created", "Status")
        self.jc_tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=25)
        
        for col in columns:
            self.jc_tree.heading(col, text=col)
            self.jc_tree.column(col, width=120)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.jc_tree.yview)
        self.jc_tree.configure(yscrollcommand=scrollbar.set)
        
        self.jc_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.jc_tree.bind("<Double-1>", lambda e: self.load_selected())
        
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x", pady=(5, 0))
        
        ttk.Button(btn_frame, text="Refresh", command=self.refresh_list).pack(side="left", padx=2)
        ttk.Button(btn_frame, text="Load Selected", command=self.load_selected).pack(side="left", padx=2)
        
        self.refresh_list()

    def refresh_list(self):
        for item in self.jc_tree.get_children():
            self.jc_tree.delete(item)
        
        for jc in self.mgr.jobcards:
            status = "Open" if jc.get("open", False) else "Closed"
            created_str = jc.get("created_at", "")[:10] if jc.get("created_at") else ""
            
            self.jc_tree.insert("", "end", iid=jc.get("id"), values=(
                jc.get("jobcard_number", ""),
                jc.get("room_type", ""),
                jc.get("fault_category", ""),
                created_str,
                status
            ))

    def load_selected(self):
        selected = self.jc_tree.selection()
        if not selected:
            messagebox.showwarning("Load", "Select a jobcard first")
            return
        
        jc_id = selected[0]
        jc = self.mgr.get_jobcard(jc_id)
        if not jc:
            messagebox.showerror("Error", "Jobcard not found")
            return
        
        self.selected_id = jc_id
        
        self.jc_number_var.set(jc.get("jobcard_number", ""))
        self.jc_room_var.set(jc.get("room_type", ""))
        self.reignited_var.set(jc.get("reignited", False))
        self.reignited_by_var.set(jc.get("reignited_by_name", ""))
        self._on_reignited_toggle()
        
        self.jc_force_no.set(jc.get("force_no", ""))
        self.jc_rank.set(jc.get("rank", ""))
        self.jc_fault_cat.set(jc.get("fault_category", ""))
        
        if DateEntry:
            try:
                created_date = datetime.fromisoformat(jc.get("created_at", "")).date()
                self.jc_created.set_date(created_date)
            except Exception:
                self.jc_created.set_date(date.today())
        else:
            if hasattr(self.jc_created, 'set'):
                self.jc_created.set(jc.get("created_at", "")[:10])
        
        is_closed = not jc.get("open", True)
        self.closed_checkbox_var.set(is_closed)
        self._on_closed_toggle()
        
        if is_closed and jc.get("closed_at"):
            if DateEntry:
                try:
                    closed_date = datetime.fromisoformat(jc.get("closed_at", "")).date()
                    self.jc_closed.set_date(closed_date)
                except Exception:
                    pass
            else:
                self.jc_closed_var.set(jc.get("closed_at", "")[:10])
        
        if DateEntry:
            if jc.get("due_date"):
                try:
                    due_date = datetime.fromisoformat(jc.get("due_date", "")).date()
                    self.jc_due.set_date(due_date)
                except Exception:
                    pass
        else:
            if hasattr(self.jc_due, 'set'):
                self.jc_due.set(jc.get("due_date", ""))
        
        self.jc_fault_text.delete("1.0", "end")
        self.jc_fault_text.insert("1.0", jc.get("fault_description", ""))
        
        self.rec_name.set(jc.get("recipient_name", ""))
        self.rec_force.set(jc.get("recipient_force_no", ""))
        self.rec_rank.set(jc.get("recipient_rank", ""))
        self.signed_off_var.set(jc.get("signed_off", False))
        self.signed_off_by.set(jc.get("signed_off_by", ""))

    def new_jobcard(self):
        self.selected_id = None
        self.jc_number_var.set("")
        self.jc_room_var.set("")
        self.reignited_var.set(False)
        self.reignited_by_var.set("")
        self._on_reignited_toggle()
        self.jc_force_no.set("")
        self.jc_rank.set("")
        self.jc_fault_cat.set("")
        
        if DateEntry:
            self.jc_created.set_date(date.today())
        else:
            if hasattr(self.jc_created, 'set'):
                self.jc_created.set(date.today().isoformat())
        
        self.closed_checkbox_var.set(False)
        self._on_closed_toggle()
        
        if DateEntry:
            self.jc_due.set_date(date.today() + timedelta(days=7))
        else:
            if hasattr(self.jc_due, 'set'):
                self.jc_due.set((date.today() + timedelta(days=7)).isoformat())
        
        self.jc_fault_text.delete("1.0", "end")
        self.rec_name.set("")
        self.rec_force.set("")
        self.rec_rank.set("")
        self.signed_off_var.set(False)
        self.signed_off_by.set("")
        if self.sig_canvas:
            self.sig_canvas.clear()

    def save_jobcard(self):
        room = self.jc_room_var.get().strip()
        if not room:
            messagebox.showerror("Validation", "Room Type is required")
            return
        
        if DateEntry:
            created_str = self.jc_created.get_date().isoformat()
        else:
            created_str = self.jc_created.get() if hasattr(self.jc_created, 'get') else date.today().isoformat()
        
        closed_str = None
        if self.closed_checkbox_var.get():
            if DateEntry:
                closed_str = self.jc_closed.get_date().isoformat()
            else:
                closed_str = self.jc_closed_var.get() if self.jc_closed_var.get() else None
        
        if DateEntry:
            due_str = self.jc_due.get_date().isoformat()
        else:
            due_str = self.jc_due.get() if hasattr(self.jc_due, 'get') else ""
        
        data = {
            "room_type": room,
            "reignited": self.reignited_var.get(),
            "reignited_by_name": self.reignited_by_var.get().strip(),
            "force_no": self.jc_force_no.get().strip(),
            "rank": self.jc_rank.get().strip(),
            "fault_category": self.jc_fault_cat.get().strip(),
            "created_at": created_str,
            "closed_at": closed_str,
            "due_date": due_str,
            "fault_description": self.jc_fault_text.get("1.0", "end").strip(),
            "recipient_name": self.rec_name.get().strip(),
            "recipient_force_no": self.rec_force.get().strip(),
            "recipient_rank": self.rec_rank.get().strip(),
            "signed_off": self.signed_off_var.get(),
            "signed_off_by": self.signed_off_by.get().strip(),
            "open": not self.closed_checkbox_var.get()
        }
        
        if self.selected_id:
            self.mgr.update_jobcard(self.selected_id, data)
            messagebox.showinfo("Success", "Jobcard updated")
        else:
            self.mgr.create_jobcard(data)
            messagebox.showinfo("Success", "Jobcard created")
        
        self.refresh_list()
        if self.on_change_callback:
            try:
                self.on_change_callback()
            except Exception:
                pass

    def delete_selected(self):
        if not self.selected_id:
            messagebox.showwarning("Delete", "No jobcard selected")
            return
        
        if messagebox.askyesno("Confirm", "Delete this jobcard?"):
            self.mgr.jobcards = [jc for jc in self.mgr.jobcards if jc.get("id") != self.selected_id]
            self.mgr.persist()
            self.new_jobcard()
            self.refresh_list()
            messagebox.showinfo("Deleted", "Jobcard deleted")
            
            if self.on_change_callback:
                try:
                    self.on_change_callback()
                except Exception:
                    pass

    def close_selected(self):
        if not self.selected_id:
            messagebox.showwarning("Close", "No jobcard selected")
            return
        
        if messagebox.askyesno("Confirm", "Close this jobcard?"):
            self.mgr.close_jobcard(self.selected_id)
            self.refresh_list()
            messagebox.showinfo("Closed", "Jobcard closed")
            
            if self.on_change_callback:
                try:
                    self.on_change_callback()
                except Exception:
                    pass

    def open_pdf_selected(self):
        if not self.selected_id:
            messagebox.showwarning("PDF", "No jobcard selected")
            return
        
        jc = self.mgr.get_jobcard(self.selected_id)
        if not jc:
            messagebox.showerror("Error", "Jobcard not found")
            return
        
        try:
            pdf_path = os.path.join(REPORTS_DIR, f"jobcard_{jc.get('jobcard_number', 'unknown')}.pdf")
            generate_jobcard_pdf(jc, pdf_path)
            
            if messagebox.askyesno("PDF Generated", f"PDF saved to:\n{pdf_path}\n\nOpen now?"):
                open_file(pdf_path)
        except Exception as e:
            messagebox.showerror("PDF Error", f"Failed to generate PDF:\n{str(e)}")

    def print_selected(self):
        if not self.selected_id:
            messagebox.showwarning("Print", "No jobcard selected")
            return
        
        jc = self.mgr.get_jobcard(self.selected_id)
        if not jc:
            messagebox.showerror("Error", "Jobcard not found")
            return
        
        try:
            pdf_path = os.path.join(REPORTS_DIR, f"jobcard_{jc.get('jobcard_number', 'unknown')}.pdf")
            generate_jobcard_pdf(jc, pdf_path)
            print_file(pdf_path)
            messagebox.showinfo("Print", "Sent to printer")
        except Exception as e:
            messagebox.showerror("Print Error", f"Failed to print:\n{str(e)}")

    def monthly_report_dialog(self):
        dlg = tk.Toplevel(self.win)
        dlg.title("Generate Monthly Jobcard Report")
        dlg.geometry("400x200")
        
        ttk.Label(dlg, text="Year:").grid(row=0, column=0, sticky="e", padx=10, pady=10)
        year_var = tk.IntVar(value=datetime.now().year)
        ttk.Spinbox(dlg, from_=2020, to=2050, textvariable=year_var, width=10).grid(row=0, column=1, sticky="w", padx=10, pady=10)
        
        ttk.Label(dlg, text="Month:").grid(row=1, column=0, sticky="e", padx=10, pady=10)
        month_var = tk.IntVar(value=datetime.now().month)
        ttk.Spinbox(dlg, from_=1, to=12, textvariable=month_var, width=10).grid(row=1, column=1, sticky="w", padx=10, pady=10)
        
        def generate():
            year = year_var.get()
            month = month_var.get()
            
            reports = self.mgr.generate_monthly_reports(year, month)
            
            if not reports:
                messagebox.showinfo("Report", f"No jobcards found for {year}-{month:02d}")
                dlg.destroy()
                return
            
            msg = f"Generated {len(reports)} report(s):\n\n"
            for room_type, filepath in reports.items():
                msg += f"• {room_type}: {filepath}\n"
            
            messagebox.showinfo("Success", msg)
            dlg.destroy()
        
        ttk.Button(dlg, text="Generate", command=generate).grid(row=2, column=0, columnspan=2, pady=20)

    def add_fault_category(self):
        cat = simpledialog.askstring("Add Category", "Enter new fault category:")
        if cat and cat.strip():
            if self.mgr.add_fault_category(cat.strip()):
                self.jc_fault_cb.config(values=self.mgr.fault_categories)
                messagebox.showinfo("Success", f"Category '{cat}' added")
            else:
                messagebox.showwarning("Duplicate", "Category already exists")


# ===== BOOKING MANAGER WITH SPECIAL BOOKING CHECKBOX =====
class BookingManager:
    def __init__(self):
        self.bookings: List[dict] = load_json(BOOKINGS_FILE, [])
        self.booked_out: List[dict] = load_json(BOOKED_OUT_FILE, [])
        self.users: Dict[str, dict] = load_json(USERS_FILE, {})
        self.email_config: dict = load_json(EMAIL_CONFIG_FILE, DEFAULT_EMAIL_CONFIG)
        
        if not self.users:
            self._create_default_admin()

    def _create_default_admin(self):
        self.users["administrator"] = {
            "password_hash": hash_password("admin"),
            "fullname": "System Administrator",
            "is_admin": True,
            "require_password_change": True
        }
        self.persist()

    def persist(self):
        save_json(BOOKINGS_FILE, self.bookings)
        save_json(BOOKED_OUT_FILE, self.booked_out)
        save_json(USERS_FILE, self.users)
        save_json(EMAIL_CONFIG_FILE, self.email_config)

    # User management
    def verify_user_credentials(self, username: str, password: str) -> bool:
        user = self.users.get(username)
        if not user:
            return False
        return user.get("password_hash") == hash_password(password)

    def add_user(self, username: str, password: str, fullname: str = "", require_password_change: bool = False, is_admin: bool = False):
        if username in self.users:
            raise ValueError(f"User '{username}' already exists")
        self.users[username] = {
            "password_hash": hash_password(password),
            "fullname": fullname,
            "is_admin": is_admin,
            "require_password_change": require_password_change
        }
        self.persist()

    def set_user_password(self, username: str, new_password: str, require_password_change: bool = False):
        if username not in self.users:
            raise ValueError(f"User '{username}' not found")
        self.users[username]["password_hash"] = hash_password(new_password)
        self.users[username]["require_password_change"] = require_password_change
        self.persist()

    def delete_user(self, username: str):
        if username == "administrator":
            raise ValueError("Cannot delete administrator")
        if username in self.users:
            del self.users[username]
            self.persist()

    def is_user_admin(self, username: str) -> bool:
        return self.users.get(username, {}).get("is_admin", False)

    # Tariffs & charges with SPECIAL BOOKING CHECKBOX support (MEALS INCLUDED)
    def get_tariff_for_booking(self, booking: dict):
        context = booking.get("context", "normal")
        room = booking.get("room_type")
        cls = ROOM_TO_CLASS.get(room, "Other")
        meals_flag = booking.get("meals", True)
        
        # NEW: Special Booking checkbox overrides standard pricing
        if booking.get("special_booking_enabled", False):
            special_rate = float(booking.get("special_booking_rate", 0.0))
            return {"per_person": special_rate, "used_context": "special_booking"}
        
        if room == "Tented Accommodation":
            tented_rate = float(booking.get("tented_rate_per_person_per_day", 0.0))
            return {"per_person": tented_rate, "used_context": "tented"}
        
        if booking.get("special_request") == "Tented accommodation":
            tented_rate = float(booking.get("tented_rate_per_person_per_day", 0.0))
            return {"per_person": tented_rate, "used_context": "tented"}
        
        if context == "sport" and booking.get("sport_standard"):
            entry = TARIFFS["sport"].get("standard")
            if entry:
                rate = entry["with_meals"] if meals_flag else entry["without"]
                return {"per_person": rate, "used_context": "sport-standard"}
        
        tset = TARIFFS.get(context, TARIFFS["normal"]).get(cls, TARIFFS.get(context, TARIFFS["normal"]).get("Other"))
        rate = tset["with_meals"] if meals_flag else tset["without"]
        return {"per_person": rate, "used_context": context}

    def compute_charge(self, booking: dict):
        def to_date(d):
            if isinstance(d, str):
                return datetime.fromisoformat(d).date()
            if isinstance(d, datetime):
                return d.date()
            return d
        
        df = to_date(booking.get("from_date")) if booking.get("from_date") else date.today()
        dt = to_date(booking.get("to_date")) if booking.get("to_date") else df
        
        days = max(1, (dt - df).days)
        
        occ = int(booking.get("occupants", 0) or 0)
        spouse = bool(booking.get("spouse", False))
        special = booking.get("special_request", "")
        context = booking.get("context", "normal")
        room_type = booking.get("room_type", "")
        
        # NEW: SPECIAL BOOKING CHECKBOX CALCULATION (MEALS INCLUDED IN RATE)
        if booking.get("special_booking_enabled", False):
            special_rate_per_night = float(booking.get("special_booking_rate", 0.0))
            
            # For Special Booking, the rate is per night total (not per person)
            # Meals are INCLUDED in this rate
            base_total_per_night = special_rate_per_night
            
            spouse_per_day = 0.0
            if spouse:
                spouse_meals_option = booking.get("spouse_meals_option", "with_meals")
                spouse_per_day = SPOUSE_PER_DAY_WITH_MEALS if spouse_meals_option == "with_meals" else SPOUSE_PER_DAY_WITHOUT_MEALS
            
            spouse_total_per_day = spouse_per_day if spouse else 0.0
            
            diet_recipients = occ + (1 if spouse and booking.get("diet_include_spouse", False) else 0)
            diet_total_per_day = float(booking.get("diet_price", 0.0)) * diet_recipients if booking.get("diet_selected", False) else 0.0
            
            total_per_day = base_total_per_night + spouse_total_per_day + diet_total_per_day
            total_stay = total_per_day * days
            
            return {
                "days": days,
                "per_person_per_day": 0.0,  # Not applicable for Special Booking
                "special_booking_rate_per_night": special_rate_per_night,
                "special_per_person_extra": 0.0,
                "special_per_booking_per_day": 0.0,
                "occupants_total_per_day": base_total_per_night,
                "spouse_per_day": spouse_per_day,
                "spouse_total_per_day": spouse_total_per_day,
                "diet_recipients": diet_recipients,
                "diet_total_per_day": diet_total_per_day,
                "casual_breakfast_per_person": 0.0,
                "total_per_day": total_per_day,
                "total_stay": total_stay,
                "beds_used": 0,
                "tariff_context": "special_booking",
                "sport_charge_mode": None
            }
        
        # STANDARD CALCULATION (existing logic)
        tariff_info = self.get_tariff_for_booking(booking)
        per_person_per_day = float(tariff_info["per_person"])
        
        special_per_person_extra = 0.0
        special_per_booking_per_day = 0.0
        sport_charge_mode = None
        
        if special == "Sport groups":
            if booking.get("sport_standard"):
                special_per_booking_per_day = SPECIAL_REQUEST_PRICE_SPORT_GROUP
                sport_charge_mode = "per_group"
            elif context == "normal":
                special_per_person_extra = SPECIAL_REQUEST_PRICE_SPORT_GROUP
                sport_charge_mode = "per_person"
        elif special == "Caravan Stand":
            special_per_booking_per_day = CARAVAN_STAND_PRICE
        elif special == "Tented accommodation":
            per_person_per_day = float(booking.get("tented_rate_per_person_per_day", 0.0))
        
        spouse_per_day = 0.0
        if spouse:
            spouse_meals_option = booking.get("spouse_meals_option", "with_meals")
            spouse_per_day = SPOUSE_PER_DAY_WITH_MEALS if spouse_meals_option == "with_meals" else SPOUSE_PER_DAY_WITHOUT_MEALS
        
        casual_breakfast_flag = bool(booking.get("casual_breakfast", False))
        casual_breakfast_per_person = CASUAL_BREAKFAST_PRICE if casual_breakfast_flag else 0.0
        
        occupants_total_per_day = (per_person_per_day + special_per_person_extra + casual_breakfast_per_person) * occ
        spouse_total_per_day = spouse_per_day if spouse else 0.0
        
        diet_recipients = occ + (1 if spouse and booking.get("diet_include_spouse", False) else 0)
        diet_total_per_day = float(booking.get("diet_price", 0.0)) * diet_recipients if booking.get("diet_selected", False) else 0.0
        
        total_per_day = occupants_total_per_day + spouse_total_per_day + diet_total_per_day + special_per_booking_per_day
        total_stay = total_per_day * days
        
        beds_used = 2 if booking.get("room_type") == "Rooivalk A-Class" and occ >= 3 else 1
        if booking.get("room_type") == "Tented Accommodation":
            beds_used = 0
        
        return {
            "days": days,
            "per_person_per_day": per_person_per_day,
            "special_booking_rate_per_night": 0.0,
            "special_per_person_extra": special_per_person_extra,
            "special_per_booking_per_day": special_per_booking_per_day,
            "occupants_total_per_day": occupants_total_per_day,
            "spouse_per_day": spouse_per_day,
            "spouse_total_per_day": spouse_total_per_day,
            "diet_recipients": diet_recipients,
            "diet_total_per_day": diet_total_per_day,
            "casual_breakfast_per_person": casual_breakfast_per_person,
            "total_per_day": total_per_day,
            "total_stay": total_stay,
            "beds_used": beds_used,
            "tariff_context": tariff_info.get("used_context", ""),
            "sport_charge_mode": sport_charge_mode
        }

    def _beds_for_booking(self, booking: dict) -> int:
        """Calculate beds required for a booking"""
        occ = int(booking.get("occupants", 0) or 0)
        room = booking.get("room_type", "")
        
        # Special booking checkbox doesn't bypass bed requirements
        if room == "Tented Accommodation":
            return 0
        
        if room == "Rooivalk A-Class" and occ >= 3:
            return 2
        
        return 1

    def beds_available(self, room_type, date_from, date_to, exclude_booking_id: Optional[str] = None):
        """Calculate available beds for a room type within a date range (CORRECTED)"""
        if room_type == "Tented Accommodation":
            return 999999
        
        def to_date(d):
            if isinstance(d, str):
                return datetime.fromisoformat(d).date()
            if isinstance(d, datetime):
                return d.date()
            return d
        
        df = to_date(date_from)
        dt = to_date(date_to)
        total = BEDS_PER_ROOMTYPE.get(room_type, 0)
        occupancy_by_day = {}
        
        for b in self.bookings:
            if exclude_booking_id and b.get("id") == exclude_booking_id:
                continue
            if b.get("room_type") != room_type:
                continue
            try:
                b_from = to_date(b.get("from_date"))
                b_to = to_date(b.get("to_date"))
                start = max(df, b_from)
                end = min(dt, b_to)
                if start >= end:
                    continue
                beds = self._beds_for_booking(b)
                days_span = (end - start).days
                for n in range(days_span):
                    day = (start + timedelta(days=n)).isoformat()
                    occupancy_by_day[day] = occupancy_by_day.get(day, 0) + beds
            except Exception:
                continue
        
        used = max(occupancy_by_day.values()) if occupancy_by_day else 0
        return max(0, total - used)

    def validate_occupants_against_beds(self, booking: dict, exclude_booking_id: Optional[str] = None) -> Tuple[bool, str]:
        """Validate if booking can be accommodated"""
        room_type = booking.get("room_type")
        
        # Special booking checkbox doesn't bypass bed restrictions
        if room_type == "Tented Accommodation":
            return True, ""
        
        if not room_type:
            return True, ""
        
        occupants = int(booking.get("occupants", 0) or 0)
        if occupants <= 0:
            return True, ""
        
        available_beds = self.beds_available(
            room_type, 
            booking.get("from_date"), 
            booking.get("to_date"), 
            exclude_booking_id
        )
        total_beds = BEDS_PER_ROOMTYPE.get(room_type, 0)
        max_occupants_allowed = available_beds
        
        if occupants > max_occupants_allowed:
            booked_beds = total_beds - available_beds
            return False, (
                f"❌ EXCEEDING MAXIMUM CAPACITY!\n\n"
                f"Room Class: {room_type}\n"
                f"═══════════════════════════════════════\n\n"
                f"📊 BED AVAILABILITY:\n"
                f"  • Total Beds in Class:     {total_beds}\n"
                f"  • Already Booked:          {booked_beds}\n"
                f"  • Available Beds:          {available_beds}\n\n"
                f"👥 OCCUPANT CAPACITY:\n"
                f"  • Maximum Allowed:         {max_occupants_allowed} person(s)\n"
                f"  • You are trying to book:  {occupants} person(s)\n"
                f"  • Exceeds capacity by:     {occupants - max_occupants_allowed} person(s)\n\n"
                f"⚠️ BOOKED QUANTITY = BEDS AVAILABLE\n\n"
                f"Please reduce occupants to {max_occupants_allowed} or fewer,\n"
                f"or select different dates when more beds are available."
            )
        return True, ""

    def get_all_room_availability(self, date_from, date_to):
        """Get availability for all room types for a specific period"""
        availability = {}
        for room_type, total_beds in BEDS_PER_ROOMTYPE.items():
            if room_type == "Tented Accommodation":
                availability[room_type] = {
                    "total": 999999, 
                    "available": 999999, 
                    "booked": 0,
                    "bookings_count": len(self.get_bookings_for_room_period(room_type, date_from, date_to))
                }
            else:
                avail = self.beds_available(room_type, date_from, date_to)
                bookings = self.get_bookings_for_room_period(room_type, date_from, date_to)
                availability[room_type] = {
                    "total": total_beds, 
                    "available": avail, 
                    "booked": total_beds - avail,
                    "bookings_count": len(bookings),
                    "bookings": bookings
                }
        return availability

    def get_bookings_for_room_period(self, room_type: str, date_from, date_to) -> List[dict]:
        """Get all bookings for a room type within a period (CORRECTED)"""
        def to_date(d):
            if isinstance(d, str):
                return datetime.fromisoformat(d).date()
            if isinstance(d, datetime):
                return d.date()
            return d
        
        df = to_date(date_from)
        dt = to_date(date_to)
        results = []
        
        for b in self.bookings:
            if b.get("room_type") != room_type:
                continue
            try:
                b_from = to_date(b.get("from_date"))
                b_to = to_date(b.get("to_date"))
                # FIX: Use <= and >= for inclusive date range
                if b_from <= dt and b_to >= df:
                    results.append(b)
            except Exception:
                continue
        
        return results
    # CRUD operations (continued from BookingManager)
    def add_booking(self, booking_data: dict) -> dict:
        booking_id = str(uuid.uuid4())
        booking = {
            "id": booking_id,
            "name": booking_data.get("name", ""),
            "force_no": booking_data.get("force_no", ""),
            "authority_number": booking_data.get("authority_number", ""),
            "unit": booking_data.get("unit", ""),
            "rank": booking_data.get("rank", ""),
            "phone": booking_data.get("phone", ""),
            "email": booking_data.get("email", ""),
            "room_type": booking_data.get("room_type", ""),
            "bungalow_number": booking_data.get("bungalow_number", ""),
            "bucanneer_number": booking_data.get("bucanneer_number", ""),
            "special_booking_enabled": booking_data.get("special_booking_enabled", False),
            "special_booking_rate": booking_data.get("special_booking_rate", 0.0),
            "from_date": booking_data.get("from_date", ""),
            "to_date": booking_data.get("to_date", ""),
            "occupants": booking_data.get("occupants", 1),
            "spouse": booking_data.get("spouse", False),
            "spouse_meals_option": booking_data.get("spouse_meals_option", "with_meals"),
            "meals": booking_data.get("meals", True),
            "context": booking_data.get("context", "normal"),
            "special_request": booking_data.get("special_request", ""),
            "sport_standard": booking_data.get("sport_standard", False),
            "diet_selected": booking_data.get("diet_selected", False),
            "diet_price": booking_data.get("diet_price", 0.0),
            "diet_include_spouse": booking_data.get("diet_include_spouse", False),
            "casual_breakfast": booking_data.get("casual_breakfast", False),
            "tented_rate_per_person_per_day": booking_data.get("tented_rate_per_person_per_day", 0.0),
            "attachments": booking_data.get("attachments", []),
            "created_at": datetime.utcnow().isoformat(),
            "created_by": booking_data.get("created_by", "")
        }
        self.bookings.append(booking)
        self.persist()
        return booking

    def update_booking(self, booking_id: str, booking_data: dict):
        for b in self.bookings:
            if b.get("id") == booking_id:
                b.update({
                    "name": booking_data.get("name", ""),
                    "force_no": booking_data.get("force_no", ""),
                    "authority_number": booking_data.get("authority_number", ""),
                    "unit": booking_data.get("unit", ""),
                    "rank": booking_data.get("rank", ""),
                    "phone": booking_data.get("phone", ""),
                    "email": booking_data.get("email", ""),
                    "room_type": booking_data.get("room_type", ""),
                    "bungalow_number": booking_data.get("bungalow_number", ""),
                    "bucanneer_number": booking_data.get("bucanneer_number", ""),
                    "special_booking_enabled": booking_data.get("special_booking_enabled", False),
                    "special_booking_rate": booking_data.get("special_booking_rate", 0.0),
                    "from_date": booking_data.get("from_date", ""),
                    "to_date": booking_data.get("to_date", ""),
                    "occupants": booking_data.get("occupants", 1),
                    "spouse": booking_data.get("spouse", False),
                    "spouse_meals_option": booking_data.get("spouse_meals_option", "with_meals"),
                    "meals": booking_data.get("meals", True),
                    "context": booking_data.get("context", "normal"),
                    "special_request": booking_data.get("special_request", ""),
                    "sport_standard": booking_data.get("sport_standard", False),
                    "diet_selected": booking_data.get("diet_selected", False),
                    "diet_price": booking_data.get("diet_price", 0.0),
                    "diet_include_spouse": booking_data.get("diet_include_spouse", False),
                    "casual_breakfast": booking_data.get("casual_breakfast", False),
                    "tented_rate_per_person_per_day": booking_data.get("tented_rate_per_person_per_day", 0.0),
                    "attachments": booking_data.get("attachments", [])
                })
                self.persist()
                return True
        return False

    def delete_booking(self, booking_id: str):
        self.bookings = [b for b in self.bookings if b.get("id") != booking_id]
        self.persist()

    def get_booking_by_id(self, booking_id: str) -> Optional[dict]:
        for b in self.bookings:
            if b.get("id") == booking_id:
                return b
        return None

    def find_by_name(self, name: str) -> List[dict]:
        name_lower = name.lower()
        return [b for b in self.bookings if name_lower in b.get("name", "").lower()]

    def bookout(self, booking_id: str, by_user: str):
        booking = self.get_booking_by_id(booking_id)
        if booking:
            booking["booked_out_at"] = datetime.utcnow().isoformat()
            booking["booked_out_by"] = by_user
            self.booked_out.append(booking)
            self.bookings = [b for b in self.bookings if b.get("id") != booking_id]
            self.persist()

    def get_bookings_by_room_and_meals(self) -> Dict[str, dict]:
        result = {}
        for room_type in BEDS_PER_ROOMTYPE.keys():
            result[room_type] = {"with_meals": [], "without_meals": []}
        
        for b in self.bookings:
            room = b.get("room_type", "")
            if room not in result:
                continue
            
            # Special booking always has meals included
            if b.get("special_booking_enabled", False):
                result[room]["with_meals"].append(b)
            elif b.get("meals", True):
                result[room]["with_meals"].append(b)
            else:
                result[room]["without_meals"].append(b)
        
        return result

    # Export / Import with SPECIAL BOOKING CHECKBOX
    def export_bookings_csv(self, path: str):
        keys = [
            "id", "name", "force_no", "authority_number", "unit", "rank",
            "phone", "email", "room_type", "bungalow_number", "bucanneer_number",
            "from_date", "to_date", "occupants", "spouse", "spouse_meals_option",
            "meals", "context", "special_request", "sport_standard",
            "diet_selected", "diet_price", "diet_include_spouse", "casual_breakfast",
            "tented_rate_per_person_per_day", "special_booking_enabled", "special_booking_rate", 
            "attachments", "created_at"
        ]
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow([k.replace("_", " ").title() for k in keys])
            for b in self.bookings:
                attachments_cell = ";".join(b.get("attachments", [])) if b.get("attachments") else ""
                row = []
                for k in keys:
                    if k == "attachments":
                        row.append(attachments_cell)
                    else:
                        row.append(b.get(k, ""))
                writer.writerow(row)

    def export_bookings_excel(self, path: str):
        if not Workbook:
            raise RuntimeError("openpyxl not installed")
        wb = Workbook()
        ws = wb.active
        headers = [
            "ID", "Name", "Force No", "Authority Number", "Unit", "Rank",
            "Phone", "Email", "Room Type", "Bungalow Number", "Bucanneer Number",
            "From Date", "To Date", "Occupants", "Spouse", "Spouse Meals Option",
            "Meals", "Context", "Special Request", "Sport Standard",
            "Diet Selected", "Diet Price", "Diet Include Spouse", "Casual Breakfast",
            "Tented Rate P/P/Day", "Special Booking Enabled", "Special Booking Rate", 
            "Attachments", "Created At"
        ]
        ws.append(headers)
        for b in self.bookings:
            attachments_cell = ";".join(b.get("attachments", [])) if b.get("attachments") else ""
            ws.append([
                b.get("id", ""), b.get("name", ""), b.get("force_no", ""), b.get("authority_number", ""),
                b.get("unit", ""), b.get("rank", ""), b.get("phone", ""), b.get("email", ""),
                b.get("room_type", ""), b.get("bungalow_number", ""), b.get("bucanneer_number", ""),
                b.get("from_date", ""), b.get("to_date", ""), b.get("occupants", ""), b.get("spouse", ""),
                b.get("spouse_meals_option", ""), b.get("meals", ""), b.get("context", ""),
                b.get("special_request", ""), b.get("sport_standard", ""), b.get("diet_selected", ""),
                b.get("diet_price", ""), b.get("diet_include_spouse", ""), b.get("casual_breakfast", False),
                b.get("tented_rate_per_person_per_day", ""), b.get("special_booking_enabled", False),
                b.get("special_booking_rate", ""),
                attachments_cell, b.get("created_at", "")
            ])
        wb.save(path)

    def import_bookings_from_csv(self, path: str) -> Tuple[int, int]:
        success, errors = 0, 0
        try:
            with open(path, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    try:
                        attachments_raw = row.get("Attachments") or row.get("attachments") or ""
                        attachments = [p for p in attachments_raw.split(";") if p.strip()] if attachments_raw else []
                        occupants = row.get("Occupants") or row.get("occupants") or "1"
                        try:
                            occupants_val = int(float(occupants))
                        except Exception:
                            occupants_val = 1
                        spouse_val = (str(row.get("Spouse") or row.get("spouse") or "False").strip().lower() == "true")
                        sport_standard_val = (str(row.get("Sport Standard") or row.get("sport_standard") or "False").strip().lower() == "true")
                        diet_selected_val = (str(row.get("Diet Selected") or row.get("diet_selected") or "False").strip().lower() == "true")
                        try:
                            diet_price_val = float(row.get("Diet Price") or row.get("diet_price") or 0.0)
                        except Exception:
                            diet_price_val = 0.0
                        diet_include_spouse_val = (str(row.get("Diet Include Spouse") or row.get("diet_include_spouse") or "False").strip().lower() == "true")
                        casual_breakfast_val = (str(row.get("Casual Breakfast") or row.get("casual_breakfast") or "False").strip().lower() == "true")
                        try:
                            tented_rate = float(row.get("Tented Rate P/P/Day") or row.get("tented_rate_per_person_per_day") or 0.0)
                        except Exception:
                            tented_rate = 0.0
                        
                        # Import special booking checkbox fields
                        special_booking_enabled_val = (str(row.get("Special Booking Enabled") or row.get("special_booking_enabled") or "False").strip().lower() == "true")
                        try:
                            special_booking_rate = float(row.get("Special Booking Rate") or row.get("special_booking_rate") or 0.0)
                        except Exception:
                            special_booking_rate = 0.0
                        
                        booking = {
                            "name": (row.get("Name") or row.get("name") or "").strip(),
                            "force_no": (row.get("Force No") or row.get("force_no") or "").strip(),
                            "authority_number": (row.get("Authority Number") or row.get("authority_number") or "").strip(),
                            "unit": (row.get("Unit") or row.get("unit") or "").strip(),
                            "rank": (row.get("Rank") or row.get("rank") or "").strip(),
                            "phone": (row.get("Phone") or row.get("phone") or "").strip(),
                            "email": (row.get("Email") or row.get("email") or "").strip(),
                            "room_type": (row.get("Room Type") or row.get("room_type") or "").strip(),
                            "bungalow_number": (row.get("Bungalow Number") or row.get("bungalow_number") or "").strip(),
                            "bucanneer_number": (row.get("Bucanneer Number") or row.get("bucanneer_number") or "").strip(),
                            "from_date": (row.get("From Date") or row.get("from_date") or "").strip(),
                            "to_date": (row.get("To Date") or row.get("to_date") or "").strip(),
                            "occupants": occupants_val,
                            "spouse": spouse_val,
                            "spouse_meals_option": row.get("Spouse Meals Option", row.get("spouse_meals_option", "with_meals")),
                            "meals": str(row.get("Meals") or row.get("meals") or "True").strip().lower() == "true",
                            "context": (row.get("Context") or row.get("context") or "normal").strip(),
                            "special_request": (row.get("Special Request") or row.get("special_request") or "").strip(),
                            "sport_standard": sport_standard_val,
                            "diet_selected": diet_selected_val,
                            "diet_price": diet_price_val,
                            "diet_include_spouse": diet_include_spouse_val,
                            "casual_breakfast": casual_breakfast_val,
                            "tented_rate_per_person_per_day": tented_rate,
                            "special_booking_enabled": special_booking_enabled_val,
                            "special_booking_rate": special_booking_rate,
                            "attachments": attachments,
                            "created_by": row.get("Created By") or row.get("created_by") or ""
                        }
                        self.add_booking(booking)
                        success += 1
                    except Exception:
                        errors += 1
        except Exception:
            return 0, 0
        return success, errors

    def generate_monthly_report(self, year: int, month: int, output_dir: str) -> str:
        """Generate monthly report with charts"""
        if not Workbook:
            raise RuntimeError("openpyxl not installed")
        
        month_bookings = []
        for b in self.bookings:
            try:
                created = datetime.fromisoformat(b.get("created_at", ""))
                if created.year == year and created.month == month:
                    month_bookings.append(b)
            except Exception:
                continue
        
        filename = f"monthly_report_{year}_{month:02d}.xlsx"
        filepath = os.path.join(output_dir, filename)
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Bookings"
        
        headers = ["Name", "Room Type", "From", "To", "Occupants", "Total (R)"]
        ws.append(headers)
        
        for b in month_bookings:
            charge = self.compute_charge(b)
            ws.append([
                b.get("name", ""),
                b.get("room_type", ""),
                b.get("from_date", ""),
                b.get("to_date", ""),
                b.get("occupants", 0),
                charge.get("total_stay", 0.0)
            ])
        
        wb.save(filepath)
        return filepath


# ===== LOGIN DIALOG WITH CUSTOM AFMDW LOGO =====
class LoginDialog:
    def __init__(self, parent, booking_mgr: BookingManager):
        self.parent = parent
        self.booking_mgr = booking_mgr
        self.username = None
        self.dlg = None

    def show(self) -> Optional[str]:
        self.dlg = tk.Toplevel(self.parent)
        self.dlg.title("AFMDW Login")
        self.dlg.geometry("550x700")
        self.dlg.resizable(False, False)
        
        # Make dialog modal
        self.dlg.transient(self.parent)
        self.dlg.grab_set()
        
        # Center the dialog
        self.dlg.update_idletasks()
        x = (self.dlg.winfo_screenwidth() // 2) - (550 // 2)
        y = (self.dlg.winfo_screenheight() // 2) - (700 // 2)
        self.dlg.geometry(f"550x700+{x}+{y}")
        
        # Set background color
        self.dlg.configure(bg='#f0f0f0')
        
        # Main container
        main_frame = ttk.Frame(self.dlg, padding=20)
        main_frame.pack(fill="both", expand=True)
        
        # ===== CUSTOM AFMDW LOGO SECTION (LARGE) =====
        logo_frame = ttk.Frame(main_frame)
        logo_frame.pack(pady=(10, 20))
        
        # Try to display custom AFMDW logo (large - 200x200)
        logo_displayed = False
        if Image and ImageTk:
            logo_img = get_logo_image('large')
            if logo_img:
                try:
                    # Resize to 200x200 for login screen
                    logo_img = logo_img.resize((200, 200), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(logo_frame, image=photo)
                    logo_label.image = photo  # Keep reference to prevent garbage collection
                    logo_label.pack()
                    logo_displayed = True
                except Exception as e:
                    print(f"Logo display error: {e}")
        
        # Fallback if logo not displayed
        if not logo_displayed:
            # Create a styled shield emoji as fallback
            fallback_frame = tk.Frame(logo_frame, bg='#003366', width=200, height=200)
            fallback_frame.pack()
            fallback_frame.pack_propagate(False)
            
            shield_label = tk.Label(
                fallback_frame, 
                text="🛡️\nAFMDW", 
                font=("Arial", 40, "bold"),
                bg='#003366',
                fg='white'
            )
            shield_label.pack(expand=True)
        
        # ===== TITLE SECTION =====
        title_frame = ttk.Frame(main_frame)
        title_frame.pack(pady=(10, 30))
        
        # Main title
        title_label = ttk.Label(
            title_frame, 
            text="AFMDW", 
            font=("Helvetica", 28, "bold"), 
            foreground="#003366"
        )
        title_label.pack()
        
        # Subtitle
        subtitle_label = ttk.Label(
            title_frame, 
            text="Air Force Museum Development Wing", 
            font=("Helvetica", 11)
        )
        subtitle_label.pack()
        
        # Motto
        motto_label = ttk.Label(
            title_frame, 
            text="Semper Alta Pete - Always Aim High", 
            font=("Helvetica", 9, "italic"), 
            foreground="#B8860B"
        )
        motto_label.pack(pady=(5, 0))
        
        # Separator line
        separator = ttk.Separator(main_frame, orient='horizontal')
        separator.pack(fill='x', pady=15)
        
        # ===== LOGIN FORM =====
        form_frame = ttk.LabelFrame(main_frame, text="  Login  ", padding=25)
        form_frame.pack(fill="x", pady=(0, 20))
        
        # Username field
        username_label = ttk.Label(
            form_frame, 
            text="Username:", 
            font=("Helvetica", 10, "bold")
        )
        username_label.grid(row=0, column=0, sticky="w", pady=(5, 10), padx=5)
        
        self.username_var = tk.StringVar()
        username_entry = ttk.Entry(
            form_frame, 
            textvariable=self.username_var, 
            width=35, 
            font=("Helvetica", 11)
        )
        username_entry.grid(row=1, column=0, pady=(0, 15), padx=5, sticky="ew")
        username_entry.focus()
        
        # Password field
        password_label = ttk.Label(
            form_frame, 
            text="Password:", 
            font=("Helvetica", 10, "bold")
        )
        password_label.grid(row=2, column=0, sticky="w", pady=(5, 10), padx=5)
        
        self.password_var = tk.StringVar()
        password_entry = ttk.Entry(
            form_frame, 
            textvariable=self.password_var, 
            show="●", 
            width=35, 
            font=("Helvetica", 11)
        )
        password_entry.grid(row=3, column=0, pady=(0, 10), padx=5, sticky="ew")
        
        # Configure grid column to expand
        form_frame.columnconfigure(0, weight=1)
        
        # Bind Enter key for easy login
        username_entry.bind("<Return>", lambda e: password_entry.focus())
        password_entry.bind("<Return>", lambda e: self.do_login())
        
        # ===== BUTTON FRAME =====
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=(10, 20))
        
        # Login button (styled)
        login_btn = ttk.Button(
            btn_frame, 
            text="Login", 
            command=self.do_login, 
            width=18
        )
        login_btn.pack(side="left", padx=10)
        
        # Cancel button
        cancel_btn = ttk.Button(
            btn_frame, 
            text="Cancel", 
            command=self.dlg.destroy, 
            width=18
        )
        cancel_btn.pack(side="left", padx=10)
        
        # ===== FOOTER =====
        footer_frame = ttk.Frame(main_frame)
        footer_frame.pack(side="bottom", pady=(20, 10))
        
        # System info
        version_label = ttk.Label(
            footer_frame, 
            text="Accommodation Management System v16.0", 
            font=("Helvetica", 8), 
            foreground="gray"
        )
        version_label.pack()
        
        location_label = ttk.Label(
            footer_frame, 
            text="Swartkop Air Force Base, South Africa", 
            font=("Helvetica", 8), 
            foreground="gray"
        )
        location_label.pack()
        
        copyright_label = ttk.Label(
            footer_frame, 
            text="© 2024 AFMDW - All Rights Reserved", 
            font=("Helvetica", 7), 
            foreground="lightgray"
        )
        copyright_label.pack(pady=(5, 0))
        
        # Wait for dialog to close
        self.parent.wait_window(self.dlg)
        return self.username

    def do_login(self):
        username = self.username_var.get().strip()
        password = self.password_var.get()
        
        if not username or not password:
            messagebox.showerror("Login Error", "Please enter username and password")
            return
        
        if self.booking_mgr.verify_user_credentials(username, password):
            user = self.booking_mgr.users.get(username, {})
            
            if user.get("require_password_change", False):
                messagebox.showinfo(
                    "Password Change Required", 
                    f"Welcome {username}!\n\nYou must change your password on first login."
                )
                
                # Password change dialog
                change_dlg = tk.Toplevel(self.dlg)
                change_dlg.title("Change Password")
                change_dlg.geometry("400x250")
                change_dlg.transient(self.dlg)
                change_dlg.grab_set()
                
                # Center the password change dialog
                change_dlg.update_idletasks()
                x = (change_dlg.winfo_screenwidth() // 2) - 200
                y = (change_dlg.winfo_screenheight() // 2) - 125
                change_dlg.geometry(f"400x250+{x}+{y}")
                
                pwd_frame = ttk.Frame(change_dlg, padding=20)
                pwd_frame.pack(fill="both", expand=True)
                
                ttk.Label(pwd_frame, text="New Password:", font=("Helvetica", 10)).pack(pady=(10, 5))
                new_pwd_var = tk.StringVar()
                new_pwd_entry = ttk.Entry(pwd_frame, textvariable=new_pwd_var, show="●", width=30)
                new_pwd_entry.pack(pady=(0, 15))
                new_pwd_entry.focus()
                
                ttk.Label(pwd_frame, text="Confirm Password:", font=("Helvetica", 10)).pack(pady=(10, 5))
                confirm_pwd_var = tk.StringVar()
                confirm_pwd_entry = ttk.Entry(pwd_frame, textvariable=confirm_pwd_var, show="●", width=30)
                confirm_pwd_entry.pack(pady=(0, 20))
                
                def change_password():
                    new_pwd = new_pwd_var.get()
                    confirm_pwd = confirm_pwd_var.get()
                    
                    if not new_pwd:
                        messagebox.showerror("Error", "Password cannot be empty")
                        return
                    
                    if new_pwd != confirm_pwd:
                        messagebox.showerror("Error", "Passwords do not match")
                        return
                    
                    if len(new_pwd) < 4:
                        messagebox.showerror("Error", "Password must be at least 4 characters")
                        return
                    
                    try:
                        self.booking_mgr.set_user_password(username, new_pwd, require_password_change=False)
                        messagebox.showinfo("Success", "Password changed successfully")
                        self.username = username
                        change_dlg.destroy()
                        self.dlg.destroy()
                    except Exception as e:
                        messagebox.showerror("Error", f"Failed to change password: {e}")
                
                # Bind Enter key
                confirm_pwd_entry.bind("<Return>", lambda e: change_password())
                
                btn_frame = ttk.Frame(pwd_frame)
                btn_frame.pack(pady=10)
                
                ttk.Button(btn_frame, text="Change Password", command=change_password, width=18).pack(side="left", padx=5)
                ttk.Button(btn_frame, text="Cancel", command=change_dlg.destroy, width=18).pack(side="left", padx=5)
                
            else:
                # Successful login without password change
                self.username = username
                self.dlg.destroy()
        else:
            messagebox.showerror("Login Failed", "Invalid username or password")
            self.password_var.set("")
            
            # Shake effect for failed login (optional visual feedback)
            try:
                original_x = self.dlg.winfo_x()
                for i in range(3):
                    self.dlg.geometry(f"+{original_x + 10}+{self.dlg.winfo_y()}")
                    self.dlg.update()
                    self.dlg.after(50)
                    self.dlg.geometry(f"+{original_x - 10}+{self.dlg.winfo_y()}")
                    self.dlg.update()
                    self.dlg.after(50)
                self.dlg.geometry(f"+{original_x}+{self.dlg.winfo_y()}")
            except:
                pass


# ===== ACCOMMODATION APP - MAIN APPLICATION WITH CUSTOM LOGO =====
class AccommodationApp(tk.Tk):
    def __init__(self):
        super().__init__()
        
        self.title("AFMDW Accommodation Management System v16")
        self.geometry("1600x900")
        
        # Set window icon if logo exists
        try:
            if os.path.exists(LOGO_SMALL_PATH) and Image and ImageTk:
                icon_img = Image.open(LOGO_SMALL_PATH)
                icon_photo = ImageTk.PhotoImage(icon_img)
                self.iconphoto(True, icon_photo)
        except:
            pass
        
        # Initialize managers
        self.booking_mgr = BookingManager()
        self.jobcard_mgr = JobcardManager()
        
        # Create logo files if they don't exist
        create_afmdw_logo()
        
        # Show login
        login = LoginDialog(self, self.booking_mgr)
        self.current_user = login.show()
        
        if not self.current_user:
            self.destroy()
            return
        
        # State variables
        self.current_booking_id = None
        self.is_edit_mode = False
        self.temp_attachments = []
        self.current_pdf_path = None
        self.availability_tiles = {}
        self.availability_tiles_container = None  # FIX: Initialize container
        self._notified_flags = set()
        
        # Build UI
        self._build_ui()
        
        # Start clock
        self._update_clock()
        
        # Check for due bookouts
        self.after(2000, lambda: self._notify_due_bookouts())
        
        # Protocol for window close
        self.protocol("WM_DELETE_WINDOW", self._on_closing)

    def _on_closing(self):
        """Handle window closing"""
        if messagebox.askokcancel("Quit", "Do you want to quit?"):
            self.destroy()

    def _build_ui(self):
        """Build main user interface"""
        # Menu bar
        self._build_menu()
        
        # Header with custom AFMDW logo and clock
        self._build_header()
        
        # Main content area with notebook
        self._build_main_content()
    def _build_menu(self):
        """Build menu bar"""
        menubar = tk.Menu(self)
        self.config(menu=menubar)
        
        # File menu
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)
        file_menu.add_command(label="New Booking", command=self._new_booking)
        file_menu.add_command(label="Export to CSV", command=self._export_csv)
        file_menu.add_command(label="Export to Excel", command=self._export_excel)
        file_menu.add_command(label="Import from CSV", command=self._import_bookings)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self._on_closing)
        
        # Bookings menu
        bookings_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Bookings", menu=bookings_menu)
        bookings_menu.add_command(label="Query Bookings", command=self._query_bookings)
        bookings_menu.add_command(label="Review Future Booked Out", command=self._review_future_booked_out)
        bookings_menu.add_command(label="By Room & Meals", command=self._show_bookings_by_room_meals)
        
        # Reports menu
        reports_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Reports", menu=reports_menu)
        reports_menu.add_command(label="Monthly Report", command=self._generate_monthly_report)
        
        # Jobcards menu
        jobcards_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Jobcards", menu=jobcards_menu)
        jobcards_menu.add_command(label="Manage Jobcards", command=self._open_jobcard_manager)
        
        # Settings menu
        settings_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Settings", menu=settings_menu)
        settings_menu.add_command(label="Email Settings", command=self._show_email_settings)
        
        # Admin menu (only for admins)
        if self.booking_mgr.is_user_admin(self.current_user):
            admin_menu = tk.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="Admin", menu=admin_menu)
            admin_menu.add_command(label="User Management", command=self._manage_users)
        
        # Help menu
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Help", menu=help_menu)
        help_menu.add_command(label="About", command=self._show_about)

    def _build_header(self):
        """Build header with CUSTOM AFMDW LOGO, title, and clock"""
        header = ttk.Frame(self, relief="raised", borderwidth=2)
        header.pack(fill="x", padx=5, pady=5)
        
        # ===== CUSTOM AFMDW LOGO SECTION (LEFT) =====
        logo_frame = ttk.Frame(header)
        logo_frame.pack(side="left", padx=10, pady=5)
        
        # Try to display custom AFMDW logo (small - 60x60)
        logo_displayed = False
        if Image and ImageTk:
            logo_img = get_logo_image('small')
            if logo_img:
                try:
                    logo_img = logo_img.resize((60, 60), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(logo_frame, image=photo)
                    logo_label.image = photo  # Keep reference
                    logo_label.pack()
                    logo_displayed = True
                except Exception as e:
                    print(f"Logo display error: {e}")
        
        # Fallback if logo not displayed
        if not logo_displayed:
            fallback_label = tk.Label(
                logo_frame, 
                text="🛡️", 
                font=("Arial", 40),
                bg='white'
            )
            fallback_label.pack()
        
        # ===== TITLE SECTION (CENTER) =====
        title_frame = ttk.Frame(header)
        title_frame.pack(side="left", expand=True, fill="x", padx=20)
        
        main_title = ttk.Label(
            title_frame, 
            text="AFMDW Accommodation Management System", 
            font=("Helvetica", 18, "bold"), 
            foreground="#003366"
        )
        main_title.pack()
        
        subtitle = ttk.Label(
            title_frame, 
            text="Air Force Museum Development Wing • Swartkop Air Force Base", 
            font=("Helvetica", 9)
        )
        subtitle.pack()
        
        motto = ttk.Label(
            title_frame, 
            text="Semper Alta Pete - Always Aim High", 
            font=("Helvetica", 8, "italic"), 
            foreground="#B8860B"
        )
        motto.pack()
        
        # ===== CLOCK AND USER INFO SECTION (RIGHT) =====
        info_frame = ttk.Frame(header)
        info_frame.pack(side="right", padx=10, pady=5)
        
        # Digital clock
        self.clock_label = ttk.Label(
            info_frame, 
            text="", 
            font=("Helvetica", 14, "bold"), 
            foreground="#003366"
        )
        self.clock_label.pack()
        
        # Current user
        user_label = ttk.Label(
            info_frame, 
            text=f"Logged in as: {self.current_user}", 
            font=("Helvetica", 9)
        )
        user_label.pack()
        
        # Admin badge
        if self.booking_mgr.is_user_admin(self.current_user):
            admin_badge = ttk.Label(
                info_frame, 
                text="[ADMIN]", 
                font=("Helvetica", 9, "bold"), 
                foreground="red"
            )
            admin_badge.pack()

    def _update_clock(self):
        """Update digital clock - with safety check"""
        try:
            if self.winfo_exists():
                now = datetime.now()
                time_str = now.strftime("%H:%M:%S")
                date_str = now.strftime("%A, %d %B %Y")
                self.clock_label.config(text=f"{time_str}\n{date_str}")
                self.after(1000, self._update_clock)
        except Exception:
            pass

    def _build_main_content(self):
        """Build main content area with notebook tabs"""
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Tab 1: Booking Form
        booking_tab = ttk.Frame(notebook)
        notebook.add(booking_tab, text="📝 New Booking")
        self._build_booking_tab(booking_tab)
        
        # Tab 2: Room Availability
        availability_tab = ttk.Frame(notebook)
        notebook.add(availability_tab, text="🏨 Room Availability")
        self._build_availability_tab(availability_tab)
        
        # Tab 3: Bookings List
        list_tab = ttk.Frame(notebook)
        notebook.add(list_tab, text="📋 All Bookings")
        self._build_list_tab(list_tab)
        
        # Tab 4: Calendar View
        if Calendar:
            calendar_tab = ttk.Frame(notebook)
            notebook.add(calendar_tab, text="📅 Calendar")
            self._build_calendar_tab(calendar_tab)

    def _build_booking_tab(self, parent):
        """Build booking form tab"""
        # Form section
        form_frame = ttk.LabelFrame(parent, text="Booking Form", padding=10)
        form_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        self._build_booking_form(form_frame)

    def _build_availability_tab(self, parent):
        """Build availability tab"""
        avail_frame = ttk.LabelFrame(parent, text="Room Availability Overview", padding=10)
        avail_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        self._build_horizontal_availability(avail_frame)

    def _build_list_tab(self, parent):
        """Build bookings list tab"""
        list_frame = ttk.LabelFrame(parent, text="All Bookings", padding=10)
        list_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        self._build_bookings_list(list_frame)

    def _build_calendar_tab(self, parent):
        """Build calendar view tab"""
        if not Calendar:
            ttk.Label(parent, text="Calendar widget not available. Install tkcalendar.").pack(pady=50)
            return
        
        calendar_frame = ttk.Frame(parent, padding=10)
        calendar_frame.pack(fill="both", expand=True)
        
        cal = Calendar(calendar_frame, selectmode='day', date_pattern='yyyy-mm-dd')
        cal.pack(pady=20)
        
        info_label = ttk.Label(calendar_frame, text="Select a date to view bookings", font=("Helvetica", 10))
        info_label.pack(pady=10)
        
        def show_date_bookings():
            selected_date = cal.get_date()
            bookings_on_date = []
            
            for b in self.booking_mgr.bookings:
                try:
                    from_date = datetime.fromisoformat(b.get("from_date", "")).date()
                    to_date = datetime.fromisoformat(b.get("to_date", "")).date()
                    sel_date = datetime.strptime(selected_date, "%Y-%m-%d").date()
                    
                    if from_date <= sel_date < to_date:
                        bookings_on_date.append(b)
                except Exception:
                    continue
            
            if bookings_on_date:
                msg = f"Bookings on {selected_date}:\n\n"
                for b in bookings_on_date:
                    msg += f"• {b.get('name', 'Unknown')} - {b.get('room_type', 'N/A')}\n"
                messagebox.showinfo("Bookings", msg)
            else:
                messagebox.showinfo("Bookings", f"No bookings on {selected_date}")
        
        ttk.Button(calendar_frame, text="Show Bookings for Selected Date", command=show_date_bookings).pack(pady=10)

    def _open_jobcard_manager(self):
        """Open jobcard management window"""
        JobcardManagerUI(self, self.jobcard_mgr, on_change_callback=self._refresh_horizontal_availability).show()

    def _show_about(self):
        """Show about dialog with CUSTOM AFMDW LOGO"""
        about_dlg = tk.Toplevel(self)
        about_dlg.title("About AFMDW")
        about_dlg.geometry("500x600")
        about_dlg.resizable(False, False)
        
        # Center dialog
        about_dlg.update_idletasks()
        x = (about_dlg.winfo_screenwidth() // 2) - 250
        y = (about_dlg.winfo_screenheight() // 2) - 300
        about_dlg.geometry(f"500x600+{x}+{y}")
        
        main_frame = ttk.Frame(about_dlg, padding=20)
        main_frame.pack(fill="both", expand=True)
        
        # Logo
        logo_frame = ttk.Frame(main_frame)
        logo_frame.pack(pady=10)
        
        if Image and ImageTk:
            logo_img = get_logo_image('large')
            if logo_img:
                try:
                    logo_img = logo_img.resize((120, 120), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(logo_frame, image=photo)
                    logo_label.image = photo
                    logo_label.pack()
                except:
                    ttk.Label(logo_frame, text="🛡️", font=("Arial", 60)).pack()
            else:
                ttk.Label(logo_frame, text="🛡️", font=("Arial", 60)).pack()
        else:
            ttk.Label(logo_frame, text="🛡️", font=("Arial", 60)).pack()
        
        # Title
        ttk.Label(main_frame, text="AFMDW", font=("Helvetica", 20, "bold"), foreground="#003366").pack(pady=5)
        ttk.Label(main_frame, text="Accommodation Management System", font=("Helvetica", 12)).pack()
        ttk.Label(main_frame, text="Version 16.0 - Complete", font=("Helvetica", 10, "italic")).pack(pady=5)
        
        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=15)
        
        # Info text
        info_text = tk.Text(main_frame, wrap="word", height=15, width=50, font=("Helvetica", 9))
        info_text.pack(fill="both", expand=True, pady=10)
        
        about_content = """Air Force Museum Development Wing
Swartkop Air Force Base, South Africa

FEATURES:
• Custom AFMDW Logo Integration
• Special Booking with custom rates (meals included)
• Bucanneer Buildings (84 beds)
• Bungalow Numbers (48 beds)
• 50 Man Tab support
• Tented Accommodation
• Live room availability with DEFECT badges
• PDF generation with custom logo
• Email notifications
• Jobcard management
• User management
• Monthly reports
• Import/Export functionality
• Dropdown calendars
• Digital clock

MOTTO:
Semper Alta Pete - Always Aim High

© 2024 AFMDW - All Rights Reserved
"""
        
        info_text.insert("1.0", about_content)
        info_text.config(state="disabled")
        
        ttk.Button(main_frame, text="Close", command=about_dlg.destroy).pack(pady=10)

    def _build_booking_form(self, parent):
        """Build the booking form with SPECIAL BOOKING CHECKBOX - MEALS INCLUDED IN SPECIAL RATE"""
        canvas_widget = tk.Canvas(parent, height=350)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas_widget.yview)
        scrollable_frame = ttk.Frame(canvas_widget)
        scrollable_frame.bind("<Configure>", lambda e: canvas_widget.configure(scrollregion=canvas_widget.bbox("all")))
        canvas_widget.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas_widget.configure(yscrollcommand=scrollbar.set)
        canvas_widget.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        form = ttk.Frame(scrollable_frame)
        form.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Three columns
        col1 = ttk.Frame(form)
        col2 = ttk.Frame(form)
        col3 = ttk.Frame(form)
        col1.grid(row=0, column=0, sticky="nsew", padx=5)
        col2.grid(row=0, column=1, sticky="nsew", padx=5)
        col3.grid(row=0, column=2, sticky="nsew", padx=5)
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)
        form.columnconfigure(2, weight=1)
        
        # ===== COLUMN 1 - PERSONAL DETAILS =====
        row = 0
        ttk.Label(col1, text="PERSONAL DETAILS", font=("Helvetica", 9, "bold")).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,5))
        row += 1
        
        personal_fields = [
            ("Name:", "name_var"),
            ("Force No:", "force_no_var"),
            ("Authority No:", "authority_number_var"),
            ("Unit:", "unit_var"),
            ("Rank:", "rank_var"),
            ("Phone:", "phone_var"),
            ("Email:", "email_var")
        ]
        
        for label, var_name in personal_fields:
            ttk.Label(col1, text=label, font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
            setattr(self, var_name, tk.StringVar())
            ttk.Entry(col1, textvariable=getattr(self, var_name), width=28, font=("Helvetica", 8)).grid(row=row, column=1, sticky="w", pady=2)
            row += 1
        
        # ===== COLUMN 2 - BOOKING DETAILS =====
        row = 0
        ttk.Label(col2, text="BOOKING DETAILS", font=("Helvetica", 9, "bold")).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,5))
        row += 1
        
        ttk.Label(col2, text="Room Type:", font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
        self.room_type_var = tk.StringVar()
        
        # Room types WITHOUT Special Booking (it's now a checkbox)
        room_types_list = list(BEDS_PER_ROOMTYPE.keys())
        
        room_combo = ttk.Combobox(col2, textvariable=self.room_type_var, values=room_types_list, state="readonly", width=26, font=("Helvetica", 8))
        room_combo.grid(row=row, column=1, sticky="w", pady=2)
        room_combo.bind("<<ComboboxSelected>>", lambda e: self._on_room_type_change())
        row += 1
        
        # NEW: SPECIAL BOOKING CHECKBOX (MEALS INCLUDED IN RATE)
        self.special_booking_enabled_var = tk.BooleanVar(value=False)
        special_booking_check = ttk.Checkbutton(
            col2, 
            text="✓ Special Booking (Custom Rate)", 
            variable=self.special_booking_enabled_var, 
            command=self._on_special_booking_toggle
        )
        special_booking_check.grid(row=row, column=0, columnspan=2, sticky="w", pady=4)
        row += 1
        
        # Bungalow Number (conditional)
        self.bungalow_number_label = ttk.Label(col2, text="Bungalow No:*", font=("Helvetica", 8, "bold"), foreground="red")
        self.bungalow_number_label.grid(row=row, column=0, sticky="w", pady=2)
        self.bungalow_number_label.grid_remove()
        self.bungalow_number_var = tk.StringVar()
        self.bungalow_number_combo = ttk.Combobox(col2, textvariable=self.bungalow_number_var, values=BUNGALOW_NUMBERS, width=26, font=("Helvetica",8))
        self.bungalow_number_combo.grid(row=row, column=1, sticky="w", pady=2)
        self.bungalow_number_combo.grid_remove()
        
        # BUCANNEER Number (conditional)
        self.bucanneer_number_label = ttk.Label(col2, text="Bucanneer Building:*", font=("Helvetica", 8, "bold"), foreground="red")
        self.bucanneer_number_label.grid(row=row, column=0, sticky="w", pady=2)
        self.bucanneer_number_label.grid_remove()
        self.bucanneer_number_var = tk.StringVar()
        self.bucanneer_number_combo = ttk.Combobox(col2, textvariable=self.bucanneer_number_var, values=BUCANNEER_NUMBERS, width=26, font=("Helvetica",8))
        self.bucanneer_number_combo.grid(row=row, column=1, sticky="w", pady=2)
        self.bucanneer_number_combo.grid_remove()
        
        # TENTED RATE (conditional - for Tented Accommodation)
        self.tented_rate_label = ttk.Label(col2, text="Tented rate P/P per day (R):", font=("Helvetica", 8, "bold"), foreground="purple")
        self.tented_rate_label.grid(row=row, column=0, sticky="w", pady=2)
        self.tented_rate_label.grid_remove()
        self.tented_rate_var = tk.DoubleVar(value=0.0)
        self.tented_rate_entry = ttk.Entry(col2, textvariable=self.tented_rate_var, width=26, font=("Helvetica", 8))
        self.tented_rate_entry.grid(row=row, column=1, sticky="w", pady=2)
        self.tented_rate_entry.grid_remove()
        self.tented_rate_entry.bind('<KeyRelease>', lambda e: self._calculate_quick())
        
        # NEW: SPECIAL BOOKING RATE (conditional - when checkbox ticked) - MEALS INCLUDED
        self.special_booking_rate_label = ttk.Label(col2, text="Special Rate per night (R):*", font=("Helvetica", 8, "bold"), foreground="darkgreen")
        self.special_booking_rate_label.grid(row=row, column=0, sticky="w", pady=2)
        self.special_booking_rate_label.grid_remove()
        self.special_booking_rate_var = tk.DoubleVar(value=0.0)
        self.special_booking_rate_entry = ttk.Entry(col2, textvariable=self.special_booking_rate_var, width=26, font=("Helvetica", 8))
        self.special_booking_rate_entry.grid(row=row, column=1, sticky="w", pady=2)
        self.special_booking_rate_entry.grid_remove()
        self.special_booking_rate_entry.bind('<KeyRelease>', lambda e: self._calculate_quick())
        
        # Store row number for managing grid positions
        self.conditional_field_row = row
        row += 1
        
        # From Date with DROPDOWN CALENDAR
        ttk.Label(col2, text="From Date:", font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
        if DateEntry:
            self.from_date_var = DateEntry(col2, width=26, date_pattern="yyyy-mm-dd", font=("Helvetica", 8))
            self.from_date_var.grid(row=row, column=1, sticky="w", pady=2)
            self.from_date_var.bind("<<DateEntrySelected>>", lambda e: self._calculate_quick())
        else:
            self.from_date_var = tk.StringVar(value=date.today().isoformat())
            ttk.Entry(col2, textvariable=self.from_date_var, width=28, font=("Helvetica", 8)).grid(row=row, column=1, sticky="w", pady=2)
        row += 1
        
        # To Date with DROPDOWN CALENDAR
        ttk.Label(col2, text="To Date:", font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
        if DateEntry:
            self.to_date_var = DateEntry(col2, width=26, date_pattern="yyyy-mm-dd", font=("Helvetica", 8))
            self.to_date_var.grid(row=row, column=1, sticky="w", pady=2)
            self.to_date_var.bind("<<DateEntrySelected>>", lambda e: self._calculate_quick())
        else:
            self.to_date_var = tk.StringVar(value=(date.today() + timedelta(days=1)).isoformat())
            ttk.Entry(col2, textvariable=self.to_date_var, width=28, font=("Helvetica", 8)).grid(row=row, column=1, sticky="w", pady=2)
        row += 1
        
        ttk.Label(col2, text="Occupants:", font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
        self.occupants_var = tk.IntVar(value=1)
        ttk.Spinbox(col2, from_=1, to=100, textvariable=self.occupants_var, width=26, font=("Helvetica", 8), command=self._calculate_quick).grid(row=row, column=1, sticky="w", pady=2)
        row += 1
        
        ttk.Label(col2, text="Spouse Options:", font=("Helvetica", 8, "bold"), foreground="darkgreen").grid(row=row, column=0, columnspan=2, sticky="w", pady=(5,2))
        row += 1
        self.spouse_with_meals_var = tk.BooleanVar()
        ttk.Checkbutton(col2, text="Spouse with meals (R31)", variable=self.spouse_with_meals_var, 
                       command=lambda: (self.spouse_without_meals_var.set(False) if self.spouse_with_meals_var.get() else None, self._calculate_quick())).grid(row=row, column=0, columnspan=2, sticky="w", pady=1)
        row += 1
        self.spouse_without_meals_var = tk.BooleanVar()
        ttk.Checkbutton(col2, text="Spouse without meals (R21)", variable=self.spouse_without_meals_var, 
                       command=lambda: (self.spouse_with_meals_var.set(False) if self.spouse_without_meals_var.get() else None, self._calculate_quick())).grid(row=row, column=0, columnspan=2, sticky="w", pady=1)
        row += 1
        
        self.casual_breakfast_var = tk.BooleanVar()
        ttk.Checkbutton(col2, text=f"Casual breakfast only (R{CASUAL_BREAKFAST_PRICE:.0f})", variable=self.casual_breakfast_var, command=self._calculate_quick).grid(row=row, column=0, columnspan=2, sticky="w", pady=3)
        row += 1
        
        # NEW: Store reference to meals checkbox widget for showing/hiding (HIDDEN WHEN SPECIAL BOOKING)
        self.meals_var = tk.BooleanVar(value=True)
        self.meals_checkbox = ttk.Checkbutton(col2, text="Meals Included", variable=self.meals_var, command=self._calculate_quick)
        self.meals_checkbox.grid(row=row, column=1, sticky="w", pady=2)
        self.meals_checkbox_row = row
        row += 1
        
        ttk.Label(col2, text="Context:", font=("Helvetica", 8, "bold"), foreground="blue").grid(row=row, column=0, sticky="w", pady=2)
        self.context_var = tk.StringVar(value="normal")
        context_combo = ttk.Combobox(col2, textvariable=self.context_var, values=["normal","sport"], state="readonly", width=26, font=("Helvetica",8))
        context_combo.grid(row=row, column=1, sticky="w", pady=2)
        context_combo.bind("<<ComboboxSelected>>", lambda e: self._update_sport_controls())
        row += 1
        
        ttk.Label(col2, text="Special:", font=("Helvetica", 8)).grid(row=row, column=0, sticky="w", pady=2)
        self.special_request_var = tk.StringVar()
        special_combo = ttk.Combobox(col2, textvariable=self.special_request_var, 
                                     values=["","Sport groups","Caravan Stand","Tented accommodation"], 
                                     width=26, font=("Helvetica",8))
        special_combo.grid(row=row, column=1, sticky="w", pady=2)
        special_combo.bind("<<ComboboxSelected>>", lambda e: (self._update_sport_controls(), self._on_special_request_change()))
        row += 1
        
        self.sport_standard_var = tk.BooleanVar()
        self.sport_standard_check = ttk.Checkbutton(col2, text="Sport Standard", variable=self.sport_standard_var, command=self._calculate_quick)
        self.sport_standard_check.grid(row=row, column=1, sticky="w", pady=2)
        row += 1
        
        self.sport_standard_explanation = ttk.Label(col2, text="", font=("Helvetica",7), foreground="blue", wraplength=220)
        self.sport_standard_explanation.grid(row=row, column=0, columnspan=2, sticky="w", pady=1)
        row += 1
        
        # ===== COLUMN 3 - DIET & ACTIONS =====
        row = 0
        ttk.Label(col3, text="SPECIAL DIET", font=("Helvetica", 9, "bold")).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,5))
        row += 1
        self.diet_selected_var = tk.BooleanVar()
        ttk.Checkbutton(col3, text="Diet Required", variable=self.diet_selected_var, command=self._calculate_quick).grid(row=row, column=0, columnspan=2, sticky="w", pady=2)
        row += 1
        ttk.Label(col3, text="Price/day:", font=("Helvetica",8)).grid(row=row, column=0, sticky="w", pady=2)
        self.diet_price_var = tk.DoubleVar(value=0.0)
        diet_entry = ttk.Entry(col3, textvariable=self.diet_price_var, width=12, font=("Helvetica",8))
        diet_entry.grid(row=row, column=1, sticky="w", pady=2)
        diet_entry.bind('<KeyRelease>', lambda e: self._calculate_quick())
        row += 1
        self.diet_include_spouse_var = tk.BooleanVar()
        ttk.Checkbutton(col3, text="Include spouse", variable=self.diet_include_spouse_var, command=self._calculate_quick).grid(row=row, column=0, columnspan=2, sticky="w", pady=2)
        row += 1
        ttk.Separator(col3, orient="horizontal").grid(row=row, column=0, columnspan=2, sticky="ew", pady=8)
        row += 1
        
        ttk.Label(col3, text="ACTIONS", font=("Helvetica", 9, "bold")).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,3))
        row += 1
        btn_width = 18
        
        action_buttons = [
            ("Calculate", self._calculate_quick),
            ("Show Details", self._show_detailed_calculation),
            ("Query", self._query_bookings),
            ("Save", self._save_booking),
            ("Edit Selected", self._edit_from_list),
        ]
        
        for text, command in action_buttons:
            ttk.Button(col3, text=text, command=command, width=btn_width).grid(row=row, column=0, columnspan=2, pady=1)
            row += 1
        
        self.cancel_edit_btn = ttk.Button(col3, text="Cancel Edit", command=self._cancel_edit, width=btn_width, state="disabled")
        self.cancel_edit_btn.grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        self.delete_booking_btn = ttk.Button(col3, text="Delete", command=self._delete_current_booking, width=btn_width, state="disabled")
        self.delete_booking_btn.grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        ttk.Button(col3, text="New", command=self._new_booking, width=btn_width).grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        ttk.Button(col3, text="Generate PDF", command=self._generate_pdf, width=btn_width).grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        self.open_pdf_btn = ttk.Button(col3, text="Open PDF", command=self._open_booking_pdf, width=btn_width, state="disabled")
        self.open_pdf_btn.grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        self.print_pdf_btn = ttk.Button(col3, text="Print PDF", command=self._print_booking_pdf, width=btn_width, state="disabled")
        self.print_pdf_btn.grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        ttk.Button(col3, text="Send Email", command=self._send_email_confirmation, width=btn_width).grid(row=row, column=0, columnspan=2, pady=1)
        row += 1
        ttk.Separator(col3, orient="horizontal").grid(row=row, column=0, columnspan=2, sticky="ew", pady=8)
        row += 1
        ttk.Label(col3, text="TOTAL", font=("Helvetica", 9, "bold")).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,3))
        row += 1
        self.quick_total_label = ttk.Label(col3, text="R 0.00", font=("Helvetica", 12, "bold"), foreground="green")
        self.quick_total_label.grid(row=row, column=0, columnspan=2, pady=5)
        
        self._update_sport_controls()

    def _on_special_booking_toggle(self):
        """Show/hide special booking rate field when checkbox is ticked - MEALS INCLUDED IN SPECIAL RATE"""
        if self.special_booking_enabled_var.get():
            # Show special rate field
            self.special_booking_rate_label.grid()
            self.special_booking_rate_entry.grid()
            
            # Hide other conditional fields
            self.bungalow_number_label.grid_remove()
            self.bungalow_number_combo.grid_remove()
            self.bucanneer_number_label.grid_remove()
            self.bucanneer_number_combo.grid_remove()
            self.tented_rate_label.grid_remove()
            self.tented_rate_entry.grid_remove()
            
            # NEW: Hide meals checkbox (meals are INCLUDED in special rate)
            if hasattr(self, 'meals_checkbox'):
                self.meals_checkbox.grid_remove()
            
            # Force meals to True (always included in special booking rate)
            self.meals_var.set(True)
            
        else:
            # Hide special rate field
            self.special_booking_rate_label.grid_remove()
            self.special_booking_rate_entry.grid_remove()
            self.special_booking_rate_var.set(0.0)
            
            # NEW: Show meals checkbox again
            if hasattr(self, 'meals_checkbox') and hasattr(self, 'meals_checkbox_row'):
                self.meals_checkbox.grid(row=self.meals_checkbox_row, column=1, sticky="w", pady=2)
            
            # Re-show appropriate field based on room type
            self._on_room_type_change()
        
        self._calculate_quick()

    def _on_room_type_change(self):
        """Handle room type selection changes - WITH BUCANNEER SUPPORT"""
        room_type = self.room_type_var.get()
        
        # If special booking is enabled, don't show any room-specific fields
        if self.special_booking_enabled_var.get():
            self.bungalow_number_label.grid_remove()
            self.bungalow_number_combo.grid_remove()
            self.bucanneer_number_label.grid_remove()
            self.bucanneer_number_combo.grid_remove()
            self.tented_rate_label.grid_remove()
            self.tented_rate_entry.grid_remove()
            return
        
        # Hide all conditional fields first
        self.bungalow_number_label.grid_remove()
        self.bungalow_number_combo.grid_remove()
        self.bucanneer_number_label.grid_remove()
        self.bucanneer_number_combo.grid_remove()
        self.tented_rate_label.grid_remove()
        self.tented_rate_entry.grid_remove()
        
        # Clear values
        self.bungalow_number_var.set("")
        self.bucanneer_number_var.set("")
        
        # Show appropriate field based on room type
        if room_type == "Bungalow":
            self.bungalow_number_label.grid()
            self.bungalow_number_combo.grid()
        elif room_type == "Bucanneer":
            self.bucanneer_number_label.grid()
            self.bucanneer_number_combo.grid()
        elif room_type == "Tented Accommodation":
            self.tented_rate_label.grid()
            self.tented_rate_entry.grid()
        
        self._calculate_quick()
        try:
            self._refresh_horizontal_availability()
        except Exception:
            pass

    def _on_special_request_change(self):
        """Handle special request changes - tented accommodation"""
        special = self.special_request_var.get()
        
        # Don't show tented rate if special booking is enabled
        if self.special_booking_enabled_var.get():
            return
        
        if special == "Tented accommodation":
            self.tented_rate_label.grid()
            self.tented_rate_entry.grid()
            # Hide room-specific fields
            self.bungalow_number_label.grid_remove()
            self.bungalow_number_combo.grid_remove()
            self.bucanneer_number_label.grid_remove()
            self.bucanneer_number_combo.grid_remove()
        else:
            # Re-show room-specific fields based on room type
            self._on_room_type_change()
        
        self._calculate_quick()

    def _update_sport_controls(self):
        """Update sport-related controls visibility and explanation"""
        context = self.context_var.get()
        special = self.special_request_var.get()
        
        if context == "sport" and special == "Sport groups":
            self.sport_standard_check.grid()
            if self.sport_standard_var.get():
                self.sport_standard_explanation.config(text=f"R{SPECIAL_REQUEST_PRICE_SPORT_GROUP:.2f} per group per day")
            else:
                self.sport_standard_explanation.config(text="Standard sport rate will apply")
        elif context == "normal" and special == "Sport groups":
            self.sport_standard_check.grid_remove()
            self.sport_standard_var.set(False)
            self.sport_standard_explanation.config(text=f"R{SPECIAL_REQUEST_PRICE_SPORT_GROUP:.2f} per person per day")
        else:
            self.sport_standard_check.grid_remove()
            self.sport_standard_var.set(False)
            self.sport_standard_explanation.config(text="")
        
        self._calculate_quick()

    def _calculate_quick(self):
        """Quick calculation - just show total"""
        try:
            booking = self._gather_form_booking()
            charge = self.booking_mgr.compute_charge(booking)
            self.quick_total_label.config(text=f"R {charge['total_stay']:.2f}")
        except Exception:
            self.quick_total_label.config(text="R 0.00")
    def _gather_form_booking(self):
        """Gather all form data into a booking dictionary - WITH SPECIAL BOOKING CHECKBOX"""
        if isinstance(self.from_date_var, tk.StringVar):
            from_date_str = self.from_date_var.get()
        else:
            from_date_str = self.from_date_var.get_date().isoformat()
        
        if isinstance(self.to_date_var, tk.StringVar):
            to_date_str = self.to_date_var.get()
        else:
            to_date_str = self.to_date_var.get_date().isoformat()
        
        has_spouse = self.spouse_with_meals_var.get() or self.spouse_without_meals_var.get()
        spouse_meals_option = "with_meals" if self.spouse_with_meals_var.get() else "without_meals"
        
        return {
            "name": self.name_var.get().strip(),
            "force_no": self.force_no_var.get().strip(),
            "authority_number": self.authority_number_var.get().strip(),
            "unit": self.unit_var.get().strip(),
            "rank": self.rank_var.get().strip(),
            "phone": self.phone_var.get().strip(),
            "email": self.email_var.get().strip(),
            "room_type": self.room_type_var.get(),
            "bungalow_number": self.bungalow_number_var.get().strip(),
            "bucanneer_number": self.bucanneer_number_var.get().strip(),
            "special_booking_enabled": bool(self.special_booking_enabled_var.get()),
            "special_booking_rate": float(self.special_booking_rate_var.get()) if hasattr(self, 'special_booking_rate_var') else 0.0,
            "from_date": from_date_str,
            "to_date": to_date_str,
            "occupants": int(self.occupants_var.get()),
            "spouse": has_spouse,
            "spouse_meals_option": spouse_meals_option,
            "meals": bool(self.meals_var.get()),
            "context": self.context_var.get(),
            "special_request": self.special_request_var.get(),
            "sport_standard": bool(self.sport_standard_var.get()),
            "diet_selected": bool(self.diet_selected_var.get()),
            "diet_price": float(self.diet_price_var.get()),
            "diet_include_spouse": bool(self.diet_include_spouse_var.get()),
            "casual_breakfast": bool(self.casual_breakfast_var.get()),
            "tented_rate_per_person_per_day": float(self.tented_rate_var.get()),
            "created_by": self.current_user,
            "attachments": list(self.temp_attachments or [])
        }

    def _load_booking_into_form(self, booking: dict):
        """Load booking data into form fields - WITH SPECIAL BOOKING CHECKBOX"""
        self.name_var.set(booking.get("name", ""))
        self.force_no_var.set(booking.get("force_no", ""))
        self.authority_number_var.set(booking.get("authority_number", ""))
        self.unit_var.set(booking.get("unit", ""))
        self.rank_var.set(booking.get("rank", ""))
        self.phone_var.set(booking.get("phone", ""))
        self.email_var.set(booking.get("email", ""))
        
        self.room_type_var.set(booking.get("room_type", ""))
        
        # Load special booking checkbox state
        special_booking_enabled = booking.get("special_booking_enabled", False)
        self.special_booking_enabled_var.set(special_booking_enabled)
        
        if special_booking_enabled:
            self.special_booking_rate_var.set(booking.get("special_booking_rate", 0.0))
            self._on_special_booking_toggle()
        else:
            self._on_room_type_change()
            
            if booking.get("room_type") == "Bungalow":
                self.bungalow_number_var.set(booking.get("bungalow_number", ""))
            elif booking.get("room_type") == "Bucanneer":
                self.bucanneer_number_var.set(booking.get("bucanneer_number", ""))
            elif booking.get("room_type") == "Tented Accommodation":
                self.tented_rate_var.set(booking.get("tented_rate_per_person_per_day", 0.0))
        
        if DateEntry:
            try:
                from_date = datetime.fromisoformat(booking.get("from_date", "")).date()
                self.from_date_var.set_date(from_date)
            except:
                pass
            try:
                to_date = datetime.fromisoformat(booking.get("to_date", "")).date()
                self.to_date_var.set_date(to_date)
            except:
                pass
        else:
            self.from_date_var.set(booking.get("from_date", ""))
            self.to_date_var.set(booking.get("to_date", ""))
        
        self.occupants_var.set(booking.get("occupants", 1))
        
        has_spouse = booking.get("spouse", False)
        spouse_meals = booking.get("spouse_meals_option", "with_meals")
        if has_spouse:
            if spouse_meals == "with_meals":
                self.spouse_with_meals_var.set(True)
                self.spouse_without_meals_var.set(False)
            else:
                self.spouse_without_meals_var.set(True)
                self.spouse_with_meals_var.set(False)
        else:
            self.spouse_with_meals_var.set(False)
            self.spouse_without_meals_var.set(False)
        
        self.casual_breakfast_var.set(booking.get("casual_breakfast", False))
        self.meals_var.set(booking.get("meals", True))
        self.context_var.set(booking.get("context", "normal"))
        self.special_request_var.set(booking.get("special_request", ""))
        
        if booking.get("special_request") == "Tented accommodation" or booking.get("room_type") == "Tented Accommodation":
            self.tented_rate_var.set(booking.get("tented_rate_per_person_per_day", 0.0))
            self._on_special_request_change()
        
        self.sport_standard_var.set(booking.get("sport_standard", False))
        self.diet_selected_var.set(booking.get("diet_selected", False))
        self.diet_price_var.set(booking.get("diet_price", 0.0))
        self.diet_include_spouse_var.set(booking.get("diet_include_spouse", False))
        
        self.temp_attachments = list(booking.get("attachments", []))
        
        self._update_sport_controls()
        self._calculate_quick()

    def _new_booking(self):
        """Clear form for new booking"""
        self.current_booking_id = None
        self.is_edit_mode = False
        
        self.name_var.set("")
        self.force_no_var.set("")
        self.authority_number_var.set("")
        self.unit_var.set("")
        self.rank_var.set("")
        self.phone_var.set("")
        self.email_var.set("")
        self.room_type_var.set("")
        self.bungalow_number_var.set("")
        self.bucanneer_number_var.set("")
        
        if hasattr(self, 'special_booking_enabled_var'):
            self.special_booking_enabled_var.set(False)
        if hasattr(self, 'special_booking_rate_var'):
            self.special_booking_rate_var.set(0.0)
        
        if hasattr(self, 'tented_rate_var'):
            self.tented_rate_var.set(0.0)
        
        if DateEntry:
            self.from_date_var.set_date(date.today())
            self.to_date_var.set_date(date.today() + timedelta(days=1))
        else:
            self.from_date_var.set(date.today().isoformat())
            self.to_date_var.set((date.today() + timedelta(days=1)).isoformat())
        
        self.occupants_var.set(1)
        self.spouse_with_meals_var.set(False)
        self.spouse_without_meals_var.set(False)
        self.casual_breakfast_var.set(False)
        self.meals_var.set(True)
        self.context_var.set("normal")
        self.special_request_var.set("")
        self.sport_standard_var.set(False)
        self.diet_selected_var.set(False)
        self.diet_price_var.set(0.0)
        self.diet_include_spouse_var.set(False)
        self.temp_attachments = []
        
        if hasattr(self, 'meals_checkbox') and hasattr(self, 'meals_checkbox_row'):
            self.meals_checkbox.grid(row=self.meals_checkbox_row, column=1, sticky="w", pady=2)
        
        try:
            self.cancel_edit_btn.config(state="disabled")
            self.delete_booking_btn.config(state="disabled")
        except:
            pass
        
        try:
            self.special_booking_rate_label.grid_remove()
            self.special_booking_rate_entry.grid_remove()
        except:
            pass
        
        self._on_room_type_change()
        self._calculate_quick()

    def _save_booking(self):
        """Save or update booking with validation - WITH SPECIAL BOOKING CHECKBOX"""
        booking = self._gather_form_booking()
        
        # Validation
        if not booking["name"]:
            messagebox.showerror("Validation", "Name is required")
            return
        
        if booking.get("special_booking_enabled", False):
            if booking.get("special_booking_rate", 0) <= 0:
                messagebox.showerror("Validation", "Special Rate per night is required when Special Booking is enabled")
                return
            if not booking.get("room_type"):
                messagebox.showerror("Validation", "Room Type is required (even for Special Bookings)")
                return
        else:
            if (booking["special_request"] != "Tented accommodation" and 
                booking["room_type"] not in ["Tented Accommodation"] and 
                not booking["room_type"]):
                messagebox.showerror("Validation", "Room Type is required (except for Tented accommodation)")
                return
        
        if not booking.get("special_booking_enabled") and booking["room_type"] == "Bungalow" and not booking.get("bungalow_number"):
            messagebox.showerror("Validation", "Bungalow Number is required for Bungalow bookings")
            return
        
        if not booking.get("special_booking_enabled") and booking["room_type"] == "Bucanneer" and not booking.get("bucanneer_number"):
            messagebox.showerror("Validation", "Bucanneer Building is required for Bucanneer bookings")
            return
        
        if (booking["special_request"] == "Tented accommodation" or booking["room_type"] == "Tented Accommodation") and booking.get("tented_rate_per_person_per_day", 0) <= 0:
            messagebox.showerror("Validation", "Tented rate per person per day is required for Tented accommodation")
            return
        
        if not booking["from_date"] or not booking["to_date"]:
            messagebox.showerror("Validation", "From Date and To Date are required")
            return
        
        try:
            from_date_str = booking["from_date"]
            to_date_str = booking["to_date"]
            
            if isinstance(from_date_str, date):
                from_dt = from_date_str
            else:
                from_dt = datetime.fromisoformat(str(from_date_str)).date()
            
            if isinstance(to_date_str, date):
                to_dt = to_date_str
            else:
                to_dt = datetime.fromisoformat(str(to_date_str)).date()
            
            if to_dt <= from_dt:
                messagebox.showerror("Validation", "To Date must be after From Date")
                return
        except Exception as e:
            messagebox.showerror("Validation", f"Invalid date format: {e}")
            return
        
        if booking["occupants"] <= 0:
            messagebox.showerror("Validation", "Occupants must be at least 1")
            return
        
        if booking["room_type"] not in ["Tented Accommodation"]:
            valid, msg = self.booking_mgr.validate_occupants_against_beds(
                booking, 
                exclude_booking_id=self.current_booking_id if self.is_edit_mode else None
            )
            if not valid:
                messagebox.showerror("Capacity Exceeded", msg)
                return
        
        try:
            if self.is_edit_mode and self.current_booking_id:
                booking["id"] = self.current_booking_id
                self.booking_mgr.update_booking(self.current_booking_id, booking)
                messagebox.showinfo("Success", "Booking updated successfully")
            else:
                result = self.booking_mgr.add_booking(booking)
                self.current_booking_id = result["id"]
                messagebox.showinfo("Success", "Booking saved successfully")
            
            self._refresh_list()
            self._refresh_horizontal_availability()
            self._calculate_quick()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save booking: {str(e)}")

    def _show_detailed_calculation(self):
        """Show detailed breakdown of charges - WITH SPECIAL BOOKING CHECKBOX"""
        booking = self._gather_form_booking()
        if not booking["name"]:
            messagebox.showwarning("Calculate", "Name required")
            return
        
        if booking.get("special_booking_enabled", False):
            if booking.get("special_booking_rate", 0) <= 0:
                messagebox.showerror("Validation Error", "Special Rate per night is required!")
                return
            if not booking.get("room_type"):
                messagebox.showerror("Validation Error", "Room Type is required!")
                return
        else:
            if (booking["special_request"] != "Tented accommodation" and 
                booking["room_type"] not in ["Tented Accommodation"] and 
                not booking["room_type"]):
                messagebox.showwarning("Calculate", "Room Type required")
                return
        
        if not booking.get("special_booking_enabled"):
            if booking["room_type"] == "Bungalow" and not booking.get("bungalow_number"):
                messagebox.showerror("Validation Error", "Bungalow Number required!")
                return
            
            if booking["room_type"] == "Bucanneer" and not booking.get("bucanneer_number"):
                messagebox.showerror("Validation Error", "Bucanneer Building required!")
                return
        
        charge = self.booking_mgr.compute_charge(booking)
        
        dlg = tk.Toplevel(self)
        dlg.title("Detailed Calculation")
        dlg.geometry("800x600")
        
        calc_text = tk.Text(dlg, font=("Courier", 9), wrap="none")
        calc_text.pack(fill="both", expand=True, padx=10, pady=10)
        
        lines = [
            "=" * 70,
            "         AFMDW BOOKING CALCULATION",
            "=" * 70,
            "",
            "GUEST INFORMATION:",
            f"  Name:          {booking['name']}",
            f"  Force No:      {booking.get('force_no', 'N/A')}",
            f"  Authority No:  {booking.get('authority_number', 'N/A')}",
            f"  Unit:          {booking.get('unit', 'N/A')}",
            f"  Rank:          {booking.get('rank', 'N/A')}",
            "",
            "BOOKING DETAILS:",
        ]
        
        if booking.get('special_booking_enabled', False):
            lines.append(f"  Room Type:      {booking.get('room_type', 'N/A')}")
            lines.append(f"  Special Booking: YES (Custom Rate)")
            lines.append(f"  Special Rate:   R{booking.get('special_booking_rate', 0):.2f} per night")
            lines.append(f"  Meals:          INCLUDED in special rate")
        elif booking.get('special_request') == 'Tented accommodation' or booking.get('room_type') == 'Tented Accommodation':
            lines.append(f"  Accommodation:  Tented accommodation")
            lines.append(f"  Rate P/P/Day:   R{booking.get('tented_rate_per_person_per_day', 0):.2f}")
        else:
            lines.append(f"  Room Type:  {booking['room_type']}")
            if booking['room_type'] == 'Bungalow':
                lines.append(f"  Bungalow Number: {booking.get('bungalow_number', 'N/A')}")
            elif booking['room_type'] == 'Bucanneer':
                lines.append(f"  Bucanneer Building: {booking.get('bucanneer_number', 'N/A')}")
        
        lines.extend([
            f"  Check-in:   {booking['from_date']}",
            f"  Check-out:  {booking['to_date']}",
            f"  Days:       {charge['days']}",
            f"  Occupants:  {booking['occupants']}",
            f"  Spouse:     {'Yes' if booking.get('spouse', False) else 'No'}"
        ])
        
        if booking.get('spouse'):
            meals_status = "Spouse with meals (R31)" if booking.get('spouse_meals_option') == "with_meals" else "Spouse without meals (R21)"
            lines.append(f"  Spouse Meals: {meals_status}")
        
        if booking.get("casual_breakfast"):
            lines.append(f"  Casual breakfast: R{CASUAL_BREAKFAST_PRICE:.2f}/person/day")
        
        lines.extend([
            "",
            "RATE BREAKDOWN:",
        ])
        
        if booking.get('special_booking_enabled', False):
            lines.append(f"  Special rate (per night):             R {charge.get('special_booking_rate_per_night', 0):>8.2f}")
        else:
            lines.append(f"  Base rate (per person/night):         R {charge['per_person_per_day']:>8.2f}")
        
        if charge.get('casual_breakfast_per_person', 0) > 0:
            lines.append(f"  Casual breakfast (per person/night):  R {charge['casual_breakfast_per_person']:>8.2f}")
        
        if charge.get('sport_charge_mode'):
            mode = charge.get('sport_charge_mode')
            if mode == 'per_group':
                lines.append(f"  Sport Standard (per group/night):     R {charge['special_per_booking_per_day']:>8.2f}")
            else:
                lines.append(f"  Sport Standard (per person/night):    R {charge['special_per_person_extra']:>8.2f}")
        
        if not booking.get('special_booking_enabled', False):
            lines.append(f"  Subtotal occupants per night:         R {charge['occupants_total_per_day']:>8.2f}")
        
        if booking.get('spouse', False):
            lines.append(f"  Spouse per day:                       R {charge['spouse_per_day']:>8.2f}")
            lines.append(f"  Spouse total per night:               R {charge['spouse_total_per_day']:>8.2f}")
        
        if charge.get('diet_total_per_day', 0) > 0:
            lines.append(f"  Special diet (x{charge['diet_recipients']}/night): R {charge['diet_total_per_day']:>8.2f}")
        
        lines.extend([
            "  " + "-" * 66,
            f"  Total per night:                      R {charge['total_per_day']:>8.2f}",
            f"  Number of nights:                     x {charge['days']:>8}",
            "  " + "=" * 66,
            f"  TOTAL AMOUNT:                         R {charge['total_stay']:>8.2f}",
            "  " + "=" * 66
        ])
        
        calc_text.insert("1.0", "\n".join(lines))
        calc_text.config(state="disabled")
        
        ttk.Button(dlg, text="Close", command=dlg.destroy).pack(pady=10)

    def _build_bookings_list(self, parent):
        """Build bookings list with treeview"""
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Button(btn_frame, text="Refresh", command=self._refresh_list).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Edit Selected", command=self._edit_from_list).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Delete Selected", command=self._delete_from_list).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Book Out", command=self._bookout_selected).pack(side="left", padx=5)
        
        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill="both", expand=True)
        
        columns = ("Name", "Room", "From", "To", "Occupants", "Total (R)")
        self.bookings_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=20)
        
        for col in columns:
            self.bookings_tree.heading(col, text=col)
            self.bookings_tree.column(col, width=150)
        
        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=self.bookings_tree.yview)
        self.bookings_tree.configure(yscrollcommand=scrollbar.set)
        
        self.bookings_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.bookings_tree.bind("<Double-1>", lambda e: self._edit_from_list())
        
        self._refresh_list()

    def _refresh_list(self):
        """Refresh bookings list"""
        for item in self.bookings_tree.get_children():
            self.bookings_tree.delete(item)
        
        for b in self.booking_mgr.bookings:
            charge = self.booking_mgr.compute_charge(b)
            room_display = b.get("room_type", "")
            
            if b.get("room_type") == "Bungalow" and b.get("bungalow_number"):
                room_display += f" #{b.get('bungalow_number')}"
            elif b.get("room_type") == "Bucanneer" and b.get("bucanneer_number"):
                room_display += f" {b.get('bucanneer_number')}"
            
            if b.get("special_booking_enabled", False):
                room_display += " [SPECIAL]"
            
            self.bookings_tree.insert("", "end", iid=b.get("id"), values=(
                b.get("name", ""),
                room_display,
                b.get("from_date", ""),
                b.get("to_date", ""),
                b.get("occupants", 0),
                f"{charge['total_stay']:.2f}"
            ))

    def _edit_from_list(self):
        """Load selected booking for editing"""
        selected = self.bookings_tree.selection()
        if not selected:
            messagebox.showwarning("Edit", "Select a booking first")
            return
        
        booking_id = selected[0]
        booking = self.booking_mgr.get_booking_by_id(booking_id)
        if not booking:
            messagebox.showerror("Error", "Booking not found")
            return
        
        self.current_booking_id = booking_id
        self.is_edit_mode = True
        
        self._load_booking_into_form(booking)
        
        try:
            self.cancel_edit_btn.config(state="normal")
            self.delete_booking_btn.config(state="normal")
        except:
            pass
        
        messagebox.showinfo("Edit Mode", f"Editing booking for {booking.get('name', 'Unknown')}")

    def _cancel_edit(self):
        """Cancel edit mode"""
        self._new_booking()
        messagebox.showinfo("Cancelled", "Edit cancelled")

    def _delete_from_list(self):
        """Delete selected booking from list"""
        selected = self.bookings_tree.selection()
        if not selected:
            messagebox.showwarning("Delete", "Select a booking first")
            return
        
        booking_id = selected[0]
        booking = self.booking_mgr.get_booking_by_id(booking_id)
        if not booking:
            messagebox.showerror("Error", "Booking not found")
            return
        
        if messagebox.askyesno("Confirm Delete", f"Delete booking for {booking.get('name', 'Unknown')}?"):
            self.booking_mgr.delete_booking(booking_id)
            self._refresh_list()
            self._refresh_horizontal_availability()
            messagebox.showinfo("Deleted", "Booking deleted")

    def _delete_current_booking(self):
        """Delete current booking being edited"""
        if not self.current_booking_id:
            messagebox.showwarning("Delete", "No booking selected")
            return
        
        booking = self.booking_mgr.get_booking_by_id(self.current_booking_id)
        if not booking:
            messagebox.showerror("Error", "Booking not found")
            return
        
        if messagebox.askyesno("Confirm Delete", f"Delete booking for {booking.get('name', 'Unknown')}?"):
            self.booking_mgr.delete_booking(self.current_booking_id)
            self._new_booking()
            self._refresh_list()
            self._refresh_horizontal_availability()
            messagebox.showinfo("Deleted", "Booking deleted")

    def _bookout_selected(self):
        """Book out selected booking"""
        selected = self.bookings_tree.selection()
        if not selected:
            messagebox.showwarning("Book Out", "Select a booking first")
            return
        
        booking_id = selected[0]
        booking = self.booking_mgr.get_booking_by_id(booking_id)
        if not booking:
            messagebox.showerror("Error", "Booking not found")
            return
        
        if messagebox.askyesno("Confirm Book Out", f"Book out {booking.get('name', 'Unknown')}?"):
            self.booking_mgr.bookout(booking_id, self.current_user)
            self._refresh_list()
            self._refresh_horizontal_availability()
            messagebox.showinfo("Booked Out", "Booking moved to booked out")

    def _build_horizontal_availability(self, parent):
        """Build color-coded availability tiles with PERIOD FILTER and DEFECT badges (CORRECTED)"""
        filter_frame = ttk.LabelFrame(parent, text="Filter by Period", padding=10)
        filter_frame.pack(fill="x", padx=5, pady=5)
        
        ttk.Label(filter_frame, text="From:").grid(row=0, column=0, sticky="w", padx=5)
        if DateEntry:
            self.avail_from_date = DateEntry(filter_frame, width=15, date_pattern="yyyy-mm-dd")
            self.avail_from_date.set_date(date.today())
            self.avail_from_date.grid(row=0, column=1, padx=5)
            self.avail_from_date.bind("<<DateEntrySelected>>", lambda e: self._refresh_horizontal_availability())
        else:
            self.avail_from_var = tk.StringVar(value=date.today().isoformat())
            ttk.Entry(filter_frame, textvariable=self.avail_from_var, width=15).grid(row=0, column=1, padx=5)
        
        ttk.Label(filter_frame, text="To:").grid(row=0, column=2, sticky="w", padx=5)
        if DateEntry:
            self.avail_to_date = DateEntry(filter_frame, width=15, date_pattern="yyyy-mm-dd")
            self.avail_to_date.set_date(date.today() + timedelta(days=30))
            self.avail_to_date.grid(row=0, column=3, padx=5)
            self.avail_to_date.bind("<<DateEntrySelected>>", lambda e: self._refresh_horizontal_availability())
        else:
            self.avail_to_var = tk.StringVar(value=(date.today() + timedelta(days=30)).isoformat())
            ttk.Entry(filter_frame, textvariable=self.avail_to_var, width=15).grid(row=0, column=3, padx=5)
        
        ttk.Button(filter_frame, text="Refresh", command=self._refresh_horizontal_availability).grid(row=0, column=4, padx=10)
        
        legend_frame = ttk.LabelFrame(parent, text="Legend", padding=5)
        legend_frame.pack(fill="x", padx=5, pady=5)
        
        legend_items = [
            ("Available", "#90EE90"),
            ("Partially Booked", "#FFD700"),
            ("Fully Booked", "#FF6B6B"),
            ("DEFECT Badge", "#FF0000")
        ]
        
        for idx, (label, color) in enumerate(legend_items):
            legend_color = tk.Label(legend_frame, text="  ", bg=color, relief="solid", borderwidth=1)
            legend_color.grid(row=0, column=idx*2, padx=5, pady=2)
            ttk.Label(legend_frame, text=label).grid(row=0, column=idx*2+1, padx=(0,10), pady=2)
        
        tiles_canvas = tk.Canvas(parent)
        tiles_scrollbar = ttk.Scrollbar(parent, orient="vertical", command=tiles_canvas.yview)
        tiles_scrollable = ttk.Frame(tiles_canvas)
        
        tiles_scrollable.bind("<Configure>", lambda e: tiles_canvas.configure(scrollregion=tiles_canvas.bbox("all")))
        tiles_canvas.create_window((0, 0), window=tiles_scrollable, anchor="nw")
        tiles_canvas.configure(yscrollcommand=tiles_scrollbar.set)
        
        tiles_canvas.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        tiles_scrollbar.pack(side="right", fill="y")
        
        self.availability_tiles_container = tiles_scrollable
        
        self._refresh_horizontal_availability()

    def _refresh_horizontal_availability(self):
        """Refresh availability tiles (CORRECTED with safety checks)"""
        if not hasattr(self, 'availability_tiles_container') or self.availability_tiles_container is None:
            return
        
        try:
            for widget in self.availability_tiles_container.winfo_children():
                widget.destroy()
        except:
            return
        
        self.availability_tiles = {}
        
        if DateEntry:
            try:
                from_date = self.avail_from_date.get_date()
                to_date = self.avail_to_date.get_date()
            except:
                from_date = date.today()
                to_date = date.today() + timedelta(days=30)
        else:
            try:
                from_date = datetime.strptime(self.avail_from_var.get(), "%Y-%m-%d").date()
                to_date = datetime.strptime(self.avail_to_var.get(), "%Y-%m-%d").date()
            except:
                from_date = date.today()
                to_date = date.today() + timedelta(days=30)
        
        availability = self.booking_mgr.get_all_room_availability(from_date, to_date)
        rooms_with_defects = [r.lower() for r in self.jobcard_mgr.rooms_with_open_jobcards()]
        
        row = 0
        col = 0
        max_cols = 4
        
        for room_type in BEDS_PER_ROOMTYPE.keys():
            avail_data = availability.get(room_type, {})
            total = avail_data.get("total", 0)
            available = avail_data.get("available", 0)
            booked = avail_data.get("booked", 0)
            bookings_count = avail_data.get("bookings_count", 0)
            
            if room_type == "Tented Accommodation":
                color = "#90EE90"
            elif available == total:
                color = "#90EE90"
            elif available > 0:
                color = "#FFD700"
            else:
                color = "#FF6B6B"
            
            tile_frame = tk.Frame(self.availability_tiles_container, relief="raised", borderwidth=2, bg=color)
            tile_frame.grid(row=row, column=col, padx=10, pady=10, sticky="nsew")
            
            room_label_text = room_type
            if room_type.lower() in rooms_with_defects:
                room_label_text += " ⚠️"
            
            tk.Label(tile_frame, text=room_label_text, font=("Helvetica", 11, "bold"), bg=color, wraplength=180).pack(pady=(5, 2))
            
            if room_type.lower() in rooms_with_defects:
                defect_label = tk.Label(tile_frame, text="DEFECT", font=("Helvetica", 8, "bold"), 
                                       bg="#FF0000", fg="white", padx=3, pady=1)
                defect_label.pack(pady=2)
            
            if room_type == "Tented Accommodation":
                tk.Label(tile_frame, text=f"Bookings: {bookings_count}", font=("Helvetica", 9), bg=color).pack(pady=2)
            else:
                tk.Label(tile_frame, text=f"Total: {total}", font=("Helvetica", 9), bg=color).pack(pady=2)
                tk.Label(tile_frame, text=f"Available: {available}", font=("Helvetica", 9), bg=color).pack(pady=2)
                tk.Label(tile_frame, text=f"Booked: {booked}", font=("Helvetica", 9), bg=color).pack(pady=2)
                tk.Label(tile_frame, text=f"Bookings: {bookings_count}", font=("Helvetica", 9), bg=color).pack(pady=2)
            
            tile_frame.bind("<Button-1>", lambda e, rt=room_type: self._show_room_bookings(rt, from_date, to_date))
            for child in tile_frame.winfo_children():
                child.bind("<Button-1>", lambda e, rt=room_type: self._show_room_bookings(rt, from_date, to_date))
            
            self.availability_tiles[room_type] = tile_frame
            
            col += 1
            if col >= max_cols:
                col = 0
                row += 1

    def _show_room_bookings(self, room_type: str, from_date, to_date):
        """Show bookings for a specific room and period"""
        bookings = self.booking_mgr.get_bookings_for_room_period(room_type, from_date, to_date)
        
        if not bookings:
            messagebox.showinfo("Room Bookings", f"No bookings for {room_type} in selected period")
            return
        
        dlg = tk.Toplevel(self)
        dlg.title(f"Bookings: {room_type}")
        dlg.geometry("950x550")
        
        header_frame = ttk.Frame(dlg)
        header_frame.pack(fill="x", padx=10, pady=10)
        
        if Image and ImageTk:
            logo_img = get_logo_image('small')
            if logo_img:
                try:
                    logo_img = logo_img.resize((40, 40), Image.Resampling.LANCZOS)
                    photo = ImageTk.PhotoImage(logo_img)
                    logo_label = ttk.Label(header_frame, image=photo)
                    logo_label.image = photo
                    logo_label.pack(side="left", padx=5)
                except:
                    pass
        
        ttk.Label(header_frame, text=f"{room_type} - {from_date} to {to_date}", 
                 font=("Helvetica", 12, "bold")).pack(side="left", padx=10)
        
        tree_frame = ttk.Frame(dlg)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        columns = ("Name", "From", "To", "Occupants", "Special Booking", "Total (R)")
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings")
        
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=140)
        
        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        for b in bookings:
            special_indicator = "YES" if b.get("special_booking_enabled", False) else "NO"
            charge = self.booking_mgr.compute_charge(b)
            tree.insert("", "end", values=(
                b.get("name", ""),
                b.get("from_date", ""),
                b.get("to_date", ""),
                b.get("occupants", 0),
                special_indicator,
                f"{charge['total_stay']:.2f}"
            ))
        
        ttk.Button(dlg, text="Close", command=dlg.destroy).pack(pady=10)

    def _generate_pdf(self):
        """Generate PDF for current booking"""
        if not self.current_booking_id:
            messagebox.showwarning("PDF", "Please save booking first")
            return
        
        booking = self.booking_mgr.get_booking_by_id(self.current_booking_id)
        if not booking:
            messagebox.showerror("Error", "Booking not found")
            return
        
        try:
            charge = self.booking_mgr.compute_charge(booking)
            safe_name = booking.get("name", "unknown").replace(" ", "_")
            pdf_path = os.path.join(BOOKINGS_DIR, f"booking_{safe_name}.pdf")
            
            generate_booking_pdf_form(booking, charge, pdf_path)
            
            self.current_pdf_path = pdf_path
            self.open_pdf_btn.config(state="normal")
            self.print_pdf_btn.config(state="normal")
            
            messagebox.showinfo("PDF Generated", f"PDF saved to:\n{pdf_path}")
        except Exception as e:
            messagebox.showerror("PDF Error", f"Failed to generate PDF:\n{str(e)}")

    def _open_booking_pdf(self):
        """Open generated PDF"""
        if not self.current_pdf_path or not os.path.exists(self.current_pdf_path):
            messagebox.showwarning("PDF", "No PDF found. Generate PDF first.")
            return
        
        try:
            open_file(self.current_pdf_path)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open PDF:\n{str(e)}")

    def _print_booking_pdf(self):
        """Print generated PDF"""
        if not self.current_pdf_path or not os.path.exists(self.current_pdf_path):
            messagebox.showwarning("PDF", "No PDF found. Generate PDF first.")
            return
        
        try:
            print_file(self.current_pdf_path)
            messagebox.showinfo("Print", "Sent to printer")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to print:\n{str(e)}")

    def _notify_due_bookouts(self):
        """Check for bookings due for book-out and notify"""
        window_days = self.booking_mgr.email_config.get("notifications", {}).get("bookout_window_days", 2)
        today = date.today()
        
        for b in self.booking_mgr.bookings:
            try:
                to_date = datetime.fromisoformat(b.get("to_date", "")).date()
                days_until = (to_date - today).days
                
                if 0 <= days_until <= window_days:
                    booking_id = b.get("id")
                    if booking_id not in self._notified_flags:
                        self._notified_flags.add(booking_id)
                        
                        notif_msg = (
                            f"Booking Due for Check-out\n\n"
                            f"Guest: {b.get('name', 'Unknown')}\n"
                            f"Room: {b.get('room_type', 'N/A')}\n"
                            f"Check-out: {b.get('to_date', 'N/A')}\n"
                            f"Days until check-out: {days_until}\n\n"
                            f"Please ensure booking is processed."
                        )
                        
                        messagebox.showwarning("⚠️ Check-out Notification", notif_msg)
            except Exception:
                continue


# ===== MAIN ENTRY POINT =====
def main():
    """Main application entry point"""
    try:
        # Create AFMDW logo on startup
        create_afmdw_logo()
        
        # Launch application
        app = AccommodationApp()
        app.mainloop()
    except Exception as e:
        print(f"Application error: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()

