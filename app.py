import mimetypes
import os
import json
import uuid
from datetime import datetime
from functools import wraps
import io
import requests  # Use standard 'requests' for Celery
from PIL import Image  # For Gemini image processing
import xml.etree.ElementTree as ET
from xml.dom import minidom
# --- NEW: Import load_dotenv ---
from dotenv import load_dotenv
from werkzeug.middleware.proxy_fix import ProxyFix
# --- Flask & Database ---
from flask import (
    Flask, render_template, request, redirect, url_for, session, flash,
    send_file, send_from_directory , jsonify
)
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func, cast, Date, extract
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

# --- Mail & Security ---
from flask_mail import Mail, Message
from itsdangerous import URLSafeTimedSerializer, SignatureExpired

# --- OAuth (Social Login) ---
from flask_dance.contrib.google import make_google_blueprint, google
from flask_dance.contrib.github import make_github_blueprint, github
from flask_dance.consumer import oauth_authorized

# --- AI ---
import google.generativeai as genai
from google.generativeai.types import HarmCategory, HarmBlockThreshold

# --- Task Queue (Celery) ---
from celery_app import celery  # Import from our new file

# --- Excel Export ---
import openpyxl


#invoice print
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import Image as PDFImage
# #---socket io ---
# from flask_socketio import SocketIO, join_room
# import socketio as python_socketio_client

# --- App Initialization ---
app = Flask(__name__)

# --- NEW: Load .env file ---
load_dotenv()



# Exchange rate api
app.config['EXCHANGE_RATE_API_KEY'] = os.environ.get('EXCHANGE_RATE_API_KEY')
# --- App Configuration (NOW SECURE) ---
app.config['SERVER_NAME'] = os.environ.get('SERVER_NAME')
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('SQLALCHEMY_DATABASE_URI')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['GEMINI_API_KEY'] = os.environ.get('GEMINI_API_KEY')
app.config['NANONETS_API_KEY'] = os.environ.get('NANONETS_API_KEY')  # (We keep this here, even if unused)

# Mail Configuration
app.config['MAIL_SERVER'] = 'smtp.googlemail.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USERNAME'] = os.environ.get('MAIL_USERNAME')
app.config['MAIL_PASSWORD'] = os.environ.get('MAIL_PASSWORD')
app.config['MAIL_DEFAULT_SENDER'] = ('AI Bill Manager', app.config['MAIL_USERNAME'])

# OAuth Configuration
os.environ['OAUTHLIB_INSECURE_TRANSPORT'] = '1'
os.environ['OAUTHLIB_RELAX_TOKEN_SCOPE'] = '1'
app.config['GOOGLE_OAUTH_CLIENT_ID'] = os.environ.get('GOOGLE_OAUTH_CLIENT_ID')
app.config['GOOGLE_OAUTH_CLIENT_SECRET'] = os.environ.get('GOOGLE_OAUTH_CLIENT_SECRET')
app.config['GITHUB_OAUTH_CLIENT_ID'] = os.environ.get('GITHUB_OAUTH_CLIENT_ID')
app.config['GITHUB_OAUTH_CLIENT_SECRET'] = os.environ.get('GITHUB_OAUTH_CLIENT_SECRET')

# Celery Configuration (Reads from .env file)
app.config['CELERY_BROKER_URL'] = os.environ.get('CELERY_BROKER_URL', 'redis://127.0.0.1:6379/0')
app.config['CELERY_RESULT_BACKEND'] = os.environ.get('CELERY_RESULT_BACKEND', 'redis://127.0.0.1:6379/0')

# socketio = SocketIO(app, message_queue=app.config['CELERY_BROKER_URL'])

# --- Initialize Extensions ---
db = SQLAlchemy(app)
mail = Mail(app)
serializer = URLSafeTimedSerializer(app.config['SECRET_KEY'])

# --- OAuth Blueprints ---
google_blueprint = make_google_blueprint(
    client_id=app.config.get('GOOGLE_OAUTH_CLIENT_ID'),
    client_secret=app.config.get('GOOGLE_OAUTH_CLIENT_SECRET'),
    scope=[
        "https://www.googleapis.com/auth/userinfo.profile",
        "https://www.googleapis.com/auth/userinfo.email"
    ],
    # We rely on Nginx (the proxy) to correctly set the X-Forwarded-Proto header.
    # We remove the incompatible 'force_https' argument.
    redirect_url='/login/google/authorized'
)
app.register_blueprint(google_blueprint, url_prefix='/login')

app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)

github_blueprint = make_github_blueprint(
    client_id=app.config.get('GITHUB_OAUTH_CLIENT_ID'),
    client_secret=app.config.get('GITHUB_OAUTH_CLIENT_SECRET'),
    # --- CRITICAL FIX: Force the secure scheme ---
    redirect_url='/login/github/authorized',
    force_https=True
    # ---------------------------------------------
)
app.register_blueprint(github_blueprint, url_prefix='/login')

# --- Database Models ---

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=True)
    name = db.Column(db.String(100), nullable=True)
    phone_number = db.Column(db.String(20), nullable=True)
    profile_image = db.Column(db.String(255), nullable=True)
    oauth_provider = db.Column(db.String(50), nullable=True)
    oauth_id = db.Column(db.String(100), nullable=True, unique=True)
    reset_token = db.Column(db.String(100), nullable=True)
    reset_token_expiration = db.Column(db.DateTime, nullable=True)
    is_verified = db.Column(db.Boolean, nullable=False, default=False)
    home_currency = db.Column(db.String(3), nullable=False, default='INR')

    business_name = db.Column(db.String(200), nullable=True)
    gstin = db.Column(db.String(20), nullable=True)
    business_address = db.Column(db.Text, nullable=True)
    logo_filename = db.Column(db.String(255), nullable=True)  # Path to uploaded logo
    signature_filename = db.Column(db.String(255), nullable=True)
    invoice_template = db.Column(db.String(20), nullable=False, default='Classic')
    def __repr__(self):
        return f'<User {self.email}>'


class Bill(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    vendor = db.Column(db.String(200), nullable=True)
    total_amount = db.Column(db.Float, nullable=True)
    transaction_date = db.Column(db.DateTime, nullable=True)
    raw_text = db.Column(db.Text, nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    image_filename = db.Column(db.String(255), nullable=True)
    collection_id = db.Column(db.Integer, db.ForeignKey('collection.id'), nullable=True)
    tax_category = db.Column(db.String(100), nullable=True, default='None')
    invoice_number = db.Column(db.String(100), nullable=True)
    # We add the new status columns
    status = db.Column(db.String(50), nullable=False, default='processing')
    error_message = db.Column(db.Text, nullable=True)

    currency = db.Column(db.String(10), nullable=False, default='INR')
    total_in_home_currency = db.Column(db.Float, nullable=True)

    def to_dict(self):
        return {
            'id': self.id,
            'vendor': self.vendor,
            'total_amount': self.total_amount,
            'transaction_date': self.transaction_date.strftime('%Y-%m-%d') if self.transaction_date else 'N/A',
            'transaction_time': self.transaction_date.strftime('%I:%M %p') if self.transaction_date else 'N/A',
            'invoice_number': self.invoice_number,
            'tax_category': self.tax_category,
            'image_filename': self.image_filename,
            'status': self.status,
            'error_message': self.error_message,
            'currency': self.currency or 'INR',  # Default to INR if null
            'total_in_home_currency': self.total_in_home_currency or 0.0
        }

    def __repr__(self):
        return f'<Bill {self.id} from {self.vendor}>'


class Collection(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    bills = db.relationship('Bill', backref='collection', lazy=True)

    def __repr__(self):
        return f'<Collection {self.name}>'


class RecurringBill(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    amount = db.Column(db.Float, nullable=False)
    due_day = db.Column(db.Integer, nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    collection_id = db.Column(db.Integer, db.ForeignKey('collection.id'), nullable=True)
    last_paid_month = db.Column(db.Integer, nullable=True)
    last_paid_year = db.Column(db.Integer, nullable=True)

    def __repr__(self):
        return f'<RecurringBill {self.name}>'


class Budget(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    amount = db.Column(db.Float, nullable=False)
    month = db.Column(db.Integer, nullable=False)
    year = db.Column(db.Integer, nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    collection_id = db.Column(db.Integer, db.ForeignKey('collection.id'), nullable=False)

    def __repr__(self):
        return f'<Budget {self.id}>'


# --- ADD THESE TO app.py ---

class Customer(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    name = db.Column(db.String(200), nullable=False)
    email = db.Column(db.String(120), nullable=True)
    phone = db.Column(db.String(20), nullable=True)
    address_line_1 = db.Column(db.String(200), nullable=True)
    address_line_2 = db.Column(db.String(200), nullable=True)
    city = db.Column(db.String(100), nullable=True)
    state = db.Column(db.String(100), nullable=True)
    pincode = db.Column(db.String(10), nullable=True)

    invoices = db.relationship('Invoice', backref='customer', lazy=True)

    def __repr__(self):
        return f'<Customer {self.name}>'


class Invoice(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    customer_id = db.Column(db.Integer, db.ForeignKey('customer.id'), nullable=False)

    invoice_number = db.Column(db.String(50), nullable=False, unique=True)
    issue_date = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    due_date = db.Column(db.DateTime, nullable=True)

    status = db.Column(db.String(20), nullable=False, default='Draft')  # e.g., "Draft", "Sent", "Paid"

    # Amounts
    total_amount = db.Column(db.Float, nullable=False, default=0.0)

    # Currency Support (The "Pro" features)
    currency = db.Column(db.String(10), nullable=False, default='INR')
    total_in_home_currency = db.Column(db.Float, nullable=True)

    items = db.relationship('InvoiceItem', backref='invoice', lazy=True, cascade="all, delete-orphan")

    def __repr__(self):
        return f'<Invoice {self.invoice_number}>'


class InvoiceItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    invoice_id = db.Column(db.Integer, db.ForeignKey('invoice.id'), nullable=False)

    description = db.Column(db.String(500), nullable=False)
    quantity = db.Column(db.Float, nullable=False, default=1.0)
    rate = db.Column(db.Float, nullable=False, default=0.0)
    tax_rate = db.Column(db.Float, nullable=False, default=0.0)
    amount = db.Column(db.Float, nullable=False, default=0.0)

    def __repr__(self):
        return f'<InvoiceItem {self.description}>'
# --- Helper Functions ---

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash("You must be logged in to view this page.", "danger")
            return redirect(url_for('login'))
        return f(*args, **kwargs)

    return decorated_function


@app.context_processor
def inject_user():
    """Injects current_user AND home_currency_symbol into all templates."""
    if 'user_id' in session:
        user = User.query.get(session['user_id'])
        if user:
            # Get the user's currency code (e.g., "INR")
            home_currency_code = user.home_currency
            # Find the symbol (e.g., "₹") from our dictionary
            home_currency_symbol = SUPPORTED_CURRENCIES.get(home_currency_code, '$')  # Default to $

            return dict(current_user=user, home_currency_symbol=home_currency_symbol)

    return dict(current_user=None, home_currency_symbol='$')  # Default for logged-out pages

GEMINI_PROMPT = """
You are an expert JSON extractor for bills. I will provide you with an image or PDF of a bill.
Your job is to find the text in the file and extract the following:
1.  "vendor": The shop or clinic name.
2.  "total": The final, total amount paid.
3.  "date": The transaction date in YYYY-MM-DD format.
4.  "invoice_number": The invoice number or bill number (can be alphanumeric).
5.  "tax_category": Classify the bill into one of these categories: 
    ['None', 'Medical (80D)', 'Rent (HRA)', 'Donation (80G)', 'Travel (LTA)']
6.  "raw_text": All the text you can read from the bill, as a single string.
7.  "currency": The 3-letter currency code of the total (e.g., "INR", "USD", "EUR"). If you see a '₹' symbol, use "INR". If you see a '$' symbol, use "USD". If you see a '€' symbol, use "EUR". If you cannot find a symbol, default to "INR".

- Use "Medical (80D)" for clinics, hospitals, pharmacies, etc.
- Use "Donation (80G)" for trusts, charities, etc.
- Use "Travel (LTA)" for flights, trains, etc.
- Use "Rent (HRA)" if it looks like a rent receipt.
- Use "None" for all other bills (like groceries).
If you can't find a piece of information, set its value to null.
Respond ONLY with a valid JSON object. Do not add any other text.
"""

def extract_details_with_gemini(filepath, gemini_key):
    """
    Uses Gemini to perform OCR and extract structured data from an image OR PDF file.
    This version is STABLE and sends the file INLINE.
    """
    try:
        # Configure Gemini INSIDE the task
        genai.configure(api_key=gemini_key)

        model = genai.GenerativeModel('gemini-flash-latest')

        # --- THIS IS THE NEW, STABLE FIX ---
        # 1. Guess the file's MIME type (safe, built-in)
        mime_type, _ = mimetypes.guess_type(filepath)
        print(f"Detected MIME type: {mime_type}")

        if mime_type not in ["image/jpeg", "image/png", "application/pdf"]:
            raise Exception(f"Unsupported file type: {mime_type}")

        # 2. Load the file bytes
        with open(filepath, "rb") as f:
            file_bytes = f.read()

        # 3. Create the file "Part" to send inline
        file_part = {
            'mime_type': mime_type,
            'data': file_bytes
        }
        # --- END OF NEW, STABLE FIX ---

        safety_settings = {
            HarmCategory.HARM_CATEGORY_HARASSMENT: HarmBlockThreshold.BLOCK_NONE,
            HarmCategory.HARM_CATEGORY_HATE_SPEECH: HarmBlockThreshold.BLOCK_NONE,
            HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_NONE,
            HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_NONE,
        }

        # 4. Send the prompt AND the file data
        response = model.generate_content(
            [GEMINI_PROMPT, file_part],  # <-- Send the inline data
            safety_settings=safety_settings
        )

        if not response.parts:
            print(f"Error calling Gemini: Response was blocked by safety filters.")
            if response.prompt_feedback:
                print(f"Prompt Feedback: {response.prompt_feedback}")
            return None

        json_text = response.text.strip().replace("```json", "").replace("```", "")
        data = json.loads(json_text)

        # 5. No need to delete the file, it was sent inline.
        return data

    except Exception as e:
        print(f"Error calling Gemini or processing file: {e}")
        return None


ALL_TAX_CATEGORIES = ['None', 'Medical (80D)', 'Rent (HRA)', 'Donation (80G)', 'Travel (LTA)']
SUPPORTED_CURRENCIES = {
    'INR': '₹',
    'USD': '$',
    'EUR': '€',
    'GBP': '£'
}

def send_reset_email(user):
    token = serializer.dumps(user.email, salt='password-reset-salt')
    base_url = app.config['SERVER_NAME']
    reset_url = f"{base_url}{url_for('reset_with_token', token=token)}"

    msg = Message(
        "Password Reset Request for AI Bill Manager",
        recipients=[user.email]
    )

    # 1. Plain text fallback (for old email clients)
    msg.body = f"""Hello,
Someone requested a password reset for your account.
To reset your password, please copy and paste this link into your browser (link expires in 30 mins):
{reset_url}

If you did not make this request, you can safely ignore this email.
"""

    # 2. HTML version (for modern clients like Gmail)
    msg.html = f"""
    <p>Hello,</p>
    <p>Someone requested a password reset for your AI Bill Manager account.</p>
    <p>If this was you, please click the button below to reset your password (link expires in 30 mins):</p>
    <p style="margin: 25px 0;">
        <a href="{reset_url}" 
           style="background-color: #019863; color: white; padding: 12px 25px; text-decoration: none; border-radius: 8px; font-family: Inter, sans-serif; font-weight: bold;">
           Reset Your Password
        </a>
    </p>
    <p>If the button doesn't work, you can copy and paste this link into your browser:</p>
    <p><a href="{reset_url}">{reset_url}</a></p>
    <p>If you did not make this request, you can safely ignore this email.</p>
    """

    mail.send(msg)


def generate_tally_xml(bills, home_currency):
    """
    Generates a Tally-compatible XML string from a list of bills.
    This creates simple "Payment" vouchers.
    """

    # Create the root <ENVELOPE>
    envelope = ET.Element('ENVELOPE')

    # Add <HEADER>
    header = ET.SubElement(envelope, 'HEADER')
    ET.SubElement(header, 'TALLYREQUEST').text = 'Import Data'
    ET.SubElement(header, 'TYPE').text = 'Data'
    ET.SubElement(header, 'ID').text = 'All Vouchers'

    # Add <BODY>
    body = ET.SubElement(envelope, 'BODY')
    import_data = ET.SubElement(body, 'IMPORTDATA')
    request_desc = ET.SubElement(import_data, 'REQUESTDESC')
    ET.SubElement(request_desc, 'REPORTNAME').text = 'All Vouchers'

    request_data = ET.SubElement(import_data, 'REQUESTDATA')

    for bill, collection_name in bills:
        # 1. Create a TALLYMESSAGE for each bill
        tally_message = ET.SubElement(request_data, 'TALLYMESSAGE', {'xmlns:UDF': 'TallyUDF'})

        # 2. Create the <VOUCHER>
        voucher = ET.SubElement(tally_message, 'VOUCHER', {
            'VCHTYPE': 'Payment',
            'ACTION': 'Create'
        })

        # Format the date as YYYYMMDD (Tally format)
        date_str = bill.transaction_date.strftime('%Y%m%d') if bill.transaction_date else datetime.today().strftime(
            '%Y%m%d')

        ET.SubElement(voucher, 'DATE').text = date_str
        ET.SubElement(voucher, 'VOUCHERTYPENAME').text = 'Payment'
        ET.SubElement(voucher, 'VOUCHERNUMBER').text = str(bill.id)
        ET.SubElement(voucher, 'PARTYLEDGERNAME').text = bill.vendor or 'Unknown Vendor'
        ET.SubElement(voucher,
                      'NARRATION').text = f"Bill payment to {bill.vendor or 'Unknown'} - Bill #{bill.invoice_number or 'N/A'}"

        # --- Ledger Entries (The complex part) ---

        # Use the converted total
        total_amount = bill.total_in_home_currency or 0.0

        # Determine the Expense Ledger name
        expense_ledger = "General Expenses"  # Default
        if bill.tax_category and bill.tax_category != 'None':
            # Clean up our category name to be a valid Tally Ledger
            expense_ledger = bill.tax_category.replace(' (80D)', '').replace(' (HRA)', '').replace(' (80G)',
                                                                                                   '').replace(' (LTA)',
                                                                                                               '') + " Expenses"

        # 1. The DEBIT (Dr) Entry (The Expense)
        debit_entry = ET.SubElement(voucher, 'ALLLEDGERENTRIES.LIST')
        ET.SubElement(debit_entry, 'LEDGERNAME').text = expense_ledger
        ET.SubElement(debit_entry, 'ISDEEMEDPOSITIVE').text = 'Yes'  # Yes = Debit
        ET.SubElement(debit_entry, 'AMOUNT').text = f"{total_amount:.2f}"

        # 2. The CREDIT (Cr) Entry (The Vendor you paid)
        credit_entry = ET.SubElement(voucher, 'ALLLEDGERENTRIES.LIST')
        ET.SubElement(credit_entry, 'LEDGERNAME').text = bill.vendor or 'Unknown Vendor'
        ET.SubElement(credit_entry, 'ISDEEMEDPOSITIVE').text = 'No'  # No = Credit
        ET.SubElement(credit_entry, 'AMOUNT').text = f"-{total_amount:.2f}"  # Negative for Cr

    # Convert the XML tree to a string
    rough_string = ET.tostring(envelope, 'utf-8')

    # Use 'minidom' to "pretty print" the XML
    reparsed = minidom.parseString(rough_string)
    return reparsed.toprettyxml(indent="  ", encoding="utf-8")


@app.route('/export/tally', methods=['POST'])
@login_required
def export_tally():
    """
    Handles the form submission from the export page
    and returns a Tally-compatible XML file.
    """

    # --- 1. Get Form Data ---
    export_source = request.form.get('export_source')
    collection_id = request.form.get('collection_id')
    tax_category_name = request.form.get('tax_category_name')
    user = User.query.get(session['user_id'])

    # --- 2. Build the same query as the main export ---
    bill_query = Bill.query.with_entities(
        Bill, Collection.name.label('collection_name')
    ).outerjoin(
        Collection, Bill.collection_id == Collection.id
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.status == 'complete'
    )

    filename = "tally_export_all.xml"

    if export_source == 'tax_basket':
        bill_query = bill_query.filter(
            Bill.tax_category != 'None',
            Bill.tax_category.isnot(None)
        )
        filename = "tally_export_tax_basket.xml"

    elif export_source == 'collection' and collection_id:
        collection = Collection.query.get(collection_id)
        if collection and collection.user_id == session['user_id']:
            bill_query = bill_query.filter(Bill.collection_id == collection_id)
            filename = f"tally_export_{collection.name}.xml"
        else:
            flash("Invalid collection.", "danger")
            return redirect(url_for('export_bills'))

    elif export_source == 'specific_tax_category' and tax_category_name:
        cleaned_category_filter = func.replace(func.lower(Bill.tax_category), ' ', '')
        bill_query = bill_query.filter(cleaned_category_filter == tax_category_name.lower())
        filename = f"tally_export_{tax_category_name}.xml"

    bills_to_export = bill_query.order_by(Bill.transaction_date.desc()).all()

    if not bills_to_export:
        flash("No bills found to export for that criteria.", "warning")
        return redirect(url_for('export_bills'))

    # --- 3. Generate the XML ---
    try:
        xml_data = generate_tally_xml(bills_to_export, user.home_currency)
    except Exception as e:
        print(f"Error generating Tally XML: {e}")
        flash(f"An error occurred while generating the XML file: {e}", "danger")
        return redirect(url_for('export_bills'))

    # --- 4. Send the file to the user ---
    mem_file = io.BytesIO(xml_data)

    return send_file(
        mem_file,
        as_attachment=True,
        download_name=filename,
        mimetype='application/xml'  # This is the key
    )

def send_verification_email(user):
    token = serializer.dumps(user.email, salt='email-verify-salt')
    base_url = app.config['SERVER_NAME']
    verify_url = f"{base_url}{url_for('verify_email', token=token)}"

    msg = Message(
        "Verify Your Email for AI Bill Manager",
        recipients=[user.email]
    )

    # 1. Plain text fallback
    msg.body = f"""Hello {user.name},
Welcome to AI Bill Manager! Please click the link below (or copy-paste it) to verify your account (link expires in 1 hour):
{verify_url}

If you did not make this request, please ignore this email.
"""

    # 2. HTML version
    msg.html = f"""
    <p>Hello {user.name},</p>
    <p>Welcome to AI Bill Manager! Please click the button below to verify your email address and activate your account (link expires in 1 hour):</p>
    <p style="margin: 25px 0;">
        <a href="{verify_url}" 
           style="background-color: #019863; color: white; padding: 12px 25px; text-decoration: none; border-radius: 8px; font-family: Inter, sans-serif; font-weight: bold;">
           Verify Your Account
        </a>
    </p>
    <p>If the button doesn't work, you can copy and paste this link into your browser:</p>
    <p><a href="{verify_url}">{verify_url}</a></p>
    <p>If you did not make this request, you can safely ignore this email.</p>
    """

    mail.send(msg)


def get_conversion_rate(api_key, from_currency, to_currency):
    """
    Fetches the conversion rate between two currencies.
    """
    # If currencies are the same, no API call needed.
    if from_currency == to_currency:
        return 1.0

    # If any currency is invalid, default to 1.0 to avoid crashes
    if not from_currency or not to_currency:
        print(f"Warning: Invalid currency code. Defaulting to 1.0 rate.")
        return 1.0

    url = f"https://v6.exchangerate-api.com/v6/{api_key}/pair/{from_currency}/{to_currency}"

    try:
        response = requests.get(url)
        response.raise_for_status()  # This will raise an error for 4xx or 5xx
        data = response.json()

        if data.get('result') == 'success' and 'conversion_rate' in data:
            rate = data['conversion_rate']
            print(f"Got conversion rate: 1 {from_currency} = {rate} {to_currency}")
            return float(rate)
        else:
            raise Exception(f"Failed to get rate from API: {data.get('error-type')}")

    except Exception as e:
        print(f"Error fetching conversion rate: {e}")
        # We raise the exception again to make the Celery task retry
        raise e


@celery.task(bind=True)
def process_bill_task(self, bill_id, filepath, manual_tax_category, nanonets_key, gemini_key, exchange_rate_key):
    """
    This background task now does all conversions and saves the
    final amounts in the user's home currency.
    """
    print(f"Starting Celery task for bill_id: {bill_id} (Attempt {self.request.retries + 1})")

    with app.app_context():
        bill = Bill.query.get(bill_id)
        if not bill:
            print(f"Error: Bill {bill_id} not found.")
            return

        # We need the user to get their home currency
        user = User.query.get(bill.user_id)
        if not user:
            print(f"Error: User {bill.user_id} for bill {bill_id} not found.")
            return

        home_currency = user.home_currency

        try:
            # --- STAGE 1: Gemini (Eyes + Brain) ---
            extracted_data = extract_details_with_gemini(filepath, gemini_key)

            if not extracted_data:
                raise Exception("Gemini could not understand the bill or was blocked by safety filters.")

            # --- Process the clean data ---
            vendor = extracted_data.get('vendor')
            total = float(extracted_data.get('total', 0.0) or 0.0)
            date_str = extracted_data.get('date')
            invoice_number = extracted_data.get('invoice_number')
            raw_text = extracted_data.get('raw_text', 'No raw text extracted.')

            # --- NEW: Get the bill's original currency ---
            original_currency = extracted_data.get('currency', 'INR').upper()

            transaction_datetime = datetime.today()
            if date_str:
                try:
                    transaction_datetime = datetime.strptime(date_str, '%Y-%m-%d')
                except ValueError:
                    pass

            ai_tax_guess = extracted_data.get('tax_category', 'None')

            # --- STAGE 2: Currency Conversion ---
            conversion_rate = get_conversion_rate(
                exchange_rate_key,
                original_currency,
                home_currency
            )

            converted_total = total * conversion_rate

            # --- 3. Update the Bill in Database (Success) ---
            bill.vendor = vendor
            bill.total_amount = total  # This is the *original* amount
            bill.currency = original_currency  # This is the *original* currency
            bill.total_in_home_currency = converted_total  # This is the *converted* amount
            bill.transaction_date = transaction_datetime
            bill.raw_text = raw_text
            bill.invoice_number = invoice_number
            if manual_tax_category == 'None':
                bill.tax_category = ai_tax_guess

            bill.status = 'complete'
            bill.error_message = None
            db.session.commit()

            print(
                f"Celery Task finished for bill_id: {bill_id}. Original: {total} {original_currency}. Saved as: {converted_total} {home_currency}")

        except Exception as e:
            # --- 4. RETRY/FAILURE LOGIC ---
            print(f"Error in Celery task for bill_id {bill_id}: {e}")

            try:
                if self.request.retries < 3:
                    wait_time = 60 * (2 ** self.request.retries)
                    print(f"Retrying task... attempt {self.request.retries + 1}/3. Waiting {wait_time}s.")
                    self.retry(exc=e, countdown=wait_time)
                else:
                    print(f"Task failed after 3 retries for bill_id {bill_id}.")
                    bill.status = 'failed'
                    bill.error_message = f"Failed after 3 retries: {str(e)}"
                    db.session.commit()
            except Exception as retry_e:
                print(f"CRITICAL: Retry logic failed. {retry_e}")
                bill.status = 'failed'
                bill.error_message = str(retry_e)
                db.session.commit()

        finally:
            print(f"Task for bill_id {bill_id} complete (status: {bill.status}). User will see on next poll.")

# --- Main Routes ---
@app.route('/pricing')
def pricing():
    return render_template('pricing.html')

@app.route('/about')
def about():
    return render_template('about.html')

@app.route('/')
def home():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    return render_template('home.html')


@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        name = request.form.get('name')
        email = request.form.get('email')
        password = request.form.get('password')
        confirm_password = request.form.get('confirm_password')

        if password != confirm_password:
            flash("Passwords do not match. Please try again.", "danger")
            return redirect(url_for('register'))

        existing_user = User.query.filter_by(email=email).first()
        if existing_user:
            flash("An account with this email already exists. Please log in.", "danger")
            return redirect(url_for('login'))

        hashed_password = generate_password_hash(password)

        new_user = User(
            email=email,
            name=name,
            password=hashed_password,
            oauth_provider='local',
            is_verified=False  # <-- Set as not verified
        )
        db.session.add(new_user)
        db.session.commit()

        # --- NEW: Send verification email ---
        try:
            send_verification_email(new_user)
            flash("Account created! Please check your email to verify your account.", "success")
            return redirect(url_for('verify_request'))  # <-- Redirect to "Check Email" page
        except Exception as e:
            print(f"Error sending verification email: {e}")
            flash("Account created, but could not send verification email. Please contact support.", "danger")
            return redirect(url_for('login'))

    return render_template('register.html')


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form['email']
        password = request.form['password']

        user = User.query.filter_by(email=email).first()

        if not user or not user.password or not check_password_hash(user.password, password):
            flash('Please check your login details and try again.', 'danger')
            return redirect(url_for('login'))

        # --- NEW: Bouncer Check ---
        if not user.is_verified:
            flash('Your account is not verified. Please check your email for a verification link.', 'danger')
            # (Optional: we could add a "Resend Email" button here later)
            return redirect(url_for('login'))
        # --- END OF CHECK ---

        session['user_id'] = user.id
        session['user_email'] = user.email
        return redirect(url_for('dashboard'))

    return render_template('login.html')


@app.route('/verify_request')
def verify_request():
    """
    A simple page that tells the user to check their email.
    """
    return render_template('verify_request.html')


@app.route('/verify_email/<token>')
def verify_email(token):
    """
    Handles the verification link clicked in the user's email.
    """
    try:
        email = serializer.loads(token, salt='email-verify-salt', max_age=3600)  # 1 hour expiry
    except SignatureExpired:
        flash('The verification link has expired. Please log in to request a new one.', 'danger')
        return redirect(url_for('login'))
    except Exception:
        flash('The verification link is invalid. Please log in to request a new one.', 'danger')
        return redirect(url_for('login'))

    user = User.query.filter_by(email=email).first()

    if not user:
        flash('Invalid verification link.', 'danger')
        return redirect(url_for('login'))

    if user.is_verified:
        flash('Your account is already verified. You can log in.', 'success')
        return redirect(url_for('login'))

    # --- SUCCESS! ---
    user.is_verified = True
    db.session.commit()

    # Log them in automatically
    session['user_id'] = user.id
    session['user_email'] = user.email

    flash(f'Welcome, {user.name}! Your account has been verified.', 'success')
    return redirect(url_for('dashboard'))

@app.route('/logout')
@login_required
def logout():
    session.clear()
    flash('You have been logged out.', 'success')
    return redirect(url_for('login'))


@app.route('/dashboard', methods=['GET', 'POST'])
@login_required
def dashboard():
    # --- POST REQUEST (File Uploads) ---
    if request.method == 'POST':
        uploaded_files = request.files.getlist('bill_file')

        if not uploaded_files or uploaded_files[0].filename == '':
            flash('No selected files', 'danger')
            return redirect(request.url)

        selected_collection_id = request.form.get('collection_id')
        collection_id = int(selected_collection_id) if selected_collection_id else None
        manual_tax_category = request.form.get('tax_category', 'None')

        files_processed = 0

        for file in uploaded_files:
            if file and file.filename != '':
                ext = os.path.splitext(file.filename)[1]
                unique_filename = f"user_{session['user_id']}_{uuid.uuid4().hex}{ext}"
                os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], unique_filename)
                file.save(filepath)

                # 1. Create "Placeholder" Bill
                placeholder_bill = Bill(
                    vendor=file.filename,
                    total_amount=0.0,
                    transaction_date=datetime.now(),  # Use local time for now
                    raw_text="Processing...",
                    status='processing',
                    user_id=session['user_id'],
                    image_filename=unique_filename,
                    collection_id=collection_id,
                    tax_category=manual_tax_category
                )
                db.session.add(placeholder_bill)
                db.session.commit()

                # 2. Send to Celery
                process_bill_task.delay(
                    bill_id=placeholder_bill.id,
                    filepath=filepath,
                    manual_tax_category=manual_tax_category,
                    nanonets_key=app.config['NANONETS_API_KEY'],
                    gemini_key=app.config['GEMINI_API_KEY'],
                    exchange_rate_key=app.config.get('EXCHANGE_RATE_API_KEY')
                )
                files_processed += 1

        if files_processed > 0:
            flash(f'{files_processed} bill(s) uploaded. Processing in background...', 'success')
        else:
            flash('No valid files were uploaded.', 'warning')

        return redirect(url_for('dashboard'))

    # --- GET REQUEST (Display Dashboard) ---

    page = request.args.get('page', 1, type=int)
    search_vendor = request.args.get('search_vendor', '')
    search_date = request.args.get('search_date', '')
    sort_year = request.args.get('sort_year', '', type=str)
    selected_collection_id = request.args.get('collection_id', None, type=int)

    # 1. Build Bill Query
    user_bill_query = Bill.query.with_entities(
        Bill, Collection.name.label('collection_name')
    ).outerjoin(
        Collection, Bill.collection_id == Collection.id
    ).filter(
        Bill.user_id == session['user_id']
    )

    if search_vendor:
        user_bill_query = user_bill_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if search_date:
        try:
            search_date_obj = datetime.strptime(search_date, '%Y-%m-%d').date()
            user_bill_query = user_bill_query.filter(cast(Bill.transaction_date, Date) == search_date_obj)
        except ValueError:
            flash('Invalid date format for search.', 'warning')
    if sort_year and sort_year.isdigit():
        user_bill_query = user_bill_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    # 2. Pagination
    pagination = user_bill_query.order_by(Bill.transaction_date.desc()).paginate(
        page=page, per_page=10, error_out=False
    )
    user_bills = pagination.items

    # 3. NEW: Calculate Monthly Stats (Income/Expense/Profit)
    # We use our helper function for this
    stats = calculate_monthly_stats(session['user_id'])

    # 4. Get Dropdown Data
    years_query = db.session.query(extract('year', Bill.transaction_date)).filter(
        Bill.user_id == session['user_id']).distinct().order_by(extract('year', Bill.transaction_date).desc())
    available_years = [str(int(y[0])) for y in years_query.all()]

    collections = Collection.query.filter_by(user_id=session['user_id']).order_by(Collection.name).all()

    return render_template(
        'dashboard.html',
        user_bills=user_bills,
        pagination=pagination,
        stats=stats,  # <-- Passing the new stats object
        search_vendor=search_vendor,
        search_date=search_date,
        sort_year=sort_year,
        available_years=available_years,
        collections=collections,
        tax_categories=ALL_TAX_CATEGORIES,
        selected_collection_id=selected_collection_id
    )


@app.route('/bill/<int:bill_id>', methods=['GET', 'POST'])
@login_required
def bill_detail(bill_id):
    """
    This new page shows the bill details, image, and
    handles the editing form all in one place.
    """
    bill = Bill.query.filter_by(id=bill_id, user_id=session['user_id']).first_or_404()
    collections = Collection.query.filter_by(user_id=session['user_id']).order_by(Collection.name).all()

    if request.method == 'POST':
        # This is the "Save Changes" logic from our old edit_bill
        bill.vendor = request.form['vendor']
        bill.invoice_number = request.form.get('invoice_number')
        bill.total_amount = float(request.form['total_amount'])
        bill.collection_id = int(request.form.get('collection_id')) if request.form.get('collection_id') else None
        bill.tax_category = request.form.get('tax_category')

        date_str = request.form['transaction_date']
        try:
            # Note: The form sends 'YYYY-MM-DD' now
            bill.transaction_date = datetime.strptime(date_str, '%Y-%m-%d')
        except ValueError:
            flash('Invalid date format. Please use YYYY-MM-DD.', 'danger')
            return redirect(url_for('bill_detail', bill_id=bill.id))

        db.session.commit()
        flash('Bill updated successfully!', 'success')
        # Redirect back to this same page to see the changes
        return redirect(url_for('bill_detail', bill_id=bill.id))

    # This is the "GET" request logic
    return render_template(
        'bill_detail.html',
        bill=bill,
        collections=collections,
        tax_categories=ALL_TAX_CATEGORIES,
        # 'request.referrer' is a smart variable that holds the URL you just came from
        back_url=request.referrer or url_for('dashboard')
    )


@app.route('/delete-bills', methods=['POST'])
@login_required
def delete_bills():
    """
    Deletes bills and returns updated Monthly P&L Stats.
    """
    data = request.json
    bill_ids = data.get('bill_ids', [])

    if not bill_ids:
        return jsonify({'success': False, 'message': 'No bills selected.'}), 400

    try:
        bills_to_delete = Bill.query.filter(
            Bill.user_id == session['user_id'],
            Bill.id.in_(bill_ids)
        ).all()

        deleted_count = 0
        deleted_ids_list = []

        for bill in bills_to_delete:
            if bill.image_filename:
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], bill.image_filename)
                if os.path.exists(filepath):
                    os.remove(filepath)

            deleted_ids_list.append(bill.id)
            db.session.delete(bill)
            deleted_count += 1

        db.session.commit()

        # Recalculate stats after delete
        new_stats = calculate_monthly_stats(session['user_id'])

        return jsonify({
            'success': True,
            'message': f'{deleted_count} bill(s) deleted successfully.',
            'deleted_ids': deleted_ids_list,
            'new_totals': new_stats
        })

    except Exception as e:
        db.session.rollback()
        print(f"Error during bill deletion: {e}")
        return jsonify({'success': False, 'message': f'Error: {e}'}), 500


@app.route('/uploads/<string:filename>')
@login_required
def get_uploaded_file(filename):
    # 1. Check if it matches a Bill
    bill = Bill.query.filter_by(image_filename=filename, user_id=session['user_id']).first()

    # 2. Check if it matches the User Profile (Avatar, Logo, Signature)
    user = User.query.get(session['user_id'])

    is_user_file = (
            (user.profile_image == filename) or
            (user.logo_filename == filename) or
            (user.signature_filename == filename)
    )

    if bill or is_user_file:
        return send_from_directory(app.config['UPLOAD_FOLDER'], filename)
    else:
        flash('You do not have permission to view this file.', 'danger')
        return redirect(url_for('dashboard'))


# --- Collection Routes ---
@app.route('/collections', methods=['GET', 'POST'])
@login_required
def manage_collections():
    if request.method == 'POST':
        collection_name = request.form.get('collection_name')
        if collection_name:
            new_collection = Collection(name=collection_name, user_id=session['user_id'])
            db.session.add(new_collection)
            db.session.commit()
            flash('New collection created!', 'success')
            return redirect(url_for('manage_collections'))

    collections = Collection.query.filter_by(user_id=session['user_id']).order_by(Collection.name).all()
    return render_template('collections.html', collections=collections)


@app.route('/collection/<int:collection_id>')
@login_required
def view_collection(collection_id):
    collection = Collection.query.filter_by(id=collection_id, user_id=session['user_id']).first_or_404()

    page = request.args.get('page', 1, type=int)
    sort_year = request.args.get('sort_year', '', type=str)
    search_vendor = request.args.get('search_vendor', '')

    bill_query = Bill.query.filter_by(collection_id=collection.id, user_id=session['user_id'])

    if search_vendor:
        bill_query = bill_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if sort_year and sort_year.isdigit():
        bill_query = bill_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    pagination = bill_query.order_by(Bill.transaction_date.desc()).paginate(
        page=page, per_page=10, error_out=False
    )
    bills = pagination.items

    # Stats Query (Fixed to only count 'complete' bills)
    stats_query = Bill.query.filter(
        Bill.user_id == session['user_id'],
        Bill.collection_id == collection_id,
        Bill.status == 'complete'
    )
    if search_vendor:
        stats_query = stats_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if sort_year and sort_year.isdigit():
        stats_query = stats_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    # --- FIX: Sum the CONVERTED amount for accurate totals ---
    total_spending_result = stats_query.with_entities(func.sum(Bill.total_in_home_currency)).scalar()
    # ---------------------------------------------------------

    total_spending = total_spending_result or 0.0
    total_bills_count = stats_query.count()
    average_bill = 0.0
    if total_bills_count > 0:
        average_bill = total_spending / total_bills_count

    years_query = db.session.query(
        extract('year', Bill.transaction_date)
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.collection_id == collection_id,
        Bill.transaction_date.isnot(None)
    ).distinct().order_by(
        extract('year', Bill.transaction_date).desc()
    )
    available_years = [str(int(y[0])) for y in years_query.all()]

    return render_template(
        'view_collection.html',
        collection=collection,
        bills=bills,
        pagination=pagination,
        total_spending=total_spending,
        total_bills=total_bills_count,
        average_bill=average_bill,
        search_vendor=search_vendor,
        sort_year=sort_year,
        available_years=available_years
    )

@app.route('/collection/delete/<int:collection_id>', methods=['POST'])
@login_required
def delete_collection(collection_id):
    collection = Collection.query.filter_by(id=collection_id, user_id=session['user_id']).first_or_404()
    Bill.query.filter_by(collection_id=collection.id, user_id=session['user_id']).update({"collection_id": None})
    db.session.delete(collection)
    db.session.commit()
    flash(f"Collection '{collection.name}' deleted. Bills moved to 'No Collection'.", 'success')
    return redirect(url_for('manage_collections'))


# --- Tax Basket Routes ---
@app.route('/tax_basket')
@login_required
def tax_basket():
    sort_year = request.args.get('sort_year', '', type=str)

    cleaned_category = func.replace(func.lower(Bill.tax_category), ' ', '')

    query = db.session.query(
        cleaned_category.label('category_name'),
        func.sum(Bill.total_amount).label('total')
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.tax_category != 'None',
        Bill.tax_category.isnot(None)
    )

    if sort_year and sort_year.isdigit():
        query = query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    tax_summary = query.group_by(
        cleaned_category
    ).order_by(
        cleaned_category
    ).all()

    grand_total = sum(item.total for item in tax_summary)

    years_query = db.session.query(
        extract('year', Bill.transaction_date)
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.tax_category != 'None',
        Bill.tax_category.isnot(None),
        Bill.transaction_date.isnot(None)
    ).distinct().order_by(
        extract('year', Bill.transaction_date).desc()
    )
    available_years = [str(int(y[0])) for y in years_query.all()]

    return render_template(
        'tax_basket.html',
        tax_summary=tax_summary,
        grand_total=grand_total,
        available_years=available_years,
        sort_year=sort_year
    )


@app.route('/tax_basket/<string:category_name>')
@login_required
def view_tax_category(category_name):
    page = request.args.get('page', 1, type=int)
    sort_year = request.args.get('sort_year', '', type=str)
    search_vendor = request.args.get('search_vendor', '')

    cleaned_category_filter = func.replace(func.lower(Bill.tax_category), ' ', '')

    bill_query = Bill.query.filter(
        Bill.user_id == session['user_id'],
        cleaned_category_filter == category_name.lower()
    )

    if search_vendor:
        bill_query = bill_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if sort_year and sort_year.isdigit():
        bill_query = bill_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    pagination = bill_query.order_by(Bill.transaction_date.desc()).paginate(
        page=page, per_page=10, error_out=False
    )
    bills = pagination.items

    # Stats Query
    stats_query = Bill.query.filter(
        Bill.user_id == session['user_id'],
        cleaned_category_filter == category_name.lower(),
        Bill.status == 'complete'
    )
    if search_vendor:
        stats_query = stats_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if sort_year and sort_year.isdigit():
        stats_query = stats_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    # --- FIX: Sum the CONVERTED amount, not the raw amount ---
    total_spending_result = stats_query.with_entities(func.sum(Bill.total_in_home_currency)).scalar()
    # ---------------------------------------------------------

    total_spending = total_spending_result or 0.0
    total_bills_count = stats_query.count()
    average_bill = 0.0
    if total_bills_count > 0:
        average_bill = total_spending / total_bills_count

    years_query = db.session.query(
        extract('year', Bill.transaction_date)
    ).filter(
        Bill.user_id == session['user_id'],
        cleaned_category_filter == category_name.lower(),
        Bill.transaction_date.isnot(None)
    ).distinct().order_by(
        extract('year', Bill.transaction_date).desc()
    )
    available_years = [str(int(y[0])) for y in years_query.all()]

    return render_template(
        'view_tax_category.html',
        category_name=category_name.title(),
        bills=bills,
        pagination=pagination,
        total_spending=total_spending,
        total_bills=total_bills_count,
        average_bill=average_bill,
        search_vendor=search_vendor,
        sort_year=sort_year,
        available_years=available_years
    )

# --- Analytics Route ---
@app.route('/analytics')
@login_required
def analytics():
    # 1. Get Year Filter
    year_filter = request.args.get('year', datetime.now().year, type=int)
    user_id = session['user_id']

    # --- PART A: MONTHLY TRENDS ---
    # Expenses
    expense_query = db.session.query(
        func.extract('month', Bill.transaction_date).label('month'),
        func.sum(Bill.total_in_home_currency).label('total')
    ).filter(
        Bill.user_id == user_id,
        Bill.status == 'complete',
        func.extract('year', Bill.transaction_date) == year_filter
    ).group_by('month').all()

    # Income
    income_query = db.session.query(
        func.extract('month', Invoice.issue_date).label('month'),
        func.sum(Invoice.total_in_home_currency).label('total')
    ).filter(
        Invoice.user_id == user_id,
        Invoice.status == 'Paid',
        func.extract('year', Invoice.issue_date) == year_filter
    ).group_by('month').all()

    monthly_expenses = [0] * 12
    monthly_income = [0] * 12
    total_expense_year = 0
    total_income_year = 0

    for item in expense_query:
        idx = int(item.month) - 1
        val = float(item.total or 0)
        monthly_expenses[idx] = val
        total_expense_year += val

    for item in income_query:
        idx = int(item.month) - 1
        val = float(item.total or 0)
        monthly_income[idx] = val
        total_income_year += val

    net_profit = total_income_year - total_expense_year

    # --- PART B: SPENDING BREAKDOWN (Collections) ---
    collection_query = db.session.query(
        Collection.name,
        func.sum(Bill.total_in_home_currency).label('total')
    ).join(Bill, Bill.collection_id == Collection.id).filter(
        Bill.user_id == user_id,
        Bill.status == 'complete',
        func.extract('year', Bill.transaction_date) == year_filter
    ).group_by(Collection.name).order_by(func.sum(Bill.total_in_home_currency).desc()).all()

    coll_labels = [c.name for c in collection_query]
    coll_values = [float(c.total or 0) for c in collection_query]

    # --- PART C: INCOME BREAKDOWN (Sources/Customers) ---   <-- NEW
    income_source_query = db.session.query(
        Customer.name,
        func.sum(Invoice.total_in_home_currency).label('total')
    ).join(Invoice, Invoice.customer_id == Customer.id).filter(
        Invoice.user_id == user_id,
        Invoice.status == 'Paid',
        func.extract('year', Invoice.issue_date) == year_filter
    ).group_by(Customer.name).order_by(func.sum(Invoice.total_in_home_currency).desc()).all()

    inc_src_labels = [i.name for i in income_source_query]
    inc_src_values = [float(i.total or 0) for i in income_source_query]

    # --- PART D: TAX BREAKDOWN ---
    tax_query = db.session.query(
        Bill.tax_category,
        func.sum(Bill.total_in_home_currency).label('total')
    ).filter(
        Bill.user_id == user_id,
        Bill.status == 'complete',
        Bill.tax_category != 'None',
        func.extract('year', Bill.transaction_date) == year_filter
    ).group_by(Bill.tax_category).order_by(func.sum(Bill.total_in_home_currency).desc()).all()

    tax_labels = [t.tax_category for t in tax_query]
    tax_values = [float(t.total or 0) for t in tax_query]

    # Years logic
    bill_years = db.session.query(extract('year', Bill.transaction_date)).filter_by(user_id=user_id).distinct()
    inv_years = db.session.query(extract('year', Invoice.issue_date)).filter_by(user_id=user_id).distinct()
    all_years = set([int(y[0]) for y in bill_years if y[0]] + [int(y[0]) for y in inv_years if y[0]])
    available_years = sorted(list(all_years), reverse=True)
    if not available_years: available_years = [datetime.now().year]

    return render_template(
        'analytics.html',
        total_expense=total_expense_year,
        total_income=total_income_year,
        net_profit=net_profit,
        monthly_income=json.dumps(monthly_income),
        monthly_expenses=json.dumps(monthly_expenses),
        coll_labels=json.dumps(coll_labels),
        coll_values=json.dumps(coll_values),
        inc_src_labels=json.dumps(inc_src_labels), # <-- NEW
        inc_src_values=json.dumps(inc_src_values), # <-- NEW
        tax_labels=json.dumps(tax_labels),
        tax_values=json.dumps(tax_values),
        available_years=available_years,
        selected_year=year_filter
    )

@app.route('/profile', methods=['GET', 'POST'])
@login_required
def profile():
    user = User.query.get(session['user_id'])
    if not user:
        flash('User not found.', 'danger')
        return redirect(url_for('logout'))

    if request.method == 'POST':
        if 'update_profile' in request.form:
            user.name = request.form.get('name')
            user.email = request.form.get('email')
            user.phone_number = request.form.get('phone_number')

            # Business Details
            user.business_name = request.form.get('business_name')
            user.gstin = request.form.get('gstin')
            user.business_address = request.form.get('business_address')
            user.invoice_template = request.form.get('invoice_template')
            # Currency
            new_currency = request.form.get('home_currency')
            if new_currency in SUPPORTED_CURRENCIES:
                user.home_currency = new_currency

            # Handle Profile Image
            if 'profile_image' in request.files:
                file = request.files['profile_image']
                if file.filename != '':
                    filename = secure_filename(f"user_{user.id}_{file.filename}")
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                    file.save(filepath)
                    user.profile_image = filename

            # --- NEW: Handle Logo Upload ---
            if 'logo_image' in request.files:
                file = request.files['logo_image']
                if file.filename != '':
                    filename = secure_filename(f"logo_{user.id}_{file.filename}")
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                    file.save(filepath)
                    user.logo_filename = filename

            # --- NEW: Handle Signature Upload ---
            if 'signature_image' in request.files:
                file = request.files['signature_image']
                if file.filename != '':
                    filename = secure_filename(f"sig_{user.id}_{file.filename}")
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                    file.save(filepath)
                    user.signature_filename = filename

            db.session.commit()
            flash('Business Profile updated successfully!', 'success')
            return redirect(url_for('profile'))

        # ... (Keep the password change logic here) ...

    return render_template('profile.html', user=user, currencies=SUPPORTED_CURRENCIES)

@app.route('/request_reset', methods=['GET', 'POST'])
def request_reset():
    if request.method == 'POST':
        email = request.form.get('email')
        user = User.query.filter_by(email=email).first()
        if user:
            send_reset_email(user)
            flash('A password reset email has been sent. Please check your inbox.', 'success')
            return redirect(url_for('login'))
        else:
            flash('No account found with that email. Please check your spelling.', 'danger')

    return render_template('request_reset.html')


@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def reset_with_token(token):
    try:
        email = serializer.loads(token, salt='password-reset-salt', max_age=1800)
    except SignatureExpired:
        flash('The password reset link has expired. Please request a new one.', 'danger')
        return redirect(url_for('request_reset'))
    except Exception:
        flash('The password reset link is invalid. Please request a new one.', 'danger')
        return redirect(url_for('request_reset'))

    user = User.query.filter_by(email=email).first()
    if not user:
        flash('User not found.', 'danger')
        return redirect(url_for('login'))

    if request.method == 'POST':
        new_password = request.form.get('new_password')
        confirm_password = request.form.get('confirm_password')

        if new_password != confirm_password:
            flash('Passwords do not match.', 'danger')
            return render_template('reset_with_token.html', token=token)

        user.password = generate_password_hash(new_password)
        db.session.commit()

        flash('Your password has been reset! You can now log in.', 'success')
        return redirect(url_for('login'))

    return render_template('reset_with_token.html', token=token)


# --- OAuth Callback Logic ---
@oauth_authorized.connect
def on_oauth_authorized(blueprint, token):
    if blueprint.name == 'google':
        resp = google.get("/oauth2/v2/userinfo")
        if not resp.ok:
            flash('Failed to fetch user info from Google.', 'danger')
            return redirect(url_for('login'))

        info = resp.json()
        oauth_id = info['id']
        email = info['email']
        name = info.get('name')
        provider = 'google'

    elif blueprint.name == 'github':
        resp = github.get("/user")
        if not resp.ok:
            flash('Failed to fetch user info from GitHub.', 'danger')
            return redirect(url_for('login'))

        info = resp.json()
        oauth_id = str(info['id'])
        email = info.get('email')
        name = info.get('name')
        provider = 'github'

        if not email:
            resp_email = github.get("/user/emails")
            if resp_email.ok:
                emails = resp_email.json()
                primary_email = next((e['email'] for e in emails if e['primary'] and e['verified']), None)
                if primary_email:
                    email = primary_email
                else:
                    verified_email = next((e['email'] for e in emails if e['verified']), None)
                    if verified_email:
                        email = verified_email
    else:
        return

    if not email:
        flash(
            f'Could not retrieve a verified email from {provider.title()}. Please set a public, verified email and try again.',
            'danger')
        return redirect(url_for('login'))

    # Find or Create User
    user = User.query.filter_by(oauth_id=oauth_id, oauth_provider=provider).first()
    if not user:
        user = User.query.filter_by(email=email).first()
        if not user:
            user = User(
                email=email,
                name=name,
                oauth_provider=provider,
                oauth_id=oauth_id,
                is_verified = True
            )
            db.session.add(user)
            db.session.commit()
            flash(f'Account created via {provider.title()}!', 'success')
        else:
            user.oauth_provider = provider
            user.oauth_id = oauth_id
            user.is_verified = True
            db.session.commit()
            flash(f'Successfully linked your {provider.title()} account!', 'success')

    session['user_id'] = user.id
    session['user_email'] = user.email
    flash(f'Logged in successfully via {provider.title()}.', 'success')
    return redirect(url_for('dashboard'))


# --- Export Routes ---
@app.route('/export', methods=['GET', 'POST'])
@login_required
def export_bills():
    if request.method == 'POST':
        export_source = request.form.get('export_source')
        collection_id = request.form.get('collection_id')
        tax_category_name = request.form.get('tax_category_name')
        selected_fields = request.form.getlist('fields')
        date_format = request.form.get('date_format', '%Y-%m-%d')

        bill_query = Bill.query.with_entities(
            Bill, Collection.name.label('collection_name')
        ).outerjoin(
            Collection, Bill.collection_id == Collection.id
        ).filter(
            Bill.user_id == session['user_id']
        )

        filename = "bills_export.xlsx"

        if export_source == 'tax_basket':
            bill_query = bill_query.filter(
                Bill.tax_category != 'None',
                Bill.tax_category.isnot(None)
            )
            filename = "tax_basket_export.xlsx"

        elif export_source == 'collection' and collection_id:
            collection = Collection.query.get(collection_id)
            if collection and collection.user_id == session['user_id']:
                bill_query = bill_query.filter(Bill.collection_id == collection_id)
                filename = f"{collection.name}_export.xlsx"
            else:
                flash("Invalid collection.", "danger")
                return redirect(url_for('export_bills'))

        elif export_source == 'specific_tax_category' and tax_category_name:
            cleaned_category_filter = func.replace(func.lower(Bill.tax_category), ' ', '')
            bill_query = bill_query.filter(cleaned_category_filter == tax_category_name.lower())
            filename = f"{tax_category_name}_export.xlsx"

        bills_to_export = bill_query.order_by(Bill.transaction_date.desc()).all()

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Export"

        header = []
        for field in selected_fields:
            if field == 'date': header.append("Date")
            if field == 'vendor': header.append("Vendor")
            if field == 'total_amount': header.append("Total Amount")
            if field == 'invoice_number': header.append("Invoice #")
            if field == 'collection': header.append("Collection")
            if field == 'tax_category': header.append("Tax Category")
        ws.append(header)

        for bill, collection_name in bills_to_export:
            row = []
            for field in selected_fields:
                if field == 'date':
                    row.append(bill.transaction_date.strftime(date_format) if bill.transaction_date else 'N/A')
                if field == 'vendor': row.append(bill.vendor)
                if field == 'total_amount': row.append(bill.total_amount)
                if field == 'invoice_number': row.append(bill.invoice_number)
                if field == 'collection': row.append(collection_name if collection_name else 'N/A')
                if field == 'tax_category': row.append(bill.tax_category)
            ws.append(row)

        mem_file = io.BytesIO()
        wb.save(mem_file)
        mem_file.seek(0)

        return send_file(
            mem_file,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    # GET Request
    collections = Collection.query.filter_by(user_id=session['user_id']).order_by(Collection.name).all()
    cleaned_category = func.replace(func.lower(Bill.tax_category), ' ', '')
    tax_categories_query = db.session.query(
        cleaned_category.label('category_name')
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.tax_category != 'None',
        Bill.tax_category.isnot(None)
    ).distinct().order_by(cleaned_category)
    tax_categories = [item.category_name for item in tax_categories_query.all()]

    return render_template('export.html', collections=collections, tax_categories=tax_categories)


@app.route('/export/collection/<int:collection_id>')
@login_required
def export_collection(collection_id):
    collection = Collection.query.filter_by(id=collection_id, user_id=session['user_id']).first_or_404()
    sort_year = request.args.get('sort_year', '', type=str)
    search_vendor = request.args.get('search_vendor', '')

    bill_query = Bill.query.filter(
        Bill.user_id == session['user_id'],
        Bill.collection_id == collection_id
    )

    if search_vendor:
        bill_query = bill_query.filter(func.lower(Bill.vendor).like(f'%{search_vendor.lower()}%'))
    if sort_year and sort_year.isdigit():
        bill_query = bill_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    bills_to_export = bill_query.order_by(Bill.transaction_date.desc()).all()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = collection.name

    ws.append([
        "Date", "Vendor", "Total Amount", "Invoice #",
        "Tax Category", "Raw Text"
    ])

    for bill in bills_to_export:
        ws.append([
            bill.transaction_date.strftime('%Y-%m-%d') if bill.transaction_date else 'N/A',
            bill.vendor,
            bill.total_amount,
            bill.invoice_number,
            bill.tax_category,
            bill.raw_text
        ])

    mem_file = io.BytesIO()
    wb.save(mem_file)
    mem_file.seek(0)

    return send_file(
        mem_file,
        as_attachment=True,
        download_name=f"{collection.name}_bills_export.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/export/tax_basket')
@login_required
def export_tax_basket():
    sort_year = request.args.get('sort_year', '', type=str)

    bill_query = Bill.query.filter(
        Bill.user_id == session['user_id'],
        Bill.tax_category != 'None',
        Bill.tax_category.isnot(None)
    )

    if sort_year and sort_year.isdigit():
        bill_query = bill_query.filter(extract('year', Bill.transaction_date) == int(sort_year))

    bills_to_export = bill_query.order_by(Bill.tax_category).all()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tax_Basket_Export"

    ws.append(["Date", "Vendor", "Total Amount", "Invoice #", "Tax Category"])

    for bill in bills_to_export:
        ws.append([
            bill.transaction_date.strftime('%Y-%m-%d') if bill.transaction_date else 'N/A',
            bill.vendor,
            bill.total_amount,
            bill.invoice_number,
            bill.tax_category
        ])

    mem_file = io.BytesIO()
    wb.save(mem_file)
    mem_file.seek(0)

    return send_file(
        mem_file,
        as_attachment=True,
        download_name=f"tax_basket_export_{sort_year or 'all'}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/check-bill-status')
@login_required
def check_bill_status():
    """
    Called by JavaScript polling.
    Returns new bills AND the new Monthly P&L Stats.
    """
    # Get polls for the dashboard context (no specific collection/tax filters)
    updated_bills_query = Bill.query.with_entities(
        Bill, Collection.name.label('collection_name')
    ).outerjoin(
        Collection, Bill.collection_id == Collection.id
    ).filter(
        Bill.user_id == session['user_id'],
        Bill.status != 'processing'
    )

    updated_bills = updated_bills_query.all()

    bill_data = []
    for bill, collection_name in updated_bills:
        bill_data.append({
            'bill': bill.to_dict(),
            'collection_name': collection_name or 'N/A'
        })

    # Get the new Profit & Loss stats
    new_stats = calculate_monthly_stats(session['user_id'])

    total_bills_count = Bill.query.filter_by(user_id=session['user_id']).count()

    return jsonify({
        'success': True,
        'updated_bills': bill_data,
        'total_bill_count': total_bills_count,
        'new_totals': new_stats  # Sending Income/Expense/Profit
    })

# --- Invoice Routes ---
@app.route('/invoices')
@login_required
def invoices():
    """
    Lists FORMAL INVOICES only.
    Hides 'INC-' (Personal Income) entries to keep this list clean for business.
    """
    # 1. Get Parameters
    page = request.args.get('page', 1, type=int)
    search_customer = request.args.get('search_customer', '')
    search_invoice_number = request.args.get('search_invoice_number', '')
    search_status = request.args.get('search_status', '')
    search_date = request.args.get('search_date', '')
    search_year = request.args.get('search_year', '')

    # 2. Build Base Query
    query = Invoice.query.filter_by(user_id=session['user_id'])

    # --- NEW: Filter OUT 'INC-' entries (Income) ---
    query = query.filter(Invoice.invoice_number.notlike('INC-%'))
    # -----------------------------------------------

    if search_customer:
        query = query.join(Customer).filter(func.lower(Customer.name).like(f'%{search_customer.lower()}%'))
    if search_invoice_number:
        query = query.filter(Invoice.invoice_number.like(f'%{search_invoice_number}%'))
    if search_status and search_status != 'all':
        query = query.filter(Invoice.status == search_status)
    if search_date:
        try:
            search_date_obj = datetime.strptime(search_date, '%Y-%m-%d').date()
            query = query.filter(cast(Invoice.issue_date, Date) == search_date_obj)
        except ValueError:
            pass
    if search_year and search_year.isdigit():
        query = query.filter(extract('year', Invoice.issue_date) == int(search_year))

    # 3. Pagination
    pagination = query.order_by(Invoice.issue_date.desc()).paginate(
        page=page, per_page=10, error_out=False
    )
    user_invoices = pagination.items

    # 4. Calculate Stats (Only for Formal Invoices)
    total_invoiced = query.with_entities(
        func.sum(func.coalesce(Invoice.total_in_home_currency, Invoice.total_amount))).scalar() or 0.0
    total_received = query.filter(Invoice.status == 'Paid').with_entities(
        func.sum(func.coalesce(Invoice.total_in_home_currency, Invoice.total_amount))).scalar() or 0.0
    total_pending = total_invoiced - total_received

    # 5. Available Years
    years_query = db.session.query(extract('year', Invoice.issue_date)).filter(Invoice.user_id == session['user_id'],
                                                                               Invoice.invoice_number.notlike(
                                                                                   'INC-%')).distinct().order_by(
        extract('year', Invoice.issue_date).desc())
    available_years = [str(int(y[0])) for y in years_query.all()]

    return render_template(
        'invoices.html',
        invoices=user_invoices,
        pagination=pagination,
        total_invoiced=total_invoiced,
        total_received=total_received,
        total_pending=total_pending,
        search_customer=search_customer,
        search_invoice_number=search_invoice_number,
        search_status=search_status,
        search_date=search_date,
        search_year=search_year,
        available_years=available_years
    )


@app.route('/invoice/new', methods=['GET', 'POST'])
@login_required
def create_invoice():
    """
    Smart Invoice Creation.
    Handles Global Tax Rate logic.
    """
    if request.method == 'POST':
        user = User.query.get(session['user_id'])

        # 1. Customer
        customer_name = request.form.get('customer_name')
        customer_email = request.form.get('customer_email')
        if not customer_name:
            flash("Customer Name is required.", "danger")
            return redirect(url_for('create_invoice'))

        customer = Customer.query.filter_by(user_id=session['user_id'], name=customer_name).first()
        if not customer:
            customer = Customer(user_id=session['user_id'], name=customer_name, email=customer_email)
            db.session.add(customer)
            db.session.flush()

        # 2. Invoice Object
        invoice_number = request.form.get('invoice_number')
        due_date_str = request.form.get('due_date')
        invoice_currency = request.form.get('invoice_currency', user.home_currency)
        invoice_status = request.form.get('invoice_status', 'Unpaid')

        due_date = None
        if due_date_str:
            try:
                due_date = datetime.strptime(due_date_str, '%Y-%m-%d')
            except:
                pass

        new_invoice = Invoice(
            user_id=session['user_id'],
            customer_id=customer.id,
            invoice_number=invoice_number,
            due_date=due_date,
            status=invoice_status,
            currency=invoice_currency,
            total_amount=0.0,
            total_in_home_currency=0.0
        )
        db.session.add(new_invoice)
        db.session.flush()

        # 3. Process Items (Applying Global Tax)
        descriptions = request.form.getlist('item_description[]')
        quantities = request.form.getlist('item_quantity[]')
        rates = request.form.getlist('item_rate[]')
        global_tax_rate = float(request.form.get('global_tax_rate') or 0)  # <-- NEW

        running_total = 0.0

        for i in range(len(descriptions)):
            desc = descriptions[i]
            if desc.strip():
                qty = float(quantities[i] or 0)
                rate = float(rates[i] or 0)

                # Calculate Line Amount (Base + Global Tax)
                base_amount = qty * rate
                tax_amount = base_amount * (global_tax_rate / 100.0)
                final_line_amount = base_amount + tax_amount

                line_item = InvoiceItem(
                    invoice_id=new_invoice.id,
                    description=desc,
                    quantity=qty,
                    rate=rate,
                    tax_rate=global_tax_rate,  # Save the global rate to the item
                    amount=final_line_amount
                )
                db.session.add(line_item)
                running_total += final_line_amount

        # 4. Final Conversion
        api_key = app.config.get('EXCHANGE_RATE_API_KEY')
        conversion_rate = get_conversion_rate(api_key, invoice_currency, user.home_currency)

        new_invoice.total_amount = running_total
        new_invoice.total_in_home_currency = running_total * conversion_rate

        db.session.commit()
        flash(f"Invoice {invoice_number} created!", "success")
        return redirect(url_for('invoices'))

    # GET Request
    customers = Customer.query.filter_by(user_id=session['user_id']).all()
    last_invoice = Invoice.query.filter_by(user_id=session['user_id']).order_by(Invoice.id.desc()).first()
    next_num = 1
    if last_invoice and last_invoice.invoice_number.startswith('INV-'):
        try:
            next_num = int(last_invoice.invoice_number.split('-')[1]) + 1
        except:
            pass
    suggested_invoice_number = f"INV-{next_num:03d}"

    return render_template('create_invoice.html', customers=customers,
                           suggested_invoice_number=suggested_invoice_number, currencies=SUPPORTED_CURRENCIES)

@app.route('/invoice/<int:invoice_id>/mark-paid', methods=['POST'])
@login_required
def mark_invoice_paid(invoice_id):
    """
    Updates an invoice status to 'Paid'.
    """
    invoice = Invoice.query.filter_by(id=invoice_id, user_id=session['user_id']).first_or_404()

    invoice.status = 'Paid'
    db.session.commit()

    flash(f"Invoice {invoice.invoice_number} marked as Paid!", "success")
    return redirect(url_for('invoices'))


@app.route('/invoice/<int:invoice_id>/download')
@login_required
def download_invoice(invoice_id):
    invoice = Invoice.query.filter_by(id=invoice_id, user_id=session['user_id']).first_or_404()
    user = User.query.get(session['user_id'])

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=40, bottomMargin=40, leftMargin=40, rightMargin=40)
    elements = []
    styles = getSampleStyleSheet()

    # --- 1. DYNAMIC THEME SELECTION ---
    template_choice = user.invoice_template or 'Classic'

    # Default Colors (Classic)
    primary_green = colors.HexColor('#019863')
    header_bg_color = primary_green
    header_text_color = colors.whitesmoke
    title_color = primary_green
    alt_row_color = colors.whitesmoke
    border_color = colors.lightgrey
    show_grid = 0.5

    if template_choice == 'Minimal':
        # Minimal: Forces all accents to Black/Lines
        header_bg_color = colors.white
        header_text_color = colors.black  # <-- FIX 1: Header Text Color is Black
        title_color = colors.black  # <-- FIX 2: Title Color is Black
        alt_row_color = colors.white
        border_color = colors.black
        show_grid = 0

    elif template_choice == 'Professional':
        # Professional: Dark Headers (Grey/Black)
        header_bg_color = colors.HexColor('#1f2937')  # Dark Grey
        header_text_color = colors.white
        title_color = colors.HexColor('#1f2937')  # Title is Dark Grey
        alt_row_color = colors.HexColor('#f3f4f6')
        border_color = colors.gray
        show_grid = 0.5
    # ----------------------------------

    # Custom Styles (Define using the DYNAMIC variable)
    title_style = ParagraphStyle('Title', parent=styles['Heading1'], fontSize=24, textColor=title_color, spaceAfter=10,
                                 alignment=2)
    header_text_right = ParagraphStyle('HeaderRight', parent=styles['Normal'], fontSize=10, leading=14, alignment=2)
    header_text = ParagraphStyle('Header', parent=styles['Normal'], fontSize=10, leading=14)
    # NOTE: table_header text color must be DYNAMIC based on header_text_color
    table_header = ParagraphStyle('TableHeader', parent=styles['Normal'], fontSize=9, textColor=header_text_color)

    # --- 2. HEADER SECTION (Using dynamic styles) ---
    logo_img = []
    if user.logo_filename:
        logo_path = os.path.join(app.config['UPLOAD_FOLDER'], user.logo_filename)
        if os.path.exists(logo_path):
            im = PDFImage(logo_path, width=100, height=50, kind='proportional')
            im.hAlign = 'LEFT'
            logo_img.append(im)

    biz_info = [
        Paragraph(f"<b>{user.business_name or user.name}</b>", styles['Heading4']),
        Paragraph(user.business_address.replace('\n', '<br/>') if user.business_address else "", header_text),
        Paragraph(f"GSTIN: {user.gstin or ''}", header_text),
        Paragraph(f"Email: {user.email}", header_text),
    ]

    inv_details = [
        Paragraph("INVOICE", title_style),
        Paragraph(f"<b>Invoice #:</b> {invoice.invoice_number}", header_text_right),
        Paragraph(f"<b>Date:</b> {invoice.issue_date.strftime('%d %b, %Y')}", header_text_right),
        Paragraph(f"<b>Due Date:</b> {invoice.due_date.strftime('%d %b, %Y') if invoice.due_date else 'N/A'}",
                  header_text_right),
    ]

    header_table = Table([[[logo_img, Spacer(1, 10)] + biz_info, inv_details]], colWidths=[300, 230])
    header_table.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP')]))
    elements.append(header_table)
    elements.append(Spacer(1, 20))
    elements.append(Table([[""]], colWidths=[530], style=[('LINEBELOW', (0, 0), (-1, -1), 1, colors.lightgrey)]))
    elements.append(Spacer(1, 20))

    # 3. Bill To (Same as before)
    customer_info = [
        Paragraph("<b>BILL TO:</b>", styles['Heading4']),
        Paragraph(f"<b>{invoice.customer.name}</b>", styles['Normal']),
        Paragraph(invoice.customer.address_line_1 or "", styles['Normal']),
    ]
    elements.append(Table([[customer_info]], colWidths=[530]))
    elements.append(Spacer(1, 30))

    # --- 4. ITEMS TABLE (APPLYING DYNAMIC THEME) ---
    data = [[
        Paragraph("<b>#</b>", table_header),
        Paragraph("<b>Item Description</b>", table_header),
        Paragraph("<b>Qty</b>", table_header),
        Paragraph("<b>Rate</b>", table_header),
        Paragraph("<b>GST %</b>", table_header),
        Paragraph("<b>Amount</b>", table_header)
    ]]

    sub_total = 0.0
    total_tax_amount = 0.0

    for i, item in enumerate(invoice.items, 1):
        tax_pct = item.tax_rate or 0.0
        final_line_amount = item.amount
        base_amount = final_line_amount / (1 + (tax_pct / 100.0))
        total_tax_amount += (final_line_amount - base_amount)
        sub_total += base_amount

        data.append([
            str(i),
            Paragraph(item.description, styles['Normal']),
            str(item.quantity),
            f"{invoice.currency} {item.rate:,.2f}",
            f"{tax_pct}%",
            f"{invoice.currency} {final_line_amount:,.2f}"
        ])

    # Define Table Styling Commands
    style_cmds = [
        ('BACKGROUND', (0, 0), (-1, 0), header_bg_color),
        ('TEXTCOLOR', (0, 0), (-1, 0), header_text_color),  # Uses dynamic color
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('ALIGN', (2, 1), (-1, -1), 'CENTER'),
        ('ALIGN', (3, 1), (-1, -1), 'RIGHT'),
        ('ALIGN', (4, 1), (-1, -1), 'CENTER'),
        ('ALIGN', (5, 1), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('TOPPADDING', (0, 0), (-1, 0), 10),

        # Grid and Row Backgrounds
        ('GRID', (0, 0), (-1, -1), show_grid, border_color),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, alt_row_color]),
    ]

    # Apply specific adjustments for Minimal Theme
    if template_choice == 'Minimal':
        # Ensure black text for header text on white background
        style_cmds.append(('TEXTCOLOR', (0, 0), (-1, 0), colors.black))
        # Add strong line under header
        style_cmds.append(('LINEBELOW', (0, 0), (-1, 0), 1, colors.black))
        # Remove grid lines entirely
        style_cmds.append(('GRID', (0, 0), (-1, -1), 0, colors.white))
        # Ensure rows are clean white
        style_cmds.append(('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.white]))

    t = Table(data, colWidths=[30, 200, 40, 80, 60, 120])
    t.setStyle(TableStyle(style_cmds))
    elements.append(t)

    # --- 5. TOTALS SECTION ---
    total_data = [
        ["Taxable Amount:", f"{invoice.currency} {sub_total:,.2f}"],
        ["Total Tax (GST):", f"{invoice.currency} {total_tax_amount:,.2f}"],
        ["GRAND TOTAL:", f"{invoice.currency} {invoice.total_amount:,.2f}"]
    ]

    total_table = Table(total_data, colWidths=[120, 120])

    # Apply custom totals style
    totals_final_style = [
        ('ALIGN', (0, 0), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('TOPPADDING', (0, -1), (-1, -1), 10),
        # Final Totals Line
        ('LINEABOVE', (0, -1), (-1, -1), 1, colors.black),
    ]

    # Conditional color for totals
    if template_choice == 'Classic':
        totals_final_style.append(('TEXTCOLOR', (1, -1), (1, -1), primary_green))
    elif template_choice == 'Professional':
        totals_final_style.append(('TEXTCOLOR', (1, -1), (1, -1), colors.HexColor('#1f2937')))
    else:  # Minimal theme remains black
        totals_final_style.append(('TEXTCOLOR', (1, -1), (1, -1), colors.black))

    total_table.setStyle(TableStyle(totals_final_style))

    layout_table = Table([["", total_table]], colWidths=[290, 240])
    layout_table.setStyle(TableStyle([('ALIGN', (1, 0), (1, 0), 'RIGHT')]))
    elements.append(layout_table)

    # --- 6. FOOTER & SIGNATURE ---
    elements.append(Spacer(1, 40))
    if user.signature_filename:
        sig_path = os.path.join(app.config['UPLOAD_FOLDER'], user.signature_filename)
        if os.path.exists(sig_path):
            im = PDFImage(sig_path, width=100, height=50, kind='proportional')
            im.hAlign = 'RIGHT'
            sig_table = Table([["", im], ["", "Authorized Signatory"]], colWidths=[350, 180])
            sig_table.setStyle(TableStyle([
                ('ALIGN', (1, 0), (1, 1), 'CENTER'),
                ('VALIGN', (1, 0), (1, 1), 'BOTTOM'),
                ('LINEABOVE', (1, 1), (1, 1), 0.5, colors.black),
            ]))
            elements.append(sig_table)

    doc.build(elements)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f"Invoice_{invoice.invoice_number}.pdf",
                     mimetype='application/pdf')

@app.route('/invoice/<int:invoice_id>')
@login_required
def view_invoice(invoice_id):
    """
    Read-Only view of a specific invoice.
    No editing allowed to prevent fraud/accounting errors.
    """
    invoice = Invoice.query.filter_by(id=invoice_id, user_id=session['user_id']).first_or_404()
    return render_template('view_invoice.html', invoice=invoice)


@app.route('/invoice/delete/<int:invoice_id>', methods=['POST'])
@login_required
def delete_invoice(invoice_id):
    """
    Deletes an invoice and all its items.
    """
    try:
        invoice = Invoice.query.filter_by(id=invoice_id, user_id=session['user_id']).first_or_404()

        # Save number for the message
        inv_num = invoice.invoice_number

        db.session.delete(invoice)
        db.session.commit()

        # Return success JSON so our JavaScript knows it worked
        flash(f"Invoice {inv_num} deleted successfully.", "success")
        return jsonify({'success': True})

    except Exception as e:
        db.session.rollback()
        print(f"Error deleting invoice: {e}")
        return jsonify({'success': False, 'message': str(e)}), 500


def generate_sales_xml(invoices, home_currency):
    """
    Generates Tally-compatible XML for SALES vouchers (Invoices).
    """
    envelope = ET.Element('ENVELOPE')
    header = ET.SubElement(envelope, 'HEADER')
    ET.SubElement(header, 'TALLYREQUEST').text = 'Import Data'
    ET.SubElement(header, 'TYPE').text = 'Data'
    ET.SubElement(header, 'ID').text = 'All Vouchers'

    body = ET.SubElement(envelope, 'BODY')
    import_data = ET.SubElement(body, 'IMPORTDATA')
    request_desc = ET.SubElement(import_data, 'REQUESTDESC')
    ET.SubElement(request_desc, 'REPORTNAME').text = 'All Vouchers'
    request_data = ET.SubElement(import_data, 'REQUESTDATA')

    for inv in invoices:
        tally_message = ET.SubElement(request_data, 'TALLYMESSAGE', {'xmlns:UDF': 'TallyUDF'})
        voucher = ET.SubElement(tally_message, 'VOUCHER', {'VCHTYPE': 'Sales', 'ACTION': 'Create'})

        date_str = inv.issue_date.strftime('%Y%m%d')
        ET.SubElement(voucher, 'DATE').text = date_str
        ET.SubElement(voucher, 'VOUCHERTYPENAME').text = 'Sales'
        ET.SubElement(voucher, 'VOUCHERNUMBER').text = inv.invoice_number
        ET.SubElement(voucher, 'PARTYLEDGERNAME').text = inv.customer.name
        ET.SubElement(voucher, 'NARRATION').text = f"Invoice #{inv.invoice_number} to {inv.customer.name}"

        total = inv.total_in_home_currency or inv.total_amount

        # 1. Debit (Dr) The Customer (They owe us money)
        dr_entry = ET.SubElement(voucher, 'ALLLEDGERENTRIES.LIST')
        ET.SubElement(dr_entry, 'LEDGERNAME').text = inv.customer.name
        ET.SubElement(dr_entry, 'ISDEEMEDPOSITIVE').text = 'Yes'  # Debit
        ET.SubElement(dr_entry, 'AMOUNT').text = f"-{total:.2f}"  # Negative for Debit in Tally Sales

        # 2. Credit (Cr) Sales Account (Income)
        cr_entry = ET.SubElement(voucher, 'ALLLEDGERENTRIES.LIST')
        ET.SubElement(cr_entry, 'LEDGERNAME').text = "Sales Account"
        ET.SubElement(cr_entry, 'ISDEEMEDPOSITIVE').text = 'No'  # Credit
        ET.SubElement(cr_entry, 'AMOUNT').text = f"{total:.2f}"  # Positive for Credit

    rough_string = ET.tostring(envelope, 'utf-8')
    reparsed = minidom.parseString(rough_string)
    return reparsed.toprettyxml(indent="  ", encoding="utf-8")


@app.route('/export/invoices-page')
@login_required
def export_invoices_page():
    return render_template('export_invoices.html')


@app.route('/export/invoices/excel', methods=['POST'])
@login_required
def export_invoices_excel():
    selected_fields = request.form.getlist('fields')
    date_format = request.form.get('date_format', '%Y-%m-%d')

    invoices = Invoice.query.filter_by(user_id=session['user_id']).order_by(Invoice.issue_date.desc()).all()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoices"

    # Dynamic Header
    header = []
    if 'date' in selected_fields: header.append("Date")
    if 'invoice_number' in selected_fields: header.append("Invoice #")
    if 'customer' in selected_fields: header.append("Customer")
    if 'amount' in selected_fields: header.append("Amount")
    if 'status' in selected_fields: header.append("Status")
    ws.append(header)

    for inv in invoices:
        row = []
        if 'date' in selected_fields: row.append(inv.issue_date.strftime(date_format))
        if 'invoice_number' in selected_fields: row.append(inv.invoice_number)
        if 'customer' in selected_fields: row.append(inv.customer.name)
        if 'amount' in selected_fields: row.append(inv.total_amount)
        if 'status' in selected_fields: row.append(inv.status)
        ws.append(row)

    mem_file = io.BytesIO()
    wb.save(mem_file)
    mem_file.seek(0)
    return send_file(mem_file, as_attachment=True, download_name="invoices_export.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/export/invoices/tally', methods=['POST'])
@login_required
def export_invoices_tally():
    user = User.query.get(session['user_id'])
    invoices = Invoice.query.filter_by(user_id=session['user_id']).all()

    try:
        xml_data = generate_sales_xml(invoices, user.home_currency)
        mem_file = io.BytesIO(xml_data)
        return send_file(mem_file, as_attachment=True, download_name="tally_sales.xml", mimetype='application/xml')
    except Exception as e:
        flash(f"Error generating Tally XML: {e}", "danger")
        return redirect(url_for('export_invoices_page'))


def calculate_monthly_stats(user_id):
    """
    Calculates Income, Expenses, Profit (Monthly)
    AND Total Bill Count (All Time).
    """
    now = datetime.now()
    current_month = now.month
    current_year = now.year

    # 1. Monthly Expenses
    expenses = db.session.query(func.sum(Bill.total_in_home_currency)).filter(
        Bill.user_id == user_id,
        Bill.status == 'complete',
        extract('month', Bill.transaction_date) == current_month,
        extract('year', Bill.transaction_date) == current_year
    ).scalar() or 0.0

    # 2. Monthly Income
    income = db.session.query(func.sum(Invoice.total_in_home_currency)).filter(
        Invoice.user_id == user_id,
        Invoice.status == 'Paid',
        extract('month', Invoice.issue_date) == current_month,
        extract('year', Invoice.issue_date) == current_year
    ).scalar() or 0.0

    # 3. Net Profit
    profit = income - expenses

    # 4. Total Bills Count (All Time) -- NEW!
    total_bills_count = Bill.query.filter_by(user_id=user_id).count()

    # Get Symbol
    user = User.query.get(user_id)
    symbol = SUPPORTED_CURRENCIES.get(user.home_currency, '$')

    return {
        'monthly_income': f'{symbol}{income:,.2f}',
        'monthly_expenses': f'{symbol}{expenses:,.2f}',
        'monthly_profit': f'{symbol}{profit:,.2f}',
        'is_positive': profit >= 0,
        'total_bills_count': total_bills_count  # <-- Sending this new number
    }


@app.route('/bill/new', methods=['GET', 'POST'])
@login_required
def create_bill():
    """
    Manually create a bill without uploading a file.
    Useful for cash expenses or lost receipts.
    """
    if request.method == 'POST':
        user = User.query.get(session['user_id'])

        vendor = request.form.get('vendor')
        amount = float(request.form.get('total_amount') or 0)
        currency = request.form.get('currency', user.home_currency)
        date_str = request.form.get('transaction_date')
        invoice_number = request.form.get('invoice_number')
        collection_id = int(request.form.get('collection_id')) if request.form.get('collection_id') else None
        tax_category = request.form.get('tax_category')
        notes = request.form.get('notes')  # We'll save this in 'raw_text'

        transaction_date = datetime.today()
        if date_str:
            try:
                transaction_date = datetime.strptime(date_str, '%Y-%m-%d')
            except ValueError:
                pass

        # Convert currency
        api_key = app.config.get('EXCHANGE_RATE_API_KEY')
        conversion_rate = get_conversion_rate(api_key, currency, user.home_currency)
        converted_total = amount * conversion_rate

        new_bill = Bill(
            user_id=session['user_id'],
            vendor=vendor,
            total_amount=amount,
            currency=currency,
            total_in_home_currency=converted_total,
            transaction_date=transaction_date,
            invoice_number=invoice_number,
            collection_id=collection_id,
            tax_category=tax_category,
            raw_text=notes or "Manual Entry",  # Note the manual entry
            status='complete',  # It's already done!
            image_filename=None  # No image
        )

        db.session.add(new_bill)
        db.session.commit()
        flash('Bill added successfully!', 'success')
        return redirect(url_for('dashboard'))

    # GET Request
    collections = Collection.query.filter_by(user_id=session['user_id']).order_by(Collection.name).all()
    return render_template('create_bill.html', collections=collections, tax_categories=ALL_TAX_CATEGORIES,
                           currencies=SUPPORTED_CURRENCIES)


@app.route('/income/new', methods=['GET', 'POST'])
@login_required
def create_income():
    """
    Manage Personal/Other Income.
    - POST: Creates a new 'Paid' invoice with 'INC-' prefix.
    - GET: Shows the form AND the history of past income entries.
    """
    if request.method == 'POST':
        user = User.query.get(session['user_id'])

        source = request.form.get('source')
        amount = float(request.form.get('amount') or 0)
        currency = request.form.get('currency', user.home_currency)
        date_str = request.form.get('date')

        date_obj = datetime.today()
        if date_str:
            try:
                date_obj = datetime.strptime(date_str, '%Y-%m-%d')
            except:
                pass

        # 1. Customer/Source
        customer = Customer.query.filter_by(user_id=session['user_id'], name=source).first()
        if not customer:
            customer = Customer(user_id=session['user_id'], name=source, email="self@income.com")
            db.session.add(customer)
            db.session.flush()

        # 2. Auto-Number (INC-xxx)
        last_inc = Invoice.query.filter(Invoice.user_id == session['user_id'],
                                        Invoice.invoice_number.like('INC-%')).order_by(Invoice.id.desc()).first()
        next_num = 1
        if last_inc:
            try:
                next_num = int(last_inc.invoice_number.split('-')[1]) + 1
            except:
                pass
        ref_number = f"INC-{next_num:03d}"

        # 3. Create Entry
        new_income = Invoice(
            user_id=session['user_id'],
            customer_id=customer.id,
            invoice_number=ref_number,
            issue_date=date_obj,
            due_date=date_obj,
            status='Paid',
            currency=currency,
            total_amount=0.0,
            total_in_home_currency=0.0
        )
        db.session.add(new_income)
        db.session.flush()

        line_item = InvoiceItem(
            invoice_id=new_income.id,
            description="Manual Income Entry",
            quantity=1,
            rate=amount,
            amount=amount
        )
        db.session.add(line_item)

        # 4. Convert
        api_key = app.config.get('EXCHANGE_RATE_API_KEY')
        conversion_rate = get_conversion_rate(api_key, currency, user.home_currency)
        new_income.total_amount = amount
        new_income.total_in_home_currency = amount * conversion_rate

        db.session.commit()
        flash('Income added successfully!', 'success')
        return redirect(url_for('create_income'))  # Reload same page to see new entry in list

    # --- GET: Fetch History ---
    # Get all invoices starting with 'INC-'
    income_history = Invoice.query.filter(
        Invoice.user_id == session['user_id'],
        Invoice.invoice_number.like('INC-%')
    ).order_by(Invoice.issue_date.desc()).all()

    return render_template('create_income.html', currencies=SUPPORTED_CURRENCIES, income_history=income_history)


@app.route('/income/edit/<int:invoice_id>', methods=['GET', 'POST'])
@login_required
def edit_income(invoice_id):
    """
    Allows editing of 'Manual Income' entries.
    Stays on the edit page after save.
    """
    invoice = Invoice.query.filter_by(id=invoice_id, user_id=session['user_id']).first_or_404()

    if not invoice.invoice_number.startswith('INC-'):
        flash("Formal invoices cannot be edited. Please void/delete them instead.", "warning")
        return redirect(url_for('view_invoice', invoice_id=invoice.id))

    if request.method == 'POST':
        source_name = request.form.get('source')
        amount = float(request.form.get('amount') or 0)
        currency = request.form.get('currency')
        date_str = request.form.get('date')

        # Update Date
        if date_str:
            try:
                new_date = datetime.strptime(date_str, '%Y-%m-%d')
                invoice.issue_date = new_date
                invoice.due_date = new_date
            except:
                pass

        # Update Source Name
        if invoice.customer.name != source_name:
            invoice.customer.name = source_name

        # Update Amounts
        invoice.currency = currency
        invoice.total_amount = amount

        # Re-calculate converted amount
        user = User.query.get(session['user_id'])
        api_key = app.config.get('EXCHANGE_RATE_API_KEY')
        conversion_rate = get_conversion_rate(api_key, currency, user.home_currency)
        invoice.total_in_home_currency = amount * conversion_rate

        # Update the line item
        if invoice.items:
            item = invoice.items[0]
            item.rate = amount
            item.amount = amount

        db.session.commit()
        flash('Income entry updated successfully!', 'success')

        # --- FIX: Redirect to the SAME page (edit_income) ---
        return redirect(url_for('create_income', invoice_id=invoice.id))
        # ----------------------------------------------------

    # GET Request
    return render_template('edit_income.html', invoice=invoice, currencies=SUPPORTED_CURRENCIES)

# --- Main App Runner ---
if __name__ == '__main__':
    # --- DEVELOPMENT RUN INSTRUCTIONS ---
    # This app requires THREE terminals to run correctly:
    #
    # 1. (Redis Server) Run your redis-server.exe
    #
    # 2. (Celery Worker) In a new terminal, run:
    #    python run_celery.py
    #    (You must have celery_app.py and run_celery.py in the same folder)
    #
    # 3. (Flask Server) In this terminal, run:
    #    python app.py
    #
    print("Starting Flask server on http://127.0.0.1:5000...")
    app.run(debug=True, port=5000, host='0.0.0.0')