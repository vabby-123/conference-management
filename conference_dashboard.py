
"""
Complete Conference Management System - FIXED VERSION
Streamlit Dashboard with Google Sheets Integration

FIXES:
- Robust header detection for Google Sheets
- Handles 600+ records properly
- Auto-detects different column name formats
- Fixed DateParseError issues
- Added debug panel for troubleshooting

Installation Required:
pip install streamlit gspread pandas qrcode pillow plotly google-auth google-auth-oauthlib google-auth-httplib2
"""

import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import qrcode
from io import BytesIO
import base64
from datetime import datetime, timedelta
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import plotly.express as px
import plotly.graph_objects as go
import time
import json
from urllib.parse import quote

# Page Configuration
st.set_page_config(
    page_title="Conference Management System",
    page_icon="🎯",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        padding: 20px;
    }
    .metric-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 20px;
        border-radius:  10px;
        color: white;
        text-align: center;
    }
    .success-box {
        background-color: #d4edda;
        border:  1px solid #c3e6cb;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
    }
    .error-box {
        background-color: #f8d7da;
        border: 1px solid #f5c6cb;
        border-radius:  5px;
        padding:  10px;
        margin:  10px 0;
    }
    .warning-box {
        background-color: #fff3cd;
        border: 1px solid #ffeaa7;
        border-radius: 5px;
        padding: 10px;
        margin: 10px 0;
    }
</style>
""", unsafe_allow_html=True)

# Column Mapper for Flexible Column Detection
class ColumnMapper:
    """Maps various column name formats to standard names"""
    
    MAPPINGS = {
        'name':  ['Name', 'Full Name', 'Participant Name', 'name', 'NAME', 'full_name'],
        'email':  ['Email Address', 'Email', 'email', 'EMAIL', 'E-mail', 'email_address'],
        'phone': ['Phone Number', 'Phone', 'phone', 'PHONE', 'Mobile', 'Contact', 'phone_number'],
        'wheelchair': ['Wheel Chair', 'Wheelchair', 'wheelchair', 'WHEELCHAIR', 'wheel_chair'],
        'volunteer':  ['Volunteer', 'volunteer', 'VOLUNTEER', 'Volunteering'],
        'uid': ['Assigned UID', 'UID', 'uid', 'ID', 'Unique ID', 'assigned_uid'],
        'confirmation1': ['Confirmation 1', 'Confirmed', 'Confirmation', 'confirmation', 'confirmation_1'],
        'cancelled': ['Cancelled', 'Canceled', 'cancelled', 'CANCELLED', 'canceled'],
        'checkin_time': ['Check-in Time', 'Checkin Time', 'check_in_time', 'checkin_time'],
        'checkin_status': ['Check-in Status', 'Checkin Status', 'check_in_status', 'checkin_status']
    }
    
    @classmethod
    def find_column(cls, df, standard_name):
        """Find actual column name in DataFrame for a standard name"""
        if standard_name not in cls.MAPPINGS: 
            return standard_name
        
        for possible_name in cls.MAPPINGS[standard_name]:
            if possible_name in df.columns:
                return possible_name
        
        return None
    
    @classmethod
    def get_safe_column(cls, df, standard_name, default=''):
        """Safely get column data with default value"""
        col = cls.find_column(df, standard_name)
        if col and col in df. columns:
            return df[col]
        return pd.Series([default] * len(df), index=df.index)
    
    @classmethod
    def has_column(cls, df, standard_name):
        """Check if DataFrame has a column matching standard name"""
        return cls.find_column(df, standard_name) is not None

# Google Sheets Connection Class - FIXED VERSION
class GoogleSheetsManager: 
    def __init__(self, credentials_dict, sheet_name):
        """Initialize Google Sheets connection using modern google-auth"""
        scope = [
            'https://www.googleapis.com/auth/spreadsheets',
            'https://www.googleapis.com/auth/drive'
        ]
        
        try:
            # Use modern Credentials class
            creds = Credentials.from_service_account_info(credentials_dict, scopes=scope)
            self.client = gspread.authorize(creds)
            
            # Try to open the sheet
            self.spreadsheet = self.client.open(sheet_name)
            
            # Try to get or create 'Participants' worksheet
            try:
                self.sheet = self.spreadsheet.worksheet('Participants')
            except gspread.exceptions.WorksheetNotFound:
                # Create the worksheet if it doesn't exist
                self.sheet = self.spreadsheet. add_worksheet(
                    title='Participants',
                    rows=1000,
                    cols=26
                )
                # Add headers
                headers = self._get_standard_columns()
                self.sheet.append_row(headers)
            
            st.sidebar.success(f"✅ Connected to '{sheet_name}' → 'Participants' tab")
            
        except gspread.exceptions.SpreadsheetNotFound:
            raise Exception(f"❌ Sheet '{sheet_name}' not found.  Please check the name and make sure you've shared it with:  {credentials_dict. get('client_email', 'your service account')}")
        except Exception as e: 
            raise Exception(f"❌ Connection error: {str(e)}")
    
    def _get_standard_columns(self):
        """Return standard column names"""
        return [
            'Name', 'Email Address', 'Phone Number', 'Wheel Chair', 'Volunteer',
            'Assigned UID', 'WA Valid', 'Confirmation Subject', 'Confirmation Text', 'Final Message',
            'Confirmation API Link', 'Cancellation Subject', 'Cancellation Text', 'Final Cancellation Message',
            'Cancellation API Link', 'Confirmation 1', 'Confirmation 1 Total', 'Confirmation 2',
            'Confirmation 2 Total', 'Confirmation 3', 'Confirmation 3 Total',
            'Cancelled', 'Cancelled Total', 'QR Code', 'Check-in Time', 'Check-in Status'
        ]
    
    def get_all_data(self):
        """Get all data from sheet as DataFrame with robust header row detection"""
        try:
            all_values = self.sheet.get_all_values()

            if not all_values or len(all_values) < 2:
                st.sidebar.warning("⚠️ Sheet is empty or too short")
                return pd.DataFrame()

            header_row_idx = None
            # Find header row containing both 'Name' and 'Email Address'
            for idx, row in enumerate(all_values):
                row_clean = [str(cell).strip().lower() for cell in row]
                if 'name' in row_clean and 'email address' in row_clean:
                    header_row_idx = idx
                    break

            if header_row_idx is None:
                st.sidebar.error("❌ Could not find header row with both 'Name' and 'Email Address' – please check your sheet format")
                return pd.DataFrame()

            headers = all_values[header_row_idx]
            data_rows = all_values[header_row_idx + 1:]

            # Remove empty rows at the end (if any)
            data_rows = [row for row in data_rows if any(str(cell).strip() for cell in row)]

            if not data_rows:
                st.sidebar.warning(f"⚠️ No data found below detected header row {header_row_idx+1}")
                return pd.DataFrame(columns=headers)

            # Pad/truncate data rows so all rows have same length as headers
            data_fixed = [row + [''] * (len(headers) - len(row)) if len(row) < len(headers) else row[:len(headers)] for row in data_rows]

            df = pd.DataFrame(data_fixed, columns=headers)
            df = df.replace('', None)
            df = df.dropna(how='all')  # drop completely empty rows

            st.sidebar.success(f"✅ Header found at row {header_row_idx+1}, loaded {len(df)} records, columns: {len(df.columns)}")
            return df

        except Exception as e:
            st.error(f"❌ Error reading data: {str(e)}")
            import traceback
            st.error(traceback.format_exc())
            return pd.DataFrame()
        




        
    
    def add_participant(self, participant_data):
        """Add new participant to sheet"""
        try:
            self.sheet.append_row(participant_data)
            return True
        except Exception as e: 
            st.error(f"Error adding participant: {str(e)}")
            return False
    
    def update_cell(self, row, col, value):
        """Update specific cell"""
        try:
            self. sheet.update_cell(row, col, value)
            return True
        except Exception as e:
            st.error(f"Error updating cell: {str(e)}")
            return False
    
    def check_duplicate(self, email, phone):
        """Check if email or phone already exists"""
        df = self.get_all_data()
        if df.empty:
            return False, False
        
        email_col = ColumnMapper.find_column(df, 'email')
        phone_col = ColumnMapper.find_column(df, 'phone')
        
        email_exists = email in df[email_col].values if email_col else False
        phone_exists = phone in df[phone_col].values if phone_col else False
        
        return email_exists, phone_exists

# QR Code Generator
class QRCodeGenerator:
    @staticmethod
    def generate_qr(data, size=200):
        """Generate QR code and return as base64 string"""
        qr = qrcode.QRCode(version=1, box_size=10, border=5)
        qr.add_data(data)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        
        buffered = BytesIO()
        img.save(buffered, format="PNG")
        img_str = base64.b64encode(buffered.getvalue()).decode()
        return img_str

# Email Manager
class EmailManager:
    def __init__(self, smtp_server, smtp_port, sender_email, sender_password):
        """Initialize email configuration"""
        self.smtp_server = smtp_server
        self. smtp_port = smtp_port
        self.sender_email = sender_email
        self.sender_password = sender_password
    
    def send_email(self, recipient, subject, body):
        """Send single email"""
        try:
            msg = MIMEMultipart()
            msg['From'] = self.sender_email
            msg['To'] = recipient
            msg['Subject'] = subject
            msg.attach(MIMEText(body, 'plain'))
            
            server = smtplib.SMTP(self.smtp_server, self.smtp_port)
            server.starttls()
            server.login(self. sender_email, self.sender_password)
            server.send_message(msg)
            server. quit()
            return True
        except Exception as e: 
            st.error(f"Error sending email to {recipient}: {str(e)}")
            return False
    
    def send_bulk_emails(self, recipients_df, subject_col, message_col):
        """Send bulk emails with progress tracking"""
        sent_count = 0
        failed_count = 0
        
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        email_col = ColumnMapper.find_column(recipients_df, 'email')
        name_col = ColumnMapper.find_column(recipients_df, 'name')
        
        for idx, row in recipients_df.iterrows():
            email = row[email_col] if email_col else ''
            name = row[name_col] if name_col else 'Participant'
            subject = row[subject_col]
            message = row[message_col]
            
            if self.send_email(email, subject, message):
                sent_count += 1
            else:
                failed_count += 1
            
            progress = (idx + 1) / len(recipients_df)
            progress_bar.progress(progress)
            status_text. text(f"Sent: {sent_count} | Failed: {failed_count} | Processing: {name}")
            time.sleep(0.1)  # Rate limiting
        
        return sent_count, failed_count

# WhatsApp Manager
class WhatsAppManager: 
    @staticmethod
    def generate_wa_link(phone, message):
        """Generate WhatsApp click-to-send link"""
        # Remove any non-numeric characters from phone
        clean_phone = ''.join(filter(str.isdigit, str(phone)))
        encoded_message = quote(message)
        return f"https://wa.me/{clean_phone}?text={encoded_message}"
    
    @staticmethod
    def validate_phone(phone):
        """Validate phone number format"""
        if pd.isna(phone):
            return False
        clean_phone = ''.join(filter(str.isdigit, str(phone)))
        return len(clean_phone) >= 10

# Analytics Generator - FIXED VERSION
class AnalyticsEngine:
    @staticmethod
    def generate_overview_metrics(df):
        """Generate overview metrics with flexible column detection - FIXED"""
        total_registered = len(df)
        
        if total_registered == 0:
            return {
                'total':  0, 'wheelchair': 0, 'volunteers': 0,
                'confirmed': 0, 'cancelled':  0, 'pending': 0
            }
        
        # Helper function to safely check column values
        def count_yes(standard_name):
            col = ColumnMapper.find_column(df, standard_name)
            if col and col in df.columns:
                return len(df[df[col]. astype(str).str.upper() == 'YES'])
            return 0
        
        def count_not_empty(standard_name):
            col = ColumnMapper.find_column(df, standard_name)
            if col and col in df. columns:
                return len(df[df[col].notna() & (df[col]. astype(str) != '')])
            return 0
        
        wheelchair_needed = count_yes('wheelchair')
        volunteers = count_yes('volunteer')
        confirmed = count_not_empty('confirmation1')
        cancelled = count_not_empty('cancelled')
        
        return {
            'total':  total_registered,
            'wheelchair': wheelchair_needed,
            'volunteers': volunteers,
            'confirmed': confirmed,
            'cancelled':  cancelled,
            'pending': total_registered - confirmed - cancelled
        }
    
    @staticmethod
    def generate_status_chart(df):
        """Generate status distribution chart with robust status detection - FIXED"""
        if len(df) == 0:
            return None
        
        # Initialize all as Pending
        df = df.copy()
        df['Status'] = 'Pending'
        
        # Check for confirmation
        conf_col = ColumnMapper.find_column(df, 'confirmation1')
        if conf_col and conf_col in df.columns:
            df.loc[df[conf_col].notna() & (df[conf_col]. astype(str) != ''), 'Status'] = 'Confirmed'
        
        # Check for cancellation
        cancel_col = ColumnMapper.find_column(df, 'cancelled')
        if cancel_col and cancel_col in df.columns:
            df.loc[df[cancel_col].notna() & (df[cancel_col].astype(str) != ''), 'Status'] = 'Cancelled'
        
        status_counts = df['Status'].value_counts()
        
        fig = px.pie(
            values=status_counts.values,
            names=status_counts.index,
            title='Participant Status Distribution',
            color_discrete_sequence=['#00cc96', '#ef553b', '#ffa15a']
        )
        return fig
    
    @staticmethod
    def generate_timeline_chart(df):
        """Generate confirmation timeline with robust date parsing - FIXED"""
        conf_col = ColumnMapper.find_column(df, 'confirmation1')
        
        if not conf_col or conf_col not in df.columns:
            return None
        
        # Filter rows with Confirmation data
        conf_df = df[df[conf_col].notna() & (df[conf_col].astype(str) != '')].copy()
        
        if len(conf_df) == 0:
            return None
        
        try:
            # Try to parse dates, coerce errors to NaT
            conf_df['Date'] = pd.to_datetime(conf_df[conf_col], errors='coerce').dt.date
            
            # Remove rows where date parsing failed
            conf_df = conf_df[conf_df['Date'].notna()]
            
            if len(conf_df) == 0:
                st.warning("⚠️ Confirmation 1 column has data but no valid dates found")
                return None
            
            daily_counts = conf_df.groupby('Date').size().reset_index(name='Count')
            
            fig = px.line(
                daily_counts,
                x='Date',
                y='Count',
                title='Daily Confirmation Trend',
                markers=True
            )
            return fig
        except Exception as e:
            st. warning(f"Could not generate timeline chart: {str(e)}")
            return None
    
    @staticmethod
    def detect_errors(df):
        """Detect errors and anomalies - FIXED"""
        errors = []
        
        email_col = ColumnMapper.find_column(df, 'email')
        phone_col = ColumnMapper.find_column(df, 'phone')
        name_col = ColumnMapper.find_column(df, 'name')
        uid_col = ColumnMapper.find_column(df, 'uid')
        conf_col = ColumnMapper.find_column(df, 'confirmation1')
        cancel_col = ColumnMapper.find_column(df, 'cancelled')
        
        # Check for duplicate emails
        if email_col and email_col in df.columns:
            duplicate_emails = df[df. duplicated(email_col, keep=False) & df[email_col].notna()]
            if len(duplicate_emails) > 0:
                error_details = duplicate_emails[[name_col, email_col]].to_dict('records') if name_col else []
                errors.append({
                    'type': 'Duplicate Email',
                    'count': len(duplicate_emails),
                    'details': error_details
                })
        
        # Check for duplicate phones
        if phone_col and phone_col in df.columns:
            duplicate_phones = df[df.duplicated(phone_col, keep=False) & df[phone_col].notna()]
            if len(duplicate_phones) > 0:
                error_details = duplicate_phones[[name_col, phone_col]].to_dict('records') if name_col else []
                errors.append({
                    'type': 'Duplicate Phone',
                    'count': len(duplicate_phones),
                    'details': error_details
                })
        
        # Check for both confirmed and cancelled
        if conf_col and cancel_col: 
            double_status = df[(df[conf_col]. notna()) & (df[cancel_col].notna())]
            if len(double_status) > 0:
                cols_to_show = [name_col, uid_col] if name_col and uid_col else []
                error_details = double_status[cols_to_show].to_dict('records') if cols_to_show else []
                errors.append({
                    'type': 'Both Confirmed & Cancelled',
                    'count': len(double_status),
                    'details':  error_details
                })
        
        # Check for invalid phone numbers
        if phone_col and phone_col in df.columns:
            invalid_phones = df[~df[phone_col].apply(WhatsAppManager.validate_phone) & df[phone_col].notna()]
            if len(invalid_phones) > 0:
                cols_to_show = [name_col, phone_col] if name_col else [phone_col]
                error_details = invalid_phones[cols_to_show].to_dict('records')
                errors.append({
                    'type': 'Invalid Phone Number',
                    'count': len(invalid_phones),
                    'details': error_details
                })
        
        return errors

# Main Application
def main():
    st.markdown('<h1 class="main-header">🎯 Conference Management Dashboard</h1>', unsafe_allow_html=True)
    
    # Sidebar Configuration
    st.sidebar.title("⚙️ Configuration")
    
    # Google Sheets Setup
    with st.sidebar.expander("📊 Google Sheets Setup", expanded=True):
        st.info("**Step 1:** Upload your Google Service Account JSON credentials")
        credentials_file = st.file_uploader("Upload Credentials JSON", type=['json'])
        
        if credentials_file:
            try:
                credentials_dict = json.loads(credentials_file.getvalue())
                st.success(f"✅ Loaded credentials for:  {credentials_dict. get('client_email', 'Unknown')}")
                
                # Show sharing instructions
                st.warning(f"⚠️ **IMPORTANT:** Make sure you've shared your Google Sheet with:\n\n`{credentials_dict.get('client_email')}`")
            except Exception as e:
                st.error(f"❌ Invalid JSON file: {str(e)}")
                credentials_dict = None
        else:
            credentials_dict = None
        
        st.info("**Step 2:** Enter your Google Sheet name (exact match)")
        sheet_name = st.text_input("Sheet Name", "Conference Management 2025")
        
        # Test connection button
        if credentials_dict and sheet_name:
            col1, col2 = st. columns(2)
            
            with col1:
                if st.button("🔗 Test Connection"):
                    with st.spinner("Testing connection..."):
                        try:
                            test_manager = GoogleSheetsManager(credentials_dict, sheet_name)
                            df_test = test_manager.get_all_data()
                            st.success(f"✅ Connected!  Found {len(df_test)} participants")
                        except Exception as e:
                            st.error(str(e))
            
            with col2:
                if st. button("🔧 Fix Sheet Headers"):
                    with st.spinner("Fixing headers..."):
                        try:
                            # Connect to sheet
                            creds = Credentials.from_service_account_info(credentials_dict, scopes=[
                                'https://www.googleapis.com/auth/spreadsheets',
                                'https://www.googleapis.com/auth/drive'
                            ])
                            client = gspread.authorize(creds)
                            spreadsheet = client.open(sheet_name)
                            sheet = spreadsheet.worksheet('Participants')
                            
                            # Get all existing data
                            all_values = sheet.get_all_values()
                            
                            # New corrected headers (no duplicates)
                            new_headers = [
                                'Name', 'Email Address', 'Phone Number', 'Wheel Chair', 'Volunteer',
                                'Assigned UID', 'WA Valid', 'Confirmation Subject', 'Confirmation Text', 'Final Message',
                                'Confirmation API Link', 'Cancellation Subject', 'Cancellation Text', 'Final Cancellation Message',
                                'Cancellation API Link', 'Confirmation 1', 'Confirmation 1 Total', 'Confirmation 2',
                                'Confirmation 2 Total', 'Confirmation 3', 'Confirmation 3 Total',
                                'Cancelled', 'Cancelled Total', 'QR Code', 'Check-in Time', 'Check-in Status'
                            ]
                            
                            # Clear and rewrite
                            sheet.clear()
                            
                            # Write new headers
                            sheet.append_row(new_headers)
                            
                            # Write back existing data (if any)
                            if len(all_values) > 1:
                                for row in all_values[1:]:  # Skip old header
                                    # Pad or trim row to match new header count
                                    while len(row) < len(new_headers):
                                        row.append('')
                                    sheet.append_row(row[: len(new_headers)])
                            
                            st.success("✅ Headers fixed! Please refresh the page.")
                            
                        except Exception as e:
                            st. error(f"Error fixing headers: {str(e)}")
    
    # Email Configuration
    with st.sidebar.expander("📧 Email Configuration", expanded=False):
        smtp_server = st.text_input("SMTP Server", "smtp. gmail.com")
        smtp_port = st.number_input("SMTP Port", value=587)
        sender_email = st. text_input("Sender Email")
        sender_password = st. text_input("Email Password", type="password")
    
    # Conference Settings
    with st.sidebar.expander("🎪 Conference Settings", expanded=False):
        conference_date = st.date_input("Conference Date")
        checkin_password = st.text_input("Check-in Password", "CONFERENCE2025")
    
    # Initialize managers if configured
    sheets_manager = None
    email_manager = None
    
    if credentials_dict and sheet_name:
        try:
            sheets_manager = GoogleSheetsManager(credentials_dict, sheet_name)
        except Exception as e:
            st.sidebar.error(str(e))
    
    if sender_email and sender_password: 
        email_manager = EmailManager(smtp_server, smtp_port, sender_email, sender_password)
        st.sidebar.success("✅ Email configured")
    
    # Main Tabs
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "📊 Dashboard",
        "👥 Registration",
        "📧 Email Campaign",
        "💬 WhatsApp Manager",
        "🔍 Monitoring",
        "📱 QR Check-in"
    ])
    
    # TAB 1: Dashboard - FIXED
    with tab1:
        if sheets_manager:
            df = sheets_manager.get_all_data()
            
            # Debug Panel - NEW
            with st.expander("🔧 Debug:  Data Loading Info"):
                st.write(f"**Total rows loaded:** {len(df)}")
                st.write(f"**Total columns:** {len(df.columns)}")
                st.write(f"**Column names:** {list(df.columns)}")
                
                if len(df) > 0:
                    st.write("**First 3 rows:**")
                    st.dataframe(df.head(3))
                    
                    st.write("**Data types:**")
                    st. write(df.dtypes)
                    
                    st.write("**Non-empty counts per column:**")
                    non_empty = {}
                    for col in df. columns:
                        non_empty[col] = len(df[df[col].notna() & (df[col].astype(str) != '')])
                    st.write(non_empty)
                    
                    st.write("**Column Mapping Results:**")
                    mappings = {}
                    for standard in ['name', 'email', 'phone', 'wheelchair', 'volunteer', 'uid', 'confirmation1', 'cancelled']:
                        found = ColumnMapper.find_column(df, standard)
                        mappings[standard] = found if found else "NOT FOUND"
                    st.json(mappings)
            
            # Metrics
            metrics = AnalyticsEngine.generate_overview_metrics(df)
            
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Total Registered", metrics['total'])
            with col2:
                percentage = f"{metrics['confirmed']/max(metrics['total'],1)*100:.1f}%" if metrics['total'] > 0 else "0%"
                st.metric("Confirmed", metrics['confirmed'], delta=percentage)
            with col3:
                st.metric("Pending", metrics['pending'])
            with col4:
                st.metric("Cancelled", metrics['cancelled'])
            
            col5, col6 = st.columns(2)
            with col5:
                st.metric("Wheelchair Required", metrics['wheelchair'])
            with col6:
                st.metric("Volunteers", metrics['volunteers'])
            
            # Charts
            st.subheader("📈 Analytics")
            col1, col2 = st. columns(2)
            
            with col1:
                status_chart = AnalyticsEngine.generate_status_chart(df)
                if status_chart:
                    st.plotly_chart(status_chart, use_container_width=True)
                else:
                    st.info("No status data available")
            
            with col2:
                timeline_chart = AnalyticsEngine.generate_timeline_chart(df)
                if timeline_chart: 
                    st.plotly_chart(timeline_chart, use_container_width=True)
                else:
                    st.info("No confirmation timeline data yet")
            
            # Recent Registrations
            st.subheader("🆕 Recent Registrations")
            if len(df) > 0:
                name_col = ColumnMapper.find_column(df, 'name')
                email_col = ColumnMapper.find_column(df, 'email')
                phone_col = ColumnMapper.find_column(df, 'phone')
                uid_col = ColumnMapper.find_column(df, 'uid')
                
                cols_to_show = [c for c in [name_col, email_col, phone_col, uid_col] if c]
                recent_df = df[cols_to_show].tail(10) if cols_to_show else df. tail(10)
                st.dataframe(recent_df, use_container_width=True)
            else:
                st.info("No registrations yet")
        else:
            st.warning("⚠️ Please configure Google Sheets connection in sidebar")
    
    # TAB 2: Registration
    with tab2:
        st.subheader("📝 Participant Registration")
        
        col1, col2 = st. columns(2)
        
        with col1:
            name = st.text_input("Full Name *")
            email = st.text_input("Email Address *")
            phone = st. text_input("Phone Number *")
        
        with col2:
            wheelchair = st.selectbox("Wheelchair Required? ", ["", "Yes", "No"])
            volunteer = st.selectbox("Interested in Volunteering?", ["", "Yes", "No"])
        
        if st.button("🎯 Register Participant", type="primary"):
            if not name or not email or not phone: 
                st.error("Please fill in all required fields!")
            elif not sheets_manager:
                st.error("Please configure Google Sheets connection first!")
            else:
                # Check duplicates
                email_exists, phone_exists = sheets_manager. check_duplicate(email, phone)
                
                if email_exists:
                    st.error("❌ This email is already registered!")
                elif phone_exists:
                    st.error("❌ This phone number is already registered!")
                else: 
                    # Generate UID
                    df = sheets_manager.get_all_data()
                    uid = f"UID-{len(df) + 1: 03d}"
                    
                    # Add participant (match header structure)
                    participant_data = [
                        name, email, phone, wheelchair, volunteer, uid,
                        '', '', '', '', '', '', '', '', '',  # Empty fields for confirmation/cancellation
                        '', '', '', '', '', '',  # Empty fields for confirmation totals
                        '', '', '', '', ''  # Empty fields for cancelled, QR, check-in
                    ]
                    
                    if sheets_manager.add_participant(participant_data):
                        # Send confirmation email
                        if email_manager:
                            confirmation_msg = f"""Dear {name},

Thank you for registering for our conference! 

Your registration has been confirmed. 
Your Unique ID: {uid}

You will receive your personalized QR code and further details closer to the event date.

Best regards,
Conference Team"""
                            
                            if email_manager. send_email(email, "Conference Registration Confirmed", confirmation_msg):
                                st.success(f"✅ Registration successful! Confirmation email sent to {email}")
                            else:
                                st.warning("⚠️ Registered but email failed to send")
                        else:
                            st.success(f"✅ Registration successful!  UID: {uid}")
                        
                        st.balloons()
                    else:
                        st.error("Failed to add participant to sheet")
    
    # TAB 3: Email Campaign
    with tab3:
        st.subheader("📧 Bulk Email Campaign")
        
        if not sheets_manager or not email_manager:
            st.warning("⚠️ Please configure both Google Sheets and Email in sidebar")
        else:
            df = sheets_manager.get_all_data()
            
            if len(df) == 0:
                st.warning("No participants to email")
            else:
                campaign_type = st.radio(
                    "Campaign Type",
                    ["Confirmation Request", "Cancellation Notice", "Custom Message"]
                )
                
                col1, col2 = st. columns(2)
                
                with col1:
                    email_subject = st.text_input("Email Subject", 
                        value="Conference Confirmation Required" if campaign_type == "Confirmation Request" 
                        else "Conference Registration Cancelled")
                
                with col2:
                    filter_option = st.selectbox(
                        "Send to",
                        ["All Participants", "Pending Only", "Confirmed Only", "Cancelled Only"]
                    )
                
                # Message template
                default_message = f"""Hi [NAME],

We're excited to have you at our conference on {conference_date}!

Please confirm your attendance by replying to this email.

Looking forward to seeing you! 

Best regards,
Conference Team"""
                
                message_template = st.text_area("Message Template (use [NAME] for personalization)", 
                                              value=default_message, height=200)
                
                # Preview
                name_col = ColumnMapper.find_column(df, 'name')
                if len(df) > 0 and name_col:
                    st.info(f"Preview for {df.iloc[0][name_col]}:  {message_template. replace('[NAME]', str(df.iloc[0][name_col]))}")
                
                # Filter recipients
                filtered_df = df. copy()
                conf_col = ColumnMapper.find_column(df, 'confirmation1')
                cancel_col = ColumnMapper.find_column(df, 'cancelled')
                
                if filter_option == "Pending Only" and conf_col and cancel_col:
                    filtered_df = df[(df[conf_col]. isna() | (df[conf_col] == '')) & (df[cancel_col].isna() | (df[cancel_col] == ''))]
                elif filter_option == "Confirmed Only" and conf_col: 
                    filtered_df = df[df[conf_col].notna() & (df[conf_col] != '')]
                elif filter_option == "Cancelled Only" and cancel_col:
                    filtered_df = df[df[cancel_col].notna() & (df[cancel_col] != '')]
                
                st.info(f"📊 Will send to {len(filtered_df)} participants")
                
                if st. button("🚀 Send Bulk Emails", type="primary"):
                    if len(filtered_df) == 0:
                        st. warning("No recipients match the filter")
                    else:
                        # Prepare messages
                        if name_col:
                            filtered_df['Message'] = filtered_df[name_col].apply(
                                lambda name: message_template.replace('[NAME]', str(name))
                            )
                        else:
                            filtered_df['Message'] = message_template
                        filtered_df['Subject'] = email_subject
                        
                        # Send emails
                        with st.spinner("Sending emails... "):
                            sent, failed = email_manager.send_bulk_emails(
                                filtered_df,
                                'Subject',
                                'Message'
                            )
                        
                        st.success(f"✅ Sent:  {sent} | ❌ Failed: {failed}")
    
    # TAB 4: WhatsApp Manager
    with tab4:
        st.subheader("💬 WhatsApp Link Generator")
        
        if not sheets_manager: 
            st.warning("⚠️ Please configure Google Sheets connection in sidebar")
        else:
            df = sheets_manager.get_all_data()
            
            if len(df) == 0:
                st.warning("No participants found")
            else:
                message_type = st.radio("Message Type", ["Confirmation", "Cancellation", "Custom"])
                
                wa_message = st.text_area("WhatsApp Message Template (use [NAME] for personalization)",
                                         value=f"""Hi [NAME], we're excited to have you at our conference!  Please confirm your attendance by replying YES.""",
                                         height=150)
                
                if st.button("🔗 Generate WhatsApp Links"):
                    name_col = ColumnMapper.find_column(df, 'name')
                    phone_col = ColumnMapper.find_column(df, 'phone')
                    
                    if not phone_col:
                        st. error("❌ Phone number column not found in data")
                    else: 
                        # Create WhatsApp links for all participants
                        wa_links = []
                        for _, row in df.iterrows():
                            participant_name = row[name_col] if name_col else 'Participant'
                            personalized_msg = wa_message.replace('[NAME]', str(participant_name))
                            link = WhatsAppManager.generate_wa_link(row[phone_col], personalized_msg)
                            wa_links.append({
                                'Name': participant_name,
                                'Phone': row[phone_col],
                                'WhatsApp Link': link
                            })
                        
                        wa_df = pd.DataFrame(wa_links)
                        
                        st.success(f"✅ Generated {len(wa_links)} WhatsApp links!")
                        
                        # Display as clickable table
                        st.markdown("### Click links below to send messages:")
                        for idx, row in wa_df.iterrows():
                            col1, col2, col3 = st.columns([2, 2, 3])
                            with col1:
                                st.write(row['Name'])
                            with col2:
                                st.write(row['Phone'])
                            with col3:
                                st.markdown(f"[📱 Send WhatsApp]({row['WhatsApp Link']})")
                        
                        # Download CSV
                        csv = wa_df.to_csv(index=False)
                        st.download_button(
                            "📥 Download as CSV",
                            csv,
                            "whatsapp_links.csv",
                            "text/csv"
                        )
    
    # TAB 5: Monitoring
    with tab5:
        st.subheader("🔍 Error Detection & Monitoring")
        
        if not sheets_manager:
            st.warning("⚠️ Please configure Google Sheets connection in sidebar")
        else:
            df = sheets_manager.get_all_data()
            
            if len(df) == 0:
                st.info("No data to monitor yet")
            else:
                errors = AnalyticsEngine.detect_errors(df)
                
                if len(errors) == 0:
                    st. success("✅ No errors detected!  System is healthy.")
                else:
                    st.error(f"⚠️ Found {len(errors)} error types")
                    
                    for error in errors:
                        with st.expander(f"❌ {error['type']} ({error['count']} issues)", expanded=True):
                            if error['details']:
                                st.write(error['details'])
                            else: 
                                st.write("Details not available")
                
                # Follow-up tracker
                st.subheader("📅 Follow-up Tracker")
                
                conf_col = ColumnMapper.find_column(df, 'confirmation1')
                cancel_col = ColumnMapper.find_column(df, 'cancelled')
                
                if conf_col and cancel_col:
                    pending_df = df[(df[conf_col].isna() | (df[conf_col] == '')) & (df[cancel_col].isna() | (df[cancel_col] == ''))]
                else:
                    pending_df = df
                
                if len(pending_df) > 0:
                    st.warning(f"⏰ {len(pending_df)} participants pending confirmation")
                    
                    name_col = ColumnMapper.find_column(df, 'name')
                    email_col = ColumnMapper.find_column(df, 'email')
                    phone_col = ColumnMapper.find_column(df, 'phone')
                    
                    cols_to_show = [c for c in [name_col, email_col, phone_col] if c]
                    if cols_to_show:
                        st.dataframe(pending_df[cols_to_show], use_container_width=True)
                    else:
                        st.dataframe(pending_df, use_container_width=True)
                else:
                    st.success("✅ All participants have responded!")
                
                # Auto-refresh
                auto_refresh = st.checkbox("Auto-refresh every 30 seconds")
                if auto_refresh: 
                    time.sleep(30)
                    st.rerun()
    
    # TAB 6: QR Check-in
    with tab6:
        st.subheader("📱 QR Code Check-in System")
        
        if not sheets_manager:
            st.warning("⚠️ Please configure Google Sheets connection in sidebar")
        else:
            df = sheets_manager.get_all_data()
            
            if len(df) == 0:
                st.info("No participants to generate QR codes for")
            else:
                # Generate QR codes
                st.write("### Generate QR Codes for All Participants")
                
                if st.button("🎫 Generate All QR Codes"):
                    qr_data = []
                    
                    name_col = ColumnMapper.find_column(df, 'name')
                    uid_col = ColumnMapper.find_column(df, 'uid')
                    
                    if not uid_col:
                        st. error("❌ UID column not found")
                    else: 
                        progress_bar = st.progress(0)
                        for idx, row in df.iterrows():
                            participant_name = row[name_col] if name_col else 'Unknown'
                            participant_uid = row[uid_col] if uid_col else f'UID-{idx}'
                            
                            # Create check-in URL with UID
                            checkin_url = f"https://your-app.com/checkin? uid={participant_uid}&name={participant_name}"
                            qr_code = QRCodeGenerator.generate_qr(checkin_url)
                            
                            qr_data. append({
                                'Name':  participant_name,
                                'UID': participant_uid,
                                'QR Code': qr_code
                            })
                            
                            progress_bar.progress((idx + 1) / len(df))
                        
                        st.success(f"✅ Generated {len(qr_data)} QR codes!")
                        
                        # Display QR codes
                        cols = st.columns(3)
                        for idx, data in enumerate(qr_data[: 12]):  # Show first 12
                            with cols[idx % 3]:
                                st. write(f"**{data['Name']}**")
                                st.write(f"UID: {data['UID']}")
                                st.image(f"data:image/png;base64,{data['QR Code']}", width=150)
                
                # Manual check-in
                st.write("### Manual Check-in")
                uid_input = st.text_input("Enter UID")
                password_input = st.text_input("Check-in Password", type="password")
                
                if st.button("✅ Check In"):
                    if password_input != checkin_password:
                        st.error("❌ Invalid password!")
                    elif not uid_input:
                        st.error("❌ Please enter UID!")
                    else:
                        uid_col = ColumnMapper.find_column(df, 'uid')
                        name_col = ColumnMapper.find_column(df, 'name')
                        
                        if not uid_col:
                            st.error("❌ UID column not found in data")
                        else: 
                            # Find participant and mark as checked in
                            participant_row = df[df[uid_col] == uid_input]
                            if len(participant_row) == 0:
                                st. error("❌ UID not found!")
                            else:
                                participant_name = participant_row. iloc[0][name_col] if name_col else 'Unknown'
                                st.success(f"✅ Checked in:  {participant_name}")
                                st.balloons()
                                # Note: Update sheet with check-in time here if needed

if __name__ == "__main__": 
    main()
