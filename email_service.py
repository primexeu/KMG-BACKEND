#!/usr/bin/env python3
"""
Dedicated Email Service Module for NOBILIA Order Comparison
Handles email configuration, testing, and sending with proper error handling
"""
import os
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime
import pandas as pd
from typing import Dict, List, Optional, Tuple
import logging

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class EmailConfig:
    """Email configuration class with validation"""
    
    def __init__(self):
        self.smtp_host = os.getenv('SMTP_HOST', 'smtp.gmail.com')
        self.smtp_port = int(os.getenv('SMTP_PORT', '587'))
        self.smtp_user = os.getenv('SMTP_USER', '')
        self.smtp_pass = os.getenv('SMTP_PASS', '')
        self.use_tls = os.getenv('SMTP_USE_TLS', 'true').lower() in ('1', 'true', 'yes')
        self.use_ssl = os.getenv('SMTP_USE_SSL', 'false').lower() in ('1', 'true', 'yes')
        self.timeout = int(os.getenv('SMTP_TIMEOUT', '30'))
        
        # Recipients
        notify_to = os.getenv('NOTIFY_TO') or os.getenv('DEST_EMAIL') or ''
        notify_cc = os.getenv('NOTIFY_CC') or os.getenv('DEST_CC') or ''
        
        self.mail_to = [x.strip() for x in notify_to.split(',') if x.strip()]
        self.mail_cc = [x.strip() for x in notify_cc.split(',') if x.strip()]
        
        # Email content
        self.subject_template = os.getenv('MAIL_SUBJECT', 'Vergleich Bestellung ↔ AB – Ergebnisse')
        self.from_name = os.getenv('MAIL_FROM_NAME', 'NOBILIA Order Checker')
    
    def is_valid(self) -> Tuple[bool, List[str]]:
        """Validate email configuration"""
        errors = []
        
        if not self.smtp_host:
            errors.append('SMTP_HOST is required')
        if not self.smtp_port or self.smtp_port <= 0:
            errors.append('SMTP_PORT must be a positive integer')
        if not self.smtp_user:
            errors.append('SMTP_USER is required')
        if not self.smtp_pass:
            errors.append('SMTP_PASS is required')
        if not self.mail_to:
            errors.append('NOTIFY_TO or DEST_EMAIL is required')
        
        return len(errors) == 0, errors
    
    def get_connection_type(self) -> str:
        """Get connection type description"""
        if self.smtp_port == 465:
            return "SMTP_SSL (port 465)"
        elif self.use_tls:
            return f"SMTP with STARTTLS (port {self.smtp_port})"
        else:
            return f"SMTP plain (port {self.smtp_port})"
    
    def print_config(self, hide_password: bool = True):
        """Print configuration for debugging"""
        logger.info("📧 Email Configuration:")
        logger.info(f"   Host: {self.smtp_host}")
        logger.info(f"   Port: {self.smtp_port}")
        logger.info(f"   User: {self.smtp_user}")
        logger.info(f"   Pass: {'***' if hide_password and self.smtp_pass else self.smtp_pass}")
        logger.info(f"   Connection: {self.get_connection_type()}")
        logger.info(f"   Timeout: {self.timeout}s")
        logger.info(f"   To: {self.mail_to}")
        logger.info(f"   CC: {self.mail_cc}")

class EmailService:
    """Main email service class"""
    
    def __init__(self, config: Optional[EmailConfig] = None):
        self.config = config or EmailConfig()
        self.last_error = None
    
    def test_connection(self) -> Tuple[bool, str]:
        """Test SMTP connection without sending email"""
        try:
            logger.info("🔍 Testing SMTP connection...")
            self.config.print_config()
            
            if self.config.smtp_port == 465:
                # SSL connection
                context = ssl.create_default_context()
                context.check_hostname = False
                context.verify_mode = ssl.CERT_NONE
                
                with smtplib.SMTP_SSL(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    context=context, 
                    timeout=self.config.timeout
                ) as server:
                    server.set_debuglevel(1)
                    server.ehlo()
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    logger.info("✅ SSL connection successful")
                    return True, "SSL connection successful"
            else:
                # TLS or plain connection
                with smtplib.SMTP(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    timeout=self.config.timeout
                ) as server:
                    server.set_debuglevel(1)
                    server.ehlo()
                    
                    if self.config.use_tls:
                        context = ssl.create_default_context()
                        context.check_hostname = False
                        context.verify_mode = ssl.CERT_NONE
                        server.starttls(context=context)
                        server.ehlo()
                    
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    logger.info("✅ TLS/Plain connection successful")
                    return True, "TLS/Plain connection successful"
                    
        except smtplib.SMTPAuthenticationError as e:
            error_msg = f"Authentication failed: {e}"
            logger.error(f"❌ {error_msg}")
            return False, error_msg
        except smtplib.SMTPConnectError as e:
            error_msg = f"Connection failed: {e}"
            logger.error(f"❌ {error_msg}")
            return False, error_msg
        except smtplib.SMTPException as e:
            error_msg = f"SMTP error: {e}"
            logger.error(f"❌ {error_msg}")
            return False, error_msg
        except Exception as e:
            error_msg = f"Unexpected error: {e}"
            logger.error(f"❌ {error_msg}")
            return False, error_msg
    
    def send_test_email(self, subject: str = "🧪 TEST: Email Service Test") -> Tuple[bool, str]:
        """Send a simple test email"""
        try:
            logger.info("📧 Sending test email...")
            
            # Create message
            msg = MIMEMultipart('alternative')
            msg['From'] = f"{self.config.from_name} <{self.config.smtp_user}>"
            msg['To'] = ', '.join(self.config.mail_to)
            if self.config.mail_cc:
                msg['Cc'] = ', '.join(self.config.mail_cc)
            msg['Subject'] = subject
            
            # Create HTML body
            html_body = f"""
            <html>
            <head>
                <style>
                    body {{ font-family: Arial, sans-serif; margin: 20px; }}
                    .header {{ background-color: #e3f2fd; padding: 15px; border-radius: 5px; margin-bottom: 20px; }}
                    .success {{ color: #2e7d32; font-weight: bold; }}
                    .config {{ background-color: #f5f5f5; padding: 10px; border-radius: 3px; margin: 10px 0; }}
                </style>
            </head>
            <body>
                <div class="header">
                    <h2>🧪 Email Service Test</h2>
                    <p class="success">✅ Email service is working correctly!</p>
                </div>
                
                <h3>📧 Configuration Details:</h3>
                <div class="config">
                    <p><strong>SMTP Host:</strong> {self.config.smtp_host}</p>
                    <p><strong>SMTP Port:</strong> {self.config.smtp_port}</p>
                    <p><strong>Connection Type:</strong> {self.config.get_connection_type()}</p>
                    <p><strong>From:</strong> {self.config.smtp_user}</p>
                    <p><strong>To:</strong> {', '.join(self.config.mail_to)}</p>
                    {f"<p><strong>CC:</strong> {', '.join(self.config.mail_cc)}</p>" if self.config.mail_cc else ""}
                </div>
                
                <p>This test email was sent at <strong>{datetime.now().strftime('%d.%m.%Y um %H:%M:%S')}</strong></p>
                
                <div style="margin-top: 30px; padding: 15px; background-color: #e8f5e8; border-radius: 5px;">
                    <p><strong>✅ Email service is ready for production use!</strong></p>
                </div>
            </body>
            </html>
            """
            
            msg.attach(MIMEText(html_body, 'html', 'utf-8'))
            
            # Send email
            recipients = self.config.mail_to + self.config.mail_cc
            
            if self.config.smtp_port == 465:
                context = ssl.create_default_context()
                context.check_hostname = False
                context.verify_mode = ssl.CERT_NONE
                with smtplib.SMTP_SSL(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    context=context, 
                    timeout=self.config.timeout
                ) as server:
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    server.send_message(msg, to_addrs=recipients)
            else:
                with smtplib.SMTP(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    timeout=self.config.timeout
                ) as server:
                    if self.config.use_tls:
                        context = ssl.create_default_context()
                        context.check_hostname = False
                        context.verify_mode = ssl.CERT_NONE
                        server.starttls(context=context)
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    server.send_message(msg, to_addrs=recipients)
            
            success_msg = f"Test email sent successfully to {', '.join(recipients)}"
            logger.info(f"✅ {success_msg}")
            return True, success_msg
            
        except Exception as e:
            error_msg = f"Failed to send test email: {e}"
            logger.error(f"❌ {error_msg}")
            self.last_error = error_msg
            return False, error_msg
    
    def send_mismatch_email(self, order_header: Dict, ab_header: Dict, 
                          items_df: pd.DataFrame, summary_stats: Dict,
                          excel_data: bytes = None) -> Tuple[bool, str]:
        """Send email with mismatch results"""
        try:
            logger.info("📧 Sending mismatch email...")
            
            # Check if there are mismatches
            mismatch_verdicts = ['Keine Übereinstimmung', 'Fehlt in Bestellung', 
                               'Fehlt in Auftragsbestätigung', 'Prüfung erforderlich']
            mismatches = items_df[items_df['Urteil'].isin(mismatch_verdicts)]
            
            if mismatches.empty:
                logger.info("✅ No mismatches found - email not sent")
                return True, "No mismatches found - email not sent"
            
            # Create subject
            order_number = order_header.get('bestellung', 'Unbekannt') if isinstance(order_header, dict) else 'Unbekannt'
            subject = f"Abweichungen in Auftragsbestätigung – Bestellung {order_number}"
            
            # Limit rows for email
            max_rows = 50
            mm = mismatches.head(max_rows).copy()
            
            def safe(v):
                return "—" if pd.isna(v) else str(v)
            
            # Create HTML body
            html_body = self._create_mismatch_html_body(
                order_number, summary_stats, mm, max_rows
            )
            
            # Create message
            msg = MIMEMultipart('alternative')
            msg['From'] = f"{self.config.from_name} <{self.config.smtp_user}>"
            msg['To'] = ', '.join(self.config.mail_to)
            if self.config.mail_cc:
                msg['Cc'] = ', '.join(self.config.mail_cc)
            msg['Subject'] = subject
            
            msg.attach(MIMEText(html_body, 'html', 'utf-8'))
            
            # Attach Excel file if provided
            if excel_data:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(excel_data)
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', 
                              'attachment; filename="vergleich_bestellung_ab.xlsx"')
                msg.attach(part)
            
            # Send email
            recipients = self.config.mail_to + self.config.mail_cc
            
            if self.config.smtp_port == 465:
                context = ssl.create_default_context()
                context.check_hostname = False
                context.verify_mode = ssl.CERT_NONE
                with smtplib.SMTP_SSL(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    context=context, 
                    timeout=self.config.timeout
                ) as server:
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    server.send_message(msg, to_addrs=recipients)
            else:
                with smtplib.SMTP(
                    self.config.smtp_host, 
                    self.config.smtp_port, 
                    timeout=self.config.timeout
                ) as server:
                    if self.config.use_tls:
                        context = ssl.create_default_context()
                        context.check_hostname = False
                        context.verify_mode = ssl.CERT_NONE
                        server.starttls(context=context)
                    server.login(self.config.smtp_user, self.config.smtp_pass)
                    server.send_message(msg, to_addrs=recipients)
            
            success_msg = f"Mismatch email sent successfully to {', '.join(recipients)}"
            logger.info(f"✅ {success_msg}")
            return True, success_msg
            
        except Exception as e:
            error_msg = f"Failed to send mismatch email: {e}"
            logger.error(f"❌ {error_msg}")
            self.last_error = error_msg
            return False, error_msg
    
    def _create_mismatch_html_body(self, order_number: str, summary_stats: Dict, 
                                 mismatches_df: pd.DataFrame, max_rows: int) -> str:
        """Create HTML body for mismatch email"""
        
        def safe(v):
            return "—" if pd.isna(v) else str(v)
        
        # Create summary badges
        badges_html = f"""
        <div style="margin:10px 0;">
            <span style="display:inline-block;background:#eef7ee;color:#1b5e20;padding:6px 10px;border-radius:6px;margin-right:6px;">
                Übereinstimmungen: <b>{summary_stats.get('matches', 0)}</b>
            </span>
            <span style="display:inline-block;background:#fdecea;color:#b71c1c;padding:6px 10px;border-radius:6px;margin-right:6px;">
                Abweichungen: <b>{summary_stats.get('mismatches', 0)}</b>
            </span>
            <span style="display:inline-block;background:#fff4e5;color:#8a6d3b;padding:6px 10px;border-radius:6px;margin-right:6px;">
                Prüfung erforderlich: <b>{summary_stats.get('review_required', 0)}</b>
            </span>
            <span style="display:inline-block;background:#e7f3fe;color:#0b5394;padding:6px 10px;border-radius:6px;margin-right:6px;">
                Fehlt in Bestellung: <b>{summary_stats.get('missing_in_order', 0)}</b>
            </span>
            <span style="display:inline-block;background:#f3e8fd;color:#4a148c;padding:6px 10px;border-radius:6px;">
                Fehlt in AB: <b>{summary_stats.get('missing_in_confirmation', 0)}</b>
            </span>
        </div>
        """
        
        # Create table rows
        table_rows = ""
        for i, row in mismatches_df.iterrows():
            verdict = safe(row.get('Urteil'))
            
            # Color by verdict
            if verdict == 'Übereinstimmung':
                badge_bg, badge_fg = '#eef7ee', '#1b5e20'
            elif verdict == 'Prüfung erforderlich':
                badge_bg, badge_fg = '#fff4e5', '#8a6d3b'
            elif verdict == 'Fehlt in Bestellung':
                badge_bg, badge_fg = '#e7f3fe', '#0b5394'
            elif verdict == 'Fehlt in Auftragsbestätigung':
                badge_bg, badge_fg = '#f3e8fd', '#4a148c'
            else:  # Keine Übereinstimmung
                badge_bg, badge_fg = '#fdecea', '#b71c1c'
            
            table_rows += f"""
            <tr>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Typ-Nr. (Bestellung)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Typ-Nr. (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Stück (Bestellung)'))}/{safe(row.get('Stück (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Ausrichtung (Bestellung)'))}/{safe(row.get('Ausrichtung (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Breite (Bestellung)'))}/{safe(row.get('Breite (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Tiefe (Bestellung)'))}/{safe(row.get('Tiefe (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Höhe (Bestellung)'))}/{safe(row.get('Höhe (AB)'))}</td>
                <td style="border:1px solid #ddd;padding:8px;">
                    <span style="background:{badge_bg};color:{badge_fg};padding:3px 6px;border-radius:4px;">{verdict}</span>
                </td>
                <td style="border:1px solid #ddd;padding:8px;">{safe(row.get('Begründung'))}</td>
            </tr>
            """
        
        return f"""
        <div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;">
            <p>Sehr geehrte Damen und Herren,</p>
            <p>bei der Überprüfung Ihrer Auftragsbestätigung für Bestellung <b>{order_number}</b> wurden Abweichungen festgestellt.</p>
            {badges_html}
            <p style="margin:6px 0 12px;">Details (max. {max_rows} Zeilen):</p>
            <table style="border-collapse:collapse;width:100%;font-size:13px;">
                <thead>
                    <tr>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Typ-Nr. (Best.)</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Typ-Nr. (AB)</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Stück B/AB</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Ausr. B/AB</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Breite B/AB</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Tiefe B/AB</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Höhe B/AB</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Urteil</th>
                        <th style="border:1px solid #ddd;background:#f7f7f7;padding:8px;text-align:left;">Begründung</th>
                    </tr>
                </thead>
                <tbody>
                    {table_rows}
                </tbody>
            </table>
            <p style="margin-top:12px;">Bitte prüfen Sie diese Punkte und teilen Sie uns mit, ob eine Korrektur erforderlich ist.</p>
            <p style="color:#666;font-size:12px;margin-top:16px;">
                Diese E-Mail wurde automatisch generiert am {datetime.now().strftime('%d.%m.%Y um %H:%M:%S')}.
            </p>
        </div>
        """

def create_sample_env_file():
    """Create a sample .env file with email configuration"""
    env_content = """# Email Configuration for NOBILIA Order Comparison
# Copy this file to .env and fill in your actual values

# SMTP Server Configuration
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USE_TLS=true
SMTP_USE_SSL=false
SMTP_TIMEOUT=30

# Email Credentials
SMTP_USER=your-email@gmail.com
SMTP_PASS=your-app-password

# Recipients
NOTIFY_TO=recipient@example.com
NOTIFY_CC=cc@example.com

# Email Content
MAIL_SUBJECT=Vergleich Bestellung ↔ AB – Ergebnisse
MAIL_FROM_NAME=NOBILIA Order Checker

# Note: For Gmail, you need to:
# 1. Enable 2-factor authentication
# 2. Generate an "App Password" for this application
# 3. Use the app password instead of your regular password
"""
    
    env_file_path = "/Users/arbri/Desktop/NOBILIA FINAL/.env.sample"
    with open(env_file_path, 'w') as f:
        f.write(env_content)
    
    print(f"✅ Sample .env file created at: {env_file_path}")
    print("📝 Please copy it to .env and fill in your actual email configuration")

if __name__ == "__main__":
    # Create sample .env file
    create_sample_env_file()
    
    # Test email service
    print("\n🧪 Testing Email Service...")
    print("=" * 50)
    
    email_service = EmailService()
    
    # Validate configuration
    is_valid, errors = email_service.config.is_valid()
    if not is_valid:
        print("❌ Email configuration is invalid:")
        for error in errors:
            print(f"   - {error}")
        print("\n💡 Please create a .env file with proper email configuration")
        print("   Run this script to create a sample .env file")
    else:
        print("✅ Email configuration is valid")
        
        # Test connection
        success, message = email_service.test_connection()
        if success:
            print(f"✅ {message}")
            
            # Send test email
            success, message = email_service.send_test_email()
            if success:
                print(f"✅ {message}")
            else:
                print(f"❌ {message}")
        else:
            print(f"❌ {message}")
