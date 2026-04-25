import argparse
import smtplib
import getpass
import os

from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

def send_email_with_attachment(sender_email, recipient_email, subject, body, attachment_path=None):
    """
    Sends an email with an optional attachment via an SMTP server.
   
    NOTE: For services like Gmail, you must use an App Password, not your regular
    account password, due to modern security protocols.
    """
    smtp_server = "smtp.gmail.com"  
    smtp_port = 587

    print(f"\nAttempting to log in as {sender_email}...")
    password = getpass.getpass("Enter your email password (or App Password): ")

    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_email
    msg['Subject'] = subject

    msg.attach(MIMEText(body, 'plain'))

    if attachment_path:
        if not os.path.exists(attachment_path):
            print(f"Error: Attachment file not found at '{attachment_path}'")
            return

        try:
            
            with open(attachment_path, "rb") as attachment:
                
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())

            encoders.encode_base64(part)

            filename = os.path.basename(attachment_path)
            part.add_header(
                'Content-Disposition',
                f"attachment; filename= {filename}",
            )

            msg.attach(part)
            print(f"Attachment '{filename}' successfully added.")
           
        except Exception as e:
            print(f"Error reading or attaching file: {e}")
            return

    server = None 
    try:
        
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
       
       
        server.login(sender_email, password)
       
        text = msg.as_string()
        server.sendmail(sender_email, recipient_email, text)
        print("\n✅ Email sent successfully!")
       
    except smtplib.SMTPAuthenticationError:
        print("\n❌ Error: Authentication failed. Check your username, password (or App Password), and security settings.")
    except Exception as e:
        print(f"\n❌ An error occurred while sending the email: {e}")
    finally:
        if server:
            server.quit()

def main():
    """
    Handles command-line arguments and calls the send_email function.
    """
    parser = argparse.ArgumentParser(
        description="Send an email with an optional attachment from the command line.",
        formatter_class=argparse.RawTextHelpFormatter,
        epilog="""
Usage Examples:
1. Send text-only email:
   python mail_cli.py -s user@domain.com -r recipient@other.com --subject "Test" -b "Hello CLI"

2. Send email with attachment:
   python mail_cli.py -s user@domain.com -r recipient@other.com --subject "Report" -b "See attached" -a /path/to/file.pdf
        """
    )

    parser.add_argument(
        '-s', '--sender',
        required=True,
        help='The sender\'s email address (e.g., your_email@gmail.com).'
    )
    parser.add_argument(
        '-r', '--recipient',
        required=True,
        help='The recipient\'s email address.'
    )
    parser.add_argument(
        '--subject',
        required=True,
        help='The subject line of the email.'
    )
    parser.add_argument(
        '-b', '--body',
        required=True,
        help='The body text of the email.'
    )

    parser.add_argument(
        '-a', '--attach',
        required=False,
        default=None,
        help='The full path to the file to attach.'
    )

    args = parser.parse_args()

    send_email_with_attachment(
        args.sender,
        args.recipient,
        args.subject,
        args.body,
        args.attach
    )

if __name__ == "__main__":
    main()

# python Mail.py -s myemail@gmail.com -r recipient@example.com --subject "Report Attached" -b "Please find the attached monthly report." -a report.pdf