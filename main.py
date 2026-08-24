# This is a sample Python script.

# Press Shift+F10 to execute it or replace it with your code.
# Press Double Shift to search everywhere for classes, files, tool windows, actions, and settings.

import os
import dotenv
import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart


# -----------------------------------
# Load Gmail Password
# -----------------------------------
def load_email_credentials():
    """
    Loads the Gmail App Password
    from the .env file.
    """

    try:

        dotenv.load_dotenv()

        password = os.getenv("GMAIL_PASSWORD")

        if password is None or password.strip() == "":
            raise ValueError(
                "GMAIL_PASSWORD was not found in the .env file."
            )

        return password

    except Exception as error:
        raise Exception(
            "Unable to load Gmail credentials."
        ) from error


# -----------------------------------
# Load Excel File
# -----------------------------------
def load_excel(filename):
    """
    Reads the Excel spreadsheet
    containing email addresses.
    """

    try:

        if not os.path.exists(filename):
            raise FileNotFoundError(
                f"The file '{filename}' does not exist."
            )

        df = pd.read_excel(filename)

        if "Email" not in df.columns:
            raise ValueError(
                "The Excel file must contain an 'Email' column."
            )

        return df

    except FileNotFoundError:
        raise

    except Exception as error:
        raise Exception(
            f"Unable to read the Excel file. Details: {error}"
        ) from error


# -----------------------------------
# Connect to Gmail
# -----------------------------------
def connect_to_email(sender_email, password):
    """
    Connects to Gmail SMTP server.
    """

    try:

        server = smtplib.SMTP(
            "smtp.gmail.com",
            587
        )

        server.starttls()

        server.login(
            sender_email,
            password
        )

        return server

    except Exception as error:
        raise Exception(
            f"Unable to connect to Gmail. Details: {error}"
        ) from error


# -----------------------------------
# Send Emails
# -----------------------------------
def send_emails(
        server,
        sender_email,
        dataframe,
        subject,
        message_body):
    """
    Sends an email to every address
    in the spreadsheet.
    """

    try:

        for index, row in dataframe.iterrows():

            receiver_email = row["Email"]

            msg = MIMEMultipart()

            msg["From"] = sender_email
            msg["To"] = receiver_email
            msg["Subject"] = subject

            msg.attach(
                MIMEText(
                    message_body,
                    "plain"
                )
            )

            server.send_message(msg)

            print(
                f"Email sent to {receiver_email}"
            )

    except Exception as error:
        raise Exception(
            f"Unable to send email. Details: {error}"
        ) from error


# -----------------------------------
# Main Program
# -----------------------------------
def main():

    server = None

    try:

        print("Bulk Email Sender")
        print("-" * 35)

        sender_email = input(
            "Enter your Gmail address: "
        ).strip()

        if sender_email == "":
            raise ValueError(
                "Sender email cannot be blank."
            )

        password = load_email_credentials()

        dataframe = load_excel(
            "rd.xlsx"
        )

        subject = "Change of Party Date"

        message_body = """
Hello all!

The party will take place this Saturday
instead of Sunday.

See you there!

Regards,
Ray
"""

        server = connect_to_email(
            sender_email,
            password
        )

        send_emails(
            server,
            sender_email,
            dataframe,
            subject,
            message_body
        )

        print("\nAll emails sent successfully.")

    except ValueError as error:
        print(f"Input Error: {error}")

    except FileNotFoundError as error:
        print(f"File Error: {error}")

    except Exception as error:
        print(f"Application Error: {error}")

    finally:

        if server is not None:
            server.quit()
            print("\nSMTP connection closed.")


# -----------------------------------
# Program Entry Point
# -----------------------------------
if __name__ == "__main__":
    main()

# See PyCharm help at https://www.jetbrains.com/help/pycharm/
