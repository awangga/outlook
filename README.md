# Mail Parser

This repository provides a set of Python scripts for interacting with email accounts, specifically designed for Outlook Web Access. It includes functionalities for collecting, parsing, and sending emails, making it a versatile tool for automating email-related tasks.

## 📚 Table of Contents

- [Features](#-features)
- [Getting Started](#-getting-started)
  - [Prerequisites](#prerequisites)
  - [Installation](#installation)
- [Usage](#-usage)
  - [Collecting Emails](#collecting-emails)
  - [Sending Emails](#sending-emails)
- [Project Structure](#-project-structure)
- [Contributing](#-contributing)
- [License](#-license)

## ✨ Features

- **Email Collection**: Fetches emails from an Outlook account, with options to filter by date, folder, and read/unread status.
- **Email Parsing**: Parses raw email data into a structured format, extracting key information such as sender, recipient, subject, body, and attachments.
- **Email Sending**: Sends individual and bulk emails, with support for HTML content.
- **Flexible Storage**: Saves collected emails to JSON or CSV files for further analysis.
- **High-Level Abstractions**: Offers easy-to-use classes for managing email interactions without delving into the complexities of IMAP and SMTP protocols.

## 🚀 Getting Started

These instructions will get you a copy of the project up and running on your local machine for development and testing purposes.

### Prerequisites

- Python 3.7 or higher
- An Outlook email account

### Installation

1. **Clone the repository:**

   ```bash
   git clone https://github.com/your-username/mail-parser.git
   cd mail-parser
   ```

2. **Create a virtual environment:**

   ```bash
   python -m venv venv
   source venv/bin/activate  # On Windows, use `venv\Scripts\activate`
   ```

3. **Install the required dependencies:**

   ```bash
   pip install -r requirements.txt
   ```

4. **Configure your environment variables:**

   Create a `.env` file in the root of the project and add the following variables:

   ```env
   IMAP_SERVER=your-imap-server.com
   IMAP_PORT=993
   SMTP_SERVER=your-smtp-server.com
   SMTP_PORT=587
   EMAIL_USER=your-email@example.com
   EMAIL_PASSWORD=your-password
   ```

   Replace the placeholder values with your actual email account details.

## 💻 Usage

The repository is structured into two main modules: `MailCollector` and `MailSender`. Below are some examples of how to use them.

### Collecting Emails

The `MailCollector` class provides methods to fetch and parse emails from your account.

```python
from mail_parser.collector import MailCollector

# Initialize the collector with your credentials
collector = MailCollector(username="your-email@example.com", password="your-password")

# Get all emails from the Inbox
all_emails = collector.get_all_emails(folder='Inbox', limit=50)

# Get unread emails from the last 7 days
unread_emails = collector.get_emails_since(days=7, only_unread=True)

# Save the collected emails to a JSON file
collector.save_to_json(all_emails, 'all_emails.json')
```

### Sending Emails

The `MailSender` class allows you to send emails.

```python
from mail_parser.sender import MailSender

# Initialize the sender with your credentials
sender = MailSender(username="your-email@example.com", password="your-password")

# Send a single email
sender.send_email(
    to="recipient@example.com",
    subject="Hello from Mail Sender",
    body="This is a test email."
)

# Send bulk emails
recipients = ["user1@example.com", "user2@example.com"]
sender.send_bulk_emails(
    recipients=recipients,
    subject="Bulk Email Test",
    body="This is a test email sent to multiple recipients."
)
```

## 📂 Project Structure

- `mail_parser/`: Contains the core modules for email handling.
  - `client.py`: A low-level client for IMAP and SMTP communication.
  - `collector.py`: A high-level class for collecting and parsing emails.
  - `sender.py`: A high-level class for sending emails.
- `config.py`: Loads and manages environment variables.
- `requirements.txt`: Lists the Python dependencies for the project.
- `.env.example`: An example file for environment variables.
- `main.ipynb`: A Jupyter Notebook with usage examples.

## 🤝 Contributing

Contributions are welcome! If you have any ideas, suggestions, or bug reports, please open an issue or submit a pull request.

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
