# Mail Parser Examples

This folder contains a collection of Python scripts demonstrating how to use the `mail-parser` library for various email-related tasks. Each script is designed to be a practical, standalone example that you can adapt for your own use cases.

## Examples Overview

- **`collect_all_emails.py`**: A script to collect the latest N emails from your inbox and save them to both JSON and CSV files.
- **`collect_unread.py`**: A simple example that fetches all unread emails and prints a summary of each.
- **`collect_recent.py`**: This script demonstrates how to collect all emails from the last 7 days.
- **`search_emails.py`**: An example of how to search for emails based on a subject pattern.
- **`send_single.py`**: A basic script for sending a single plain text email.
- **`send_html.py`**: This script shows how to send an email with HTML content.
- **`bulk_send.py`**: A demonstration of how to send the same email to multiple recipients.
- **`forward.py`**: An example of how to forward emails that match a specific condition.
- **`combined_workflow.py`**: A more complex example that collects statistics and sends an HTML report.

## How to Run the Examples

1.  **Navigate to the project root:**

    ```bash
    cd /path/to/mail-parser
    ```

2.  **Ensure dependencies are installed:**

    Make sure you have installed the required packages from `requirements.txt`.

3.  **Run the desired example:**

    You can run the examples as Python modules from the project root. For example, to run the `collect_all_emails.py` script, use the following command:

    ```bash
    python -m examples.collect_all_emails
    ```

    Alternatively, you can run the scripts directly:

    ```bash
    python examples/collect_all_emails.py
    ```

## Important Notes

-   **Credentials**: The example scripts use placeholder credentials (`'your-username'`, `'your-password'`). You will need to replace these with your actual email account details before running the scripts.
-   **File I/O**: Some of the examples read from or write to files (e.g., JSON, CSV) in the current working directory.
