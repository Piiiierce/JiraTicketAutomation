import win32com.client
from dotenv import load_dotenv
import os
from jira import JIRA
import re
from datetime import timedelta

load_dotenv()

print("JIRA_SERVER:", os.getenv("JIRA_SERVER"))
print("JIRA_EMAIL:", os.getenv("JIRA_EMAIL"))
print("JIRA_TOKEN length:", len(os.getenv("JIRA_TOKEN") or ""))

jira = JIRA(
    server=os.getenv("JIRA_SERVER"),
    basic_auth=(os.getenv("JIRA_EMAIL"), os.getenv("JIRA_TOKEN"))
)

# Connect to Outlook
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
folder = outlook.GetDefaultFolder(6).Folders["To Jira"]  # 6 = Inbox

# Loop through emails
for message in folder.Items:
    try:
        body = message.Body

        # Extract 'Project LCP' value
        match = re.search(r'Project LCP:\s*(\S+)', body)
        if match:
            summary = match.group(1)
        else:
            summary = message.Subject  # fallback if not found


        # Compute due date (2 days from when the email was received)
        due_date = message.ReceivedTime + timedelta(days=2)
        due_date_str = due_date.strftime("%Y-%m-%d")


        # Create Jira ticket
        issue_dict = {
            'project': {'key': 'LCPR'},  # Your project key
            'summary': summary,
            'description': body,
            'issuetype': {'name': 'Task'},
            'duedate': due_date_str,
        }
        new_issue = jira.create_issue(fields=issue_dict)
        print(f"✅ Created Jira issue {new_issue.key} | Summary: {summary} | Due: {due_date_str}")

        #
        # Test
        #

    except Exception as e:
        print(f"❌ Failed to create Jira issue for email. Error: {e}")