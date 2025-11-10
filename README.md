Jira Automation from Outlook Emails

This Python script connects to Microsoft Outlook, reads emails from a specified folder (ex: “To Jira”), and automatically creates Jira tickets based on the email contents.

Key Features

Connects securely to Jira Cloud using API tokens stored in a .env file

Extracts Project LCP value from email body to use as the Jira issue summary

Uses the full email body as the Jira issue description

Automatically sets the Jira due date to 2 days after the email was received

Optionally processes only unread emails and moves them to a “Processed” folder after ticket creation

Supports custom project keys, issue types, and folder names



Tech

Python 3.10+

jira (Atlassian Python API)

pywin32 (for Outlook automation)

python-dotenv



Example Workflow

Place incoming project emails into a designated “To Jira” folder in Outlook

Run the script

Script parses each email, creates Jira tasks automatically, and (optionally) moves processed emails



Environment Variables (.env)

JIRA_SERVER=https://yourdomain.atlassian.net
JIRA_EMAIL=you@company.com
JIRA_TOKEN=your_api_token


