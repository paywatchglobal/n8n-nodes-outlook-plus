# Changelog

## 0.1.0

- First release: **Outlook Plus** node (Message: Send, Get Many, Get, Update, Move; Attachment: Get Many, Download) over Microsoft Graph application access.
- Authentication: **Workload Identity (Workflow-Bound)** (registry `mail` grants) or **App Registration** (certificate or client secret) with a required mailbox allow-list.
- Tokens are requested for the Microsoft Graph `.default` scope only, and are only ever sent to `https://graph.microsoft.com/v1.0/`.
