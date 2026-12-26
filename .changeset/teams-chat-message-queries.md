---
"@chat-adapter/teams": patch
---

Fix Microsoft Teams chat message reads so `thread.allMessages`, `thread.getParticipants()`, and `fetchMessages` stay within the query limits of Microsoft Graph's `GET /chats/{id}/messages` endpoint. Chat reads request at most 50 messages per call with `createdDateTime desc` and `createdDateTime lt` cursors, and the adapter sorts and pages the results, including forward reads and limits above 50.
