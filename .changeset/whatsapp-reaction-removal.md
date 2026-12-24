---
"@chat-adapter/whatsapp": patch
---

Report a WhatsApp reaction removal as `added: false` with an empty `rawEmoji` when Meta omits the `emoji` field from the webhook payload.
