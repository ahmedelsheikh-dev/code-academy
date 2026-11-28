# Code Academy (أكاديمية كود)
Arabic programming-courses store. Static frontend (GitHub Pages) + Google Apps Script/Sheets backend. $0.
- Payment: Vodafone Cash / InstaPay, buyer enters the transfer reference, Telegram bot notifies admin with Approve/Reject buttons, course unlocks on approval.
- Admin: `/admin.html` (orders, courses, manual grant).
- Content protection is deterrence only (no right-click/copy/print, blur on focus loss/PrintScreen, per-buyer watermark, content only served from API after approval). Screenshots cannot be fully prevented on the web.
- Backend: `Code.gs`. Set `API_URL` in `config.js`. Script properties: ADMIN_PASSWORD, TG_TOKEN, TG_CHAT_ID.
