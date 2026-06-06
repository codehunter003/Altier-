Atelier — TableOrder System
A full-stack restaurant ordering system built entirely on Google Sheets + Google Apps Script, with two standalone HTML frontends. No server, no database, no monthly bills — just a spreadsheet and two HTML files.

Overview

Atelier has three components:
FileRoleappscript-v5.gsBackend — deployed as a Google Apps Script Web Appatelier-admin-v4.htmlAdmin portal — orders, kitchen queue, menu management, inventory, analyticsatelier-customer-v4.htmlGuest experience — browse menu, place orders, track status, leave reviews

Features
Guest Interface

Name + table number + email login (session persisted)
Browse menu by category with images, descriptions, and estimated cook times
Add to cart and place orders
Live per-item order status tracking (Order placed → Chef is cooking → Ready to serve)
Order history for past (paid) sessions
Submit item reviews with star ratings

Admin Portal

Orders dashboard — live table view with payment status, item statuses, and guest info
Kitchen queue — FIFO-sorted active orders; batch status controls (pending / cooking / done) that sync item statuses automatically
Menu management — add/edit items with category, price, availability toggle, image URL, and estimated cook time
Inventory management — track stock quantities, set minimum thresholds, flag low/critical items
Story/content manager — publish pinned updates or announcements visible to guests
Analytics — revenue by day/hour, top items, category breakdown, review ratings, serve-time timeliness, inventory health

Backend (Apps Script)

Single-file REST-style API (doGet / doPost routing by action parameter)
Auto-initialises sheet headers on first run — no manual sheet setup needed
Kitchen batch status persisted in a dedicated kitchenStatus sheet (v5)
Serve timestamps stamped automatically when all items reach Ready to serve


Google Sheets Structure
Seven sheets are used. They are created automatically if missing.
SheetColumnscustomerstimestamp, name, tableNumber, email, sessionId, orderIdmenucategory, item_name, price, available, description, image, estimatedTimeordersorderId, sessionId, items, total, timestamp, itemStatuses, paymentStatus, tableNumber, servedTimestampreviewsreviewId, orderId, sessionId, itemName, rating, review, guestName, timestampstorystoryId, type, title, content, imageUrl, timestamp, tags, pinnedinventoryitemId, name, category, qty, unit, minQty, lastUpdated, noteskitchenStatusorderId, batchStatus, updatedAt

Setup
1. Create the Google Sheet

Open Google Sheets and create a new spreadsheet.
You don't need to create any sheets manually — the backend will initialise them on the first request.

2. Deploy the Apps Script backend

In your spreadsheet, go to Extensions → Apps Script.
Delete any existing code and paste the contents of appscript-v5.gs.
Click Deploy → New deployment.

Type: Web app
Execute as: Me
Who has access: Anyone


Authorise the app when prompted.
Copy the Web App URL — you'll need this in the next step.

3. Configure the HTML files
In both atelier-admin-v4.html and atelier-customer-v4.html, find the line near the top of the <script> section that defines the backend URL:
jsconst BACKEND_URL = 'YOUR_WEB_APP_URL_HERE';
Replace YOUR_WEB_APP_URL_HERE with the Web App URL from step 2.
4. Host the HTML files
The HTML files are fully self-contained (no build step, no npm). You can host them anywhere:

GitHub Pages — push to a repo and enable Pages
Netlify / Vercel — drag and drop
Local — open directly in a browser for testing

Point your staff to the admin file and your guests to the customer file.

API Reference
All requests go to the single Web App URL. GET requests use query parameters; POST requests use form-encoded body parameters.
GET actions
actionDescriptionmenuReturns all menu itemsadminOrdersReturns all orders with guest infoactiveOrdersReturns unpaid orders for a sessionIdorderHistoryReturns paid orders for a sessionIditemStatusesReturns item statuses for an orderIdkitchenQueueReturns FIFO-sorted active orders for the kitchenkitchenBatchStatusReturns batch statuses for all active ordersgetReviewsReturns reviews (optionally filtered by orderId)getStoryReturns story/content entriesgetInventoryReturns all inventory itemsanalyticsReturns full analytics payload
POST actions
actionKey parametersloginname, tableNumber, emailplaceOrdersessionId, items (JSON), total, tableNumberquickOrderSame as placeOrderupdateItemStatusorderId, itemName, statusupdatePaymentorderId, paymentStatus (pending|paid)markServedorderIdupdateKitchenBatchStatusorderId, batchStatus (pending|cooking|done)addMenuItemname, category, price, available, description, image, estimatedTimeaddStorytype, title, content, imageUrl, tags, pinnedupdateStorystoryId + any updatable fieldsdeleteStorystoryIdupdateInventoryitemId, qty (and optional fields)addInventoryItemname, category, qty, unit, minQty, notesdeleteInventoryItemitemIdsubmitRevieworderId, sessionId, itemName, rating, review, guestName

Version History

v5 — Added persistent kitchenStatus sheet; batch status changes (cooking/done) now auto-sync item-level statuses across the orders sheet.
v4 — Added estimatedTime to menu items; servedTimestamp column on orders; inventory lastUpdated and notes fields; timeliness analytics.
v3 — Inventory module, story/content manager, analytics dashboard.
v2 — Kitchen queue view, per-item status tracking, review system.
v1 — Initial release: login, menu, order placement, payment toggle.


Limitations & Notes

Apps Script Web Apps have a quota on executions. For low-to-medium volume restaurants this is not a concern, but high-traffic deployments may hit limits.
There is no real-time push — the frontends poll on a short interval. Polling frequency can be adjusted in the HTML files.
Authentication is email-based and session-scoped, not password-protected. It is designed for a trusted dine-in environment, not a public-facing e-commerce store.
All data lives in your Google Sheet, which you own and can export at any time.

Customer Portal 
<img width="945" height="430" alt="image" src="https://github.com/user-attachments/assets/2040fcfa-620c-4026-99e2-7879dbd6d873" />
<img width="943" height="431" alt="image" src="https://github.com/user-attachments/assets/c51d411a-e426-4963-869e-6e8c9c91f73d" />

Admin portal
<img width="945" height="434" alt="image" src="https://github.com/user-attachments/assets/13ebb488-6847-47b4-b11b-4c7391cf7504" />
<img width="935" height="385" alt="image" src="https://github.com/user-attachments/assets/a587df8a-d035-4c85-a1fc-711d05184a19" />
<img width="940" height="428" alt="image" src="https://github.com/user-attachments/assets/9ff4d85f-98cb-439e-9ce6-d9a598a91d18" />
<img width="940" height="437" alt="image" src="https://github.com/user-attachments/assets/99703d07-56d5-4e11-8faa-e20d3d8cdce8" />
<img width="946" height="439" alt="image" src="https://github.com/user-attachments/assets/d5e3a461-2e37-46c2-9b45-75f29377ac4f" />
<img width="944" height="420" alt="image" src="https://github.com/user-attachments/assets/1876610d-b96b-4697-9f6f-fa3e40637c0b" />
