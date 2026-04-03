# BETSY ROADMAP
**Last updated: 2026-03-31**

Betsy is an automated Etsy digital-product business. She builds spreadsheet templates, bundles them, writes listing copy, and will eventually handle delivery and sales tracking — all triggered via Telegram.

---

## Phase 1 — Core Builder + Telegram Bot ✅ COMPLETE

### Infrastructure
- [x] `betsy_telegram_bot.py` (229 lines) — Telegram polling bot
  - `betsy:` prefix command dispatch
  - Commands: `build`, `bundle`, `status`, `list`, `help`
  - Newline-aware chunking for long responses
  - Typing indicator with `threading.Event` loop
  - Unauthorized chat ID filtering
  - Loads `~/.env` on startup
- [x] `betsy_builder.py` (700+ lines) — spreadsheet builder
  - 6 niche builders: budget, biweekly, wedding, business, debt, savings
  - Teal/mint color scheme throughout
  - Niche scoring / auto-detection
  - Bundle builder with `_copy_sheet()`, cover tab, 15% discount pricing
  - Title truncation with fixed `| Instant Download` suffix
  - Combined listing copy per bundle
- [x] `com.betsy.etsy.plist` — LaunchAgent installed and running (PID confirmed)

### Current Catalog (10 products in `~/betsy_data/output/`)
| Product | Type | Price |
|---|---|---|
| Budget Dashboard | Individual | $11 |
| Biweekly Paycheck Planner | Individual | $9 |
| Wedding Planner | Individual | $14 |
| Business P&L Tracker | Individual | $12 |
| Debt Tracker | Individual | $9 |
| Savings Goals Tracker | Individual | $9 |
| Budget Bundle | Bundle | ~$25 |
| Debt Freedom Bundle | Bundle | ~$25 |
| Side Hustle Bundle | Bundle | ~$26 |
| Complete Bundle | Bundle | $54 |

---

## Phase 2 — Intelligence + Automation

- [ ] Weekly auto-build scheduler — runs Sunday, researches trending niche, builds automatically
- [ ] `betsy: research` command — calls Claude API for niche trend analysis
- [ ] Name trigger — respond to bare `betsy` (without colon prefix)
- [ ] Typing indicator investigation — may be too fast to see on Mac Mini; needs tuning

---

## Phase 3 — Delivery Pipeline

- [ ] Google Sheets API integration
- [ ] Auto-delivery PDF generator
- [ ] Auto Google Drive upload with sharing permissions set

---

## Phase 4 — Shop Launch + Sales Tracking

- [ ] Open Etsy shop at etsy.com/sell
- [ ] Google Drive delivery folder setup
- [ ] Sales tracking log

---

## File Map

```
~/betsy_tools/
  betsy_telegram_bot.py   — Telegram polling bot
  betsy_builder.py        — Spreadsheet + bundle builder
  BETSY_ROADMAP.md        — This file

~/betsy_data/
  output/                 — Built .xlsx products (10 ready)

~/Library/LaunchAgents/
  com.betsy.etsy.plist    — LaunchAgent (auto-start on login)
```
