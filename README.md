# Sheets by Betsy

Automated Etsy digital-product business — generates and lists financial spreadsheet templates via a Telegram-controlled pipeline.

## Overview

Sheets by Betsy is a hands-off digital product operation. The system builds polished financial spreadsheet templates (budget trackers, debt payoff planners, savings trackers, wedding budgets, business trackers, and more), prices bundles automatically, generates Etsy listing copy, and can post products through a Telegram bot interface.

## Product Categories

- **Budget Trackers** — monthly and bi-weekly budget spreadsheets
- **Debt Freedom** — debt payoff and snowball planners
- **Savings Trackers** — goal-based savings spreadsheets
- **Wedding Budget** — wedding planning and cost tracker
- **Business Tracker** — small business income/expense tracker
- **Bundles** — curated multi-product bundles with automatic pricing
  - Budget Bundle
  - Debt Freedom Bundle
  - Side Hustle Bundle
  - Complete Personal Finance Bundle

## System Components

### Core Scripts

- `betsy_builder.py` — core spreadsheet builder; generates `.xlsx` files and companion Etsy listing `.txt` files for each product
- `betsy_etsy.py` — Etsy integration layer; handles product listings and pricing logic
- `betsy_telegram_bot.py` — Telegram bot interface; accepts commands to trigger builds, list products, and manage the shop

### Output

Generated files land in `output/` with timestamped filenames:
- `betsy_<product>_<timestamp>.xlsx` — the spreadsheet file for sale
- `betsy_<product>_<timestamp>_listing.txt` — the Etsy listing title, description, and tags

Bundle outputs follow the pattern:
- `Betsy_Bundle_<BundleName>_<timestamp>.xlsx`
- `Betsy_Bundle_<BundleName>_<timestamp>_listing.txt`

## Roadmap

See `BETSY_ROADMAP.md` for planned features including automated Etsy posting, pricing tiers, and new product categories.

## Security

`.env`, `*.pem`, and `*.token` files are gitignored and must never be committed. Keep Etsy API credentials and Telegram bot tokens in `.env` only.
