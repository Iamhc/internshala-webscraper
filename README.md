# Internshala Scraper

Scrapes Internshala internship listings (and optionally your chat messages) into Excel using Playwright.

## Setup
```bash
git clone https://github.com/Iamhc/internshala-webscraper.git
cd internshala-webscraper
python -m venv .venv
.venv\Scripts\activate          # Mac/Linux: source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

## Usage
```bash
python web-scraper.py python                  # python internships, 3 pages
python web-scraper.py web-development --pages 5
python web-scraper.py data-science --wfh      # work from home only
```

## Optional: login + messages
Create a `.env` file:
```
INTERNSHALA_EMAIL=your-email
INTERNSHALA_PASSWORD=your-password
```
Then:
```bash
python web-scraper.py --login       # once, saves session to auth.json
python web-scraper.py --messages    # exports your chats to internshala_messages.xlsx
```
