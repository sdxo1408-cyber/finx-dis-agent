<div align="center">

# FINX DIS Agent
### AI-Powered Daily Income Statement Generator for Raw Meat Businesses

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.9%2B-blue)](https://python.org)
[![Powered by Claude](https://img.shields.io/badge/Powered%20by-Claude%20AI-blueviolet)](https://openrouter.ai)

*Built by [Sahil](https://github.com/sdxo1408) for Dili Darbar Fresh, Kanpur.*

</div>

---

## The Problem

Running a raw meat business — chicken, fish, mutton — means dealing with daily stock that doesn't carry over neatly. Every morning you start with whatever's left from yesterday. Every evening you need to know exactly:

- How many kg were sold across every product and cut
- What the procurement cost was (often split across opening carry-forward stock + fresh restock at a different rate)
- What the gross and net profit looks like after expenses
- What carries forward to tomorrow's opening

**Most businesses in this space track this in a WhatsApp forward or a handwritten register.** That means:
- No consistent format from day to day
- Manual arithmetic errors
- No carry-forward discipline — yesterday's closing stock gets forgotten or miskeyed
- No audit trail or historical record
- Zero time for the owner to focus on anything else

Dedicated ERP software (Busy, TallyPrime, Vyapar) exists but is built for retail/inventory at scale. It requires:
- Significant setup time and training
- SKU-level product cataloguing
- A dedicated accountant or admin to operate
- Monthly subscription costs of ₹2,000–₹8,000+

None of it is designed for the reality of a raw meat business where the "product" is a live bird one hour and boneless cuts the next.

---

## The Solution

FINX DIS Agent is a **terminal-based AI agent** that takes your day's business data as **free-form text** — exactly how you'd describe it to an assistant — and generates a fully formatted, colour-coded **Daily Income Statement (DIS)** Excel file in seconds.

You type something like:

```
Opened with 40 birds at 1.76 kg avg, carried over 6.8 kg broiler.
Restocked 25 birds at 1.60 kg avg, Rs 120/kg.
Closing: 10 birds (1.60 avg), 6.8 kg broiler.
Fish 3 kg and mutton 2.5 kg same as yesterday.
Cash 10000, UPI 5000, delivery 11780.
Expenses: Miscellaneous 2000.
```

And it produces a clean, professional Excel sheet with:

- Complete stock movement (opening → restock → closing → sold)
- FIFO blended cost calculation for chicken sold
- Dynamic carry-forward for any number of cuts (including new ones like Drumsticks, Liver, etc.)
- Procurement cost breakdown
- Gross profit and net profit after operating expenses
- A closing stock snapshot that feeds tomorrow's sheet automatically

**No manual copy-paste. No formula errors. No forgotten carry-forwards.**

---

## How It's Different

| Feature | FINX DIS Agent | WhatsApp/Register | Tally / Vyapar |
|---|---|---|---|
| Setup time | < 5 minutes | None | Days to weeks |
| Input method | Free-form text | Manual writing | Structured form entry |
| Carry-forward automation | ✅ Automatic | ❌ Manual | Partial |
| FIFO blended cost | ✅ Built-in | ❌ Manual calc | ✅ (complex setup) |
| Dynamic new cuts | ✅ Auto-detected | ❌ | ❌ (requires SKU setup) |
| Output format | Excel (.xlsx) | None | Reports (PDF/Excel) |
| Cost | Free (API pay-as-you-go) | Free | ₹2,000–₹8,000/month |
| Built for raw meat | ✅ | N/A | ❌ Generic |
| AI parsing | ✅ | ❌ | ❌ |

---

## Target Audience

- **Raw meat shop owners** (chicken, fish, mutton, seafood) running daily operations
- **Small food processing units** tracking daily stock movement and margins
- **Delivery-first meat brands** needing a daily P&L without a full accountant
- **Any perishable goods business** where carry-forward stock and FIFO costing matters

---

## Key Benefits

**For the owner:**
- Know your exact net profit every evening in under 2 minutes
- Never lose track of carry-forward stock again
- Catch procurement cost leakages immediately
- Build a clean daily financial history without any accounting knowledge

**For the business:**
- Audit-ready Excel records going back to day one
- FIFO-accurate cost of goods sold — not guesswork
- Expense tracking with supplier due payment separation
- Extensible: new cuts (drumsticks, liver, keema) are auto-detected and persisted

---

## Project Structure

```
FINX-DIS-AGENT/
├── main.py           # Entry point — orchestrates the full workflow
├── input_parser.py   # Sends free-form text to Claude → structured JSON
├── generator.py      # Builds the Excel DIS from parsed data
├── storage.py        # Reads yesterday's closing stock from the previous sheet
├── config.py         # Environment config (API key, paths)
├── requirements.txt  # Python dependencies
├── .env.example      # Template for your API key
├── .gitignore        # Keeps secrets and data out of git
├── LICENSE           # MIT License
└── sheets/           # Generated DIS files (gitignored — your private data)
```

---

## Setup

### 1. Clone the repo

```bash
git clone https://github.com/sdxo1408/finx-dis-agent.git
cd finx-dis-agent
```

### 2. Create and activate a virtual environment

```bash
python3 -m venv venv
source venv/bin/activate        # macOS / Linux
# or: venv\Scripts\activate     # Windows
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Set up your API key

```bash
cp .env.example .env
```

Open `.env` and replace `your-openrouter-api-key-here` with your actual key from [openrouter.ai/keys](https://openrouter.ai/keys).

```
OPENROUTER_API_KEY=sk-or-v1-xxxxxxxxxxxxxxxx
```

### 5. Run the agent

```bash
python3 main.py
```

---

## Daily Usage

Run `python3 main.py` from the project folder (with venv active).

The agent will:
1. Load yesterday's closing stock automatically from the previous sheet
2. Prompt you to enter today's data as free text
3. Parse it with Claude AI → structured data
4. Ask for a rate if any new cut is detected (saved to `custom_rates.json` for future days)
5. Generate the Excel DIS and auto-open it

Type `END` on a new line when you've finished entering your data.

---

## Excel Sheet Sections

| Section | Content |
|---|---|
| A | Chicken stock movement — opening, carry-forwards, restock, closing, sold |
| B | Fish & mutton stock movement |
| C | Total procurement cost, sold cost, closing stock value |
| D | Daily expenses (with supplier due payment separation) |
| E | Day-end summary — revenue, gross profit, net profit |
| F | Closing stock snapshot (hardcoded values — feeds tomorrow's opening) |

**Colour coding:**
- 🔵 Blue text — hardcoded input values
- ⚫ Black text — Excel formulas
- 🟢 Green rows — sold / consumed today
- 🔵 Blue rows — totals and subtotals

---

## Dynamic Cut Support

The agent handles any chicken cut beyond the standard five (Whole Birds, Boneless, Bones & Paws, Wings, Full Broiler). If you mention "10 kg drumsticks closing" in your input:

- The parser auto-detects it as an extra cut
- You are asked for the procurement rate once
- The rate is saved to `custom_rates.json`
- From the next day, the cut carries forward automatically — opening stock in Section A, closing in Section F
- FIFO cost pool includes it

---

## Security

- Your OpenRouter API key lives only in `.env` — never committed to git
- Generated Excel sheets (which contain real business data) are gitignored
- `custom_rates.json` is gitignored
- No external data transmission beyond the OpenRouter API call for parsing

---

## License

MIT License — see [LICENSE](LICENSE) for full terms.

Copyright © 2026 Sahil (sd.xo). All rights reserved.

---

## Acknowledgements

Built on top of [OpenRouter](https://openrouter.ai) · [Claude](https://anthropic.com) · [openpyxl](https://openpyxl.readthedocs.io) · [python-dotenv](https://github.com/theskumar/python-dotenv)
