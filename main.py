import os
import json
import subprocess
import sys
from input_parser import parse_input
from storage import get_yesterday_closing
from generator import generate_dis
from config import CUSTOM_RATES_FILE


def load_custom_rates():
    """Load saved rates for extra cuts from custom_rates.json."""
    if os.path.exists(CUSTOM_RATES_FILE):
        with open(CUSTOM_RATES_FILE, "r") as f:
            return json.load(f)
    return {}


def save_custom_rates(rates):
    """Persist rates for extra cuts to custom_rates.json."""
    with open(CUSTOM_RATES_FILE, "w") as f:
        json.dump(rates, f, indent=2)


def resolve_extra_cut_rates(data, custom_rates):
    """
    For any extra cut in parsed data that has no rate, check custom_rates.json
    first. If still missing, prompt Sahil and save the answer for future days.
    Returns data with rates filled in.
    """
    extra_cuts = data["chicken"].get("extra_cuts", [])
    if not extra_cuts:
        return data

    updated = False
    for cut in extra_cuts:
        if cut.get("rate", 0) == 0:
            label = cut["label"]
            if label in custom_rates:
                cut["rate"] = custom_rates[label]
                print(f"   ✅ Rate for '{label}': ₹{cut['rate']}/kg (from saved rates)")
            else:
                # Ask Sahil
                print(f"\n⚠️  New cut detected: '{label}'")
                while True:
                    try:
                        rate = float(input(f"   Enter procurement rate for '{label}' (₹/kg): ₹"))
                        if rate > 0:
                            break
                        print("   Rate must be greater than 0. Try again.")
                    except ValueError:
                        print("   Please enter a valid number.")
                cut["rate"] = rate
                custom_rates[label] = rate
                updated = True
                print(f"   ✅ Rate ₹{rate}/kg saved for future use.")

    if updated:
        save_custom_rates(custom_rates)
        print(f"   💾 Rates saved to custom_rates.json")

    data["chicken"]["extra_cuts"] = extra_cuts
    return data


def main():
    print("\n" + "="*55)
    print("   DILI DARBAR FRESH — Daily Income Statement Agent")
    print("="*55)

    # ── Step 1: Load saved custom rates ───────────────────────────
    custom_rates = load_custom_rates()

    # ── Step 2: Check yesterday's closing stock ────────────────────
    print("\n📂 Checking yesterday's closing stock...")
    yesterday = get_yesterday_closing()
    if yesterday:
        print(f"\n   {len(yesterday)} item(s) carried forward from yesterday.")
    else:
        print("   No previous sheet found. Starting fresh.")

    # ── Step 3: Take today's input ─────────────────────────────────
    print("\n" + "-"*55)
    print("📝 Enter today's data as free text.")
    print("   Include: opening stock, restock, closing stock,")
    print("   fish, mutton, revenue, expenses.")
    print("   Type END on a new line when done.")
    print("-"*55 + "\n")

    lines = []
    while True:
        line = input()
        if line.strip().upper() == "END":
            break
        lines.append(line)

    user_input = "\n".join(lines)

    if not user_input.strip():
        print("❌ No input provided. Exiting.")
        sys.exit(1)

    # ── Step 4: Parse input via Claude ─────────────────────────────
    print("\n⏳ Parsing your input with Claude...")
    try:
        data = parse_input(user_input)
        print("✅ Parsed successfully.")
        print(f"   Date    : {data['date']}")
        print(f"   Chicken : {data['chicken']['opening_pcs']} pcs opening, "
              f"{data['chicken']['restock_pcs']} pcs restock")
        total_rev = (data['revenue']['cash'] +
                     data['revenue']['delivery'] +
                     data['revenue']['upi'])
        print(f"   Revenue : ₹{total_rev:,}")
        extra = data['chicken'].get('extra_cuts', [])
        if extra:
            print(f"   Extra cuts detected: {[e['label'] for e in extra]}")
    except Exception as e:
        print(f"❌ Parsing failed: {e}")
        sys.exit(1)

    # ── Step 5: Resolve rates for any new extra cuts ───────────────
    if data["chicken"].get("extra_cuts"):
        print("\n🔍 Checking rates for extra cuts...")
        data = resolve_extra_cut_rates(data, custom_rates)

    # ── Step 6: Inject yesterday's closing ─────────────────────────
    if yesterday:
        print("\n🔄 Injecting yesterday's closing as today's opening...")
        data["yesterday_closing"] = yesterday

    # ── Step 7: Generate the Excel sheet ───────────────────────────
    print("\n⏳ Generating Excel sheet...")
    try:
        filepath = generate_dis(data, yesterday)
    except Exception as e:
        print(f"❌ Generation failed: {e}")
        sys.exit(1)

    # ── Step 8: Auto-open the file ─────────────────────────────────
    print("\n📊 Opening your DIS sheet...")
    try:
        if sys.platform == "darwin":
            subprocess.run(["open", filepath])
        elif sys.platform == "win32":
            os.startfile(filepath)
        else:
            subprocess.run(["xdg-open", filepath])
    except Exception:
        print(f"   Could not auto-open. Find it at: {filepath}")

    print("\n" + "="*55)
    print("   ✅ Done! Have a great evening, Sahil.")
    print("="*55 + "\n")


if __name__ == "__main__":
    main()
