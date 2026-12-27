#!/usr/bin/env python3
"""Stress test: what happens to our price when loans fail together?

All loans here are SIMULATED. Scenarios, never forecasts.
Written by AI under my direction.
Run:  python3 loan_pool_stress_test_v2.py

Safe to run: it uses only Python's built-in tools. It installs nothing, does not use
the internet, and only reads the Excel file. It never changes a file.
"""
import math
import random
import re
import statistics as stats
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

# ---- Inputs: the same numbers as the Excel file ------------------------------------
CHECKOUT_LOSSES = [0.0248, 0.0118, 0.0138, 0.0171, 0.0092]  # CFPB, Dec 2025, p. 13
LOANS_FAILED = [0.0247, 0.0185, 0.0244, 0.0263, 0.0183]     # same table, 2019 to 2023
SHARE_OWNED = 0.75      # the buyer owns three of the four payments
FEE = 0.1               # cents per $1, our estimate
COST_OF_MONEY = 0.06    # a year, what Affirm pays on average
HIGHEST_PRICE = 97.1    # cents per $1, our decision
RECESSION = 2.6         # losses rise this many times
WEEKS_OUT, WEEKS_IN_YEAR = 4, 52

# ---- Inputs for the two-year test --------------------------------------------------
YEARLY_LOANS = 3_500    # $ million bought in a year: $7 billion over two years
DEAL_MONTHS = 24
MONTHS_TO_SEE = 4       # months until a batch of loans shows its losses (Excel, Monitor tab)
MONTHS_IF_SLOWER = 7    # the slower case: PayPal writes most consumer loans off at 180 days late
GOOD_TIMES, BAD_TIMES = 64.2, 10.3  # average length in months, 1945 to 2020 (NBER)

POOL_SIZE = 10_000      # loans in one pool, $100 owed on each
RUNS = 10_000           # pools that we simulate
CLAIM = 0.02            # the seller says that this share of loans fails
SAMPLE = 500            # loans that we check in the seller test
ALARM = 15              # failures in the sample that ring the alarm
SEED = 2028             # same seed, same loans, same answer
EXCEL_FILE = Path(__file__).with_name("PayPal_Loan_Model_Sliders_v4.xlsx")


def check(name, value, low, high):
    """Stop on any input that cannot be true, such as a loss of 150%."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not low <= value <= high:
        raise ValueError(f"{name} must be between {low} and {high}, not {value!r}")
    return value


# ---- The model ---------------------------------------------------------------------
def break_even(loss, rate=COST_OF_MONEY, fee=FEE):
    """Highest price, in cents per $1 owed, that still covers the cost of money."""
    check("loss", loss, 0, 1), check("rate", rate, 0, 1), check("fee", fee, 0, 100)
    return (100 - 100 * loss - fee) / (1 + rate * WEEKS_OUT / WEEKS_IN_YEAR)


def max_loss(price, rate=COST_OF_MONEY, fee=FEE):
    """The breaking point: above this loss, the price no longer covers the cost of money."""
    check("price", price, 1, 100), check("rate", rate, 0, 1), check("fee", fee, 0, 100)
    return (100 - fee - price * (1 + rate * WEEKS_OUT / WEEKS_IN_YEAR)) / 100


def count_failures(rng, loans, fail_rate):
    """Flip a weighted coin for every loan, but jump straight to the next failure."""
    failures, position = 0, 0
    while fail_rate > 0:
        position += int(math.log(1 - rng.random()) / math.log1p(-fail_rate)) + 1
        if position > loans:
            break
        failures += 1
    return failures


def simulate(average, spread, runs=RUNS, seed=SEED):
    """Return the fail rate and the sample failures of each pool.

    Each pool first draws its own fail rate, so its loans share good or bad times.
    A spread of 0 means that loans fail independently.
    """
    check("average", average, 0.0001, 0.5), check("spread", spread, 0, 0.2), check("runs", runs, 100, 1_000_000)
    rng = random.Random(seed)
    size = average * (1 - average) / spread**2 - 1 if spread else None
    if size is not None and size <= 0:
        raise ValueError("spread is too wide for this average")
    pools = []
    for _ in range(runs):
        rate = rng.betavariate(average * size, (1 - average) * size) if spread else average
        rate = min(rate, 0.999)
        pools.append((count_failures(rng, POOL_SIZE, rate) / POOL_SIZE, count_failures(rng, SAMPLE, rate)))
    return pools


def two_years(loss, can_stop, months=MONTHS_TO_SEE, runs=RUNS, seed=SEED):
    """Buy one batch of loans a month for two years. A recession can start in any month.

    Return, for each deal, the profit in $ million after the cost of money, and whether
    a recession came. With the right to stop, the buyer stops for good when a batch
    shows losses above the breaking point. That takes some months after we bought the batch.
    """
    check("loss", loss, 0, 1), check("months", months, 1, DEAL_MONTHS), check("runs", runs, 100, 1_000_000)
    rng = random.Random(seed)
    cost = HIGHEST_PRICE * (1 + COST_OF_MONEY * WEEKS_OUT / WEEKS_IN_YEAR)
    limit, batch = max_loss(HIGHEST_PRICE), YEARLY_LOANS / 12
    deals = []
    for _ in range(runs):
        recession, losses = False, []
        for _ in range(DEAL_MONTHS):
            recession = rng.random() >= 1 / BAD_TIMES if recession else rng.random() < 1 / GOOD_TIMES
            losses.append(min(1, loss * (RECESSION if recession else 1)))
        bought = DEAL_MONTHS
        if can_stop:
            bought = next((month + months for month, seen in enumerate(losses) if seen > limit), DEAL_MONTHS)
        profit = sum(batch * (100 - 100 * x - FEE - cost) / 100 for x in losses[:bought])
        deals.append((profit, max(losses) > loss))
    return deals


def alarm_share(pools):
    """How often the seller test rings."""
    return sum(found >= ALARM for _, found in pools) / len(pools)


# ---- Checks ------------------------------------------------------------------------
def excel(name):
    """Read a named cell, or a named row of cells, from the Excel file, as last saved."""
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    link = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    with zipfile.ZipFile(EXCEL_FILE) as book:
        # 1. Find where the name points, such as Model!$B$8 or Facts!$B$39:$F$39.
        workbook = ET.fromstring(book.read("xl/workbook.xml"))
        places = {item.get("name"): item.text for item in workbook.iter(main + "definedName")}
        tab, cells = places[name].replace("$", "").replace("'", "").split("!")
        # 2. Find the file that holds that tab.
        files = {item.get("Id"): item.get("Target")
                 for item in ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
        tabs = {item.get("name"): files[item.get(link)] for item in workbook.iter(main + "sheet")}
        sheet = ET.fromstring(book.read("xl/" + tabs[tab].removeprefix("/xl/")))
    # 3. Read the saved values.
    values = {cell.get("r"): cell.findtext(main + "v") for cell in sheet.iter(main + "c")}
    first, _, last = cells.partition(":")
    if not last:
        return float(values[first])
    row = first[1:]     # the named rows use one-letter columns only
    return [float(values[chr(column) + row]) for column in range(ord(first[0]), ord(last[0]) + 1)]


def rejects(function, *args):
    try:
        function(*args)
    except ValueError:
        return True
    return False


def run_checks(loss, average, spread, normal, severity):
    simulated = stats.mean(rate for rate, _ in normal)
    return {
        "Bad inputs are rejected (a loss of 150%, a negative rate, text)":
            rejects(break_even, 1.5) and rejects(break_even, loss, -0.01) and rejects(break_even, "2%"),
        "No losses, no fee, free money: the price is 100": break_even(0, 0, 0) == 100,
        "Price and breaking point undo each other": math.isclose(max_loss(break_even(loss)), loss),
        "The same seed gives the same loans":
            simulate(average, spread, 100) == simulate(average, spread, 100),
        "Simulated loans fail at the CFPB rate, within 0.05 points": abs(simulated - average) < 0.0005,
        "The spread of losses matches Excel, within 0.05 points":
            abs(stats.stdev(rate for rate, _ in normal) * severity - excel("Loss_spread")) < 0.0005,
        "The inputs are the same as in Excel":
            [CHECKOUT_LOSSES, LOANS_FAILED, SHARE_OWNED, FEE, COST_OF_MONEY, HIGHEST_PRICE,
             RECESSION, CLAIM, SAMPLE, ALARM]
            == [excel(name) for name in ("CFPB_dollars_lost", "CFPB_loans_failed", "Share_owned", "Collection_fee",
                "Cost_of_money", "Highest_price", "Recession_times", "Seller_claim", "Sample_size", "Alarm_count")],
        "The seller test rings as often as in Excel, within 1 point":
            abs(alarm_share(simulate(CLAIM, 0)) - excel("False_alarm")) < 0.01,
        "Code and Excel give the same break-even price, within 0.1 cents":
            abs(break_even(simulated * severity) - excel("Break_even_normal")) < 0.1
            and math.isclose(break_even(loss), excel("Break_even_normal"), abs_tol=0.001),
        "Two-year test: with no recession, the right to stop changes nothing":
            all([d for d in two_years(loss, True, months, 1000) if not d[1]]
                == [d for d in two_years(loss, False, runs=1000) if not d[1]]
                for months in (MONTHS_TO_SEE, MONTHS_IF_SLOWER)),
        "Two-year test: a recession comes as often as the NBER averages say, within 2 points":
            abs(stats.mean(hit for _, hit in two_years(loss, False))
                - (1 - (1 - 1 / GOOD_TIMES) ** DEAL_MONTHS)) < 0.02,
    }


# ---- Report ------------------------------------------------------------------------
def report(title, pools, severity):
    losses = sorted(rate * severity for rate, _ in pools)
    low, high = losses[len(losses) // 20], losses[-len(losses) // 20]
    limit = max_loss(HIGHEST_PRICE)
    print(f"\n{title}")
    print(f"  Average dollars lost            {stats.mean(losses):7.2%}")
    print(f"  Middle 90% of pools lose        {low:7.2%} to {high:.2%}")
    print(f"  Break-even price, same pools    {break_even(high):6.1f} to {break_even(low):.1f} cents")
    print(f"  Pools where {HIGHEST_PRICE} covers the cost of money (losses up to {limit:.2%}): "
          f"{sum(x <= limit for x in losses) / len(losses):.0%}")
    print(f"  Pools where the seller test rings (claim: {CLAIM:.0%} fail): "
          f"{alarm_share(pools):.0%}")


def report_two_years(loss):
    def money(value):
        size = f"${abs(value):.0f} million"
        return size if size == "$0 million" else ("-" if value < 0 else "+") + size

    keep, stop = two_years(loss, False), two_years(loss, True)
    slower = two_years(loss, True, MONTHS_IF_SLOWER)
    print(f"\n4. Two years of buying at {HIGHEST_PRICE} cents. Recessions start and end at random")
    print(f"  Deals that meet a recession     {stats.mean(hit for _, hit in keep):7.0%}")
    print(f"  Average profit after the cost of money   {'Must keep buying':>18}"
          f"{f'Can stop, month {MONTHS_TO_SEE}':>20}{f'Can stop, month {MONTHS_IF_SLOWER}':>20}")
    for label, test in (("All deals", lambda hit: True), ("No recession", lambda hit: not hit),
                        ("With a recession", lambda hit: hit)):
        row = [stats.mean(profit for profit, hit in deals if test(hit)) for deals in (keep, stop, slower)]
        print(f"    {label:<37}{money(row[0]):>18}{money(row[1]):>20}{money(row[2]):>20}")
    print(f"  'Can stop' means: stop for good when a batch shows losses above {max_loss(HIGHEST_PRICE):.2%}, "
          f"{MONTHS_TO_SEE} or {MONTHS_IF_SLOWER} months after we bought it")


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if not zipfile.is_zipfile(EXCEL_FILE):
        sys.exit(f"Cannot open {EXCEL_FILE.name}. Keep it in the same folder as this code, with this exact name.")
    yearly = [check("loss", x, 0, 1) / SHARE_OWNED for x in CHECKOUT_LOSSES]
    loss, average = stats.mean(yearly), stats.mean(LOANS_FAILED)
    severity = loss / average                    # dollars lost for each loan that fails
    spread = stats.stdev(yearly) / severity      # so that dollars lost vary as in Excel

    print("STRESS TEST ON SIMULATED LOANS. These are scenarios, not real-world odds.")
    print(f"{RUNS:,} pools, {POOL_SIZE:,} loans in each. Break-even at the average loss: {break_even(loss):.1f} cents")
    normal = simulate(average, spread)
    report("1. Loans fail one by one (independent)", simulate(average, 0), severity)
    report("2. Loans fail together, normal times", normal, severity)
    report(f"3. Loans fail together, recession (x{RECESSION})",
           simulate(average * RECESSION, spread * RECESSION), severity)

    report_two_years(loss)

    print("\nCHECKS")
    results = run_checks(loss, average, spread, normal, severity)
    for name, passed in results.items():
        print(f"  {'OK  ' if passed else 'FAIL'}  {name}")
    if not all(results.values()):
        sys.exit("\nA check failed. Do not use these numbers.")
    print("\nAll checks passed.")


if __name__ == "__main__":
    main()
