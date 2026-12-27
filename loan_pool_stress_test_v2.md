# The stress test, in plain words

**The picture:** a roof can survive one leak. The question here is what happens when every room leaks in the same storm.

The Excel file finds the price at the *average* loss. This code asks a harder question: what if many loans fail **together**?

> **All loans here are simulated.** These are scenarios, not real-world odds. AI wrote this code under my direction, and a separate AI session reviewed the first version. The two-year test is newer. Any AI can miss a mistake that another AI made.

## What it found

The code makes 10,000 pools, with 10,000 loans in each pool.

| Scenario | Average dollars lost | Middle 90% of pools lose | Pools where 97.1 cents covers the cost of money |
|---|---|---|---|
| 1. Loans fail one by one | 2.05% | 1.83% to 2.27% | 99% |
| 2. Loans fail together, normal times | 2.04% | 0.89% to 3.54% | 69% |
| 3. Loans fail together, recession | 5.31% | 2.32% to 9.21% | 5% |

**What it means:** scenarios 1 and 2 have the same average loss, but very different risk. A bigger pool protects a buyer from bad luck. It does not protect a buyer from a bad economy. That is why the right to stop buying matters.

## What the right to stop is worth

The code also plays out the full two-year deal 10,000 times. A recession can start in any month. All results are the average profit at 97.1 cents, after the cost of money.

| Deals | The buyer must keep buying | Can stop, losses show at month 4 | Can stop, losses show at month 7 |
|---|---|---|---|
| All deals | about $0 | +$9 million | +$5 million |
| No recession | +$21 million | +$21 million | +$21 million |
| With a recession (31% of deals) | -$48 million | -$18 million | -$31 million |

**What it means:** the right to stop does not prevent a loss. It makes the loss much smaller. The buyer still loses, because a batch of loans needs about four months to show its losses, and the buyer keeps buying during that time.

**Why month 7 is there:** four months is the main case. It comes from Affirm's chart, and Affirm writes loans off at 120 days late. PayPal writes most consumer loans off at 180 days, so its losses can show near month seven. A slower signal costs more. That is why we ask for monthly reports with late payments.

**How it works:** the buyer buys $292 million of loans each month, which is $7 billion over two years. Good times last 64.2 months on average, and recessions last 10.3 months. These are the averages from 1945 to 2020 (NBER). Losses rise 2.6 times in a recession. With the right to stop, the buyer stops for good when a batch shows losses above 2.35%, four months after buying it (or seven, in the slower case).

## How it works

1. **Start with the Excel numbers.** The code uses the same loss data, fee and cost of money (6%, what Affirm pays on average).
2. **Give each pool its own luck.** Each pool draws its own fail rate from a beta curve, which is a curve that stays between 0% and 100%. The average is 2.24% and the spread is 0.88 points. Every loan in the pool then shares that rate. This is how loans fail together.
3. **Flip a weighted coin for each loan.** Count the loans that fail.
4. **Turn failures into dollars.** On average, dollars lost are 91% of loans failed (2.05% ÷ 2.24%). The code holds that share fixed. By year, it ran from 67% to 134%.
5. **Compare with the breaking point.** At 97.1 cents, losses above 2.35% no longer cover the cost of money.
6. **Repeat for a recession.** The average and the spread both grow 2.6 times.

## Three numbers that look alike

| Name | Number | What it counts |
|---|---|---|
| Pool size | 10,000 | Loans in one pool |
| Runs | 10,000 | Pools that we simulate |
| Sample | 500 | Loans that we check in the seller test |

More runs make our picture sharper. They do not make the deal safer.

## The seller test, when loans fail together

The seller claims that 2% of loans fail. The alarm rings at 15 failures or more in a sample of 500.

| Scenario | How often the alarm rings |
|---|---|
| 1. Loans fail one by one | 15% |
| 2. Loans fail together, normal times | 24% |
| 3. Loans fail together, recession | 89% |

The Excel file shows 8% false alarms when the claim is exactly true. The first number here is higher because these loans fail at the CFPB average, 2.24%, and not at the claimed 2%. Simulated results can be off by about a point.

## How the code checks itself

It prints OK or FAIL for each check. If one check fails, it stops and says not to use the numbers.

- It rejects bad inputs, such as a loss of 150%.
- With no losses, no fee and free money, the price must be 100 cents.
- The price and the breaking point must undo each other.
- The same seed must give the same loans, so anyone gets the same answer.
- The simulated loans must fail at the CFPB rate, and dollars lost must vary as much as in Excel.
- Every shared input must equal its cell in the Excel file.
- The seller test must ring as often as in Excel, within 1 point.
- The break-even price must match the Excel file.
- In the two-year test, the right to stop must change nothing when no recession comes.
- Recessions must come as often as the NBER averages say, within 2 points.

If you change a yellow cell in Excel, the code can say FAIL. That is correct. The two files no longer agree. The tables above come from a real run, and the code does not test each line of them.

## What it cannot tell you

- **When the next recession comes.** The two-year test uses past averages. It does not predict one.
- **How the real contract works.** We do not know if the buyer can stop. We assume a clean stop, with no fee.
- **How PayPal's own loans behave.** The loss data covers six lenders together, for only five years.
- **The exact link between loans.** The spread comes from five yearly numbers. That is a small sample.
- **How much of the swing comes from failed loans.** We set the spread at 0.88 points so that dollars lost vary as in Excel. The CFPB's failed-loan rates vary less, 0.38 points. With 0.38, the alarm would ring about 19% of the time in normal times and 99% in a recession.

## How to run it

Keep the code and `PayPal_Loan_Model_Sliders_v4.xlsx` in the same folder. Then run `python3 loan_pool_stress_test_v2.py`. It takes a few seconds.

**Is it safe to run?** Yes. It uses only Python's built-in tools. It installs nothing and does not use the internet. It only reads the Excel file, and it never changes a file.
