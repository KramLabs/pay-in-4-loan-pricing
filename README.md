# Would I buy PayPal's Pay in 4 loans, and at what price?

In September 2025, Blue Owl funds agreed to buy up to about $7 billion of PayPal's US Pay in 4 loans. The price is not public. So I worked out what I would pay.

## My answer

**I would pay up to 97.1 cents for each $1 owed. I would stop buying when expected losses pass 2.35%.**

At normal losses of about 2.05%, that price earns about 10% a year before the cost of money. The biggest risk is a recession, when many loans fail together.

## The files

| File | What it is |
|---|---|
| [Memo](PayPal_Loan_Memo.pdf) | The answer, the risks and every source, in two pages. **Start here.** |
| [Flow chart](PayPal_Loan_Flow_Chart.pdf) | How I worked with AI, step by step |
| [Excel model](PayPal_Loan_Model_Sliders_v4.xlsx) | The math, with sliders. Click the download button to open it in Excel. |
| [Stress test, in plain words](loan_pool_stress_test_v2.md) | What happens when loans fail together |
| [Stress test code](loan_pool_stress_test_v2.py) | The Python code behind it |

## Run the code

You need Python 3.9 or newer. Keep the code and the Excel file in the same folder. Then run:

```
python3 loan_pool_stress_test_v2.py
```

It installs nothing, does not use the internet, and never changes a file.

## How I made it

AI did the heavy lifting: it built the model, wrote the code and drafted the memo. I made the decisions. All sources are public.

This is an independent learning exercise. It is not connected to PayPal or Blue Owl, and it is not investment advice. The results are scenarios, not forecasts.
