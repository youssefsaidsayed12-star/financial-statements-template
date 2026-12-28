# Financial Statements Template

A ready-made financial statements template: Income Statement + Balance Sheet
+ Cash Flow Statement. One Python file generates a formatted Excel file,
and all totals are calculated automatically with formulas.

## What you need
- Python
- The openpyxl library, install it with one command:
  pip install openpyxl

## How to use it

1. Open the template.py file
2. Change the company name in this line:
   ws["A1"] = "[Company Name] - Reported Financial Data"
3. Change the years in the YEARS line if you want, for example:
   YEARS = ["2021", "2022", "2023", "2024", "2025"]
4. Put your numbers instead of the word None.
   Every line looks like this:
   ("Net sales (Revenue)", None, None, None, None, None)
   The five values are the five years, in order.
   So if your sales are 100 in year one and 120 in year two:
   ("Net sales (Revenue)", 100, 120, None, None, None)
5. Run the code. It will create a file called
   financial_statements_template.xlsx

## Watch out for 3 things

1. Expenses are entered as negative numbers.
   Cost of sales, expenses, and taxes should be negative.
2. Do not type anything in the total rows.
   Rows like Gross profit and Total assets are calculated automatically.
   Leave them as None.
3. If an item does not apply to you, leave it as None.
   It will show as zero and will not break anything.

## How do you know your numbers are correct?

Look at the Balance Sheet Check row at the top of the file.
- OK in green: your balance sheet balances.
- ERROR in red: a number is wrong, check your balance sheet figures.

## Want to add or remove an item?

Add a new line in the list in the same format,
but do not rename the total rows, because the formulas are linked to them by name.
