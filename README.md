# Excel Logical Functions and Lookups

An eight-part workbook for decisions, thresholds and employee lookups using IF, AND, VLOOKUP, INDEX/MATCH and XLOOKUP.

## Assignment files

- [Logical Functions & Lookup.xlsx](Logical%20Functions%20%26%20Lookup.xlsx)

## Work through the examples

Use a current Excel desktop version that supports XLOOKUP. Open Q1–Q8 in order.

| Sheet | Pattern | Practice |
| --- | --- | --- |
| Q1–Q3 | IF, AND, nested IF | Check scores and attendance at the thresholds and just below them. |
| Q4 | Exact VLOOKUP | Find E103. Use FALSE for an exact ID match. |
| Q5 | Approximate VLOOKUP | Keep commission thresholds sorted in ascending order. |
| Q6 | IF | Compare leave taken with the allowance. Equal usage is OK. |
| Q7 | INDEX and MATCH | Find E105 by matching the ID exactly. |
| Q8 | XLOOKUP | Find the department by employee ID. Add a missing-ID result for practice. |

## Verify the results

| Lookup | Expected saved result |
| --- | --- |
| Q4, H18 | Finance |
| Q5, F18 | 10% |
| Q7, F18 | 72,000 |
| Q8, E18 | IT |

Use the Python check to inspect the workbook from the command line.

~~~sh
python -m pip install -r requirements.txt
python check_workbook.py
~~~
