# sheetclaim

Verify a structured numeric claim against the original Excel cells before an agent publishes a report. The result contains a verdict, reasons and the source cells used for the value, metric, scale and reporting period. Runs locally.

```sh
pip install sheetclaim
```

For a reproducible example, download Microsoft's [FY25 Q4 financial statements](https://cdn-dynmedia-1.microsoft.com/is/content/microsoftcorp/FinancialStatementFY25q4) as `msft.xlsx`.

```python
from sheetclaim import Claim, verify

claim = Claim(sheet="Income Statements", cell="B12", metric="Total revenue",
              value=76441, unit="million", year=2025, months=12)
print(verify("msft.xlsx", claim).as_dict())
# mismatch: B6 says Three Months Ended June 30.
```

Change the period to 3 to verify the quarterly figure. The annual figure is 281724 million in F12. In the same table F28 is diluted earnings per share. Its unit is `per_share` and its annual value is 13.64. Use `metric="Earnings per share Diluted"` to include the section label.

```sh
sheetclaim msft.xlsx '{"sheet":"Income Statements","cell":"F12","metric":"Total revenue","value":281724,"unit":"million","year":2025,"months":12}'
```

Supply the number and its scale as stated in the claim. Scale names are `one`, `thousand`, `ten_thousand`, `million`, `hundred_million` and `billion`. Percent values use percentage points (12 for a 12% cell). Rates per share use `per_share`. Currency identity and exchange rates are outside this first release. Period lengths are 3, 6, 9 or 12 months. Korean unit headings such as `단위: 백만원` and period headers such as `연간` are supported. With a Korean `누적` header, `1분기`, `2분기`/`반기`, `3분기` and `4분기` identify year-to-date periods of 3, 6, 9 and 12 months. A cumulative header without a usable quarter or explicit month count is insufficient evidence; conflicting period headers remain ambiguous.

The verifier works with literal numeric cells, explicit headers and numeric years. It does not recalculate Excel formulas. For multiple tables on a sheet, pass the table bounds including the unit and period headers as `region="A4:H28"` or `--region A4:H28`. Evidence and explicit mismatches take precedence over missing attributes. Missing or ambiguous header evidence otherwise yields `insufficient`. CLI exit codes are 0 for a match, 1 for a mismatch, 3 for insufficient evidence and 2 for invalid input.

## Verify a FinSheet citation

The [runnable example](examples/finsheet_verification.py) calls FinSheet's published source function `tool_cite_cells` with an annual-revenue claim and then verifies the structured claim against the same workbook. Both example claims have a valid cell citation. The B12 claim fails because B6 says three months. The F12 claim passes with the twelve-month header in F6.

```sh
git clone https://github.com/TomaIjatomi/finsheet-agent finsheet-agent
git -C finsheet-agent checkout 2893f1c90e2340dea09f027ae60a63e78d1218ed
python -m pip install sheetclaim==0.1.0 pandas
curl -fL https://cdn-dynmedia-1.microsoft.com/is/content/microsoftcorp/FinancialStatementFY25q4 -o msft.xlsx
PYTHONPATH="$PWD/finsheet-agent/src" python examples/finsheet_verification.py msft.xlsx
```
