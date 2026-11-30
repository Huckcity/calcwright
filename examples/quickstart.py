"""Quote calculator: an analyst's Excel model served from Python."""
import calcwright

wb = calcwright.load("pricing-model.xlsx")
for amount in (50_000, 120_000, 250_000):
    wb["Inputs!B2"] = amount
    print(amount, wb["Quote!C10"])

report = wb.verify()   # compare every formula with the value Excel saved
print(f"{report['matched']}/{report['cells']} formula cells identical to Excel")
