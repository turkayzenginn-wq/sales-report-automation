"""Generate a realistic sample sales dataset (fictional coffee chain) as an Excel file.

Usage:
    python generate_sample_data.py --output sample_sales.xlsx
"""
import argparse
from datetime import date, timedelta

import numpy as np
import pandas as pd

STORES = {"Downtown": 1.25, "Harbor": 1.0, "University": 0.85}
PRODUCTS = {
    # name: (category, unit price, base daily units)
    "Espresso": ("Coffee", 2.80, 40),
    "Cappuccino": ("Coffee", 3.60, 55),
    "Latte": ("Coffee", 3.90, 60),
    "Cold Brew": ("Coffee", 4.20, 25),
    "Green Tea": ("Tea", 2.90, 15),
    "Chai Latte": ("Tea", 3.80, 18),
    "Croissant": ("Bakery", 2.50, 30),
    "Blueberry Muffin": ("Bakery", 2.70, 22),
    "Bagel Sandwich": ("Food", 5.90, 20),
}


def generate(year: int = 2026, seed: int = 42) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    rows = []
    day = date(year, 1, 1)
    while day.year == year:
        month = day.month
        weekend = day.weekday() >= 5
        # Seasonality: cold drinks peak in summer, hot drinks in winter
        summer = np.sin((month - 4) / 12 * 2 * np.pi)  # ~+1 in Jul, ~-1 in Jan
        growth = 1 + 0.015 * (month - 1)  # slow growth through the year
        for store, store_factor in STORES.items():
            student_factor = 0.6 if (store == "University" and month in (7, 8)) else 1.0
            for product, (category, price, base) in PRODUCTS.items():
                season = 1 + 0.45 * summer if product == "Cold Brew" else 1 - 0.12 * summer
                weekday_factor = 1.15 if (weekend and category in ("Bakery", "Food")) else 1.0
                mean = base * store_factor * season * growth * weekday_factor * student_factor
                units = int(rng.poisson(max(mean, 0.1)))
                if units == 0:
                    continue
                discount = 0.10 if rng.random() < 0.05 else 0.0
                rows.append(
                    {
                        "Date": day,
                        "Store": store,
                        "Product": product,
                        "Category": category,
                        "Units": units,
                        "Unit Price": price,
                        "Discount": discount,
                        "Revenue": round(units * price * (1 - discount), 2),
                    }
                )
        day += timedelta(days=1)
    return pd.DataFrame(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", default="sample_sales.xlsx")
    parser.add_argument("--year", type=int, default=2026)
    args = parser.parse_args()
    df = generate(args.year)
    df.to_excel(args.output, index=False, sheet_name="Sales")
    print(f"Wrote {len(df):,} rows to {args.output}")


if __name__ == "__main__":
    main()
