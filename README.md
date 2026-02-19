# CME / NYMEX Crude Oil (CL) Holiday Calendar Generator – Excel Add-In (.xlam)

Excel VBA add-in that provides a deterministic holiday calendar for **CME/NYMEX Crude Oil (CL)**, including observed-date adjustments and conditional early-close days.

The add-in exposes a single worksheet function:

    CrudeOilHoliday(HolidayNumber, Year)

It returns either:

- A valid Excel `Date`
- An Excel error value (`#N/A`, `#VALUE!`, `#NUM!`)

---

## Purpose

This library provides a rule-based implementation of the CME holiday calendar for NYMEX Crude Oil (CL), covering:

- Full exchange holidays
- Observed date adjustments (Saturday/Friday, Sunday/Monday logic)
- Conditional early-close days
- Juneteenth (from 2022 onward)

It is designed for:

- Backtesting
- Trading calendar filtering
- Data cleaning
- Strategy validation
- Deterministic calendar generation (no external data dependency)

---

## Coverage

Validated against official CME holiday calendars for:

**Years: 2007–2026**

### Result of comparison

- All major full-close holidays match CME historical calendar.
- Observed-date logic is historically consistent.
- No structural deviations detected in the tested range.

---

## Function Reference

### CrudeOilHoliday(HolidayNumber, Year)

| HolidayNumber | Holiday |
|---------------|----------|
| 1 | New Year's Day |
| 2 | Martin Luther King Jr. Day (3rd Monday of January) |
| 3 | Presidents Day (3rd Monday of February) |
| 4 | Good Friday (Easter − 2 days) |
| 5 | Memorial Day (Last Monday of May) |
| 6 | Juneteenth (June 19, Year ≥ 2022) |
| 7 | Day Before Independence Day (conditional early close) |
| 8 | Independence Day |
| 9 | Labor Day (1st Monday of September) |
| 10 | Thanksgiving (4th Thursday of November) |
| 11 | Day After Thanksgiving |
| 12 | Christmas Eve (conditional early close) |
| 13 | Christmas Day |
| 14 | New Year's Eve (conditional early close) |

---

## Observed-Date Rules Implemented

### Fixed-Date Holidays (Observed)

If holiday falls on:

- Saturday → Observed Friday  
- Sunday → Observed Monday  

Applies to:

- New Year’s Day
- Juneteenth
- Independence Day
- Christmas Day

---

### Conditional Early-Close Logic

Some holidays are modeled as separate entries to reproduce CME behavior:

- **Independence Day**
  - (7) Day Before Independence Day  
  - (8) Independence Day  

- **Christmas**
  - (12) Christmas Eve  
  - (13) Christmas Day  

- **New Year**
  - (14) New Year's Eve  
  - (1) New Year's Day  

If early close does not apply → function returns `#N/A`.

---

## Error Handling

| Error | Meaning |
|--------|---------|
| `#NUM!` | Year outside Excel date range (1900–9999) |
| `#VALUE!` | Invalid HolidayNumber |
| `#N/A` | Holiday does not apply in that year |

---

## Implementation Details

### Core Components

- Easter calculation via Meeus algorithm
- Generic `weekdayDate()` engine for nth weekday logic
- Deterministic rule-based modeling
- Modular private holiday functions
- Public dispatcher function

No external API calls.  
No dependency on live CME feeds.  
Fully deterministic.

---

## Validation Notes

For 2007–2026:

- Full-close holidays: 100% alignment with CME calendar
- Observed logic: correct
- Juneteenth implementation: correct from 2022 onward
- Good Friday calculation: correct
- No historical mismatches detected

---

## Important Disclaimer

This library models historical CME holiday rules as deterministic logic.

CME may:

- Modify early-close times
- Change trading session structure
- Introduce new holidays

Always verify against official CME publications for forward-looking production systems.

---

## Example Usage

    =CrudeOilHoliday(13, 2021)

Returns:

    24-Dec-2021

Because December 25, 2021 fell on Saturday (observed Friday).

---

    =CrudeOilHoliday(6, 2023)

Returns:

    19-Jun-2023

Juneteenth (Monday, no adjustment needed).

---

## Recommended Use Cases

- Quant research
- NinjaTrader / NT8 integration
- Data preprocessing pipelines
- Backtesting frameworks
- Energy derivatives analytics

---

## License

MIT License

Copyright (c) 2026

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
