# CME / NYMEX Crude Oil (CL) Holiday Calendar Generator – Excel Add-In (.xlam)

## What This Repository Does (In One Sentence)

Provides a deterministic Excel function that returns official CME/NYMEX CL holiday dates for any given year.

## Purpose

Provides a deterministic, rule-based implementation of the CME holiday calendar for NYMEX Crude Oil (CL), covering:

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

## Contents

This repository contains:

- A production-ready **Excel Add-In (.xlam)**
- A companion **Excel Macro-Enabled Workbook (.xlsm)** used for development and validation

The `.xlsm` workbook serves as the controlled environment where the VBA logic can be reviewed, adjusted, tested, and then exported to a customized Add-In.

It includes three worksheets:

- `help` – In-Excel user documentation generated from a custom Ribbon button located in the far-right Ribbon tab (“Custom Tools Documentation”).
- `rules` – Summary of the interpreted CME holiday rules applied to CL.
- `test` – Validation sheet computing all 14 full and early-close holidays for 2007–2026.


## Function

The Add-In exposes a single worksheet function:

    CrudeOilHoliday(HolidayNumber, Year)

It returns either:

- A valid Excel `Date`
- An Excel error value (`#N/A`, `#VALUE!`, `#NUM!`)

### Function Parameters

#### **Year**
Four-digit integer in the range 1900–9999.

#### **HolidayNumber**
Integer in the range 1–14 identifying the holiday, as defined below.

| HolidayNumber | Holiday |
|---------------|----------|
| 1  | New Year's Day |
| 2  | Martin Luther King Jr. Day (3rd Monday of January) |
| 3  | Presidents Day (3rd Monday of February) |
| 4  | Good Friday (Easter − 2 days) |
| 5  | Memorial Day (Last Monday of May) |
| 6  | Juneteenth (June 19, Year ≥ 2022) |
| 7  | Day Before Independence Day (conditional early close) |
| 8  | Independence Day (July 4, observed rule applied) |
| 9  | Labor Day (1st Monday of September) |
| 10 | Thanksgiving (4th Thursday of November) |
| 11 | Day After Thanksgiving |
| 12 | Christmas Eve (conditional early close) |
| 13 | Christmas Day (December 25, observed rule applied) |
| 14 | New Year's Eve (conditional early close) |


## Design Philosophy

The separation between the execution layer (.xlam) and the development/validation layer (.xlsm) ensures transparent rule interpretation, controlled adjustments, and reproducible results.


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

### Complete Set of Rules Applied  

![Set of Rules](images/rules.png)

The figure above shows the rules implemented in the VBA code for each holiday.


## Error Handling

| Error | Meaning |
|--------|---------|
| `#NUM!` | Year outside Excel date range (1900–9999) |
| `#VALUE!` | Invalid HolidayNumber |
| `#N/A` | Holiday does not apply in that year |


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


## Test and validation

Validated against official CME holiday calendars for the period 2007–2026.

![Holiday validation result](images/test.png)

The figure above displays the holiday dates produced by the Add-In for the 2007–2026 period. This dataset serves as the basis for subsequent manual validation against the official CME holiday schedules.

### Result of comparison

- All major full-close holidays match CME historical calendar.
- Conditional early-close days match CME historical calendar.
- Observed-date logic is historically consistent.
- No historical mismatches detected.
- No structural deviations detected in the tested range.


## Important Disclaimer

This library models historical CME holiday rules as deterministic logic.

CME may:

- Modify early-close times
- Change trading session structure
- Introduce new holidays

Always verify against official CME publications for forward-looking production systems.


## Example Usage

### Example 1 – Christmas Day (Observed Rule)

```excel
=CrudeOilHoliday(13, 2021)
```

**Parameters**

- `13` → Christmas Day  
- `2021` → Target year  

**Returns**

```
24-Dec-2021
```

**Explanation**

In 2021, December 25 fell on a Saturday.  
According to the CME observed-holiday rule implemented in the function:

- If the holiday falls on Saturday → it is observed on the previous Friday.

Therefore, Christmas Day was officially observed on **Friday, December 24, 2021**, and that is the value returned by the function.


### Example 2 – Juneteenth (No Adjustment Required)

```excel
=CrudeOilHoliday(6, 2023)
```

**Parameters**

- `6` → Juneteenth  
- `2023` → Target year  

**Returns**

```
19-Jun-2023
```

**Explanation**

Juneteenth is defined as June 19 (for years ≥ 2022).

In 2023, June 19 fell on a Monday.  
Since it did not fall on a weekend, no observed-date adjustment was required.

The function therefore returns the actual calendar date:

**Monday, June 19, 2023**


## Recommended Use Cases

- Quant research
- NinjaTrader / NT8 integration
- Data preprocessing pipelines
- Backtesting frameworks
- Energy derivatives analytics


## Code

Below is the full VBA implementation of the CME CL holiday calendar generator:

```vba
' General helper functions ====================================================
Private Function easterSunday(ByVal yyyy As Long) As Date
    
    Dim a As Long, b As Long, c As Long
    Dim d As Long, e As Long, f As Long
    Dim g As Long, h As Long, i As Long
    Dim k As Long, l As Long, m As Long
    Dim month As Long, day As Long
    
    a = yyyy Mod 19
    b = yyyy \ 100
    c = yyyy Mod 100
    d = b \ 4
    e = b Mod 4
    f = (b + 8) \ 25
    g = (b - f + 1) \ 3
    h = (19 * a + b - d - g + 15) Mod 30
    i = c \ 4
    k = c Mod 4
    l = (32 + 2 * e + 2 * i - h - k) Mod 7
    m = (a + 11 * h + 22 * l) \ 451
    
    month = (h + l - 7 * m + 114) \ 31
    day = ((h + l - 7 * m + 114) Mod 31) + 1
    
    easterSunday = DateSerial(yyyy, month, day)
    
End Function

Private Function weekdayDate(ByVal yyyy As Long, ByVal mm As Long, ByVal dddd As String, ByVal pos As String) As Variant
' -------------------------------------------------------------------------
' Function: weekdayDate
'
' Description:
'   Returns the date corresponding to a specific occurrence of a weekday
'   within a given month and year.
'
' Parameters:
'   yyyy (Long)  - Four-digit year.
'   mm   (Long)  - Month number (1–12).
'   dddd (String)- Weekday name in English ("monday" to "friday").
'   pos  (String)- Ordinal position within the month:
'                  "1st", "2nd", "3rd", "4th", "5th", "last".
'
' Returns:
'   Variant
'     - A Date value if the requested occurrence exists.
'     - CVErr(xlErrValue) if inputs are invalid.
'     - CVErr(xlErrNA) if the requested occurrence does not exist
'       (e.g., 5th weekday not present in that month).
'
' Notes:
'   - Weekday calculation assumes vbMonday as the first day of the week.
'   - Only Monday through Friday are supported.
' -------------------------------------------------------------------------

    Dim targetWeekday As Long
    Dim firstDay As Date
    Dim firstMatch As Date
    Dim resultDate As Date
    Dim offset As Long
    
    ' Map weekday string
    Select Case LCase(dddd)
        Case "monday":    targetWeekday = 1
        Case "tuesday":   targetWeekday = 2
        Case "wednesday": targetWeekday = 3
        Case "thursday":  targetWeekday = 4
        Case "friday":    targetWeekday = 5
        Case Else
            weekdayDate = CVErr(xlErrValue)
            Exit Function
    End Select
    
    firstDay = DateSerial(yyyy, mm, 1)
    
    ' Find first occurrence of that weekday in month
    offset = (targetWeekday - Weekday(firstDay, vbMonday) + 7) Mod 7
    firstMatch = firstDay + offset
    
    Select Case LCase(pos)
    
        Case "1st": resultDate = firstMatch
        Case "2nd": resultDate = firstMatch + 7
        Case "3rd": resultDate = firstMatch + 14
        Case "4th": resultDate = firstMatch + 21
        Case "5th": resultDate = firstMatch + 28
        
        Case "last"
            Dim lastDay As Date
            lastDay = DateSerial(yyyy, mm + 1, 0)
            offset = (Weekday(lastDay, vbMonday) - targetWeekday + 7) Mod 7
            resultDate = lastDay - offset
            
        Case Else
            weekdayDate = CVErr(xlErrValue)
            Exit Function
    End Select
    
    ' Validate month (important for 5th)
    If month(resultDate) <> mm Then
        weekdayDate = CVErr(xlErrNA)
    Else
        weekdayDate = resultDate
    End If
    
End Function
' =============================================================================

' Holiday helper functions ====================================================
Private Function goodFriday(ByVal yyyy As Long) As Date
    
    goodFriday = easterSunday(yyyy) - 2
    
End Function

Private Function newYearsDay(ByVal yyyy As Long) As Date
    
    Dim d As Date
    d = DateSerial(yyyy, 1, 1)
    
    Select Case Weekday(d, vbMonday)
        Case 6 ' Saturday
            newYearsDay = d - 1
        Case 7 ' Sunday
            newYearsDay = d + 1
        Case Else
            newYearsDay = d
    End Select
    
End Function

Private Function juneteenth(ByVal yyyy As Long) As Variant
    
    If yyyy < 2022 Then
        juneteenth = CVErr(xlErrNA)
        Exit Function
    End If
    
    Dim d As Date
    d = DateSerial(yyyy, 6, 19)
    
    Select Case Weekday(d, vbMonday)
        Case 6 ' Saturday
            juneteenth = d - 1
        Case 7 ' Sunday
            juneteenth = d + 1
        Case Else
            juneteenth = d
    End Select
    
End Function

Private Function dayBeforeIndepDay(ByVal yyyy As Long) As Variant
    
    Dim d As Date
    'Independence day
    d = DateSerial(yyyy, 7, 4)
    
    Select Case Weekday(d, vbMonday)
        Case 2 To 5 ' Tuesday to Friday
            dayBeforeIndepDay = DateSerial(yyyy, 7, 3)
        Case 7 ' Sunday
            dayBeforeIndepDay = DateSerial(yyyy, 7, 2)
        Case Else ' Monday or Saturday
            dayBeforeIndepDay = CVErr(xlErrNA)
    End Select
    
End Function

Private Function independenceDay(ByVal yyyy As Long) As Date
    
    Dim d As Date
    d = DateSerial(yyyy, 7, 4)
    
    Select Case Weekday(d, vbMonday)
        Case 6 ' Saturday
            independenceDay = d - 1
        Case 7 ' Sunday
            independenceDay = d + 1
        Case Else
            independenceDay = d
    End Select
    
End Function

Private Function christmasEve(ByVal yyyy As Long) As Variant
        
    Dim d As Date
    'Christmas Day
    d = DateSerial(yyyy, 12, 25)
    
    Select Case Weekday(d, vbMonday)
        Case 2 To 5 ' Tuesday to Friday
            christmasEve = DateSerial(yyyy, 12, 24)
        Case 7 ' Sunday
            christmasEve = DateSerial(yyyy, 12, 23)
        Case Else ' Monday or Saturday
            christmasEve = CVErr(xlErrNA)
    End Select
    
End Function

Private Function christmasDay(ByVal yyyy As Long) As Date
    
    Dim d As Date
    d = DateSerial(yyyy, 12, 25)
    
    Select Case Weekday(d, vbMonday)
        Case 6 ' Saturday
            christmasDay = d - 1
        Case 7 ' Sunday
            christmasDay = d + 1
        Case Else
            christmasDay = d
    End Select
    
End Function

Private Function newYearsEve(ByVal yyyy As Long) As Variant
        
    Dim d As Date
    'New Year's Date
    d = DateSerial((yyyy + 1), 1, 1)
    
    Select Case Weekday(d, vbMonday)
        Case 2 To 5 ' Tuesday to Friday
            newYearsEve = DateSerial(yyyy, 12, 31)
        Case 7 ' Sunday
            newYearsEve = DateSerial(yyyy, 12, 30)
        Case Else ' Monday or Saturday
            newYearsEve = CVErr(xlErrNA)
    End Select
    
End Function

Private Function martinLutherKing(ByVal yyyy As Long) As Variant
    
    martinLutherKing = weekdayDate(yyyy, 1, "monday", "3rd")
    
End Function

Private Function presidentsDay(ByVal yyyy As Long) As Variant
    
    presidentsDay = weekdayDate(yyyy, 2, "monday", "3rd")
    
End Function

Private Function memorialDay(ByVal yyyy As Long) As Variant
    
    memorialDay = weekdayDate(yyyy, 5, "monday", "last")
    
End Function

Private Function laborDay(ByVal yyyy As Long) As Variant
    
    laborDay = weekdayDate(yyyy, 9, "monday", "1st")
    
End Function

Private Function thanksgiving(ByVal yyyy As Long) As Variant
    
    thanksgiving = weekdayDate(yyyy, 11, "thursday", "4th")
    
End Function

Private Function dayAfterThanksgiving(ByVal yyyy As Long) As Variant

    Dim t As Variant
    t = thanksgiving(yyyy)

    If IsError(t) Then
        dayAfterThanksgiving = t
    Else
        dayAfterThanksgiving = t + 1
    End If

End Function
' =============================================================================

Public Function CrudeOilHoliday(ByVal holidayNumber As Long, ByVal yyyy As Long) As Variant

    ' Year range validation (Excel Date safe range)
    If yyyy < 1900 Or yyyy > 9999 Then
        CrudeOilHoliday = CVErr(xlErrNum)
        Exit Function
    End If
    
    Select Case holidayNumber
        
        Case 1
            CrudeOilHoliday = newYearsDay(yyyy)
            
        Case 2
            CrudeOilHoliday = martinLutherKing(yyyy)
            
        Case 3
            CrudeOilHoliday = presidentsDay(yyyy)
            
        Case 4
            CrudeOilHoliday = goodFriday(yyyy)
            
        Case 5
            CrudeOilHoliday = memorialDay(yyyy)
            
        Case 6
            CrudeOilHoliday = juneteenth(yyyy)
            
        Case 7
            CrudeOilHoliday = dayBeforeIndepDay(yyyy)
            
        Case 8
            CrudeOilHoliday = independenceDay(yyyy)
            
        Case 9
            CrudeOilHoliday = laborDay(yyyy)
            
        Case 10
            CrudeOilHoliday = thanksgiving(yyyy)
            
        Case 11
            CrudeOilHoliday = dayAfterThanksgiving(yyyy)
            
        Case 12
            CrudeOilHoliday = christmasEve(yyyy)
            
        Case 13
            CrudeOilHoliday = christmasDay(yyyy)
            
        Case 14
            CrudeOilHoliday = newYearsEve(yyyy)
            
        Case Else
            CrudeOilHoliday = CVErr(xlErrValue)
            
    End Select

End Function

Public Sub PrintCrudeOilHolidayHelp(control As IRibbonControl)
' Function signature 1: Public Sub PrintCrudeOilHolidayHelp(control As IRibbonControl)
'   -> Used when calling the procedure from a Ribbon action.
'
' ---
'
' Function signature 2: Public Sub PrintCrudeOilHolidayHelp()
'   -> Used when calling the procedure from an event handler, e.g. Workbook_Open()...
'
' ...
' Private Sub Workbook_Open()
'     PrintCrudeOilHolidayHelp
' End Sub
'
' ---
'
' Event handlers are triggered by actions on an object (e.g., a Workbook).
' Therefore, they cannot exist in an Add-In (.xlam), since Add-Ins are libraries
' without worksheets or other host objects.
'
' For this reason, a .xlam that needs to initiate a call to a procedure such as
' PrintCrudeOilHolidayHelp must use signature 1.
'
' In contrast, a .xlsm contains objects (e.g., worksheets), so procedures can be
' called either with signature 2 from event handlers, or with signature 1 from
' the Ribbon.

    Dim ws As Worksheet
    Dim r As Long
    
    ' --- Get or create sheet ---
    On Error Resume Next
    Set ws = Application.ActiveWorkbook.Worksheets("help")
    On Error GoTo 0
    
    If ws Is Nothing Then
        Set ws = Application.ActiveWorkbook.Worksheets.Add
        ws.Name = "help"
    End If
    
    ws.Cells.Clear
    r = 1
    
    ' --- Title ---
    ws.Cells(r, 1).Value = "CME/NYMEX Crude Oil Holiday Function"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 14
    r = r + 2
    
    ' --- Purpose ---
    ws.Cells(r, 1).Value = "Purpose:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ws.Cells(r, 1).Value = "Returns the CME/NYMEX holiday date for CL based on observed-date rules implemented in VBA."
    r = r + 1
    ws.Cells(r, 1).Value = "For Independence Day, Christmas and New Year's Day, the CME holiday is modeled"
    r = r + 1
    ws.Cells(r, 1).Value = "using two separate entries -see Mapping below:"
    r = r + 1
    ws.Cells(r, 1).Value = "  - Independence Day >>> (7) Day Before Independence Day + (8) Independence Day"
    r = r + 1
    ws.Cells(r, 1).Value = "  - Christmas >>> (12) Christmas Eve + (13) Christmas Day"
    r = r + 1
    ws.Cells(r, 1).Value = "  - New Year >>> (14) New year's Eve + (1) New Year's Day"
    r = r + 1
    ws.Cells(r, 1).Value = "When combined, each pair reproduces the full CME holiday structure"
    r = r + 1
    ws.Cells(r, 1).Value = "for CL, including observed days and conditional early closes."
    r = r + 2
    
    ' --- Syntax ---
    ws.Cells(r, 1).Value = "Syntax:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(HolidayNumber, Year)"
    r = r + 2
    
    ' --- Mapping ---
    ws.Cells(r, 1).Value = "HolidayNumber Mapping:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    
    ws.Cells(r, 1).Value = "1  - New Year's Day (Jan 1)": r = r + 1
    ws.Cells(r, 1).Value = "2  - Martin Luther King Jr. Day (3rd Monday of January)": r = r + 1
    ws.Cells(r, 1).Value = "3  - Presidents Day (3rd Monday of February)": r = r + 1
    ws.Cells(r, 1).Value = "4  - Good Friday (Easter - 2 days)": r = r + 1
    ws.Cells(r, 1).Value = "5  - Memorial Day (Last Monday of May)": r = r + 1
    ws.Cells(r, 1).Value = "6  - Juneteenth (Jun 19 if Year >= 2022)": r = r + 1
    ws.Cells(r, 1).Value = "7  - Day Before Independence Day (conditional early close)": r = r + 1
    ws.Cells(r, 1).Value = "8  - Independence Day (Jul 4)": r = r + 1
    ws.Cells(r, 1).Value = "9  - Labor Day (1st Monday of September)": r = r + 1
    ws.Cells(r, 1).Value = "10 - Thanksgiving (4th Thursday of November)": r = r + 1
    ws.Cells(r, 1).Value = "11 - Day After Thanksgiving": r = r + 1
    ws.Cells(r, 1).Value = "12 - Christmas Eve (conditional early close)": r = r + 1
    ws.Cells(r, 1).Value = "13 - Christmas Day (Dec 25)": r = r + 1
    ws.Cells(r, 1).Value = "14 - New Year's Eve (conditional early close)": r = r + 2
    
    ' --- Observed Rules ---
    ws.Cells(r, 1).Value = "Observed Rules (As Implemented in Code):"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    
    ws.Cells(r, 1).Value = "New Year's Day (Jan 1):"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Saturday >>> Observed on Friday (Dec 31)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Sunday >>> Observed on Monday (Jan 2)"
    r = r + 2
    
    ws.Cells(r, 1).Value = "Juneteenth (Jun 19 if Year >= 2022):"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Saturday >>> Observed on Friday (Jun 18)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Sunday >>> Observed on Monday (Jun 20)"
    r = r + 2
    
    ws.Cells(r, 1).Value = "Independence Day (Jul 4):"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Saturday >>> Observed on Friday (Jul 3)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Sunday >>> Observed on Monday (Jul 5)"
    r = r + 2
    
    ws.Cells(r, 1).Value = "Day Before Independence Day:"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jul 4 is Tue-Fri >>> Jul 3"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jul 4 is Sun >>> Jul 2"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jul 4 is Mon or Sat >>> #N/A"
    r = r + 2
    
    ws.Cells(r, 1).Value = "Christmas Day (Dec 25):"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Saturday >>> Observed on Friday (Dec 24)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If it falls on Sunday >>> Observed on Monday (Dec 26)"
    r = r + 2
    
    ws.Cells(r, 1).Value = "Christmas Eve:"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Dec 25 is Tue-Fri >>> Dec 24"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Dec 25 is Sun >>> Dec 23"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Dec 25 is Mon or Sat >>> #N/A"
    r = r + 2
    
    ws.Cells(r, 1).Value = "New Year's Eve:"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jan 1 next year is Tue-Fri >>> Dec 31"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jan 1 next year is Sun >>> Dec 30"
    r = r + 1
    ws.Cells(r, 1).Value = "  - If Jan 1 next year is Mon or Sat >>> #N/A"
    r = r + 2
    
    ' --- Error Handling ---
    ws.Cells(r, 1).Value = "Error Handling:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    
    ws.Cells(r, 1).Value = "#NUM!   >>> Value of argument 'Year' is outside Excel valid range (1900–9999)"
    r = r + 1
    ws.Cells(r, 1).Value = "#VALUE! >>> Value of argument 'HolidayNumber' is invalid"
    r = r + 1
    ws.Cells(r, 1).Value = "#N/A    >>> Holiday does not apply for that year"
    r = r + 2
    
    ' --- Return Type ---
    ws.Cells(r, 1).Value = "Return Type:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ws.Cells(r, 1).Value = "Variant (Date or Excel Error value)"
    r = r + 2
    
    ' --- Examples ---
    ws.Cells(r, 1).Value = "Examples:"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    
    ws.Cells(r, 1).Value = "Parameter Explanation:"
    r = r + 1
    ws.Cells(r, 1).Value = "  - HolidayNumber: Numeric ID from the mapping above (1–14)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - Year: Calendar year for which the CME holiday date is requested"
    r = r + 1
    ws.Cells(r, 1).Value = "  - Return Value: Excel error value or date representing the official CME/NYMEX early or full close"
    r = r + 2
    
    ' Example 1
    ws.Cells(r, 1).Value = "Example 1:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(12, 2021)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 12 = Christmas Eve (conditional early close)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2021 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns #N/A because Christmas (Dec 25) fell on Saturday"
    r = r + 2
    
    ' Example 2
    ws.Cells(r, 1).Value = "Example 2:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(13, 2021)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 13 = Christmas Day"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2021 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns 24-Dec-2021 because Dec 25 fell on Saturday (observed Friday)"
    r = r + 2
    
    ' Example 3
    ws.Cells(r, 1).Value = "Example 3:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(10, 2026)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 10 = Thanksgiving (4th Thursday of November)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2026 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns 26-Nov-2026"
    r = r + 2
    
    ' Example 4
    ws.Cells(r, 1).Value = "Example 4:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(8, 2021)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 8 = Independence Day"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2021 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns 05-Jul-2021 because July 4 fell on Sunday (observed Monday)"
    r = r + 2
    
    ' Example 5
    ws.Cells(r, 1).Value = "Example 5:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(7, 2021)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 7 = Day Before Independence Day (conditional early close)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2021 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns 02-Jul-2021 because July 4 fell on Sunday"
    r = r + 2
    
    ' Example 6
    ws.Cells(r, 1).Value = "Example 6:"
    r = r + 1
    ws.Cells(r, 1).Value = "CrudeOilHoliday(6, 2023)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 6 = Juneteenth (Jun 19 if Year >= 2022)"
    r = r + 1
    ws.Cells(r, 1).Value = "  - 2023 = Target year"
    r = r + 1
    ws.Cells(r, 1).Value = "  >>> Returns 19-Jun-2023 (June 19 fell on Monday, no adjustment needed)"
    
    ws.Columns("A:A").AutoFit
    ws.Columns("A:A").WrapText = True
    ws.Activate

End Sub
```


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
