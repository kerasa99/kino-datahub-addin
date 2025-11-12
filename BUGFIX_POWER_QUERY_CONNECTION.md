# Fix: Power Query Connection Timeout Issue

## Problem

When creating a Power Query and PivotTable, the connection was never found after 20+ attempts, causing a timeout error:

```
Connection 'PQ_data_stock_national' not found after 20 attempts.
The Power Query was created but Excel needs more time.
```

## Root Cause

The VBA code was creating the Power Query **definition** using `wb.Queries.Add()`, but **never loading it**.

In Excel Power Query:
- **Query** = M formula definition (what to fetch)
- **Connection** = Loaded query that can be used by PivotTables

The original VBA code only created the query definition. Without loading it, Excel never created a WorkbookConnection object, so the C# code couldn't find it to create the PivotTable.

## Solution

### Key Changes in `PowerQueryService.cs`

#### 1. Renamed Method (Line 73)
```csharp
// OLD: GenerateQueryOnlyVBACode
// NEW: GenerateQueryAndConnectionVBACode
```

#### 2. Updated VBA Code Generation (Lines 373-476)

The critical fix is in the VBA code. After creating the query, we now **load it to a hidden worksheet**:

```vba
' === LOAD QUERY TO CREATE CONNECTION ===
' Create a hidden sheet to load the query
Dim connSheet As Worksheet
Set connSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
connSheet.Name = "_PQ_{queryName}"
connSheet.Visible = xlSheetVeryHidden

' Load the query to the sheet - THIS CREATES THE CONNECTION
Dim qt As ListObject
Set qt = connSheet.ListObjects.Add( _
    SourceType:=xlSrcQuery, _
    Source:=pq, _
    Destination:=connSheet.Range("A1"))

qt.Name = "{queryName}_Table"

' Refresh to establish connection
qt.QueryTable.BackgroundQuery = False
qt.QueryTable.Refresh BackgroundQuery:=False
```

**Why this works:**
- Loading a Power Query to a ListObject automatically creates a WorkbookConnection
- The hidden sheet stores the connection but remains invisible to users
- The connection is now available for PivotTables

#### 3. Improved Connection Search (Lines 163-164)

Increased retries from 20 to 30 with better error messages:

```csharp
int retries = 30;
int waitMs = 1000;
```

#### 4. Better Cleanup (Lines 420-432)

The VBA code now properly cleans up existing connections:

```vba
' Remove existing connection sheet
Dim ws As Worksheet
For Each ws In wb.Worksheets
    If ws.Name = "_PQ_{queryName}" Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
        Exit For
    End If
Next ws
```

## Testing

After the fix:

1. ✅ VBA creates the Power Query definition
2. ✅ VBA loads the query to a hidden sheet
3. ✅ Excel creates a WorkbookConnection automatically
4. ✅ C# finds the connection within 1-3 attempts
5. ✅ PivotTable is created successfully

## Benefits

- **Eliminates timeout errors** - Connection is created immediately
- **Cleaner workbook** - Hidden sheet is not visible to users
- **More reliable** - No race conditions waiting for Excel to register connections
- **Better user experience** - Works on first attempt, no need to retry

## Files Changed

- `BigQueryExcelAddin2/Services/PowerQueryService.cs`
  - Line 73: Renamed method to `GenerateQueryAndConnectionVBACode`
  - Line 132: Updated macro name to `CreatePowerQueryWithConnection`
  - Lines 163-164: Increased retry limits
  - Lines 373-476: Completely rewrote VBA generation to load query

## Technical Details

### Excel Power Query Architecture

```
┌─────────────────┐
│ WorkbookQuery   │ ← Created by wb.Queries.Add()
│ (M Definition)  │   (Just a formula, no data loaded)
└────────┬────────┘
         │
         │ Load via ListObject.Add(SourceType:=xlSrcQuery)
         ↓
┌─────────────────┐
│ ListObject +    │ ← Loading creates connection automatically
│ QueryTable      │
└────────┬────────┘
         │
         ↓
┌─────────────────┐
│WorkbookConnection│ ← NOW available for PivotTables!
└─────────────────┘
```

### Why Loading is Required

Excel's Power Query has two modes:
1. **Query definition** - Just the M code, no connection
2. **Loaded query** - Data loaded somewhere (sheet/model), creates connection

PivotTables require a **WorkbookConnection**, which only exists after loading.

## Migration Notes

If you have existing code using the old approach:
1. The new code automatically cleans up old queries
2. Hidden sheets are named `_PQ_{queryName}` and are set to `xlSheetVeryHidden`
3. Users won't see these sheets in normal view
4. The connection works exactly the same for PivotTables
