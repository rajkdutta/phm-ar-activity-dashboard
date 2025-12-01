# 🚀 QUICK START GUIDE: Building AR Activity Data Model

## 📋 Prerequisites

1. **Power BI Desktop** (latest version)
2. **Tabular Editor 2** (FREE) - Download from: https://tabulareditor.com/
3. Your file location: `C:\Users\rajkd\PB\PHM\AR_Activity_by_Payor.xlsx`

---

## 🎯 METHOD 1: AUTOMATED BUILD WITH TABULAR EDITOR (FASTEST - 5 MINUTES)

### Step 1: Create a New Power BI File

1. Open **Power BI Desktop**
2. **File** → **New**
3. Immediately save as: `C:\Users\rajkd\PB\PHM\AR_Activity_Dashboard.pbix`
4. **Close Power BI Desktop**

### Step 2: Open in Tabular Editor

1. **Right-click** your new `.pbix` file
2. Select **"Open with Tabular Editor"** (or launch Tabular Editor and open the file)
3. You should see the model in Tabular Editor

### Step 3: Run the Automation Script

1. In Tabular Editor, go to **Advanced Scripting** (toolbar icon or Ctrl+Shift+S)
2. Open the script file: `TabularEditor_BuildModel.csx` (provided separately)
3. **Verify the file path** in line 9:
   ```csharp
   var basePath = @"C:\Users\rajkd\PB\PHM\";
   ```
4. Click **Run** (▶ button or F5)
5. Wait 30-60 seconds
6. Click **OK** when you see success message

### Step 4: Save and Refresh

1. In Tabular Editor: **File** → **Save**
2. Close Tabular Editor
3. Open your `.pbix` file in **Power BI Desktop**
4. You'll see a refresh prompt - click **"Refresh"**
5. Wait for all tables to load (may take 2-5 minutes)

### ✅ DONE! Your complete data model is ready!

---

## 🎯 METHOD 2: MANUAL BUILD (IF SCRIPT DOESN'T WORK - 30 MINUTES)

### Step 1: Load Source Data

1. Open Power BI Desktop
2. **Get Data** → **Excel** → Select `AR_Activity_by_Payor.xlsx`
3. Select "AR Activity by Payor" sheet
4. Click **Transform Data** (Power Query Editor opens)

### Step 2: Create Reference Queries

1. **Right-click** the source query → **Reference**
2. Rename to: `DimPayor`
3. Repeat to create references for:
   - `DimProduct`
   - `DimPatient`
   - `DimInvoice`
   - `FactARTransactions`

### Step 3: Build DimPayor

In the `DimPayor` query:

1. **Select Columns**: PayorKey, InsName, InsuranceGroup, PayorLevel
2. **Remove Duplicates**: Home → Remove Rows → Remove Duplicates
3. **Add Index Column**: Add Column → Index Column → From 1
4. Rename index to `PayorSK`
5. **Add Custom Column** (PayorCategory):
   ```m
   if [InsName] = "[Patient]" then "Patient Pay"
   else if Text.Contains([InsName], "Medicare") then "Medicare"
   else if Text.Contains([InsName], "Medicaid") then "Medicaid"
   else "Commercial"
   ```

### Step 4: Build DimProduct

In the `DimProduct` query:

1. **Select Columns**: ItemID, ItemName, ItemDescription, ItemGroup, TherapyName, TherapyType, HCPC, Manufacturer
2. **Remove Duplicates**
3. **Add Index Column** → Rename to `ProductSK`
4. **Add Custom Column** (IsPerDiem):
   ```m
   [ItemGroup] = "Per Diem"
   ```

### Step 5: Build DimPatient

In the `DimPatient` query:

1. **Select Columns**: PtKey, PtID, City, StateName, Zip, DeliveryCounty
2. **Remove Duplicates**
3. **Add Index Column** → Rename to `PatientSK`
4. **Transform** Zip to Text type

### Step 6: Build DimInvoice

In the `DimInvoice` query:

1. **Select Columns**: InvKey, InvNbrDisplay, InvoiceStatus, SaleType, InvoiceCreateDate, InvoiceServiceDate
2. **Remove Duplicates**
3. **Add Index Column** → Rename to `InvoiceSK`
4. **Add Custom Column** (ServiceDateKey):
   ```m
   if [InvoiceServiceDate] <> null 
   then Number.From(Date.ToText([InvoiceServiceDate], "yyyyMMdd"))
   else null
   ```

### Step 7: Build FactARTransactions

In the `FactARTransactions` query:

1. **Add Custom Column** (PaymentDateKey):
   ```m
   if [PmtDt] <> null 
   then Number.From(Date.ToText([PmtDt], "yyyyMMdd"))
   else null
   ```
2. **Add Custom Column** (ServiceDateKey):
   ```m
   if [InvoiceServiceDate] <> null
   then Number.From(Date.ToText([InvoiceServiceDate], "yyyyMMdd"))
   else null
   ```
3. **Add Custom Column** (ARAgingDays):
   ```m
   if [PaymentDate] <> null and [InvoiceServiceDate] <> null
   then Duration.Days([PaymentDate] - [InvoiceServiceDate])
   else if [InvoiceStatus] = "Open"
   then Duration.Days(DateTime.LocalNow() - [InvoiceServiceDate])
   else null
   ```
4. **Replace null with 0** in financial columns (Charge, Payment, etc.)

### Step 8: Create DimDate (Calendar Table)

1. In Power Query: **New Source** → **Blank Query**
2. Open **Advanced Editor**
3. Paste this code:
   ```m
   let
       StartDate = #date(2020, 1, 1),
       EndDate = #date(2026, 12, 31),
       NumberOfDays = Duration.Days(EndDate - StartDate) + 1,
       DateList = List.Dates(StartDate, NumberOfDays, #duration(1, 0, 0, 0)),
       TableFromList = Table.FromList(DateList, Splitter.SplitByNothing()),
       ChangedType = Table.TransformColumnTypes(TableFromList, {{"Column1", type date}}),
       RenamedColumns = Table.RenameColumns(ChangedType, {{"Column1", "Date"}}),
       InsertYear = Table.AddColumn(RenamedColumns, "Year", each Date.Year([Date])),
       InsertQuarter = Table.AddColumn(InsertYear, "Quarter", each Date.QuarterOfYear([Date])),
       InsertMonth = Table.AddColumn(InsertQuarter, "Month", each Date.Month([Date])),
       InsertMonthName = Table.AddColumn(InsertMonth, "MonthName", each Date.MonthName([Date])),
       InsertDateKey = Table.AddColumn(InsertMonthName, "DateKey", 
           each Number.From(Date.ToText([Date], "yyyyMMdd")))
   in
       InsertDateKey
   ```
4. Rename query to `DimDate`

### Step 9: Close & Apply

1. Click **Close & Apply** in Power Query
2. Wait for data to load

### Step 10: Create Relationships

In Model View:

1. Drag `FactARTransactions[PaymentDateKey]` → `DimDate[DateKey]`
2. Drag `FactARTransactions[PayorKey]` → `DimPayor[PayorKey]`
3. Drag `FactARTransactions[ItemID]` → `DimProduct[ItemID]`
4. Drag `FactARTransactions[PtKey]` → `DimPatient[PtKey]`
5. Drag `FactARTransactions[InvKey]` → `DimInvoice[InvKey]`

### Step 11: Create Measures

1. Right-click in the report view → **New Table**
2. Name it: `_Measures`
3. Delete the auto-created column
4. Create these key measures:
   - `Total Charges = SUM(FactARTransactions[Charge])`
   - `Total Payments = SUM(FactARTransactions[Payment])`
   - `Collection Rate % = DIVIDE([Total Payments], [Total Charges], 0)`
   - `Outstanding AR = CALCULATE([Total Charges] - [Total Payments], FactARTransactions[InvoiceStatus] = "Open")`

---

## 🎯 METHOD 3: IMPORT PREPARED DIMENSION TABLES (HYBRID - 15 MINUTES)

### Option A: If you have CSV files

1. I've created pre-built dimension tables as CSV files
2. Import each CSV using **Get Data** → **Text/CSV**
3. Only create `FactARTransactions` from your original Excel file
4. Create relationships manually

### Option B: Power Query Template

1. Use the provided M code scripts for each table
2. Copy-paste into Advanced Editor for each query

---

## 📊 VALIDATION CHECKLIST

After building the model, verify:

- ✅ **DimDate**: 2,557 rows (2020-2026)
- ✅ **DimPayor**: 114 rows
- ✅ **DimProduct**: 142 rows
- ✅ **DimPatient**: 378 rows
- ✅ **DimInvoice**: 15,423 rows
- ✅ **FactARTransactions**: 139,172 rows
- ✅ **Relationships**: At least 5 relationships created
- ✅ **Total Charges measure**: Shows $11,069,106.28
- ✅ **Collection Rate**: Shows ~55.69%

---

## 🐛 TROUBLESHOOTING

### Issue: "Cannot find file"
**Solution**: Update the file path in all queries:
- Open Power Query Editor
- For each query, click the Source step
- Update path to: `C:\Users\rajkd\PB\PHM\AR_Activity_by_Payor.xlsx`

### Issue: "Circular dependency detected"
**Solution**: 
- Delete the FilePath parameter if it exists
- Use direct file paths in each query

### Issue: Tabular Editor script fails
**Solution**: Use Method 2 (Manual Build) or Method 3 (CSV Import)

### Issue: Refresh takes too long
**Solution**: 
- Disable "Automatically detect data types" in Power Query
- Only load necessary columns in FactARTransactions

---

## 🎨 NEXT STEPS: BUILD YOUR DASHBOARD

Once your model is ready:

1. Create a new report page
2. Add these visuals:
   - **Card**: Total Charges, Total Payments, Collection Rate %
   - **Line Chart**: Payments by Month (DimDate[MonthName] x Total Payments)
   - **Bar Chart**: Top 10 Payors (DimPayor[InsName] x Total Payments)
   - **Table**: Payor Performance Matrix
3. Add slicers:
   - Date range (DimDate[Year], DimDate[MonthName])
   - Insurance Group (DimPayor[InsuranceGroup])
   - Invoice Status (FactARTransactions[InvoiceStatus])

---

## 📧 SUPPORT

If you encounter issues:
1. Check the file path is correct
2. Verify Excel file is not open
3. Ensure you have permissions to read the file
4. Try Method 2 (Manual) if automation fails

**Recommended**: Start with Method 1 (Tabular Editor script) - it's the fastest and most reliable!
