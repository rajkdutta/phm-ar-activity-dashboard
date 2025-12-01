// ============================================================================
// TABULAR EDITOR SCRIPT: AR Activity Data Model Builder
// ============================================================================
// This script creates a complete star schema data model for AR Activity data
// Run this in Tabular Editor 2 (free) or Tabular Editor 3
// ============================================================================

var basePath = @"C:\Users\rajkd\PB\PHM\";

// ============================================================================
// STEP 1: CREATE SHARED EXPRESSION (for file path reusability)
// ============================================================================
Model.AddExpression("FilePath", "Expression.DataSource", 
    "\"C:\\Users\\rajkd\\PB\\PHM\\AR_Activity_by_Payor.xlsx\"");

// ============================================================================
// STEP 2: CREATE DATE DIMENSION (Calculated Table)
// ============================================================================
var dimDate = Model.AddCalculatedTable("DimDate");
dimDate.Expression = @"
ADDCOLUMNS(
    CALENDAR(DATE(2020, 1, 1), DATE(2026, 12, 31)),
    ""DateKey"", INT(FORMAT([Date], ""YYYYMMDD"")),
    ""Year"", YEAR([Date]),
    ""Quarter"", QUARTER([Date]),
    ""QuarterName"", ""Q"" & FORMAT([Date], ""Q""),
    ""Month"", MONTH([Date]),
    ""MonthName"", FORMAT([Date], ""MMMM""),
    ""MonthShort"", FORMAT([Date], ""MMM""),
    ""MonthYear"", FORMAT([Date], ""MMM YYYY""),
    ""WeekNum"", WEEKNUM([Date]),
    ""DayOfWeek"", WEEKDAY([Date]),
    ""DayOfWeekName"", FORMAT([Date], ""DDDD""),
    ""DayOfMonth"", DAY([Date]),
    ""IsWeekday"", IF(WEEKDAY([Date]) >= 2 && WEEKDAY([Date]) <= 6, TRUE, FALSE),
    ""FiscalYear"", IF(MONTH([Date]) >= 7, YEAR([Date]) + 1, YEAR([Date])),
    ""FiscalQuarter"", IF(MONTH([Date]) >= 7, 
        CEILING((MONTH([Date]) - 6) / 3, 1),
        CEILING((MONTH([Date]) + 6) / 3, 1))
)";

// Mark as Date Table
dimDate.DataCategory = "Time";
var dateColumn = dimDate.Columns["Date"];
dateColumn.IsKey = true;
dateColumn.DataType = DataType.DateTime;
Model.Tables["DimDate"].Columns["DateKey"].DataType = DataType.Int64;

// ============================================================================
// STEP 3: CREATE DIMENSION TABLES FROM SOURCE
// ============================================================================

// Create source reference (will be used by all tables)
var sourceTable = Model.AddTable("_Source_AR_Activity");
sourceTable.IsHidden = true;
sourceTable.Partitions[0].Expression = @"
let
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    Sheet = Source{[Name=""AR Activity by Payor""]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
    ChangedType = Table.TransformColumnTypes(PromotedHeaders, {
        {""PtKey"", Int64.Type},
        {""PayorKey"", Int64.Type},
        {""InvKey"", Int64.Type},
        {""PmtDt"", type datetime},
        {""Charge"", type number},
        {""Payment"", type number},
        {""InvoiceServiceDate"", type datetime}
    })
in
    ChangedType";

// --- DimPayor ---
var dimPayor = Model.AddTable("DimPayor");
dimPayor.Partitions[0].Expression = @"
let
    Source = _Source_AR_Activity,
    SelectColumns = Table.SelectColumns(Source, {
        ""PayorKey"", ""InsName"", ""InsuranceGroup"", ""PayorLevel""
    }),
    RemoveDuplicates = Table.Distinct(SelectColumns),
    AddIndex = Table.AddIndexColumn(RemoveDuplicates, ""PayorSK"", 1, 1),
    ReplaceNulls = Table.ReplaceValue(AddIndex, null, ""Unknown"", 
        Replacer.ReplaceValue, {""InsName"", ""InsuranceGroup"", ""PayorLevel""}),
    AddPayorCategory = Table.AddColumn(ReplaceNulls, ""PayorCategory"", 
        each if [InsName] = ""[Patient]"" then ""Patient Pay""
             else if Text.Contains([InsName], ""Medicare"") then ""Medicare""
             else if Text.Contains([InsName], ""Medicaid"") then ""Medicaid""
             else ""Commercial"", type text),
    AddIsGovt = Table.AddColumn(AddPayorCategory, ""IsGovernmentPayor"",
        each [PayorCategory] = ""Medicare"" or [PayorCategory] = ""Medicaid"", type logical)
in
    AddIsGovt";

// Set column properties
dimPayor.Columns["PayorSK"].IsKey = true;
dimPayor.Columns["PayorKey"].IsHidden = true;

// --- DimProduct ---
var dimProduct = Model.AddTable("DimProduct");
dimProduct.Partitions[0].Expression = @"
let
    Source = _Source_AR_Activity,
    SelectColumns = Table.SelectColumns(Source, {
        ""ItemID"", ""ItemName"", ""ItemDescription"", ""ItemGroup"", 
        ""TherapyName"", ""TherapyType"", ""HCPC"", ""Manufacturer""
    }),
    RemoveDuplicates = Table.Distinct(SelectColumns),
    AddIndex = Table.AddIndexColumn(RemoveDuplicates, ""ProductSK"", 1, 1),
    ReplaceNulls = Table.ReplaceValue(AddIndex, null, ""Unknown"",
        Replacer.ReplaceValue, {""ItemName"", ""TherapyType"", ""ItemGroup""}),
    AddIsPerDiem = Table.AddColumn(ReplaceNulls, ""IsPerDiem"",
        each [ItemGroup] = ""Per Diem"", type logical)
in
    AddIsPerDiem";

dimProduct.Columns["ProductSK"].IsKey = true;
dimProduct.Columns["ItemID"].IsHidden = true;

// --- DimPatient ---
var dimPatient = Model.AddTable("DimPatient");
dimPatient.Partitions[0].Expression = @"
let
    Source = _Source_AR_Activity,
    SelectColumns = Table.SelectColumns(Source, {
        ""PtKey"", ""PtID"", ""City"", ""StateName"", ""Zip"", ""DeliveryCounty""
    }),
    RemoveDuplicates = Table.Distinct(SelectColumns),
    AddIndex = Table.AddIndexColumn(RemoveDuplicates, ""PatientSK"", 1, 1),
    ReplaceNulls = Table.ReplaceValue(AddIndex, null, ""Unknown"",
        Replacer.ReplaceValue, {""City"", ""StateName"", ""DeliveryCounty""}),
    ChangeZipType = Table.TransformColumnTypes(ReplaceNulls, {{""Zip"", type text}})
in
    ChangeZipType";

dimPatient.Columns["PatientSK"].IsKey = true;
dimPatient.Columns["PtKey"].IsHidden = true;

// --- DimInvoice ---
var dimInvoice = Model.AddTable("DimInvoice");
dimInvoice.Partitions[0].Expression = @"
let
    Source = _Source_AR_Activity,
    SelectColumns = Table.SelectColumns(Source, {
        ""InvKey"", ""InvNbrDisplay"", ""InvoiceStatus"", ""SaleType"",
        ""InvoiceCreateDate"", ""InvoiceOpenDate"", ""InvoiceServiceDate""
    }),
    RemoveDuplicates = Table.Distinct(SelectColumns),
    AddIndex = Table.AddIndexColumn(RemoveDuplicates, ""InvoiceSK"", 1, 1),
    AddCreateDateKey = Table.AddColumn(AddIndex, ""CreateDateKey"",
        each if [InvoiceCreateDate] <> null 
        then Number.From(Date.ToText([InvoiceCreateDate], ""yyyyMMdd""))
        else null, Int64.Type),
    AddServiceDateKey = Table.AddColumn(AddCreateDateKey, ""ServiceDateKey"",
        each if [InvoiceServiceDate] <> null
        then Number.From(Date.ToText([InvoiceServiceDate], ""yyyyMMdd""))
        else null, Int64.Type)
in
    AddServiceDateKey";

dimInvoice.Columns["InvoiceSK"].IsKey = true;
dimInvoice.Columns["InvKey"].IsHidden = true;

// --- DimTransactionType ---
var dimTransType = Model.AddCalculatedTable("DimTransactionType");
dimTransType.Expression = @"
DATATABLE(
    ""TransTypeSK"", INTEGER,
    ""TransType"", STRING,
    ""TransCategory"", STRING,
    {
        {1, ""Payment"", ""Payment""},
        {2, ""Invoice"", ""Charge""},
        {3, ""Adjust Allowable"", ""Adjustment""},
        {4, ""Write-Off"", ""Adjustment""},
        {5, ""Write-Off Allowable"", ""Adjustment""},
        {6, ""Denial"", ""Denial""},
        {7, ""Refund"", ""Refund""},
        {8, ""Recoupment"", ""Refund""},
        {9, ""Balance Transfer"", ""Transfer""},
        {10, ""Credit Adjustment"", ""Adjustment""},
        {11, ""Applied Payment"", ""Payment""}
    }
)";

dimTransType.Columns["TransTypeSK"].IsKey = true;

// ============================================================================
// STEP 4: CREATE FACT TABLE
// ============================================================================

var factTable = Model.AddTable("FactARTransactions");
factTable.Partitions[0].Expression = @"
let
    Source = _Source_AR_Activity,
    
    // Add Date Keys
    AddPaymentDateKey = Table.AddColumn(Source, ""PaymentDateKey"",
        each if [PmtDt] <> null 
        then Number.From(Date.ToText([PmtDt], ""yyyyMMdd""))
        else null, Int64.Type),
    
    AddServiceDateKey = Table.AddColumn(AddPaymentDateKey, ""ServiceDateKey"",
        each if [InvoiceServiceDate] <> null
        then Number.From(Date.ToText([InvoiceServiceDate], ""yyyyMMdd""))
        else null, Int64.Type),
    
    AddPostedDateKey = Table.AddColumn(AddServiceDateKey, ""PostedDateKey"",
        each if [PaymentPostedDate] <> null
        then Number.From(Date.ToText([PaymentPostedDate], ""yyyyMMdd""))
        else null, Int64.Type),
    
    // Replace nulls in financial columns
    ReplaceNullsFinancial = Table.ReplaceValue(AddPostedDateKey, null, 0,
        Replacer.ReplaceValue, 
        {""Charge"", ""Allow"", ""Payment"", ""Adjust"", ""WriteOff"", ""Refund"", ""Tax"",
         ""WA"", ""AA"", ""Recoupment"", ""SCRefund"", ""SCPayment"", ""TOTAL PAYMENT""}),
    
    // Add calculated columns
    AddNetPayment = Table.AddColumn(ReplaceNullsFinancial, ""NetPayment"",
        each [Payment] - [Refund], type number),
    
    // Add AR Aging
    AddARAgingDays = Table.AddColumn(AddNetPayment, ""ARAgingDays"",
        each if [PaymentDate] <> null and [InvoiceServiceDate] <> null
        then Duration.Days([PaymentDate] - [InvoiceServiceDate])
        else if [InvoiceStatus] = ""Open""
        then Duration.Days(DateTime.LocalNow() - [InvoiceServiceDate])
        else null, Int64.Type),
    
    AddARAgingBucket = Table.AddColumn(AddARAgingDays, ""ARAgingBucket"",
        each if [ARAgingDays] = null then ""N/A""
        else if [ARAgingDays] <= 30 then ""0-30 Days""
        else if [ARAgingDays] <= 60 then ""31-60 Days""
        else if [ARAgingDays] <= 90 then ""61-90 Days""
        else if [ARAgingDays] <= 120 then ""91-120 Days""
        else ""120+ Days"", type text)
in
    AddARAgingBucket";

// ============================================================================
// STEP 5: CREATE RELATIONSHIPS
// ============================================================================

// DimDate relationships
Model.AddRelationship();
Model.Relationships.Add();

var rel1 = factTable.AddRelationship();
rel1.FromColumn = factTable.Columns["PaymentDateKey"];
rel1.ToColumn = dimDate.Columns["DateKey"];
rel1.IsActive = true;

var rel2 = factTable.AddRelationship();
rel2.FromColumn = factTable.Columns["ServiceDateKey"];
rel2.ToColumn = dimDate.Columns["DateKey"];
rel2.IsActive = false;

var rel3 = factTable.AddRelationship();
rel3.FromColumn = factTable.Columns["PostedDateKey"];
rel3.ToColumn = dimDate.Columns["DateKey"];
rel3.IsActive = false;

// Dimension relationships
var rel4 = factTable.AddRelationship();
rel4.FromColumn = factTable.Columns["PayorKey"];
rel4.ToColumn = dimPayor.Columns["PayorKey"];

var rel5 = factTable.AddRelationship();
rel5.FromColumn = factTable.Columns["ItemID"];
rel5.ToColumn = dimProduct.Columns["ItemID"];

var rel6 = factTable.AddRelationship();
rel6.FromColumn = factTable.Columns["PtKey"];
rel6.ToColumn = dimPatient.Columns["PtKey"];

var rel7 = factTable.AddRelationship();
rel7.FromColumn = factTable.Columns["InvKey"];
rel7.ToColumn = dimInvoice.Columns["InvKey"];

var rel8 = factTable.AddRelationship();
rel8.FromColumn = factTable.Columns["TransType"];
rel8.ToColumn = dimTransType.Columns["TransType"];

// ============================================================================
// STEP 6: CREATE MEASURES TABLE AND KEY MEASURES
// ============================================================================

var measuresTable = Model.AddTable("_Measures");
measuresTable.Partitions.Clear();

// Core Financial Metrics
measuresTable.AddMeasure("Total Charges", "SUM(FactARTransactions[Charge])", "Financial\\Core");
measuresTable.AddMeasure("Total Payments", "SUM(FactARTransactions[Payment])", "Financial\\Core");
measuresTable.AddMeasure("Total Allowable", "SUM(FactARTransactions[Allow])", "Financial\\Core");
measuresTable.AddMeasure("Total Adjustments", "SUM(FactARTransactions[Adjust])", "Financial\\Core");
measuresTable.AddMeasure("Total WriteOffs", "SUM(FactARTransactions[WriteOff])", "Financial\\Core");
measuresTable.AddMeasure("Total Refunds", "SUM(FactARTransactions[Refund])", "Financial\\Core");
measuresTable.AddMeasure("Net Payment", "[Total Payments] - [Total Refunds]", "Financial\\Core");

// Collection Metrics
measuresTable.AddMeasure("Collection Rate %", 
    "DIVIDE([Total Payments], [Total Charges], 0) * 100", "Financial\\Collection");
measuresTable.AddMeasure("Write-off Rate %",
    "DIVIDE([Total WriteOffs], [Total Charges], 0) * 100", "Financial\\Collection");
measuresTable.AddMeasure("Denial Rate %",
    @"VAR DenialAmount = CALCULATE([Total Charges], FactARTransactions[TransType] = ""Denial"")
RETURN DIVIDE(DenialAmount, [Total Charges], 0) * 100", "Financial\\Collection");

// AR Metrics
measuresTable.AddMeasure("Outstanding AR",
    @"CALCULATE(
    [Total Charges] - [Total Payments],
    FactARTransactions[InvoiceStatus] = ""Open""
)", "AR\\Outstanding");

measuresTable.AddMeasure("Average Days in AR",
    @"AVERAGEX(
    FILTER(FactARTransactions, FactARTransactions[ARAgingDays] <> BLANK()),
    FactARTransactions[ARAgingDays]
)", "AR\\Outstanding");

// Invoice Metrics
measuresTable.AddMeasure("Total Invoices", 
    "DISTINCTCOUNT(FactARTransactions[InvKey])", "Invoice");
measuresTable.AddMeasure("Average Invoice Amount",
    "DIVIDE([Total Charges], [Total Invoices], 0)", "Invoice");
measuresTable.AddMeasure("Open Invoice Count",
    @"CALCULATE([Total Invoices], FactARTransactions[InvoiceStatus] = ""Open"")", "Invoice");

// Time Intelligence
measuresTable.AddMeasure("Total Charges MTD",
    "TOTALMTD([Total Charges], DimDate[Date])", "Time Intelligence");
measuresTable.AddMeasure("Total Charges YTD",
    "TOTALYTD([Total Charges], DimDate[Date])", "Time Intelligence");
measuresTable.AddMeasure("Total Payments Prior Month",
    "CALCULATE([Total Payments], DATEADD(DimDate[Date], -1, MONTH))", "Time Intelligence");
measuresTable.AddMeasure("Payment Growth MoM %",
    @"VAR CurrentMonth = [Total Payments]
VAR PriorMonth = [Total Payments Prior Month]
RETURN DIVIDE(CurrentMonth - PriorMonth, PriorMonth, 0) * 100", "Time Intelligence");

// Format measures
foreach(var measure in measuresTable.Measures)
{
    if(measure.Name.Contains("Rate") || measure.Name.Contains("Growth"))
    {
        measure.FormatString = "0.00%";
    }
    else if(measure.Name.Contains("Total") || measure.Name.Contains("Outstanding") || measure.Name.Contains("Average"))
    {
        measure.FormatString = "$#,##0.00";
    }
}

// ============================================================================
// STEP 7: SET TABLE DISPLAY FOLDERS
// ============================================================================

// Set columns to display folders
foreach(var col in factTable.Columns)
{
    if(col.Name.Contains("Date") && col.Name.Contains("Key"))
        col.DisplayFolder = "Date Keys";
    else if(col.Name == "PayorKey" || col.Name == "PtKey" || col.Name == "InvKey" || col.Name == "ItemID")
        col.DisplayFolder = "Foreign Keys";
    else if(col.Name == "Charge" || col.Name == "Payment" || col.Name.Contains("Allow") || 
            col.Name.Contains("Adjust") || col.Name.Contains("Write"))
        col.DisplayFolder = "Financial Measures";
}

// ============================================================================
// COMPLETION MESSAGE
// ============================================================================
Info("✓ Data model created successfully!\n\n" +
     "Tables created:\n" +
     "  - DimDate (calculated)\n" +
     "  - DimPayor\n" +
     "  - DimProduct\n" +
     "  - DimPatient\n" +
     "  - DimInvoice\n" +
     "  - DimTransactionType (calculated)\n" +
     "  - FactARTransactions\n" +
     "  - _Measures (with 20+ measures)\n\n" +
     "Relationships: 8 created\n\n" +
     "Next steps:\n" +
     "1. Save the model\n" +
     "2. Refresh all tables\n" +
     "3. Start building dashboards!");
