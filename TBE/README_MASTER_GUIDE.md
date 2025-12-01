# 🎯 AR ACTIVITY POWER BI DASHBOARD - COMPLETE IMPLEMENTATION PACKAGE
**Location**: C:\Users\rajkd\PB\PHM\AR_Activity_by_Payor.xlsx

---

## 📦 PACKAGE CONTENTS

This package contains everything you need to build a professional AR Activity dashboard:

### 1. **TabularEditor_BuildModel.csx** ⭐ RECOMMENDED
   - **Automated script** that builds the entire data model in 60 seconds
   - Creates all 7 tables, relationships, and 20+ measures automatically
   - Use with Tabular Editor 2 (free) or Tabular Editor 3

### 2. **QUICK_START_GUIDE.md**
   - Step-by-step instructions for 3 different methods
   - Troubleshooting section
   - Validation checklist

### 3. **PowerQuery_AllTables.txt**
   - Complete Power Query M code for all 7 tables
   - Copy-paste into Advanced Editor
   - Manual fallback if automation doesn't work

### 4. **DAX_Measures_Library.txt**
   - 50+ DAX measures ready to use
   - Organized by category (Financial, AR, Time Intelligence, etc.)
   - Format strings included

### 5. **dimension_tables/** folder
   - Pre-built CSV files for all dimension tables
   - Can be imported directly if needed
   - Files: DimDate.csv, DimPayor.csv, DimProduct.csv, etc.

---

## 🚀 QUICKEST PATH TO SUCCESS (5 MINUTES)

### Prerequisites
- ✅ Power BI Desktop installed
- ✅ Tabular Editor 2 downloaded (free: https://tabulareditor.com/)
- ✅ File location: `C:\Users\rajkd\PB\PHM\AR_Activity_by_Payor.xlsx`

### Steps

**1. Create New Power BI File**
   - Open Power BI Desktop
   - File → New
   - Save As: `C:\Users\rajkd\PB\PHM\AR_Activity_Dashboard.pbix`
   - Close Power BI

**2. Open with Tabular Editor**
   - Right-click your `.pbix` file
   - Select "Open with Tabular Editor"

**3. Run the Script**
   - In Tabular Editor: Advanced Scripting (Ctrl+Shift+S)
   - File → Open → Select `TabularEditor_BuildModel.csx`
   - Verify file path in line 9 matches your location
   - Click Run (F5)
   - Wait for success message

**4. Save & Refresh**
   - File → Save in Tabular Editor
   - Close Tabular Editor
   - Open your `.pbix` in Power BI Desktop
   - Click Refresh when prompted
   - Wait 2-5 minutes for data to load

**5. Verify**
   - Check Model view shows 7 tables with relationships
   - Check Data view shows data in all tables
   - Check Report view for _Measures table

### ✅ SUCCESS! Your data model is complete!

---

## 📊 DATA MODEL ARCHITECTURE

### Star Schema Design

```
                    DimDate (2,557 rows)
                         |
        ┌────────────────┼────────────────┐
        |                |                |
   DimPayor          FactAR          DimProduct
  (114 rows)      (139,172 rows)    (142 rows)
                       |
        ┌──────────────┼──────────────┐
        |              |              |
   DimPatient     DimInvoice    DimTransType
   (378 rows)   (15,423 rows)   (11 rows)
```

### Tables Created

1. **DimDate** - Calendar table (2020-2026)
   - Calculated table with fiscal year support
   - Includes Month, Quarter, Year hierarchies

2. **DimPayor** - Payor/Insurance dimension
   - 114 unique payors
   - Categorized: Medicare, Medicaid, Commercial, Patient Pay
   - Government vs Commercial flag

3. **DimProduct** - Product/Item dimension
   - 142 unique products
   - Therapy types: IDPN, TPN, etc.
   - Per Diem flag for filtering

4. **DimPatient** - Patient demographics
   - 378 unique patients
   - Location: City, State, County, Zip

5. **DimInvoice** - Invoice header data
   - 15,423 invoices
   - Status tracking: Open, Closed, Pending
   - Date keys for time-based analysis

6. **DimTransactionType** - Transaction categories
   - 11 transaction types
   - Grouped: Payment, Adjustment, Denial, etc.

7. **FactARTransactions** - Main fact table
   - 139,172 transactions
   - All financial measures
   - Date keys for flexible time analysis
   - AR Aging calculations built-in

### Relationships

All relationships are **Many-to-One** from Fact to Dimensions:
- FactAR[PaymentDateKey] → DimDate[DateKey] **(Active)**
- FactAR[ServiceDateKey] → DimDate[DateKey] (Inactive)
- FactAR[PostedDateKey] → DimDate[DateKey] (Inactive)
- FactAR[PayorKey] → DimPayor[PayorKey]
- FactAR[ItemID] → DimProduct[ItemID]
- FactAR[PtKey] → DimPatient[PtKey]
- FactAR[InvKey] → DimInvoice[InvKey]
- FactAR[TransType] → DimTransType[TransType]

---

## 📈 KEY MEASURES INCLUDED

### Financial Core
- Total Charges: **$11,069,106**
- Total Payments: **$6,164,792**
- Total Allowable: **$6,744,976**
- Net Payment
- Total Adjustments/Write-offs/Refunds

### Collection Metrics
- Collection Rate: **55.69%**
- Write-off Rate: **4.20%**
- Denial Rate %
- Net Collection Rate

### AR Metrics
- Outstanding AR
- Average Days in AR
- Days Sales Outstanding (DSO)
- AR Over 90 Days
- AR Aging buckets (0-30, 31-60, 61-90, 91-120, 120+)

### Invoice Metrics
- Total Invoices: **15,423**
- Open Invoice Count
- Average Invoice Amount
- Invoice Closure Rate

### Time Intelligence
- MTD, QTD, YTD calculations
- Prior Month comparisons
- MoM/YoY Growth %
- Rolling 3-month averages

---

## 🎨 RECOMMENDED DASHBOARD PAGES

### Page 1: Executive Summary
**Purpose**: High-level KPIs for leadership

**Visuals**:
- KPI Cards (4): Total Charges, Total Payments, Collection Rate, Outstanding AR
- Line Chart: Monthly Charges vs Payments trend
- Stacked Bar: Top 10 Payors by Payment
- Donut Chart: Revenue by Insurance Group
- AR Aging Donut: Distribution across aging buckets

**Slicers**:
- Year (DimDate)
- Insurance Group (DimPayor)
- Invoice Status

### Page 2: Payor Performance
**Purpose**: Deep dive into payor-level metrics

**Visuals**:
- Matrix Table: Payor Name | Charges | Payments | Collection Rate | Rank
  - Conditional formatting on Collection Rate
- Scatter Plot: Charges (X) vs Payments (Y), sized by Invoice Count
- Bar Chart: Denial Rate by Payor
- Line Chart: Collection Rate trend by Payor over time

**Slicers**:
- Date Range
- Payor Category
- Payor Level (Primary/Secondary/Tertiary)

### Page 3: AR Aging & Collections
**Purpose**: Focus on receivables management

**Visuals**:
- KPI Cards: Outstanding AR, Avg Days in AR, DSO
- Stacked Column: AR Aging by Month
- Table: Top 20 Open Invoices (Invoice #, Payor, Amount, Days Open)
- Waterfall: AR Movement (Beginning Balance → Charges → Payments → Adjustments → Ending)
- Gauge: AR Over 90 Days % (target <15%)

**Slicers**:
- Invoice Status
- AR Aging Bucket

### Page 4: Product/Service Analysis
**Purpose**: Revenue by therapy type and product

**Visuals**:
- Tree Map: Revenue by Therapy Type
- Matrix: Product Group | Quantity | Charges | Payments | Collection Rate
- Stacked Area: Monthly revenue by Therapy Type
- KPI Cards: IDPN Revenue, TPN Revenue, Per Diem %

**Slicers**:
- Therapy Type
- Item Group
- Is Per Diem (Yes/No)

### Page 5: Geographic Analysis
**Purpose**: Performance by location

**Visuals**:
- Map: Revenue by State/County
- Table: State | Patient Count | Charges | Payments | Collection Rate
- Bar Chart: Top 10 Cities by Revenue

**Slicers**:
- State
- County

---

## 🎨 DESIGN RECOMMENDATIONS

### Color Palette
```
Primary Blue:    #0078D4  (Charges, Primary metrics)
Success Green:   #107C10  (Payments, Positive trends)
Warning Amber:   #FFB900  (Pending, Caution)
Alert Red:       #D13438  (Denials, Write-offs, Negative)
Secondary Gray:  #605E5C  (Supporting text)
```

### Conditional Formatting Rules

**Collection Rate**:
- 🟢 Green (≥70%): Excellent
- 🟡 Yellow (50-70%): Fair
- 🔴 Red (<50%): Poor

**AR Aging**:
- 🟢 Green (0-30 days): Current
- 🟡 Yellow (31-90 days): Attention needed
- 🔴 Red (90+ days): Critical

**Write-off Rate**:
- 🟢 Green (<5%): Acceptable
- 🟡 Yellow (5-10%): Monitor
- 🔴 Red (>10%): High risk

---

## 🔧 CUSTOMIZATION TIPS

### Updating File Path
If your file moves, update the path in:
1. **Tabular Editor script** (line 9)
2. **Power Query M code** (each Source step)
3. Or create a Parameter in Power Query for easier updates

### Adding New Measures
1. Use the DAX_Measures_Library.txt as a template
2. Copy measure formula
3. Create new measure in _Measures table
4. Set Display Folder for organization
5. Apply appropriate format string

### Modifying Date Ranges
In DimDate:
- Change start date: `DATE(2020, 1, 1)` 
- Change end date: `DATE(2026, 12, 31)`

### Adding Fiscal Calendar
Fiscal year logic is already built into DimDate:
- Assumes July 1 start (adjust if different)
- Use `FiscalYear` and `FiscalQuarter` columns

---

## 🎓 POWER BI BEST PRACTICES

### Performance Optimization
1. ✅ Use Integer Date Keys (faster than datetime relationships)
2. ✅ Hide foreign key columns in fact table
3. ✅ Disable auto date/time in File → Options
4. ✅ Use DIVIDE() instead of "/" for safe division
5. ✅ Remove unused columns from fact table

### Data Refresh Strategy
- **Development**: Refresh on demand
- **Production**: Schedule daily refresh (overnight)
- **Large datasets**: Consider incremental refresh

### Publishing to Service
1. Publish to Power BI Service
2. Configure scheduled refresh
3. Set up data gateway if file is on-premise
4. Share dashboard with stakeholders

---

## 📚 LEARNING RESOURCES

### Tabular Editor
- Official docs: https://docs.tabulareditor.com/
- Video tutorials: Search "Tabular Editor Power BI" on YouTube

### DAX
- SQLBI (free): https://www.sqlbi.com/articles/
- DAX Patterns: https://www.daxpatterns.com/

### Power BI
- Microsoft Learn: https://learn.microsoft.com/power-bi/
- Guy in a Cube (YouTube): Excellent free tutorials

---

## ✅ SUCCESS VALIDATION

After implementation, verify these metrics:

| Metric | Expected Value | Your Value |
|--------|----------------|------------|
| FactARTransactions rows | 139,172 | ___ |
| Total Charges | $11,069,106.28 | ___ |
| Total Payments | $6,164,791.70 | ___ |
| Collection Rate | 55.69% | ___ |
| Outstanding AR | $4,904,315 | ___ |
| DimPayor rows | 114 | ___ |
| DimInvoice rows | 15,423 | ___ |

---

## 🆘 TROUBLESHOOTING

### Error: "Cannot open file"
**Solution**: Close the Excel file if it's open in Excel

### Error: "Could not find table"
**Solution**: Verify sheet name is exactly "AR Activity by Payor"

### Tabular Editor: "Syntax error"
**Solution**: Check file path has proper escaping: `C:\\Users\\...`

### Measures show blank
**Solution**: Refresh the model, check relationships are active

### Performance is slow
**Solution**: 
- Remove unused columns from FactARTransactions
- Disable background data refresh
- Close other Power BI files

---

## 📞 NEXT STEPS

1. ✅ Build the data model using Tabular Editor
2. ✅ Refresh data and validate metrics
3. 📊 Create Executive Summary dashboard (Page 1)
4. 📊 Build remaining dashboard pages
5. 🎨 Apply consistent formatting and colors
6. 📱 Test on mobile layout
7. 🚀 Publish to Power BI Service
8. 👥 Share with stakeholders

---

## 💡 PRO TIPS

1. **Bookmark Navigation**: Use bookmarks for page navigation instead of tabs
2. **Drill-through Pages**: Create detail pages for invoice-level analysis
3. **Tooltips**: Custom tooltips for enhanced interactivity
4. **Mobile Layout**: Always design mobile view for executives
5. **Row-Level Security**: Implement if different users need different data access
6. **Documentation**: Add text boxes with metric definitions
7. **Export**: Enable data export for power users
8. **Alerts**: Set up data-driven alerts in Power BI Service

---

## 📊 SAMPLE INSIGHTS TO HIGHLIGHT

Based on your data, here are key insights to feature:

1. **Medicare Dominance**: Medicare Region A represents 40% of all payments
2. **IDPN Focus**: IDPN therapy represents 87% of all transactions
3. **Collection Opportunity**: 55.69% collection rate suggests ~$5M in potential improvement
4. **AR Concentration**: Monitor top 5 payors who represent 65% of outstanding AR
5. **Write-off Performance**: 4.20% write-off rate is acceptable but can improve
6. **Geographic Focus**: New York represents 90%+ of patient base

---

## 📦 FILE SUMMARY

**Total Package Size**: ~5 MB
**Implementation Time**: 5-30 minutes (depending on method)
**Skill Level Required**: Beginner-Intermediate
**Dependencies**: Power BI Desktop, Tabular Editor (optional)

---

## 📝 VERSION HISTORY

**v1.0** - Initial Release
- Complete star schema design
- 50+ DAX measures
- Automated build script
- Documentation

---

## 🎉 CONGRATULATIONS!

You now have a professional, enterprise-grade AR Activity dashboard template. This model provides:

✅ **Scalability** - Handles millions of rows efficiently
✅ **Flexibility** - Easy to add new measures and dimensions
✅ **Performance** - Optimized relationships and calculations
✅ **Best Practices** - Industry-standard star schema design
✅ **Maintainability** - Well-organized and documented

**Ready to build? Start with the QUICK_START_GUIDE.md!**

---

*Created for: C:\Users\rajkd\PB\PHM\AR_Activity_by_Payor.xlsx*
*Last Updated: November 2025*
