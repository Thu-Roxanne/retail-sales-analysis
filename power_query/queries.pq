// Power Query (M) code from retail_sales_analysis.xlsx. Change FilePath to your copy of the raw data.
[ CountSupplementaryCodePoints = true ]
section Section1;

shared Clean_Sales = let
    FilePath = "C:\path\to\Online Retail.xlsx",
    Source = Excel.Workbook(File.Contents(FilePath), null, true),
    RawSheet = Source{[Item = "Online Retail", Kind = "Sheet"]}[Data],
    Headers = Table.PromoteHeaders(RawSheet, [PromoteAllScalars = true]),
    // IDs are text: we never add them up, and cancelled invoices start with C
    Typed = Table.TransformColumnTypes(Headers, {
        {"InvoiceNo", type text}, {"StockCode", type text}, {"Description", type text},
        {"Quantity", Int64.Type}, {"InvoiceDate", type datetime}, {"UnitPrice", type number},
        {"CustomerID", type text}, {"Country", type text}}),
    // Rows identical in all 8 columns are treated as double entries
    NoDuplicates = Table.Distinct(Typed),
    Tidy = Table.TransformColumns(NoDuplicates, {
        {"StockCode", each Text.Upper(Text.Trim(_)), type text},
        {"Description", each if _ = null then null else Text.Trim(_), type text}}),
    NonProductCodes = {"POST", "DOT", "M", "C2", "D", "S", "BANK CHARGES", "AMAZONFEE", "CRUK", "B"},
    // The order of these tests matters: the first one that is true wins
    AddLineType = Table.AddColumn(Tidy, "LineType", each
        if [InvoiceNo] = "556444" and [StockCode] = "22502" then "Excluded: entry error"
        else if List.Contains(NonProductCodes, [StockCode])
            or Text.StartsWith([StockCode], "GIFT_")
            or Text.StartsWith([InvoiceNo], "A") then "Excluded: non-product"
        else if Text.StartsWith([InvoiceNo], "C") then "Cancellation"
        else if [Quantity] <= 0 or [UnitPrice] <= 0 then "Excluded: zero price or stock adjustment"
        else "Sale", type text),
    KeepUsed = Table.SelectRows(AddLineType, each [LineType] = "Sale" or [LineType] = "Cancellation"),
    AddGross = Table.AddColumn(KeepUsed, "GrossSales", each if [LineType] = "Sale" then [Quantity] * [UnitPrice] else 0, type number),
    AddCancelled = Table.AddColumn(AddGross, "CancelledValue", each if [LineType] = "Cancellation" then -[Quantity] * [UnitPrice] else 0, type number),
    // Filled only on sales, so counting distinct values gives orders
    AddOrder = Table.AddColumn(AddCancelled, "SalesInvoice", each if [LineType] = "Sale" then [InvoiceNo] else null, type text),
    AddMonth = Table.AddColumn(AddOrder, "Month", each Date.StartOfMonth(DateTime.Date([InvoiceDate])), type date)
in
    AddMonth;

shared Monthly_Sales = let
    Grouped = Table.Group(Clean_Sales, {"Month"}, {
        {"GrossSales", each List.Sum([GrossSales]), type number},
        {"CancelledValue", each List.Sum([CancelledValue]), type number},
        {"Orders", each List.Count(List.Distinct(List.RemoveNulls([SalesInvoice]))), Int64.Type}}),
    AddNet = Table.AddColumn(Grouped, "NetRevenue", each [GrossSales] - [CancelledValue], type number),
    Sorted = Table.Sort(AddNet, {{"Month", Order.Ascending}})
in
    Sorted;

shared Product_Sales = let
    Grouped = Table.Group(Clean_Sales, {"StockCode"}, {
        {"Product", each List.Mode(List.RemoveNulls([Description])), type text},
        {"GrossSales", each List.Sum([GrossSales]), type number},
        {"CancelledValue", each List.Sum([CancelledValue]), type number}}),
    AddNet = Table.AddColumn(Grouped, "NetRevenue", each [GrossSales] - [CancelledValue], type number),
    Sorted = Table.Sort(AddNet, {{"NetRevenue", Order.Descending}})
in
    Sorted;

shared Country_Sales = let
    Grouped = Table.Group(Clean_Sales, {"Country"}, {
        {"GrossSales", each List.Sum([GrossSales]), type number},
        {"CancelledValue", each List.Sum([CancelledValue]), type number},
        {"Orders", each List.Count(List.Distinct(List.RemoveNulls([SalesInvoice]))), Int64.Type}}),
    AddNet = Table.AddColumn(Grouped, "NetRevenue", each [GrossSales] - [CancelledValue], type number),
    Sorted = Table.Sort(AddNet, {{"NetRevenue", Order.Descending}})
in
    Sorted;

shared Customer_Sales = let
    WithID = Table.SelectRows(Clean_Sales, each [CustomerID] <> null and [LineType] = "Sale"),
    Grouped = Table.Group(WithID, {"CustomerID"}, {
        {"Orders", each List.Count(List.Distinct([InvoiceNo])), Int64.Type},
        {"GrossSales", each List.Sum([GrossSales]), type number}}),
    AddRepeat = Table.AddColumn(Grouped, "RepeatCustomer", each if [Orders] >= 2 then "Yes" else "No", type text),
    Sorted = Table.Sort(AddRepeat, {{"GrossSales", Order.Descending}})
in
    Sorted
;
