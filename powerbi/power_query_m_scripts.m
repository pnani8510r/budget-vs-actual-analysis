// ============================================================================
// Power Query M Scripts — Budget vs Actual Analysis (Star Schema)
// Set the path below to your local clone's data\ folder before running:
// Example: "C:\Projects\budget-vs-actual-analysis\data\"
// ============================================================================

// 1. Fact_Budget_Actual
let
    Source = Csv.Document(
        File.Contents("C:\path\to\budget-vs-actual-analysis\data\Fact_Budget_Actual.csv"),
        [Delimiter = ",", Columns = 14, Encoding = 65001, QuoteStyle = QuoteStyle.None]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(PromotedHeaders, {
        {"Transaction_ID", type text},
        {"Date_Key", type text},
        {"Month", type text},
        {"Quarter", type text},
        {"Region_ID", type text},
        {"Region", type text},
        {"Dept_ID", type text},
        {"Department", type text},
        {"Category", type text},
        {"Budget_USD", Int64.Type},
        {"Actual_USD", Int64.Type},
        {"Variance_USD", Int64.Type},
        {"Variance_Pct", type number},
        {"Status", type text}
    }),
    TrimmedText = Table.TransformColumns(TypedColumns, {
        {"Region", Text.Trim},
        {"Department", Text.Trim},
        {"Category", Text.Trim}
    }),
    FilteredValidRows = Table.SelectRows(TrimmedText, each [Budget_USD] > 0),
    AddedMonthStartDate = Table.AddColumn(
        FilteredValidRows,
        "Month_Start_Date",
        each Date.FromText([Date_Key] & "-01"),
        type date
    )
in
    AddedMonthStartDate;


// 2. Dim_Date
let
    Source = Csv.Document(
        File.Contents("C:\path\to\budget-vs-actual-analysis\data\Dim_Date.csv"),
        [Delimiter = ",", Columns = 5, Encoding = 65001, QuoteStyle = QuoteStyle.None]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(PromotedHeaders, {
        {"Date_Key", type text},
        {"Month_Name", type text},
        {"Month_Num", Int64.Type},
        {"Quarter", type text},
        {"Fiscal_Year", type text}
    }),
    AddedMonthStartDate = Table.AddColumn(
        TypedColumns,
        "Month_Start_Date",
        each Date.FromText([Date_Key] & "-01"),
        type date
    )
in
    AddedMonthStartDate;


// 3. Dim_Region
let
    Source = Csv.Document(
        File.Contents("C:\path\to\budget-vs-actual-analysis\data\Dim_Region.csv"),
        [Delimiter = ",", Columns = 3, Encoding = 65001, QuoteStyle = QuoteStyle.None]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(PromotedHeaders, {
        {"Region_ID", type text},
        {"Region_Name", type text},
        {"Regional_Director", type text}
    })
in
    TypedColumns;


// 4. Dim_Department
let
    Source = Csv.Document(
        File.Contents("C:\path\to\budget-vs-actual-analysis\data\Dim_Department.csv"),
        [Delimiter = ",", Columns = 4, Encoding = 65001, QuoteStyle = QuoteStyle.None]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    TypedColumns = Table.TransformColumnTypes(PromotedHeaders, {
        {"Dept_ID", type text},
        {"Department_Name", type text},
        {"Division", type text},
        {"Primary_Category", type text}
    })
in
    TypedColumns;
