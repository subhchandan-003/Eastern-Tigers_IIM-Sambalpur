// ================================================================
// INSIGHTIFY — Power Query M Code for Power BI
// ================================================================
// Use: Home → Transform Data → Advanced Editor → paste each query
// ================================================================


// ─── QUERY 1: Fact_Restaurants ─────────────────────────────────
// In Power BI: Get Data → Text/CSV → select Fact_Restaurants.csv

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\data\Fact_Restaurants.csv"),
        [Delimiter=",", Columns=23, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_id", Int64.Type},
        {"restaurant_name", type text},
        {"rating", type number},
        {"num_votes", Int64.Type},
        {"cost_for_two", type number},
        {"cuisine_count", Int64.Type},
        {"online_order", type text},
        {"table_booking", type text},
        {"location", type text},
        {"restaurant_type", type text},
        {"service_type", type text},
        {"popular_dish", type text},
        {"cuisines", type text},
        {"high_rated", type logical},
        {"multi_cuisine", type logical},
        {"rating_category", type text},
        {"rating_category_sort", Int64.Type},
        {"cost_category", type text},
        {"cost_category_sort", Int64.Type},
        {"cuisine_diversity", type text},
        {"cuisine_diversity_sort", Int64.Type},
        {"engagement_level", type text},
        {"engagement_level_sort", Int64.Type}
    })
in
    Types


// ─── QUERY 2: Dim_Location ────────────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\data\Dim_Location.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"location", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type},
        {"high_rated_count", Int64.Type},
        {"online_order_count", Int64.Type},
        {"high_rated_pct", type number},
        {"online_order_pct", type number}
    })
in
    Types


// ─── QUERY 3: Dim_RestaurantType ──────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\data\Dim_RestaurantType.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_type", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type}
    })
in
    Types


// ─── QUERY 4: Dim_ServiceType ─────────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\data\Dim_ServiceType.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"service_type", type text},
        {"restaurant_count", Int64.Type},
        {"avg_rating", type number},
        {"avg_cost", type number}
    })
in
    Types


// ─── QUERY 5: Summary_TopChains ───────────────────────────────

let
    Source = Csv.Document(
        File.Contents(DataFilePath & "\data\Summary_TopChains.csv"),
        [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Types = Table.TransformColumnTypes(Headers, {
        {"restaurant_name", type text},
        {"branch_count", Int64.Type},
        {"avg_rating", type number},
        {"rating_std", type number},
        {"min_rating", type number},
        {"max_rating", type number},
        {"avg_cost", type number},
        {"total_votes", Int64.Type}
    })
in
    Types


// ─── PARAMETER: DataFilePath ──────────────────────────────────
// Create this parameter in Power Query:
// Home → Manage Parameters → New Parameter
//   Name: DataFilePath
//   Type: Text
//   Current Value: <full path to the powerbi folder>
//   e.g.: C:\Users\LENOVO\Downloads\699d89d586cc0_Insightify_R1\powerbi

