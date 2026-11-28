// Create each query: Power BI Desktop > Home > Transform data > New Source > Blank Query >
// Advanced Editor. Paste ONE block and rename the query to the name in its header.
// Only input columns are loaded; calculated values come from DAX, so results do not
// depend on Excel's saved formula results.

// ===== Query: WorkbookPath  (edit to your own path) =====
"C:\Projects\ProjectPulse-AI\data\ProjectPulse_Tracker.xlsx" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]

// ===== Query: Settings =====
let
    Source = Excel.Workbook(File.Contents(WorkbookPath), null, true),
    About = Source{[Item="About", Kind="Sheet"]}[Data],
    AsOf = Date.From(About{2}[Column2]),
    Result = #table(type table [AsOfDate = date], {{AsOf}})
in
    Result

// ===== Query: Projects =====
let
    Source = Excel.Workbook(File.Contents(WorkbookPath), null, true),
    Data = Source{[Item="Projects", Kind="Sheet"]}[Data],
    Headed = Table.PromoteHeaders(Data, [PromoteAllScalars=true]),
    Selected = Table.SelectColumns(Headed, {"Project ID","Project Name","Project Manager","Client Name","Start Date","Deadline","Priority","Project Status"}),
    Rows = Table.SelectRows(Selected, each [Project ID] <> null and [Project ID] <> ""),
    Typed = Table.TransformColumnTypes(Rows, {{"Project ID", type text},{"Project Name", type text},{"Project Manager", type text},{"Client Name", type text},{"Start Date", type date},{"Deadline", type date},{"Priority", type text},{"Project Status", type text}})
in
    Typed

// ===== Query: Tasks =====
let
    Source = Excel.Workbook(File.Contents(WorkbookPath), null, true),
    Data = Source{[Item="Tasks", Kind="Sheet"]}[Data],
    Headed = Table.PromoteHeaders(Data, [PromoteAllScalars=true]),
    Selected = Table.SelectColumns(Headed, {"Task ID","Project ID","Task Name","Assigned Employee","Start Date","Due Date","Completion Date","Priority","Task Status","Progress Percentage","Remarks"}),
    Rows = Table.SelectRows(Selected, each [Task ID] <> null and [Task ID] <> ""),
    Typed = Table.TransformColumnTypes(Rows, {{"Task ID", type text},{"Project ID", type text},{"Task Name", type text},{"Assigned Employee", type text},{"Start Date", type date},{"Due Date", type date},{"Completion Date", type date},{"Priority", type text},{"Task Status", type text},{"Progress Percentage", type number},{"Remarks", type text}}),
    // Invalid cells become null. Check View > Column quality before applying.
    Clean = Table.ReplaceErrorValues(Typed, {{"Start Date", null},{"Due Date", null},{"Completion Date", null},{"Progress Percentage", null}})
in
    Clean

// ===== Query: Employees =====
let
    Source = Excel.Workbook(File.Contents(WorkbookPath), null, true),
    Data = Source{[Item="Employees", Kind="Sheet"]}[Data],
    Headed = Table.PromoteHeaders(Data, [PromoteAllScalars=true]),
    // Email is not needed for reporting, so it is not loaded.
    Selected = Table.SelectColumns(Headed, {"Employee ID","Employee Name","Department"}),
    Rows = Table.SelectRows(Selected, each [Employee ID] <> null and [Employee ID] <> ""),
    Typed = Table.TransformColumnTypes(Rows, {{"Employee ID", type text},{"Employee Name", type text},{"Department", type text}})
in
    Typed

// ===== Query: Risks =====
let
    Source = Excel.Workbook(File.Contents(WorkbookPath), null, true),
    Data = Source{[Item="Risks and Issues", Kind="Sheet"]}[Data],
    Headed = Table.PromoteHeaders(Data, [PromoteAllScalars=true]),
    Rows = Table.SelectRows(Headed, each [Risk ID] <> null and [Risk ID] <> ""),
    Typed = Table.TransformColumnTypes(Rows, {{"Risk ID", type text},{"Project ID", type text},{"Risk Description", type text},{"Severity", type text},{"Responsible Person", type text},{"Resolution Status", type text},{"Mitigation Plan", type text}})
in
    Typed
