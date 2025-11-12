using System;
using System.Text;
using System.Collections.Generic;
using BigQueryExcelAddin2.Models;
using BigQueryExcelAddin2.Helpers;
using Excel = Microsoft.Office.Interop.Excel;
using System.Configuration;
using System.Runtime.InteropServices;

namespace BigQueryExcelAddin2.Services
{
    public class PowerQueryService
    {
        private readonly string projectId;

        public PowerQueryService()
        {
            projectId = ConfigurationManager.AppSettings["BigQueryProjectId"];
        }

        public bool IsPowerQueryAvailable()
        {
            try
            {
                var excel = Globals.ThisAddIn.Application;
                int version = int.Parse(excel.Version.Split('.')[0]);

                Logger.Log($"Excel version: {version}");
                return version >= 16;
            }
            catch (Exception ex)
            {
                Logger.Log($"Error checking Power Query availability: {ex.Message}");
                return false;
            }
        }

        public bool IsVBAAccessEnabled()
        {
            try
            {
                var excel = Globals.ThisAddIn.Application;
                var workbook = excel.ActiveWorkbook;
                var test = workbook.VBProject;

                Logger.Log("VBA access is enabled");
                return true;
            }
            catch (Exception ex)
            {
                Logger.Log($"VBA access not enabled: {ex.Message}");
                return false;
            }
        }

        public void CreatePowerQueryAndPivotViaVBA(string queryName, FilterOptions filters, bool createPivot)
        {
            try
            {
                Logger.Log($"=== Creating Power Query{(createPivot ? " + Pivot" : "")} via VBA ===");
                Logger.Log($"Query name: {queryName}");

                var excel = Globals.ThisAddIn.Application;
                var workbook = excel.ActiveWorkbook;

                if (!IsVBAAccessEnabled())
                {
                    throw new Exception(
                        "VBA automation requires 'Trust access to VBA project object model'.\n\n" +
                        "ENABLE IT:\n" +
                        "File → Options → Trust Center → Trust Center Settings\n" +
                        "→ Macro Settings → ☑ Trust access to the VBA project object model\n\n" +
                        "Restart Excel and try again.");
                }

                // Generate M code
                string mCode = GenerateMCodeForFilters(filters);
                Logger.Log("M code generated");

                // Escape for VBA
                string escapedMCode = EscapeForVBA(mCode);

                // Generate VBA code - Creates query AND loads it to create connection
                string vbaCode = GenerateQueryAndConnectionVBACode(queryName, escapedMCode, filters.TableName);

                Logger.Log("VBA code generated, executing...");

                // Access VBA project
                dynamic vbProject = workbook.VBProject;
                dynamic vbComponents = vbProject.VBComponents;

                // Remove existing temp module
                try
                {
                    dynamic existingModule = vbComponents.Item("TempPQModule");
                    vbComponents.Remove(existingModule);
                }
                catch { }

                // Add new module
                Logger.Log("Adding VBA module...");
                dynamic vbModule = vbComponents.Add(1);
                vbModule.Name = "TempPQModule";

                // Add code to module
                dynamic codeModule = vbModule.CodeModule;
                codeModule.AddFromString(vbaCode);

                Logger.Log("Executing VBA macro...");

                // Execute
                excel.Run("TempPQModule.CreatePowerQueryWithConnection");

                Logger.Log("VBA macro executed - Query and connection created");

                // Wait for Excel to fully register the connection
                Logger.Log("Waiting for Excel to register connection...");
                System.Threading.Thread.Sleep(3000);

                // Force Excel to update its object model
                excel.Calculate();
                System.Windows.Forms.Application.DoEvents();

                // Clean up VBA module
                try
                {
                    vbComponents.Remove(vbModule);
                    Logger.Log("Temp module removed");
                }
                catch (Exception cleanupEx)
                {
                    Logger.Log($"Cleanup warning: {cleanupEx.Message}");
                }

                // NOW CREATE PIVOT FROM C# (more reliable than VBA)
                if (createPivot)
                {
                    Logger.Log("Creating pivot table from C#...");
                    CreatePivotTableFromConnection(queryName, filters.TableName);
                }

                Logger.Log("✓ Power Query" + (createPivot ? " and Pivot" : "") + " created successfully!");
            }
            catch (Exception ex)
            {
                Logger.Log($"ERROR in CreatePowerQueryAndPivotViaVBA: {ex}");
                throw;
            }
        }

        private void CreatePivotTableFromConnection(string queryName, string tableName)
        {
            try
            {
                var excel = Globals.ThisAddIn.Application;
                var workbook = excel.ActiveWorkbook;

                Logger.Log($"Looking for connection: {queryName}");

                // Wait and retry to find connection from C#
                Excel.WorkbookConnection queryConn = null;
                int retries = 30;
                int waitMs = 1000;

                for (int i = 0; i < retries; i++)
                {
                    try
                    {
                        // Force Excel to recalculate/refresh its object model
                        excel.Calculate();
                        System.Windows.Forms.Application.DoEvents();

                        int connCount = workbook.Connections.Count;
                        Logger.Log($"  Attempt {i + 1}/{retries} - Found {connCount} connection(s)");

                        // Use indexed access instead of foreach (more reliable with COM)
                        for (int c = 1; c <= connCount; c++)
                        {
                            try
                            {
                                Excel.WorkbookConnection conn = workbook.Connections[c];
                                string connName = conn.Name;
                                Logger.Log($"    Connection[{c}]: '{connName}'");

                                if (connName == queryName || connName.Contains(queryName))
                                {
                                    queryConn = conn;
                                    Logger.Log($"    ✓ MATCHED: '{connName}'");
                                    break;
                                }
                            }
                            catch (Exception connEx)
                            {
                                Logger.Log($"    Error reading connection {c}: {connEx.Message}");
                            }
                        }

                        if (queryConn != null)
                            break;

                        if (connCount == 0)
                        {
                            Logger.Log($"    No connections yet, waiting...");
                        }

                        System.Threading.Thread.Sleep(waitMs);
                    }
                    catch (Exception ex)
                    {
                        Logger.Log($"  Error accessing connections: {ex.Message}");
                        System.Threading.Thread.Sleep(waitMs);
                    }
                }

                if (queryConn == null)
                {
                    Logger.Log("Connection search FAILED.");
                    Logger.Log($"  Workbook name: {workbook.Name}");
                    Logger.Log($"  Total connection attempts: {retries}");

                    throw new Exception(
                        $"Connection '{queryName}' not found after {retries} attempts.\n\n" +
                        "The Power Query was created but Excel needs more time.\n" +
                        "Please check the Queries & Connections pane (Data → Queries & Connections)\n" +
                        "to see if the query exists. You can create the pivot manually:\n\n" +
                        "1. Insert → PivotTable\n" +
                        "2. Use External Data Source\n" +
                        "3. Choose connection: " + queryName);
                }

                Logger.Log("Connection found! Creating pivot sheet...");

                // Create pivot sheet
                string pivotSheetName = $"Pivot_{tableName.Replace(" ", "_")}";
                if (pivotSheetName.Length > 31)
                    pivotSheetName = pivotSheetName.Substring(0, 31);

                // Remove existing sheet if exists
                try
                {
                    Excel.Worksheet existingSheet = (Excel.Worksheet)workbook.Worksheets[pivotSheetName];
                    excel.DisplayAlerts = false;
                    existingSheet.Delete();
                    excel.DisplayAlerts = true;
                }
                catch { }

                // Create new sheet at beginning
                Excel.Worksheet pivotSheet = (Excel.Worksheet)workbook.Worksheets.Add(
                    Before: workbook.Worksheets[1]);
                pivotSheet.Name = pivotSheetName;

                Logger.Log($"Pivot sheet created: {pivotSheetName}");

                // Create PivotCache from connection
                Logger.Log("Creating PivotCache from connection...");

                Excel.PivotCache pivotCache = workbook.PivotCaches().Create(
                    SourceType: Excel.XlPivotTableSourceType.xlExternal,
                    SourceData: queryConn,
                    Version: Excel.XlPivotTableVersionList.xlPivotTableVersion15);

                Logger.Log("PivotCache created, creating PivotTable...");

                // Create PivotTable
                Excel.PivotTable pivotTable = pivotCache.CreatePivotTable(
                    TableDestination: pivotSheet.Range["A3"],
                    TableName: $"PivotTable_{tableName.Replace(" ", "_")}",
                    DefaultVersion: Excel.XlPivotTableVersionList.xlPivotTableVersion15);

                Logger.Log("PivotTable created, configuring...");

                // Configure pivot table
                pivotTable.ManualUpdate = false;
                pivotTable.EnableFieldList = true;
                pivotTable.EnableWizard = true;
                pivotTable.EnableDrilldown = true;
                pivotTable.InGridDropZones = true;
                pivotTable.RowAxisLayout(Excel.XlLayoutRowType.xlTabularRow);

                // Add title
                var titleCell = pivotSheet.Range["A1"];
                titleCell.Value2 = $"Pivot Table: {tableName}";
                titleCell.Font.Bold = true;
                titleCell.Font.Size = 14;
                titleCell.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(68, 114, 196));

                // Activate sheet
                pivotSheet.Activate();
                pivotSheet.Range["A3"].Select();

                Logger.Log("✓ Pivot table created successfully!");

                System.Windows.Forms.MessageBox.Show(
                    $"✓ SUCCESS!\n\n" +
                    $"Power Query: {queryName}\n" +
                    $"Connection: ✓ Ready\n" +
                    $"Pivot Table: {pivotSheetName}\n\n" +
                    $"NEXT STEPS:\n" +
                    $"• Pivot Table Field List should appear on right\n" +
                    $"• Drag fields to build your analysis\n" +
                    $"• Right-click pivot → Refresh to update data\n\n" +
                    $"FEATURES:\n" +
                    $"→ No row limits (uses connection)\n" +
                    $"→ Refreshable from BigQuery\n" +
                    $"→ Clean workbook (no data sheets)",
                    "Pivot Table Created",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Logger.Log($"ERROR creating pivot: {ex}");
                throw new Exception(
                    $"Power Query created successfully, but pivot creation failed:\n\n" +
                    $"{ex.Message}\n\n" +
                    $"You can create the pivot manually:\n" +
                    $"1. Insert → PivotTable\n" +
                    $"2. Use External Data Source\n" +
                    $"3. Choose connection: {queryName}");
            }
        }

        private string GenerateMCodeForFilters(FilterOptions filters)
        {
            var sb = new StringBuilder();

            sb.AppendLine("let");
            sb.AppendLine($"    Source = Odbc.DataSource(\"DSN=BigQueryDSN\", [HierarchicalNavigation=true]),");
            sb.AppendLine($"    Database = Source{{[Name=\"{projectId}\",Kind=\"Database\"]}}[Data],");
            sb.AppendLine($"    Schema = Database{{[Name=\"{filters.DatasetId}\",Kind=\"Schema\"]}}[Data],");
            sb.AppendLine($"    Table = Schema{{[Name=\"{filters.TableName}\",Kind=\"Table\"]}}[Data]");

            if (!string.IsNullOrEmpty(filters.DateColumnName))
            {
                sb.Append(",");
                sb.AppendLine($"    FilteredRows = Table.SelectRows(Table, each [{filters.DateColumnName}] >= #date({filters.StartDate:yyyy,M,d}) and [{filters.DateColumnName}] <= #date({filters.EndDate:yyyy,M,d}))");
                sb.AppendLine("in");
                sb.AppendLine("    FilteredRows");
            }
            else
            {
                sb.AppendLine("in");
                sb.AppendLine("    Table");
            }

            return sb.ToString();
        }

        private string EscapeForVBA(string text)
        {
            string escaped = text.Replace("\"", "\"\"");
            var lines = escaped.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
            var result = new StringBuilder();

            for (int i = 0; i < lines.Length; i++)
            {
                if (i == 0)
                {
                    result.Append($"\"{lines[i]}\"");
                }
                else
                {
                    result.Append($" & vbCrLf & \"{lines[i]}\"");
                }
            }

            return result.ToString();
        }

        private string GenerateQueryAndConnectionVBACode(string queryName, string escapedMCode, string tableName)
        {
            return $@"
Sub CreatePowerQueryWithConnection()
    On Error GoTo ErrorHandler

    Dim wb As Workbook
    Set wb = ActiveWorkbook

    Application.ScreenUpdating = False
    Application.DisplayStatusBar = True
    Application.Calculation = xlCalculationManual

    ' === CLEAN UP EXISTING ===
    On Error Resume Next

    ' Remove existing connection sheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = ""_PQ_{queryName}"" Then
            Application.DisplayAlerts = False
            ws.Delete
            Application.DisplayAlerts = True
            Exit For
        End If
    Next ws

    ' Remove existing query
    Dim existingQuery As WorkbookQuery
    Set existingQuery = wb.Queries(""{queryName}"")
    If Not existingQuery Is Nothing Then
        existingQuery.Delete
        Application.Wait (Now + TimeValue(""00:00:01""))
    End If

    ' Remove existing connections
    Dim i As Integer
    For i = wb.Connections.Count To 1 Step -1
        If InStr(wb.Connections(i).Name, ""{queryName}"") > 0 Then
            wb.Connections(i).Delete
        End If
    Next i

    Application.Wait (Now + TimeValue(""00:00:01""))

    On Error GoTo ErrorHandler

    ' === CREATE POWER QUERY ===
    Application.StatusBar = ""Creating Power Query: {queryName}...""

    Dim mFormula As String
    mFormula = {escapedMCode}

    ' Create the query
    Dim pq As WorkbookQuery
    Set pq = wb.Queries.Add( _
        Name:=""{queryName}"", _
        Formula:=mFormula, _
        Description:=""BigQuery: {tableName}"")

    Application.StatusBar = ""Power Query created, loading data...""
    DoEvents

    ' === LOAD QUERY TO CREATE CONNECTION ===
    ' Create a hidden sheet to load the query
    Dim connSheet As Worksheet
    Set connSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    connSheet.Name = ""_PQ_{queryName}""
    connSheet.Visible = xlSheetVeryHidden

    ' Load the query to the sheet - THIS CREATES THE CONNECTION
    Dim qt As ListObject
    Set qt = connSheet.ListObjects.Add( _
        SourceType:=xlSrcQuery, _
        Source:=pq, _
        Destination:=connSheet.Range(""A1""))

    qt.Name = ""{queryName}_Table""

    ' Refresh to establish connection
    Application.StatusBar = ""Establishing connection to BigQuery...""
    qt.QueryTable.BackgroundQuery = False
    qt.QueryTable.Refresh BackgroundQuery:=False

    ' Wait for connection to be fully registered
    Application.Wait (Now + TimeValue(""00:00:02""))
    DoEvents

    Application.StatusBar = ""Connection ready!""

CleanExit:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox ""Error creating Power Query: "" & Err.Description & "" ("" & Err.Number & "")"", vbCritical
    Resume CleanExit
End Sub
";
        }
    }
}
