Imports System.IO ' Import System.IO for file and path operations
Imports System.Reflection ' Import Reflection to inspect ReliaSoftAPI objects at runtime
Imports System.Collections ' Import non-generic collections for reflection fallbacks
Imports System.Linq ' Import Linq extensions for grouping and ordering
Imports Microsoft.Office.Interop.Excel ' Import Excel interop to interact with Excel files
Imports ReliaSoftAPI ' Import ReliaSoft API types for repository and RawDataSet manipulation

Public Module RepositoryCreation ' Define module named RepositoryCreation to contain program entry point and helpers
    Private logWriter As StreamWriter = Nothing ' Module-level StreamWriter used to write the per-run audit log

    Private Structure TransferScope
        Public AnalysisMode As LoadExcelData.BatchAnalysisMode
        Public Year As Integer
        Public Month As Integer
        Public Label As String
        Public DataSetSuffix As String
    End Structure

    Private Function BuildTransferScopes(monthList As List(Of DateTime),
                                         analysisMode As LoadExcelData.BatchAnalysisMode) As List(Of TransferScope)
        Dim scopes As New List(Of TransferScope)()
        If analysisMode = LoadExcelData.BatchAnalysisMode.Overall Then
            scopes.Add(New TransferScope With {
                .AnalysisMode = LoadExcelData.BatchAnalysisMode.Overall,
                .Year = 0,
                .Month = 0,
                .Label = "Overall",
                .DataSetSuffix = "Overall"
            })
            Return scopes
        End If

        For Each monthDt As DateTime In monthList
            scopes.Add(New TransferScope With {
                .AnalysisMode = LoadExcelData.BatchAnalysisMode.Monthly,
                .Year = monthDt.Year,
                .Month = monthDt.Month,
                .Label = $"{monthDt.Year}-{monthDt.Month:00}",
                .DataSetSuffix = $"{monthDt.Year}{monthDt.Month:00}"
            })
        Next
        Return scopes
    End Function

    Private Function BuildDataSetName(repairCode As String,
                                      partCode As String,
                                      scope As TransferScope) As String
        Return $"{repairCode}_{partCode}_{scope.DataSetSuffix}"
    End Function

    Sub Main() ' Program entry point for the console application
        Dim sourceExcel As String = "D:\BaiduSyncdisk\01-ReliaSoft\12-Pre sale customer\laoban\lanban-Warranty-Fitted.xlsx" ' Full path to source Excel file containing warranty and sales data
        Dim repoPath As String = "D:\BaiduSyncdisk\01-ReliaSoft\12-Pre sale customer\laoban\Laoban-Warranty.rsr26" ' Full path to the ReliaSoft repository file
        ' Make sure the shared log is initialised (silent no-op if already up)
        AppLog.Init()
        DoTransfer(repoPath, sourceExcel, False, LoadExcelData.BatchAnalysisMode.Monthly)


    End Sub

    Private Sub DoTransfer(ByVal repoPath As String,
                           ByVal sourceExcel As String,
                           ByVal overwriteAll As Boolean,
                           ByVal analysisMode As LoadExcelData.BatchAnalysisMode)
        Dim excelFileName As String = Path.GetFileName(sourceExcel) ' Extract the Excel file name from the path
        Dim logFileName As String = $"Meta Data for RS Repository-'{excelFileName}'.txt" ' Compose the log file name using the Excel file name
        Dim logFolder As String = Path.GetDirectoryName(sourceExcel) ' Get the folder of the source Excel file
        If String.IsNullOrWhiteSpace(logFolder) Then logFolder = Directory.GetCurrentDirectory() ' Fallback to current directory if Excel folder is empty
        Dim logPath As String = Path.Combine(logFolder, logFileName) ' Combine folder and file name to form the full log file path

        Try ' Top-level Try to ensure logWriter is disposed in the Finally block
            Try ' Try to create the preferred log file in the Excel folder
                logWriter = New StreamWriter(logPath, False, System.Text.Encoding.UTF8) ' Open the log file for writing with UTF-8 encoding, overwrite if exists
            Catch ex As Exception ' Catch exceptions when creating preferred log file
                Dim fallback As String = Path.Combine(Directory.GetCurrentDirectory(), logFileName) ' Compose fallback log path in current directory
                Try ' Try to create fallback log file
                    logWriter = New StreamWriter(fallback, False, System.Text.Encoding.UTF8) ' Open fallback log file for writing
                    logPath = fallback ' Replace logPath with fallback path so Log writes correct path
                Catch ex2 As Exception ' Catch exceptions when creating fallback log file
                    logWriter = Nothing ' If both fail, set logWriter to Nothing and continue with console-only logging
                End Try ' End fallback log creation Try
            End Try ' End preferred log creation Try

            Log($"Log file: {logPath}") ' Write initial log line indicating where logs are written

            Dim savedSets As Integer = 0 ' Counter for number of datasets successfully saved
            Dim skippedByTTF As Integer = 0 ' Counter for datasets skipped due to insufficient TTF count
            Dim skippedByNoData As Integer = 0 ' Counter for datasets skipped due to no data

            LoadExcelData.SourceFilePath = sourceExcel
            Dim calcParams = LoadExcelData.GetCalculationParameters() ' Retrieve actual code combinations and months from the Excel file
            Dim transferScopes As List(Of TransferScope) = BuildTransferScopes(calcParams.MonthList, analysisMode)
            Log($"RDW transfer mode={analysisMode}; actual combinations={calcParams.CodeCombinationList.Count}; analysis scopes={transferScopes.Count}; source months={calcParams.MonthList.Count}.")

            If calcParams.CodeCombinationList.Count = 0 Then
                Throw New InvalidOperationException("No valid RepairCode/PartCode combinations were found in the source Warranty sheet.")
            End If
            If transferScopes.Count = 0 Then
                Throw New InvalidOperationException("No valid Sales months were found for Monthly RDW transfer.")
            End If

            Dim warrantyData As Object = Nothing ' Placeholder variable to hold in-memory warranty worksheet data
            Dim salesData As Object = Nothing ' Placeholder variable to hold in-memory sales worksheet data
            Try ' Try to load all worksheet data into memory to avoid repeated Excel IO
                LoadExcelData.LoadAllData(warrantyData, salesData) ' Load warranty and sales sheet data into memory
                Log("Loaded warranty and sales data into memory.") ' Log successful in-memory load
            Catch ex As Exception ' Catch exceptions raised while loading Excel data
                Log("Unable to load Excel data into memory: " & ex.ToString()) ' Log full exception details for debugging
                Log("Press any key to exit...") ' Inform user that program will wait for a key press
                Console.ReadKey() ' Wait for user input before exiting to allow reading the console/log messages
                Return ' Exit Main because data is required to continue
            End Try ' End Try block for loading Excel data

            Dim analysisEndDate As DateTime
            If Not LoadExcelData.TryGetLatestRepairDate(warrantyData, analysisEndDate) Then
                Throw New InvalidOperationException("No valid Repair Created Date was found in Warranty column 3.")
            End If
            Log($"RDW life unit=days; observation end={analysisEndDate:yyyy-MM-dd}; mode={analysisMode}.")

            Dim validCodeCombinations As List(Of Tuple(Of String, String)) =
                LoadExcelData.GetValidFailureCombinationsFromBuffer(calcParams.CodeCombinationList, warrantyData, salesData)
            Dim excludedCombinationCount As Integer = calcParams.CodeCombinationList.Count - validCodeCombinations.Count
            Log($"V16.01 valid-failure combination precheck: source combinations={calcParams.CodeCombinationList.Count}; retained with TTF>0={validCodeCombinations.Count}; excluded with no valid failures={excludedCombinationCount}.")
            If validCodeCombinations.Count = 0 Then
                Throw New InvalidOperationException("No RepairCode/PartCode combination has a valid failure after date, positive-TTF and Sales-month validation.")
            End If

            Dim MyRepository As Repository = Nothing ' Declare variable that will hold the connected Repository instance
            Try ' Try to validate repository path and connect to repository
                If Not File.Exists(repoPath) Then ' Check that repository file exists at the configured path
                    Log("Repository file not found: " & repoPath) ' Log missing file error
                    Log("Please verify the path and try again.") ' Provide guidance to user
                    Log("Press any key to exit...") ' Prompt user before exit
                    Console.ReadKey() ' Pause for user to read message
                    Return ' Exit Main as repository is required
                End If ' End check for repo file existence

                MyRepository = New Repository() ' Create a new Repository instance from ReliaSoftAPI
                MyRepository.ConnectToRepository(repoPath) ' Connect to the local .rsr26 repository file
                Log("Connected to repository: " & repoPath) ' Log successful connection
            Catch ex As Exception ' Handle exceptions during connection (missing DLLs, locked file, permissions, etc.)
                Log("Failed to connect to repository: " & ex.Message) ' Log brief error message
                Log(ex.ToString()) ' Log full exception details
                Log("Please check RSDB.dll dependency, permissions, or whether another process locks the file.") ' Provide troubleshooting hints
                Log("Press any key to exit...") ' Prompt user before exit
                Console.ReadKey() ' Pause
                Return ' Exit Main because repository connection is required
            End Try ' End Try block for repository connection

            Dim plannedNames As New List(Of String)() ' List to collect the names of RawDataSets that will be created and attempted to save
            For Each combination As Tuple(Of String, String) In validCodeCombinations
                For Each scope As TransferScope In transferScopes
                    plannedNames.Add(BuildDataSetName(combination.Item1, combination.Item2, scope))
                Next
            Next
            Log($"Planned RDW names={plannedNames.Count}. Overall creates one name per actual failure-mode combination; Monthly creates one per combination and Sales month.")

            Dim duplicates As New List(Of String)() ' Prepare list for duplicates detected via direct existence checks
            For Each name As String In plannedNames ' Iterate each planned dataset name
                ' consider both unstarred and starred variants as duplicates
                If RawDataSetExists(MyRepository, name) Or RawDataSetExists(MyRepository, "*" & name) Then
                    duplicates.Add(name) ' Add the base name to duplicates list if either variant exists in repository
                End If
            Next ' End planned name existence checks

            Dim localOverwrite As Boolean = overwriteAll ' parameter will be honored by RunTransferRawData
            If duplicates.Count > 0 Then ' If duplicates were detected
                Log("") ' Log blank line for readability
                Log($"Found {duplicates.Count} duplicate dataset(s) in repository.") ' Log number of duplicates found
                Log("The following datasets already exist:") ' Log heading for list
                For Each d As String In duplicates ' Iterate each duplicate to show to the user
                    Log($" - {d}") ' Log each duplicate name
                Next ' End duplicates listing
                If Not localOverwrite Then
                    ' Ask user via message box in UI scenarios; in console mode default to cancel
                    Try
                        Dim resp = System.Windows.Forms.MessageBox.Show($"Found {duplicates.Count} duplicate dataset(s). Overwrite all?", "Overwrite?", System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Question)
                        If resp = System.Windows.Forms.DialogResult.Yes Then
                            localOverwrite = True
                        Else
                            Log("User cancelled operation due to duplicate datasets. Exiting without saving.")
                            Return
                        End If
                    Catch
                        ' In non-UI console scenarios, do not overwrite
                        Log("Duplicates detected and no overwrite permission; exiting.")
                        Return
                    End Try
                End If
                If localOverwrite Then
                    Log("User chose to overwrite existing duplicate datasets.")
                    TryDeleteExistingRawDataSets(MyRepository, duplicates) ' Try to delete existing datasets if delete method exists
                End If
            Else ' No duplicates were detected
                Log("No duplicate dataset names detected in repository (or none existed).") ' Log no-duplicates result
            End If ' End duplicates processing

            For Each combination As Tuple(Of String, String) In validCodeCombinations
                Dim repairCode As String = combination.Item1
                Dim partCode As String = combination.Item2
                For Each scope As TransferScope In transferScopes
                        Dim filter As LoadExcelData.WeibullFilter ' Declare filter variable to pass to buffer lookup
                        filter.RepairCode = repairCode ' Set filter repair code
                        filter.PartCode = partCode ' Set filter part code
                        filter.Year = scope.Year
                        filter.Month = scope.Month
                        filter.AnalysisMode = scope.AnalysisMode
                        filter.AnalysisEndDate = analysisEndDate

                        Dim weibull As LoadExcelData.WeibullData = Nothing ' Variable to hold returned Weibull data for this filter
                        Try ' Try to retrieve Weibull data from buffered arrays
                            weibull = LoadExcelData.GetWeibullDataFromBuffer(filter, warrantyData, salesData) ' Get TTF and suspension lists for this filter
                        Catch ex As Exception ' Catch any errors from buffer retrieval
                            Log($"Failed to get Weibull data: {repairCode},{partCode},{scope.Label} -> {ex.Message}")
                            Continue For
                        End Try ' End retrieval Try

                        Dim ttfCount As Integer = If(weibull.TTFList, New List(Of Double)()).Count ' Count failure records safely
                        Dim suspCount As Integer = If(weibull.SuspensionList, New List(Of Double)()).Count ' Count suspension records safely
                        Dim totalCount As Integer = ttfCount + suspCount ' Compute combined count for quick checks

                        If totalCount = 0 Then ' If no data present
                            Log($"Skipping (no data): {repairCode},{partCode},{scope.Label}")
                            skippedByNoData += 1 ' Increment no-data counter
                            Continue For ' Skip saving for this filter
                        End If ' End no-data check

                        If ttfCount < LoadExcelData.MinFailures Then ' If not enough failures
                            Log($"Skipping (TTF<{LoadExcelData.MinFailures}): {repairCode},{partCode},{scope.Label} -> TTF={ttfCount}, RecurrentFailures={weibull.RecurrentFailureCount}, Susp={suspCount}")
                            skippedByTTF += 1 ' Increment skipped-by-TTF counter
                            Continue For ' Skip dataset creation for this filter
                        End If ' End TTF threshold check

                        Dim datasetName As String = BuildDataSetName(repairCode, partCode, scope)
                        If weibull.RecurrentFailureCount > 0 Then
                            Log($"Recurrent same-mode failures for {datasetName}: {weibull.RecurrentFailureCount}; intervals use current repair date minus previous same-mode repair date.")
                        End If
                        ' If failures < MinFailures, mark name with a leading '*' to indicate low-confidence
                        Dim saveName As String = datasetName
                        Dim failCountForMark As Integer = If(weibull.TTFList IsNot Nothing, weibull.TTFList.Count, 0)
                        If failCountForMark > 0 AndAlso failCountForMark < LoadExcelData.MarkThreshold Then
                            saveName = "*" & datasetName
                        End If

                        ' Check existence for both variants
                        Dim existsUnstar As Boolean = RawDataSetExists(MyRepository, datasetName)
                        Dim existsStar As Boolean = RawDataSetExists(MyRepository, saveName)

                        If (existsUnstar Or existsStar) AndAlso localOverwrite Then
                            Dim deleted As Boolean = False
                            ' Prefer deleting the exact variant that exists
                            If existsStar Then
                                deleted = DeleteRawDataSetByName(MyRepository, saveName)
                            End If
                            If Not deleted AndAlso existsUnstar Then
                                deleted = DeleteRawDataSetByName(MyRepository, datasetName)
                            End If
                            If deleted Then Log($"Deleted existing dataset before saving: {datasetName}") Else Log($"Could not delete existing dataset (will attempt save): {datasetName}") ' Log deletion result
                        ElseIf (existsUnstar Or existsStar) AndAlso Not localOverwrite Then ' If dataset exists but user did not permit overwrite
                            Log($"Skipping (duplicate & user declined overwrite): {datasetName}") ' Log skip due to user decision
                            Continue For ' Skip saving this duplicate
                        End If ' End per-dataset overwrite handling

                        Dim rawDataSet As New RawDataSet() ' Create RawDataSet object to collect rows
                        rawDataSet.ExtractedName = saveName ' Set dataset's name property (starred if low failures)
                        rawDataSet.ExtractedType = RawDataSetType.Weibull ' Mark dataset type as Weibull

                        Dim addedRows As Integer = 0 ' Local counter to track number of units represented in dataset

                        For Each ttf As Double In weibull.TTFList ' Loop through each TTF (failure) value
                            Dim Row As New RawData() ' Create RawData instance for a single failure unit
                            Row.StateFS = "F" ' Set state field to "F" to indicate failure
                            Row.StateTime = ttf ' Set the failure time value for this unit
                            Row.FailureMode = $"{repairCode}-{partCode}" ' Set a readable failure mode label
                            Row.NumberInState = 1.0 ' Set NumberInState to 1.0 because each failure row represents one unit
                            Try ' Try to add the row to the RawDataSet
                                rawDataSet.AddDataRow(Row) ' Add the failure row via API
                                addedRows += 1 ' Increment the units counter by one for each failure row added
                            Catch ex As Exception ' Catch add-row exceptions
                                Log($"Failed to add failure row to dataset {datasetName}: {ex.Message}") ' Log add-row failure
                            End Try ' End add-row Try
                        Next ' End loop adding individual failure rows

                        Try ' Wrap grouping and adding of suspension records in Try to handle grouping errors
                            If weibull.SuspensionList IsNot Nothing AndAlso weibull.SuspensionList.Count > 0 Then ' Only process grouping if suspensions exist
                                Dim roundedSusp = weibull.SuspensionList.Select(Function(x) Math.Round(x, 6)).ToList() ' Round suspension times to 6 decimals to avoid floating-point grouping issues
                                Dim suspensionGroups = roundedSusp.GroupBy(Function(x) x).OrderBy(Function(g) g.Key) ' Group rounded suspension times and order by time
                                Log($"Suspension groups for {datasetName}: groups={suspensionGroups.Count()} totalSusp={suspCount}") ' Log number of groups and total susp count for verification
                                For Each grp In suspensionGroups ' Iterate each group of equal suspension time
                                    Dim Row As New RawData() ' Create RawData instance representing grouped suspensions
                                    Row.StateFS = "S" ' Set state to "S" to indicate suspension
                                    Row.StateTime = grp.Key ' Set the group's suspension time as StateTime
                                    Row.FailureMode = $"{repairCode}-{partCode}" ' Use same FailureMode label as failures for traceability
                                    Row.NumberInState = Convert.ToDouble(grp.Count()) ' Set NumberInState to the number of suspended units at this time
                                    rawDataSet.AddDataRow(Row) ' Add the grouped suspension row to the RawDataSet
                                    addedRows += grp.Count() ' Increase addedRows by the number of units represented by this grouped row
                                Next ' End group iteration
                            Else ' No suspension records to process
                                Log($"No suspensions to group for {datasetName}") ' Log that there were no suspension records
                            End If ' End check for suspension list presence
                        Catch ex As Exception ' Catch exceptions in grouping logic
                            Log($"Failed to add grouped suspension rows for {datasetName}: {ex.Message}") ' Log grouping error details
                        End Try ' End grouping Try

                        Try ' Try to save constructed dataset to repository
                            MyRepository.DataWarehouse.SaveRawDataSet(rawDataSet) ' Save the dataset into repository via API
                            LogSavedRawDataSet(rawDataSet, addedRows) ' Log successful save with the represented unit count
                            savedSets += 1 ' Increment saved sets counter
                        Catch ex As Exception ' Catch save exceptions
                            Log($"Failed to save to repository: {rawDataSet.ExtractedName} -> {ex.Message}") ' Log save failure
                            Log(ex.ToString()) ' Log full exception details
                            ' Continue processing other datasets even if this save failed
                        End Try ' End save Try
                Next
            Next

            Log("") ' Add an empty line to the log for readability
            Log($"Processing complete. Saved sets: {savedSets}, Skipped (TTF<{LoadExcelData.MinFailures}): {skippedByTTF}, Skipped (no data): {skippedByNoData}") ' Log summary counts
            Log("Press any key to exit...") ' Prompt user before exit
            Console.ReadKey() ' Wait for user input before closing console window
        Finally ' Ensure cleanup of logWriter even if exceptions occur
            If logWriter IsNot Nothing Then ' If logWriter was initialized
                Try ' Try to flush and close the writer cleanly
                    logWriter.Flush() ' Flush buffered content to disk
                    logWriter.Close() ' Close the StreamWriter to release file handle
                Catch ' Suppress exceptions from closing writer to avoid masking primary errors
                End Try ' End Try for closing writer
                logWriter = Nothing ' Null out the writer reference
            End If ' End check for logWriter not Nothing
        End Try ' End top-level Try/Finally
    End Sub

    Private Sub TryDeleteExistingRawDataSets(myRepository As Repository, duplicates As List(Of String))
        For Each name As String In duplicates
            Try
                Dim deleted As Boolean = False
                ' Attempt to delete both starred and unstarred variants
                If DeleteRawDataSetByName(myRepository, name) Then
                    deleted = True
                ElseIf DeleteRawDataSetByName(myRepository, "*" & name) Then
                    deleted = True
                End If

                If deleted Then
                    Log($"Deleted existing dataset: {name}")
                Else
                    Log($"Could not delete existing dataset: {name}")
                End If
            Catch ex As Exception
                Log($"Exception deleting {name}: {ex.Message}")
            End Try
        Next
    End Sub

    Private Sub LogSavedRawDataSet(rawDataSet As RawDataSet, rowCount As Integer) ' Helper to log that a dataset was saved with count
        Log($"Saved: {rawDataSet.ExtractedName} (total units represented={rowCount})") ' Delegate to Log() to write timestamped line to console and file
    End Sub ' End of LogSavedRawDataSet

    Private Sub Log(message As String) ' Unified logging helper that writes timestamped message to console and to log file when available
        Dim line As String = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {message}" ' Prefix message with timestamp for traceability
        Console.WriteLine(line) ' Write message immediately to console for interactive feedback
        ' Mirror to the shared AppLog so failures are visible from the main log too
        AppLog.Info(message)
        If logWriter IsNot Nothing Then ' If the log file is open, attempt to write the same line to it
            Try ' Guard file writes to prevent logging errors from crashing program
                logWriter.WriteLine(line) ' Write the line to log file
                logWriter.Flush() ' Flush to ensure content is persisted promptly
            Catch ' Suppress any IO exceptions during logging to keep main flow running
            End Try ' End Try for file write
        End If ' End check for logWriter not Nothing
    End Sub ' End of Log

    Private Function RawDataSetExists(repo As Repository, name As String) As Boolean ' Robust check whether a dataset with given name exists in repository
        Try ' Try block to avoid throwing exceptions while probing the API via reflection
            Dim dw As Object = repo.DataWarehouse ' Get DataWarehouse object reference
            Dim dwType As Type = dw.GetType() ' Get runtime Type for DataWarehouse

            Dim existCandidates = {"RawDataSetExists", "Exists", "HasRawDataSet", "Contains", "DatasetExists", "DataSetExists"} ' Candidate method names for existence check
            For Each mName As String In existCandidates ' Iterate candidate method names
                Dim mi As MethodInfo = dwType.GetMethod(mName, BindingFlags.Public Or BindingFlags.Instance) ' Try to find the method
                If mi IsNot Nothing Then ' If method is found
                    Dim params = mi.GetParameters() ' Inspect parameters
                    If params.Length = 1 AndAlso params(0).ParameterType Is GetType(String) Then ' If signature matches (string) -> bool
                        Dim res As Object = mi.Invoke(dw, New Object() {name}) ' Invoke the existence check with the dataset name
                        If TypeOf res Is Boolean Then ' If return value is boolean
                            Return Convert.ToBoolean(res) ' Return boolean result to caller
                        End If ' End return-type check
                    End If ' End param check
                End If ' End method check
            Next ' End existence method check loop

            Dim getCandidates = {"GetRawDataSet", "GetRawDataSetByName", "FindRawDataSet", "GetDataset", "FindDataset", "Item"} ' Candidate getters
            For Each gName As String In getCandidates ' Iterate candidate getter method names
                Dim gmi As MethodInfo = dwType.GetMethod(gName, BindingFlags.Public Or BindingFlags.Instance) ' Try to get method info
                If gmi IsNot Nothing Then ' If method exists
                    Dim gps = gmi.GetParameters() ' Get method parameters
                    If gps.Length = 1 AndAlso gps(0).ParameterType Is GetType(String) Then ' If method accepts a single string parameter
                        Dim result As Object = gmi.Invoke(dw, New Object() {name}) ' Invoke it with the dataset name
                        If result IsNot Nothing Then ' If result is non-null, dataset exists
                            Return True ' Return true to indicate existence
                        End If ' End null check
                    End If ' End params check
                End If ' End method existence check
            Next ' End getter candidates loop

            Dim candidateProps = {"RawDataSets", "RawDataSetCollection", "DataSets", "Datasets"} ' Candidate collection property names
            For Each propName As String In candidateProps ' Iterate candidate property names
                Dim prop As Reflection.PropertyInfo = dwType.GetProperty(propName, BindingFlags.Public Or BindingFlags.Instance) ' Try get property
                If prop IsNot Nothing Then ' If property found
                    Dim col As Object = prop.GetValue(dw) ' Get the collection
                    Dim colEnum As IEnumerable = TryCast(col, IEnumerable) ' Try to cast to IEnumerable
                    If colEnum IsNot Nothing Then ' If cast succeeded
                        For Each item In colEnum ' Iterate each item in collection
                            Try ' Try to extract name property from each item
                                Dim nameProp As Reflection.PropertyInfo = item.GetType().GetProperty("ExtractedName", BindingFlags.Public Or BindingFlags.Instance) ' Look for ExtractedName
                                If nameProp IsNot Nothing Then ' If present
                                    Dim nm As Object = nameProp.GetValue(item) ' Read the name value
                                    If nm IsNot Nothing AndAlso String.Equals(nm.ToString(), name, StringComparison.OrdinalIgnoreCase) Then ' Compare ignoring case
                                        Return True ' Found a match, return true
                                    End If ' End compare
                                End If ' End nameProp check
                            Catch ' Ignore per-item exceptions and continue enumeration
                            End Try ' End inner Try
                        Next ' End item enumeration
                    End If ' End colEnum check
                End If ' End prop check
            Next ' End collection property loop
        Catch ex As Exception ' Catch reflection errors to avoid crash
            Log("Warning: RawDataSetExists reflection probe failed: " & ex.Message) ' Log that reflection-based probe failed
        End Try ' End Try for reflection-based existence checks

        Return False ' If none of the checks reported existence, return False as default
    End Function ' End of RawDataSetExists

    Private Function DeleteRawDataSetByName(repo As Repository, name As String) As Boolean ' Attempt to delete a single RawDataSet by name using various reflection strategies
        Try ' Wrap deletion attempts to avoid throwing to caller
            Dim dw As Object = repo.DataWarehouse ' Get DataWarehouse object
            Dim dwType As Type = dw.GetType() ' Get runtime Type for reflection

            Dim deleteCandidates = {"DeleteRawDataSet", "RemoveRawDataSet", "DeleteDataSet", "RemoveDataSet", "DeleteDataset", "RemoveDataset"} ' Candidate delete method names
            For Each methodName As String In deleteCandidates ' Iterate candidate delete method names
                Dim mi As MethodInfo = dwType.GetMethod(methodName, BindingFlags.Public Or BindingFlags.Instance) ' Try to find method
                If mi IsNot Nothing Then ' If method found
                    Dim params = mi.GetParameters() ' Inspect parameters
                    If params.Length = 1 AndAlso params(0).ParameterType Is GetType(String) Then ' If signature matches (string)
                        mi.Invoke(dw, New Object() {name}) ' Invoke deletion by name
                        Return True ' Return true if no exception thrown
                    ElseIf params.Length = 1 Then ' If a single parameter but not string, try passing the string anyway (some APIs accept object)
                        mi.Invoke(dw, New Object() {name}) ' Attempt delete with string parameter
                        Return True ' Return true if invocation succeeded
                    End If ' End params handling
                End If ' End method found check
            Next ' End candidate delete methods loop

            ' If no delete method found, try enumerating dataset collection and remove by item or call item.Delete()
            Dim candidateProps = {"RawDataSets", "RawDataSetCollection", "DataSets", "Datasets"} ' Candidate collection property names
            For Each propName As String In candidateProps ' Iterate candidate collection names
                Dim prop As Reflection.PropertyInfo = dwType.GetProperty(propName, BindingFlags.Public Or BindingFlags.Instance) ' Try to get property
                If prop IsNot Nothing Then ' If property exists
                    Dim col As Object = prop.GetValue(dw) ' Get the collection instance
                    Dim colEnum As IEnumerable = TryCast(col, IEnumerable) ' Try to cast to IEnumerable
                    If colEnum IsNot Nothing Then ' If cast succeeded
                        For Each item In colEnum ' Iterate items in collection
                            Try ' Try to match by ExtractedName property
                                Dim nameProp As Reflection.PropertyInfo = item.GetType().GetProperty("ExtractedName", BindingFlags.Public Or BindingFlags.Instance) ' Find ExtractedName
                                If nameProp IsNot Nothing Then ' If ExtractedName present
                                    Dim nm As Object = nameProp.GetValue(item) ' Read name
                                    If nm IsNot Nothing AndAlso String.Equals(nm.ToString(), name, StringComparison.OrdinalIgnoreCase) Then ' If name matches
                                        ' Try to remove via DataWarehouse remove method that accepts object
                                        Dim removeMethodCandidates = {"Remove", "RemoveRawDataSet", "Delete", "DeleteRawDataSet"} ' Candidate remove method names
                                        For Each rmName As String In removeMethodCandidates ' Iterate candidate removal methods
                                            Dim rmi As MethodInfo = dwType.GetMethod(rmName, BindingFlags.Public Or BindingFlags.Instance) ' Try to find removal method
                                            If rmi IsNot Nothing Then ' If removal method found
                                                Dim rparams = rmi.GetParameters() ' Inspect parameters
                                                If rparams.Length = 1 Then ' If expects one parameter, try to pass the item
                                                    rmi.Invoke(dw, New Object() {item}) ' Invoke removal with the item instance
                                                    Return True ' Return true on success
                                                End If ' End param check
                                            End If ' End rmi not nothing
                                        Next ' End remove method candidates loop

                                        ' If collection supports IList, try to call Remove(item)
                                        Dim ilist = TryCast(col, IList) ' Try to cast collection to IList
                                        If ilist IsNot Nothing Then ' If cast succeeded
                                            ilist.Remove(item) ' Remove the item from collection
                                            Return True ' Return true on success
                                        End If ' End IList check
                                    End If ' End name match check
                                End If ' End nameProp check
                            Catch ex As Exception ' Catch per-item removal exceptions and continue searching
                                Log($"Warning when attempting deletion on item: {ex.Message}") ' Log warning
                            End Try ' End per-item Try
                        Next ' End iterate items
                    End If ' End colEnum check
                End If ' End prop not nothing
            Next ' End candidateProps loop
        Catch ex As Exception ' Catch any exceptions during deletion attempts
            Log("Warning: DeleteRawDataSetByName failed: " & ex.Message) ' Log deletion failure
        End Try ' End top-level Try for deletion

        Return False ' If deletion not successful, return False
    End Function ' End of DeleteRawDataSetByName

    ' Public API for calling from WinForms. Uses same repository and excel paths as provided.
    Friend Sub RunTransferRawData(ByVal repoPath As String,
                                  ByVal sourceExcel As String,
                                  ByVal overwriteAll As Boolean,
                                  ByVal analysisMode As LoadExcelData.BatchAnalysisMode)
        ' Simple validation
        If String.IsNullOrWhiteSpace(repoPath) Then
            System.Windows.Forms.MessageBox.Show("Repository path is empty.")
            Return
        End If
        If Not File.Exists(repoPath) Then
            System.Windows.Forms.MessageBox.Show("Repository file not found: " & repoPath)
            Return
        End If
        If String.IsNullOrWhiteSpace(sourceExcel) Then
            System.Windows.Forms.MessageBox.Show("Source Excel path is empty.")
            Return
        End If
        If Not File.Exists(sourceExcel) Then
            System.Windows.Forms.MessageBox.Show("Source Excel file not found: " & sourceExcel)
            Return
        End If

        ' Assign paths to local variables used by existing code and call main logic by copying core of Main
        ' For simplicity, set LoadExcelData.SourceFilePath and call Main's logic path via a small refactor would be ideal,
        ' but to minimize edits, temporarily set module-level variables and call Main logic by reusing Sub Main pattern.
        ' Best approach is to call the Main implementation, but Main expects fixed paths; therefore call Main after setting vars.
        ' However Main uses local vars; so instead call the original Main (console) to execute. To avoid duplicate message boxes,
        ' we will call the existing code flow by invoking Main in a Task.
        Try
            LoadExcelData.SourceFilePath = sourceExcel
            System.Threading.Tasks.Task.Run(Sub()
                                                Try
                                                    DoTransfer(repoPath, sourceExcel, overwriteAll, analysisMode)
                                                Catch ex As Exception
                                                    System.Windows.Forms.MessageBox.Show("Transfer failed: " & ex.Message)
                                                End Try
                                            End Sub)
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show("Failed to start transfer: " & ex.Message)
        End Try
    End Sub

End Module ' End of RepositoryCreation module
