' Define a module named LoadExcelData
' Load time to failure and suspended data into public data structure WeibullData for RS API to use.
' The data is loaded from an Excel file with two sheets: Warranty and Sales.
' The Warranty sheet contains failure and suspension data, while the Sales sheet contains sales data for calculating additional suspensions.
' The module provides functions to filter the data based on Repair Code, Part Code, Year, and Month.
' The filtered data is returned as a WeibullData structure with two lists: TTFList (failures) and SuspensionList (suspensions).
' Load the whole data into memory once to avoid repeated Excel access.
' Version : 3.0 
' This version shall be used together with BatchCalculation V 3.0 to perform batch calculations and output results to Excel.
' Author  : Nathan Wu
' Date    : 2024-09-23


Imports Microsoft.Office.Interop
Imports System.Globalization


Module LoadExcelData
    Public Enum BatchAnalysisMode
        Monthly = 0
        Overall = 1
    End Enum

    Public Property SourceFilePath As String
    ' The UI selects the output scope. The data filter carries the same value
    ' so each calculation remains explicit and does not depend on global state.
    Public Property SelectedBatchAnalysisMode As BatchAnalysisMode = BatchAnalysisMode.Monthly
    ' Minimal number of failures required to run Weibull analysis (configurable from UI)
    Public Property MinFailures As Integer = 5
    ' Threshold for marking low-confidence results (independent from MinFailures)
    Public Property MarkThreshold As Integer = 10
    ' V11: failure counts from 1 to this value - 1 use RRX before falling back to MLE.
    Public Property SmallSampleRRXThreshold As Integer = 6

    Private Structure WarrantyOccurrence
        Public RowIndex As Integer
        Public RepairDate As DateTime
    End Structure

    Private ReadOnly recurrenceCacheLock As New Object()
    Private recurrenceCacheSource As Object = Nothing
    Private recurrenceCache As Dictionary(Of Integer, DateTime) = Nothing

    Private ReadOnly SupportedDateFormats As String() = {
        "yyyy/M/d", "yyyy/MM/dd", "yyyy-M-d", "yyyy-MM-dd",
        "yyyy.M.d", "yyyy.MM.dd", "yyyyMMdd",
        "M/d/yyyy", "MM/dd/yyyy", "M-d-yyyy", "MM-dd-yyyy",
        "d/M/yyyy", "dd/MM/yyyy", "d-M-yyyy", "dd-MM-yyyy"
    }

    Public Function TryGetExcelDate(dateObj As Object, ByRef parsedDate As DateTime) As Boolean
        parsedDate = DateTime.MinValue
        If dateObj Is Nothing Then Return False

        If TypeOf dateObj Is DateTime Then
            parsedDate = CType(dateObj, DateTime)
            Return True
        End If

        If IsNumeric(dateObj) Then
            Try
                Dim oaDate As Double = Convert.ToDouble(dateObj, CultureInfo.InvariantCulture)
                If oaDate > 20000 AndAlso oaDate < 73050 Then
                    parsedDate = DateTime.FromOADate(oaDate)
                    Return True
                End If
            Catch
                Return False
            End Try
        End If

        Dim textDate As String = dateObj.ToString().Trim()
        If String.IsNullOrWhiteSpace(textDate) Then Return False

        If DateTime.TryParseExact(textDate, SupportedDateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, parsedDate) Then
            Return True
        End If
        If DateTime.TryParse(textDate, CultureInfo.CurrentCulture, DateTimeStyles.None, parsedDate) Then
            Return True
        End If
        If DateTime.TryParse(textDate, CultureInfo.GetCultureInfo("en-US"), DateTimeStyles.None, parsedDate) Then
            Return True
        End If

        Return False
    End Function

    ' Define a structure to hold two lists: one for TTF (failures) and one for suspensions
    Public Structure WeibullData
        ' List to store Time-To-Failure values (failures)
        Public TTFList As List(Of Double)
        ' List to store suspension values (censored data)
        Public SuspensionList As List(Of Double)
        ' List to store filters
        Public MonthList As List(Of DateTime)
        Public PartCodeList As List(Of String)
        Public RepairCodeList As List(Of String)
        Public CodeCombinationList As List(Of Tuple(Of String, String))
        Public InvalidLifetimeRowCount As Integer
        Public AddedUnobservedSuspensionCount As Integer
        Public FutureSalesSuspensionCount As Integer
        Public OutOfSalesScopeWarrantyRowCount As Integer
        Public RecurrentIntervalCount As Integer
        Public RecurrentFailureCount As Integer
        Public InvalidRecurrentIntervalCount As Integer

    End Structure

    Public Function GetCalculationParameters() As WeibullData
        ' Initialize result structure with empty lists
        Dim result As New WeibullData With {
        .TTFList = New List(Of Double),
        .SuspensionList = New List(Of Double),
        .MonthList = New List(Of DateTime),
        .PartCodeList = New List(Of String),
        .RepairCodeList = New List(Of String),
        .CodeCombinationList = New List(Of Tuple(Of String, String))
        }
        Dim combinationKeys As New HashSet(Of String)(StringComparer.Ordinal)

        Dim excelApp As New Excel.Application
        Dim workbook As Excel.Workbook = Nothing
        Dim worksheet_Warranty As Excel.Worksheet = Nothing
        Dim worksheet_Sales As Excel.Worksheet = Nothing

        Try
            ' Open Excel file. Use SourceFilePath if provided by UI; otherwise fall back to default.
            Dim defaultPath As String = "D:\BaiduSyncdisk\01-ReliaSoft\07-After sales technical support\Anyway_China\Anyway_Orignial_Warranty.xlsx"
            Dim filePath As String = If(String.IsNullOrWhiteSpace(SourceFilePath), defaultPath, SourceFilePath)
            workbook = excelApp.Workbooks.Open(filePath)
            ' Ensure SourceFilePath is set for callers
            SourceFilePath = filePath

            worksheet_Warranty = CType(workbook.Sheets(1), Excel.Worksheet)
            worksheet_Sales = CType(workbook.Sheets(2), Excel.Worksheet)

            ' Process Warranty sheet for Repair Codes and Part Codes
            Dim usedRange_Warranty As Excel.Range = worksheet_Warranty.UsedRange
            Dim dataArr_Warranty(,) As Object = usedRange_Warranty.Value2
            Dim rowCount_Warranty As Integer = dataArr_Warranty.GetLength(0)

            For i As Integer = 2 To rowCount_Warranty
                ' Get Repair Code (column 5)
                Dim repairCode = If(dataArr_Warranty(i, 5) IsNot Nothing, dataArr_Warranty(i, 5).ToString().Trim(), "")
                If Not String.IsNullOrEmpty(repairCode) AndAlso Not result.RepairCodeList.Contains(repairCode) Then
                    result.RepairCodeList.Add(repairCode)
                End If

                ' Get Part Code (column 6)
                Dim partCode = If(dataArr_Warranty(i, 6) IsNot Nothing, dataArr_Warranty(i, 6).ToString().Trim(), "")
                If Not String.IsNullOrEmpty(partCode) AndAlso Not result.PartCodeList.Contains(partCode) Then
                    result.PartCodeList.Add(partCode)
                End If

                If Not String.IsNullOrEmpty(repairCode) AndAlso Not String.IsNullOrEmpty(partCode) Then
                    Dim comboKey As String = repairCode & ChrW(30) & partCode
                    If combinationKeys.Add(comboKey) Then
                        result.CodeCombinationList.Add(Tuple.Create(repairCode, partCode))
                    End If
                End If
            Next

            ' Process Sales sheet for Month List
            Dim usedRange_Sales As Excel.Range = worksheet_Sales.UsedRange
            Dim dataArr_Sales(,) As Object = usedRange_Sales.Value2
            Dim rowCount_Sales As Integer = dataArr_Sales.GetLength(0)

            For j As Integer = 2 To rowCount_Sales
                Dim salesDateObj = dataArr_Sales(j, 1)
                Dim salesDt As DateTime
                If TryGetExcelDate(salesDateObj, salesDt) Then
                    Dim monthDt As New DateTime(salesDt.Year, salesDt.Month, 15)
                    If Not result.MonthList.Contains(monthDt) Then
                        result.MonthList.Add(monthDt)
                    End If
                End If
            Next

            ' Sort all lists
            result.PartCodeList.Sort()
            result.RepairCodeList.Sort()
            result.CodeCombinationList.Sort(Function(a, b)
                                               Dim repairCompare = String.Compare(a.Item1, b.Item1, StringComparison.Ordinal)
                                               If repairCompare <> 0 Then Return repairCompare
                                               Return String.Compare(a.Item2, b.Item2, StringComparison.Ordinal)
                                           End Function)
            result.MonthList.Sort()

        Catch ex As Exception
            Console.WriteLine("Error in GetCalculationParameters: " & ex.Message)
        Finally
            ' Cleanup
            If workbook IsNot Nothing Then workbook.Close(False)
            excelApp.Quit()
            ReleaseObject(worksheet_Warranty)
            ReleaseObject(worksheet_Sales)
            ReleaseObject(workbook)
            ReleaseObject(excelApp)
        End Try

        Return result
    End Function

    ' Structure to hold filter conditions
    Public Structure WeibullFilter
        Public RepairCode As String
        Public PartCode As String
        Public Year As Integer
        Public Month As Integer
        Public AnalysisMode As BatchAnalysisMode
        Public AnalysisEndDate As DateTime
    End Structure

    Private Function TryGetDateInFilterScope(dateObj As Object,
                                             filter As WeibullFilter,
                                             ByRef scopeDate As DateTime) As Boolean
        scopeDate = DateTime.MinValue
        If Not TryGetExcelDate(dateObj, scopeDate) Then Return False

        If filter.AnalysisMode = BatchAnalysisMode.Overall Then
            Return True
        End If

        Return scopeDate.Year = filter.Year AndAlso scopeDate.Month = filter.Month
    End Function

    Public Function TryGetLatestRepairDate(warrantyData As Object, ByRef latestRepairDate As DateTime) As Boolean
        latestRepairDate = DateTime.MinValue
        Try
            Dim dataArrWarranty(,) As Object = warrantyData
            Dim rowCountWarranty As Integer = dataArrWarranty.GetLength(0)
            For i As Integer = 2 To rowCountWarranty
                Dim repairDate As DateTime
                If TryGetExcelDate(dataArrWarranty(i, 3), repairDate) AndAlso repairDate > latestRepairDate Then
                    latestRepairDate = repairDate
                End If
            Next
        Catch
            latestRepairDate = DateTime.MinValue
        End Try
        Return latestRepairDate <> DateTime.MinValue
    End Function

    Private Function TryGetLifetimeInDays(repairDateObj As Object,
                                          shipDate As DateTime,
                                          ByRef lifetimeDays As Double) As Boolean
        lifetimeDays = 0
        Dim repairDate As DateTime
        If Not TryGetExcelDate(repairDateObj, repairDate) Then Return False

        lifetimeDays = (repairDate.Date - shipDate.Date).TotalDays
        Return lifetimeDays > 0
    End Function

    Private Function GetMonthKey(value As DateTime) As String
        Return value.ToString("yyyy-MM", CultureInfo.InvariantCulture)
    End Function

    Private Function GetPreviousSameModeRepairDates(warrantyData As Object) As Dictionary(Of Integer, DateTime)
        SyncLock recurrenceCacheLock
            If Object.ReferenceEquals(recurrenceCacheSource, warrantyData) AndAlso recurrenceCache IsNot Nothing Then
                Return recurrenceCache
            End If

            Dim occurrencesByKey As New Dictionary(Of String, List(Of WarrantyOccurrence))(StringComparer.Ordinal)
            Dim previousDateByRow As New Dictionary(Of Integer, DateTime)()
            Dim dataArrWarranty(,) As Object = warrantyData
            Dim rowCountWarranty As Integer = dataArrWarranty.GetLength(0)

            For i As Integer = 2 To rowCountWarranty
                Dim serialNumber As String = If(dataArrWarranty(i, 1) IsNot Nothing, dataArrWarranty(i, 1).ToString().Trim(), "")
                If String.IsNullOrWhiteSpace(serialNumber) Then Continue For

                Dim repairCode As String = If(dataArrWarranty(i, 5) IsNot Nothing, dataArrWarranty(i, 5).ToString().Trim(), "")
                Dim partCode As String = If(dataArrWarranty(i, 6) IsNot Nothing, dataArrWarranty(i, 6).ToString().Trim(), "")
                If String.IsNullOrWhiteSpace(repairCode) OrElse String.IsNullOrWhiteSpace(partCode) Then Continue For

                Dim repairDate As DateTime
                If Not TryGetExcelDate(dataArrWarranty(i, 3), repairDate) Then Continue For

                Dim occurrenceKey As String = serialNumber.ToUpperInvariant() & ChrW(30) & repairCode & ChrW(30) & partCode
                Dim occurrences As List(Of WarrantyOccurrence) = Nothing
                If Not occurrencesByKey.TryGetValue(occurrenceKey, occurrences) Then
                    occurrences = New List(Of WarrantyOccurrence)()
                    occurrencesByKey.Add(occurrenceKey, occurrences)
                End If
                occurrences.Add(New WarrantyOccurrence With {.RowIndex = i, .RepairDate = repairDate.Date})
            Next

            For Each occurrenceGroup In occurrencesByKey.Values
                occurrenceGroup.Sort(Function(leftOccurrence, rightOccurrence)
                                         Dim dateCompare As Integer = DateTime.Compare(leftOccurrence.RepairDate, rightOccurrence.RepairDate)
                                         If dateCompare <> 0 Then Return dateCompare
                                         Return leftOccurrence.RowIndex.CompareTo(rightOccurrence.RowIndex)
                                     End Function)
                For occurrenceIndex As Integer = 1 To occurrenceGroup.Count - 1
                    previousDateByRow(occurrenceGroup(occurrenceIndex).RowIndex) = occurrenceGroup(occurrenceIndex - 1).RepairDate
                Next
            Next

            recurrenceCacheSource = warrantyData
            recurrenceCache = previousDateByRow
            Return recurrenceCache
        End SyncLock
    End Function

    ' Function to load and filter data from Excel, returning a WeibullData structure
    ' Accept filter as a parameter
    Public Function GetWeibullData(filter As WeibullFilter) As WeibullData
        ' Create a new instance of the Excel application
        Dim excelApp As New Excel.Application
        ' Declare a variable to hold the workbook object
        Dim workbook As Excel.Workbook = Nothing
        ' Declare a variable to hold the first worksheet (Warranty data)
        Dim worksheet_Warranty As Excel.Worksheet = Nothing
        ' Declare a variable to hold the second worksheet (Sales data)
        Dim worksheet_Sales As Excel.Worksheet = Nothing
        ' Initialize the result structure with empty lists for TTF and Suspension
        Dim result As New WeibullData With {
            .TTFList = New List(Of Double),
            .SuspensionList = New List(Of Double)
        }

        Try
            ' Open the target Excel workbook (use configured SourceFilePath or fallback)
            Dim defaultPath As String = "D:\BaiduSyncdisk\01-ReliaSoft\07-After sales technical support\Anyway_China\Anyway_Orignial_Warranty.xlsx"
            Dim fileToOpen As String = If(String.IsNullOrWhiteSpace(SourceFilePath), defaultPath, SourceFilePath)
            workbook = excelApp.Workbooks.Open(fileToOpen)
            ' Get the first worksheet in the workbook and name it worksheet_Warranty
            worksheet_Warranty = CType(workbook.Sheets(1), Excel.Worksheet)
            ' Get the second worksheet in the workbook and name it worksheet_Sales
            worksheet_Sales = CType(workbook.Sheets(2), Excel.Worksheet)

            ' Get the used range (all cells with data) from the Warranty worksheet
            Dim usedRange_Warranty As Excel.Range = worksheet_Warranty.UsedRange
            ' Read the used range into a 2D array (rows, columns) for Warranty data
            Dim dataArr_Warranty(,) As Object = usedRange_Warranty.Value2

            ' Get the used range (all cells with data) from the Sales worksheet
            Dim usedRange_Sales As Excel.Range = worksheet_Sales.UsedRange
            ' Read the used range into a 2D array (rows, columns) for Sales data
            Dim dataArr_Sales(,) As Object = usedRange_Sales.Value2

            If filter.AnalysisEndDate = DateTime.MinValue AndAlso Not TryGetLatestRepairDate(dataArr_Warranty, filter.AnalysisEndDate) Then
                Throw New InvalidOperationException("No valid Repair Created Date was found in Warranty column 3.")
            End If
            result = BuildWeibullData(filter, dataArr_Warranty, dataArr_Sales)

            ' Catch any exceptions that occur during Excel operations
        Catch ex As Exception
            ' Print the error message to the console
            Console.WriteLine("Error: " & ex.Message)
        Finally
            ' Close the workbook if it was opened
            If workbook IsNot Nothing Then workbook.Close(False)
            ' Quit the Excel application
            excelApp.Quit()
            ' Release COM objects to free resources
            ReleaseObject(worksheet_Warranty)
            ReleaseObject(worksheet_Sales)
            ReleaseObject(workbook)
            ReleaseObject(excelApp)
        End Try

        ' Return the structure containing the filtered TTF and Suspension lists
        Return result
    End Function

    ' 一次性加载所有原始数据到内存
    Public Sub LoadAllData(ByRef warrantyData As Object, ByRef salesData As Object)
        Dim excelApp As New Excel.Application
        Dim workbook As Excel.Workbook = Nothing
        Try
            Dim defaultPath As String = "D:\BaiduSyncdisk\01-ReliaSoft\07-After sales technical support\Anyway_China\Anyway_Orignial_Warranty.xlsx"
            Dim filePath As String = If(String.IsNullOrWhiteSpace(SourceFilePath), defaultPath, SourceFilePath)
            workbook = excelApp.Workbooks.Open(filePath)
            SourceFilePath = filePath
            Dim worksheet_Warranty = CType(workbook.Sheets(1), Excel.Worksheet)
            Dim worksheet_Sales = CType(workbook.Sheets(2), Excel.Worksheet)
            warrantyData = worksheet_Warranty.UsedRange.Value2
            salesData = worksheet_Sales.UsedRange.Value2
        Finally
            If workbook IsNot Nothing Then workbook.Close(False)
            excelApp.Quit()
            ReleaseObject(workbook)
            ReleaseObject(excelApp)
        End Try
    End Sub

    ' 利用内存中的数据进行过滤，避免重复打开Excel
    Public Function GetWeibullDataFromBuffer(filter As WeibullFilter, warrantyData As Object, salesData As Object) As WeibullData
        Dim result As New WeibullData With {
            .TTFList = New List(Of Double),
            .SuspensionList = New List(Of Double)
        }
        Try
            If filter.AnalysisEndDate = DateTime.MinValue AndAlso Not TryGetLatestRepairDate(warrantyData, filter.AnalysisEndDate) Then
                Throw New InvalidOperationException("No valid Repair Created Date was found in Warranty column 3.")
            End If
            result = BuildWeibullData(filter, warrantyData, salesData)
        Catch ex As Exception
            AppLog.ErrorFull("GetWeibullDataFromBuffer failed", ex)
        End Try
        Return result
    End Function

    ' V16.01: retain only source combinations that have at least one valid
    ' failure after applying the same date, Sales-month and recurrence rules.
    Public Function GetValidFailureCombinationsFromBuffer(
        candidateCombinations As IEnumerable(Of Tuple(Of String, String)),
        warrantyData As Object,
        salesData As Object) As List(Of Tuple(Of String, String))

        Dim retainedCombinations As New List(Of Tuple(Of String, String))()
        If candidateCombinations Is Nothing OrElse warrantyData Is Nothing OrElse salesData Is Nothing Then
            Return retainedCombinations
        End If

        Dim candidateList As New List(Of Tuple(Of String, String))(candidateCombinations)
        Dim candidateKeys As New HashSet(Of String)(StringComparer.Ordinal)
        For Each combination In candidateList
            If combination Is Nothing Then Continue For
            candidateKeys.Add(combination.Item1 & ChrW(30) & combination.Item2)
        Next

        Dim overallFilter As New WeibullFilter With {
            .AnalysisMode = BatchAnalysisMode.Overall
        }
        Dim salesByMonth As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim salesDateByMonth As New Dictionary(Of String, DateTime)(StringComparer.Ordinal)
        LoadSalesCohorts(overallFilter, salesData, salesByMonth, salesDateByMonth)

        Dim validKeys As New HashSet(Of String)(StringComparer.Ordinal)
        Dim previousSameModeRepairDateByRow As Dictionary(Of Integer, DateTime) = GetPreviousSameModeRepairDates(warrantyData)
        Dim dataArrWarranty(,) As Object = warrantyData
        Dim rowCountWarranty As Integer = dataArrWarranty.GetLength(0)

        For i As Integer = 2 To rowCountWarranty
            Dim shipDate As DateTime
            If Not TryGetDateInFilterScope(dataArrWarranty(i, 7), overallFilter, shipDate) Then Continue For
            If Not salesByMonth.ContainsKey(GetMonthKey(shipDate)) Then Continue For

            Dim lifetimeDays As Double
            Dim previousSameModeRepairDate As DateTime
            If previousSameModeRepairDateByRow.TryGetValue(i, previousSameModeRepairDate) Then
                Dim currentRepairDate As DateTime
                If Not TryGetExcelDate(dataArrWarranty(i, 3), currentRepairDate) Then Continue For
                lifetimeDays = (currentRepairDate.Date - previousSameModeRepairDate.Date).TotalDays
                If lifetimeDays <= 0 Then Continue For
            ElseIf Not TryGetLifetimeInDays(dataArrWarranty(i, 3), shipDate, lifetimeDays) Then
                Continue For
            End If

            Dim repairCode As String = If(dataArrWarranty(i, 5) IsNot Nothing, dataArrWarranty(i, 5).ToString().Trim(), "")
            Dim partCode As String = If(dataArrWarranty(i, 6) IsNot Nothing, dataArrWarranty(i, 6).ToString().Trim(), "")
            Dim combinationKey As String = repairCode & ChrW(30) & partCode
            If candidateKeys.Contains(combinationKey) Then validKeys.Add(combinationKey)
        Next

        ' Preserve the stable, sorted source order used by the result workbook.
        For Each combination In candidateList
            If combination Is Nothing Then Continue For
            Dim combinationKey As String = combination.Item1 & ChrW(30) & combination.Item2
            If validKeys.Contains(combinationKey) Then retainedCombinations.Add(combination)
        Next

        Return retainedCombinations
    End Function

    Private Function BuildWeibullData(filter As WeibullFilter, warrantyData As Object, salesData As Object) As WeibullData
        Dim result As New WeibullData With {
            .TTFList = New List(Of Double),
            .SuspensionList = New List(Of Double)
        }
        Dim observedWarrantyCountByMonth As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim salesByMonth As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Dim salesDateByMonth As New Dictionary(Of String, DateTime)(StringComparer.Ordinal)
        LoadSalesCohorts(filter, salesData, salesByMonth, salesDateByMonth)
        Dim previousSameModeRepairDateByRow As Dictionary(Of Integer, DateTime) = GetPreviousSameModeRepairDates(warrantyData)
        Dim dataArrWarranty(,) As Object = warrantyData
        Dim rowCountWarranty As Integer = dataArrWarranty.GetLength(0)

        For i As Integer = 2 To rowCountWarranty
            Dim shipDate As DateTime
            If Not TryGetDateInFilterScope(dataArrWarranty(i, 7), filter, shipDate) Then Continue For

            Dim monthKey As String = GetMonthKey(shipDate)
            If Not salesByMonth.ContainsKey(monthKey) Then
                result.OutOfSalesScopeWarrantyRowCount += 1
                Continue For
            End If

            Dim lifetimeDays As Double
            Dim previousSameModeRepairDate As DateTime
            Dim isRecurrentInterval As Boolean = previousSameModeRepairDateByRow.TryGetValue(i, previousSameModeRepairDate)
            If isRecurrentInterval Then
                Dim currentRepairDate As DateTime
                If Not TryGetExcelDate(dataArrWarranty(i, 3), currentRepairDate) Then
                    result.InvalidLifetimeRowCount += 1
                    Continue For
                End If
                lifetimeDays = (currentRepairDate.Date - previousSameModeRepairDate.Date).TotalDays
                If lifetimeDays <= 0 Then
                    result.InvalidLifetimeRowCount += 1
                    result.InvalidRecurrentIntervalCount += 1
                    Continue For
                End If
                result.RecurrentIntervalCount += 1
            ElseIf Not TryGetLifetimeInDays(dataArrWarranty(i, 3), shipDate, lifetimeDays) Then
                result.InvalidLifetimeRowCount += 1
                Continue For
            End If

            Dim observedCount As Integer = 0
            observedWarrantyCountByMonth.TryGetValue(monthKey, observedCount)
            observedWarrantyCountByMonth(monthKey) = observedCount + 1

            Dim repairCode As String = If(dataArrWarranty(i, 5) IsNot Nothing, dataArrWarranty(i, 5).ToString().Trim(), "")
            Dim partCode As String = If(dataArrWarranty(i, 6) IsNot Nothing, dataArrWarranty(i, 6).ToString().Trim(), "")
            If repairCode = filter.RepairCode AndAlso partCode = filter.PartCode Then
                result.TTFList.Add(lifetimeDays)
                If isRecurrentInterval Then result.RecurrentFailureCount += 1
            Else
                result.SuspensionList.Add(lifetimeDays)
            End If
        Next

        AddUnobservedSalesSuspensions(filter, salesByMonth, salesDateByMonth, observedWarrantyCountByMonth, result)
        Return result
    End Function

    Private Sub LoadSalesCohorts(filter As WeibullFilter,
                                 salesData As Object,
                                 ByRef salesByMonth As Dictionary(Of String, Integer),
                                 ByRef salesDateByMonth As Dictionary(Of String, DateTime))
        Dim dataArrSales(,) As Object = salesData
        Dim rowCountSales As Integer = dataArrSales.GetLength(0)

        For j As Integer = 2 To rowCountSales
            Dim salesDate As DateTime
            If Not TryGetDateInFilterScope(dataArrSales(j, 1), filter, salesDate) Then Continue For

            Dim salesQuantityObj As Object = dataArrSales(j, 2)
            If Not IsNumeric(salesQuantityObj) Then Continue For

            Dim monthKey As String = GetMonthKey(salesDate)
            Dim salesQuantity As Integer = Convert.ToInt32(salesQuantityObj)
            Dim existingQuantity As Integer = 0
            salesByMonth.TryGetValue(monthKey, existingQuantity)
            salesByMonth(monthKey) = existingQuantity + salesQuantity
            If Not salesDateByMonth.ContainsKey(monthKey) Then salesDateByMonth.Add(monthKey, salesDate)
        Next
    End Sub

    Private Sub AddUnobservedSalesSuspensions(filter As WeibullFilter,
                                              salesByMonth As Dictionary(Of String, Integer),
                                              salesDateByMonth As Dictionary(Of String, DateTime),
                                              observedWarrantyCountByMonth As Dictionary(Of String, Integer),
                                              ByRef result As WeibullData)
        If filter.AnalysisEndDate = DateTime.MinValue Then Return

        For Each salesMonth In salesByMonth
            Dim observedCount As Integer = 0
            observedWarrantyCountByMonth.TryGetValue(salesMonth.Key, observedCount)
            Dim additionalSuspensionCount As Integer = salesMonth.Value - observedCount
            If additionalSuspensionCount <= 0 Then Continue For

            Dim censorDays As Double = (filter.AnalysisEndDate.Date - salesDateByMonth(salesMonth.Key).Date).TotalDays
            If censorDays <= 0 Then
                result.FutureSalesSuspensionCount += additionalSuspensionCount
                Continue For
            End If

            For k As Integer = 1 To additionalSuspensionCount
                result.SuspensionList.Add(censorDays)
            Next
            result.AddedUnobservedSuspensionCount += additionalSuspensionCount
        Next
    End Sub

    ' Independent function to print the contents of a worksheet's data array
    'Public Sub PrintWorksheetData(sheetName As String, dataArr As Object)
    '    ' Print the worksheet name
    '    Console.WriteLine("---- " & sheetName & " ----")
    '    ' Check if the dataArr is not Nothing
    '    If dataArr Is Nothing Then
    '        Console.WriteLine("No data found.")
    '        Return
    '    End If

    '    ' Get the number of rows and columns
    '    Dim rowCount As Integer = dataArr.GetLength(0)
    '    Dim colCount As Integer = dataArr.GetLength(1)

    '    ' Loop through each row
    '    For i As Integer = 1 To rowCount
    '        ' Loop through each column
    '        For j As Integer = 1 To colCount
    '            ' Print each cell value, separated by tabs
    '            Dim cellValue As Object = dataArr(i, j)
    '            If cellValue IsNot Nothing Then
    '                Console.Write(cellValue.ToString() & vbTab)
    '            Else
    '                Console.Write(vbTab)
    '            End If
    '        Next
    '        ' New line after each row
    '        Console.WriteLine()
    '    Next
    '    Console.WriteLine("---- End of " & sheetName & " ----")
    'End Sub

    ' Function to print the contents of the final WeibullData lists (TTFList and SuspensionList)
    Public Sub PrintWeibullData(result As WeibullData)
        Console.WriteLine("---- Final WeibullData ----")
        Console.WriteLine("TTFList (Failures):")
        If result.TTFList IsNot Nothing AndAlso result.TTFList.Count > 0 Then
            For Each ttf In result.TTFList
                Console.WriteLine(ttf)
            Next
        Else
            Console.WriteLine("No failure data.")
        End If

        Console.WriteLine("SuspensionList (Suspensions):")
        If result.SuspensionList IsNot Nothing AndAlso result.SuspensionList.Count > 0 Then
            For Each susp In result.SuspensionList
                Console.WriteLine(susp)
            Next
        Else
            Console.WriteLine("No suspension data.")
        End If
        Console.WriteLine("---- End of WeibullData ----")
    End Sub

    ' Function to print max and count for TTFList and SuspensionList
    Public Sub PrintWeibullStats(result As WeibullData, filter As WeibullFilter)
        ' Count of elements
        Dim ttfCount As Integer = If(result.TTFList IsNot Nothing, result.TTFList.Count, 0)
        Dim suspCount As Integer = If(result.SuspensionList IsNot Nothing, result.SuspensionList.Count, 0)
        Dim totalCount As Integer = ttfCount + suspCount

        ' Max value (handle empty list)
        Dim ttfMax As Double = If(ttfCount > 0, result.TTFList.Max(), Double.NaN)
        Dim suspMax As Double = If(suspCount > 0, result.SuspensionList.Max(), Double.NaN)
        Dim totalMax As Double = IIf(ttfMax > suspMax, ttfMax, suspMax)

        Console.WriteLine($"---- Weibull Stats for {filter.Year}-{filter.Month:00} ----{filter.RepairCode}-{filter.PartCode}")
        Console.WriteLine($"TTFList: Count = {ttfCount}, Max = {If(Double.IsNaN(ttfMax), "N/A", ttfMax.ToString())}")
        Console.WriteLine($"SuspensionList: Count = {suspCount}, Max = {If(Double.IsNaN(suspMax), "N/A", suspMax.ToString())}")
        Console.WriteLine("---- End of Stats ----")
    End Sub

    ' Helper subroutine to release COM objects and force garbage collection
    Private Sub ReleaseObject(ByVal obj As Object)
        Try
            ' Release the COM object
            System.Runtime.InteropServices.Marshal.ReleaseComObject(obj)
            obj = Nothing
        Catch
            ' If release fails, set object to Nothing anyway
            obj = Nothing
        End Try
        ' Force garbage collection to clean up resources
        GC.Collect()
    End Sub


End Module
