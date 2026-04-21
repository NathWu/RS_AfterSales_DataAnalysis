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


Module LoadExcelData
    Public Property SourceFilePath As String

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

    End Structure

    Public Function GetCalculationParameters() As WeibullData
        ' Initialize result structure with empty lists
        Dim result As New WeibullData With {
        .TTFList = New List(Of Double),
        .SuspensionList = New List(Of Double),
        .MonthList = New List(Of DateTime),
        .PartCodeList = New List(Of String),
        .RepairCodeList = New List(Of String)
        }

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
            Next

            ' Process Sales sheet for Month List
            Dim usedRange_Sales As Excel.Range = worksheet_Sales.UsedRange
            Dim dataArr_Sales(,) As Object = usedRange_Sales.Value2
            Dim rowCount_Sales As Integer = dataArr_Sales.GetLength(0)

            For j As Integer = 2 To rowCount_Sales
                Dim salesDateObj = dataArr_Sales(j, 1)
                If salesDateObj IsNot Nothing AndAlso IsNumeric(salesDateObj) Then
                    Dim salesDt As Date = DateTime.FromOADate(Convert.ToDouble(salesDateObj))
                    Dim monthDt As New DateTime(salesDt.Year, salesDt.Month, 15)
                    If Not result.MonthList.Contains(monthDt) Then
                        result.MonthList.Add(monthDt)
                    End If
                End If
            Next

            ' Sort all lists
            result.PartCodeList.Sort()
            result.RepairCodeList.Sort()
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
    End Structure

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

            ' Get the number of rows in the Warranty array (first dimension)
            Dim rowCount_Warranty As Integer = dataArr_Warranty.GetLength(0)
            ' Get the number of rows in the Sales array (first dimension)
            Dim rowCount_Sales As Integer = dataArr_Sales.GetLength(0)
            ' Assume columns: 1=..., 2=..., 3=Date, 4=TTF, 5=Repair Code, 6=..., 7=Change Part Code
            ' Adjust indices if your Excel columns are different (Excel Interop is 1-based)

            ' Loop through each row in the Warranty worksheet, starting from the second row (skip header)
            For i As Integer = 2 To rowCount_Warranty
                Dim ttfObj = dataArr_Warranty(i, 4)
                Dim repairCode = If(dataArr_Warranty(i, 5) IsNot Nothing, dataArr_Warranty(i, 5).ToString().Trim(), "")
                Dim partCode = If(dataArr_Warranty(i, 6) IsNot Nothing, dataArr_Warranty(i, 6).ToString().Trim(), "")
                Dim dateObj = dataArr_Warranty(i, 7)
                Dim isTargetMonth As Boolean = False
                If dateObj IsNot Nothing AndAlso IsNumeric(dateObj) Then
                    Dim dt As Date = DateTime.FromOADate(Convert.ToDouble(dateObj))
                    isTargetMonth = (dt.Year = filter.Year AndAlso dt.Month = filter.Month)
                End If

                ' Check if the TTF value is numeric (not empty or text)
                If IsNumeric(ttfObj) Then
                    Dim ttf As Double = Convert.ToDouble(ttfObj)
                    ' Add the new filter: date in column 7 must be within target month and year
                    If repairCode = filter.RepairCode AndAlso partCode = filter.PartCode AndAlso isTargetMonth Then
                        result.TTFList.Add(ttf)
                    ElseIf isTargetMonth Then
                        result.SuspensionList.Add(ttf)
                    End If
                End If
            Next

            ' Calculate total sales in worksheet_Sales column 2 for the same month
            Dim salesCount As Integer = 0
            For j As Integer = 2 To rowCount_Sales
                Dim salesDateObj = dataArr_Sales(j, 1) ' 1: date column
                Dim isTargetMonth As Boolean = False
                If salesDateObj IsNot Nothing AndAlso IsNumeric(salesDateObj) Then
                    Dim salesDt As Date = DateTime.FromOADate(Convert.ToDouble(salesDateObj))
                    isTargetMonth = (salesDt.Year = filter.Year AndAlso salesDt.Month = filter.Month) 'get a true or false return for later usage.
                    Console.WriteLine($"Row {j}: Date={salesDt.ToString("yyyy-MM-dd")}, IsTarget={isTargetMonth}")
                End If



                If isTargetMonth Then
                    Dim salesNumObj = dataArr_Sales(j, 2)
                    If IsNumeric(salesNumObj) Then
                        salesCount += Convert.ToInt32(salesNumObj) 'convert to integer and accumulate the quantity in case there are multiple month data refer to an identical month.
                        Console.WriteLine($"  Adding sales (Total now: {salesCount})")
                    End If
                End If
            Next

            ' Calculate the second type of suspension, result are defined to be a weibull data object with two lists
            Dim totalCount As Integer = result.TTFList.Count + result.SuspensionList.Count
            Dim totalMax As Double = Double.NaN
            If result.TTFList.Count > 0 AndAlso result.SuspensionList.Count > 0 Then
                totalMax = Math.Max(result.TTFList.Max(), result.SuspensionList.Max())
            ElseIf result.TTFList.Count > 0 Then
                totalMax = result.TTFList.Max()
            ElseIf result.SuspensionList.Count > 0 Then
                totalMax = result.SuspensionList.Max()
            Else
                totalMax = 0
            End If

            Dim secondSuspCount As Integer = salesCount - totalCount
            If secondSuspCount > 0 Then
                For k As Integer = 1 To secondSuspCount
                    result.SuspensionList.Add(totalMax + 1)
                Next
            End If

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
            Dim dataArr_Warranty(,) As Object = warrantyData
            Dim dataArr_Sales(,) As Object = salesData
            Dim rowCount_Warranty As Integer = dataArr_Warranty.GetLength(0)
            Dim rowCount_Sales As Integer = dataArr_Sales.GetLength(0)

            For i As Integer = 2 To rowCount_Warranty
                Dim ttfObj = dataArr_Warranty(i, 4)
                Dim repairCode = If(dataArr_Warranty(i, 5) IsNot Nothing, dataArr_Warranty(i, 5).ToString().Trim(), "")
                Dim partCode = If(dataArr_Warranty(i, 6) IsNot Nothing, dataArr_Warranty(i, 6).ToString().Trim(), "")
                Dim dateObj = dataArr_Warranty(i, 7)
                Dim isTargetMonth As Boolean = False
                If dateObj IsNot Nothing AndAlso IsNumeric(dateObj) Then
                    Dim dt As Date = DateTime.FromOADate(Convert.ToDouble(dateObj))
                    isTargetMonth = (dt.Year = filter.Year AndAlso dt.Month = filter.Month)
                End If

                If IsNumeric(ttfObj) Then
                    Dim ttf As Double = Convert.ToDouble(ttfObj)
                    If repairCode = filter.RepairCode AndAlso partCode = filter.PartCode AndAlso isTargetMonth Then
                        result.TTFList.Add(ttf)
                    ElseIf isTargetMonth Then
                        result.SuspensionList.Add(ttf)
                    End If
                End If
            Next

            Dim salesCount As Integer = 0
            For j As Integer = 2 To rowCount_Sales
                Dim salesDateObj = dataArr_Sales(j, 1)
                Dim isTargetMonth As Boolean = False
                If salesDateObj IsNot Nothing AndAlso IsNumeric(salesDateObj) Then
                    Dim salesDt As Date = DateTime.FromOADate(Convert.ToDouble(salesDateObj))
                    isTargetMonth = (salesDt.Year = filter.Year AndAlso salesDt.Month = filter.Month)
                End If
                If isTargetMonth Then
                    Dim salesNumObj = dataArr_Sales(j, 2)
                    If IsNumeric(salesNumObj) Then
                        salesCount += Convert.ToInt32(salesNumObj)
                    End If
                End If
            Next

            Dim totalCount As Integer = result.TTFList.Count + result.SuspensionList.Count
            Dim totalMax As Double = Double.NaN
            If result.TTFList.Count > 0 AndAlso result.SuspensionList.Count > 0 Then
                totalMax = Math.Max(result.TTFList.Max(), result.SuspensionList.Max())
            ElseIf result.TTFList.Count > 0 Then
                totalMax = result.TTFList.Max()
            ElseIf result.SuspensionList.Count > 0 Then
                totalMax = result.SuspensionList.Max()
            Else
                totalMax = 0
            End If

            Dim secondSuspCount As Integer = salesCount - totalCount
            If secondSuspCount > 0 Then
                For k As Integer = 1 To secondSuspCount
                    result.SuspensionList.Add(totalMax + 1)
                Next
            End If
        Catch ex As Exception
            ' 可选：日志记录
        End Try
        Return result
    End Function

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