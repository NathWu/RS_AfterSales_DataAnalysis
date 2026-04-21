' RS_API_VisualBasic
' This example demonstrates how to load data from an Excel file into a WeibullData structure,
' filter the data based on specific conditions, and then perform a Weibull analysis using the ReliaSoft API.
' It includes error handling and resource management for Excel interop. 
' Make sure to adjust the file path and column indices according to your actual Excel file structure.   
' Ensure that the ReliaSoft API is properly referenced in your project.
' Version : 3.0
' Compare to 1.0, add a loop through function to automatically output the result of all filter combinations to excel.
' Date    : 2025-09-23
' Author  : Nathan Wu


Imports Microsoft.Office.Interop.Excel
Imports ReliaSoftAPI

Module BatchCalculation

    Sub Main()
        ' 获取所有计算参数
        Dim calculationParams = LoadExcelData.GetCalculationParameters()

        ' 组合所有 RepairCode 和 PartCode
        Dim codeCombList As New List(Of Tuple(Of String, String))
        For Each partCode In calculationParams.PartCodeList
            For Each repairCode In calculationParams.RepairCodeList
                codeCombList.Add(Tuple.Create(repairCode, partCode))
            Next
        Next

        ' 一次性批量加载原始数据，避免多次打开Excel
        Dim allWarrantyData As Object = Nothing
        Dim allSalesData As Object = Nothing
        LoadExcelData.LoadAllData(allWarrantyData, allSalesData)

        ' 创建 Excel 应用
        Dim xlApp As New Application
        Dim xlBook As Workbook = xlApp.Workbooks.Add()
        Dim xlSheet As Worksheet = xlBook.Sheets(1)

        ' 写表头
        xlSheet.Cells(1, 1) = "Year-Month"
        Dim colIdx As Integer = 2
        For Each comb In codeCombList
            xlSheet.Cells(1, colIdx) = $"{comb.Item1}-{comb.Item2} Beta"
            xlSheet.Cells(1, colIdx + 1) = $"{comb.Item1}-{comb.Item2} Eta"
            colIdx += 2
        Next

        ' 写数据
        Dim rowIdx As Integer = 2
        Dim skipAll As Boolean = False
        For Each monthDt In calculationParams.MonthList
            xlSheet.Cells(rowIdx, 1) = $"{monthDt.Year}-{monthDt.Month:00}"
            colIdx = 2

            ' 检查所有组合的TTF数量
            Dim allTTFSmall As Boolean = True
            Dim ttfCountList As New List(Of Integer)
            Dim weibullDataList As New List(Of LoadExcelData.WeibullData)

            For Each comb In codeCombList
                Dim filter As New LoadExcelData.WeibullFilter With {
                    .RepairCode = comb.Item1,
                    .PartCode = comb.Item2,
                    .Year = monthDt.Year,
                    .Month = monthDt.Month
                }
                ' 使用缓存数据进行过滤
                Dim weibullData = LoadExcelData.GetWeibullDataFromBuffer(filter, allWarrantyData, allSalesData)
                weibullDataList.Add(weibullData)
                ttfCountList.Add(weibullData.TTFList.Count)
                If weibullData.TTFList.Count >= 6 Then
                    allTTFSmall = False
                End If
            Next

            ' 如果所有组合TTF都小于6，后续月份全部跳过
            If allTTFSmall Then
                skipAll = True
            End If

            For i = 0 To codeCombList.Count - 1
                Dim betaVal As Object = "NaN"
                Dim etaVal As Object = "NaN"
                Dim weibullData = weibullDataList(i)
                If weibullData.TTFList.Count >= 5 AndAlso Not skipAll Then
                    Dim WDS As New WeibullDataSet
                    For Each ttf In weibullData.TTFList
                        WDS.AddFailure(ttf, 1)
                    Next
                    For Each susp In weibullData.SuspensionList
                        WDS.AddSuspension(susp, 1)
                    Next

                    WDS.AnalysisSettings.Distribution = WeibullSolverDistribution.Weibull
                    WDS.AnalysisSettings.Parameters = WeibullSolverNumParameters.MS_2Parameter
                    WDS.AnalysisSettings.Analysis = WeibullSolverMethod.MLE

                    WDS.Calculate()
                    Dim ModelParameters() As ParamValues = WDS.FittedModel.Parameters()
                    If ModelParameters.Length >= 2 Then
                        betaVal = ModelParameters(0).Value
                        etaVal = ModelParameters(1).Value
                    End If
                End If
                xlSheet.Cells(rowIdx, 2 + i * 2) = betaVal
                xlSheet.Cells(rowIdx, 3 + i * 2) = etaVal
            Next

            rowIdx += 1
            If skipAll Then
                ' 后续所有月份都填NaN
                For remainRow = rowIdx To calculationParams.MonthList.Count + 1
                    xlSheet.Cells(remainRow, 1) = $"{calculationParams.MonthList(remainRow - 2).Year}-{calculationParams.MonthList(remainRow - 2).Month:00}"
                    For i = 0 To codeCombList.Count - 1
                        xlSheet.Cells(remainRow, 2 + i * 2) = "NaN"
                        xlSheet.Cells(remainRow, 3 + i * 2) = "NaN"
                    Next
                Next
                Exit For
            End If
        Next

        ' 保存并关闭
        Dim sourcePath As String = LoadExcelData.SourceFilePath
        If String.IsNullOrWhiteSpace(sourcePath) Then
            MsgBox("Source file path is not set. Please select the source Excel file before running.")
            xlBook.Close(False)
            xlApp.Quit()
            Return
        End If
        Dim sourceDir As String = System.IO.Path.GetDirectoryName(sourcePath)
        Dim origName As String = System.IO.Path.GetFileNameWithoutExtension(sourcePath)
        ' sanitize origName to valid filename
        Dim invalidChars = System.IO.Path.GetInvalidFileNameChars()
        For Each ch In invalidChars
            origName = origName.Replace(ch, "_"c)
        Next
        Dim outName As String = $"WeibullResults_{origName}.xlsx"
        Dim outPath As String = IO.Path.Combine(sourceDir, outName)

        ' Inform user which source and output are used (helps verify appended name)
        MsgBox($"Using source: {sourcePath}{vbCrLf}Output will be: {outPath}")
        xlBook.SaveAs(Filename:=outPath)
        xlBook.Close()
        xlApp.Quit()

        ' 释放资源
        System.Runtime.InteropServices.Marshal.ReleaseComObject(xlSheet)
        System.Runtime.InteropServices.Marshal.ReleaseComObject(xlBook)
        System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp)

        MsgBox("分析结果已导出到：" & outPath)
    End Sub

End Module
