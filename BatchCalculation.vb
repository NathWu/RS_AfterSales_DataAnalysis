' RS_API_VisualBasic
' This example demonstrates how to load data from an Excel file into a WeibullData structure,
' filter the data based on specific conditions, and then perform a Weibull analysis using the ReliaSoft API.
' It includes error handling and resource management for Excel interop. 
' Make sure to adjust the file path and column indices according to your actual Excel file structure.   
' Ensure that the ReliaSoft API is properly referenced in your project.
' Version : 4.0
' Compare to 3.0, updated for ReliaSoft 2026 (ReliaSoftAPI26.dll, RSBS26.dll)
' Date    : 2026-06-06
' Author  : Nathan Wu


Imports Microsoft.Office.Interop.Excel
Imports ReliaSoftAPI

Module BatchCalculation

    Private Structure WeibullFitResult
        Public Beta As Object
        Public Eta As Object
        Public MethodName As String
        Public FallbackUsed As Boolean
        Public Failed As Boolean
    End Structure

    Private Function FitWeibullData(weibullData As LoadExcelData.WeibullData,
                                    repairCode As String,
                                    partCode As String,
                                    analysisLabel As String) As WeibullFitResult
        Dim result As New WeibullFitResult With {
            .Beta = "NaN",
            .Eta = "NaN",
            .MethodName = "Skipped",
            .FallbackUsed = False,
            .Failed = False
        }

        Dim failCount As Integer = If(weibullData.TTFList IsNot Nothing, weibullData.TTFList.Count, 0)
        If failCount < LoadExcelData.MinFailures Then
            Return result
        End If

        If failCount < LoadExcelData.SmallSampleRRXThreshold Then
            Try
                Return FitWithMethod(weibullData, WeibullSolverMethod.RRX, False)
            Catch rrxEx As Exception
                AppLog.Warn($"{analysisLabel} {repairCode}-{partCode}: RRX failed for {failCount} failures; retrying MLE. {rrxEx.Message}")
                Try
                    Return FitWithMethod(weibullData, WeibullSolverMethod.MLE, True)
                Catch mleEx As Exception
                    AppLog.LogError($"{analysisLabel} {repairCode}-{partCode}: MLE fallback failed after RRX failure. {mleEx.Message}")
                    result.MethodName = "Failed"
                    result.FallbackUsed = True
                    result.Failed = True
                    Return result
                End Try
            End Try
        End If

        Try
            Return FitWithMethod(weibullData, WeibullSolverMethod.MLE, False)
        Catch mleEx As Exception
            AppLog.LogError($"{analysisLabel} {repairCode}-{partCode}: MLE failed for {failCount} failures. {mleEx.Message}")
            result.MethodName = "Failed"
            result.Failed = True
            Return result
        End Try
    End Function

    Private Function FitWithMethod(weibullData As LoadExcelData.WeibullData,
                                   method As WeibullSolverMethod,
                                   fallbackUsed As Boolean) As WeibullFitResult
        Dim WDS As New WeibullDataSet
        For Each ttf In weibullData.TTFList
            WDS.AddFailure(ttf, 1)
        Next
        For Each susp In weibullData.SuspensionList
            WDS.AddSuspension(susp, 1)
        Next

        WDS.AnalysisSettings.Distribution = WeibullSolverDistribution.Weibull
        WDS.AnalysisSettings.Parameters = WeibullSolverNumParameters.MS_2Parameter
        WDS.AnalysisSettings.Analysis = method
        If method = WeibullSolverMethod.RRX Then
            WDS.AnalysisSettings.RankingMethod = WeibullSolverRankMethod.Median
        End If

        WDS.Calculate()
        If WDS.FittedModel Is Nothing Then
            Throw New InvalidOperationException("ReliaSoft did not return a fitted model.")
        End If

        Dim modelParameters() As ParamValues = WDS.FittedModel.Parameters()
        If modelParameters Is Nothing OrElse modelParameters.Length < 2 Then
            Throw New InvalidOperationException("ReliaSoft fitted model did not return beta and eta parameters.")
        End If

        Return New WeibullFitResult With {
            .Beta = modelParameters(0).Value,
            .Eta = modelParameters(1).Value,
            .MethodName = method.ToString(),
            .FallbackUsed = fallbackUsed,
            .Failed = False
        }
    End Function

    Private Sub WriteFitResult(xlSheet As Worksheet,
                               rowIdx As Integer,
                               combinationIndex As Integer,
                               weibullData As LoadExcelData.WeibullData,
                               fitResult As WeibullFitResult)
        Dim betaCell As Range = CType(xlSheet.Cells(rowIdx, 2 + combinationIndex * 2), Range)
        Dim etaCell As Range = CType(xlSheet.Cells(rowIdx, 3 + combinationIndex * 2), Range)
        betaCell.Value = fitResult.Beta
        etaCell.Value = fitResult.Eta

        Try
            Dim failCount As Integer = If(weibullData.TTFList IsNot Nothing, weibullData.TTFList.Count, 0)
            If failCount > 0 AndAlso failCount < LoadExcelData.MarkThreshold Then
                If IsNumeric(fitResult.Beta) Or IsNumeric(fitResult.Eta) Then
                    Dim redOle As Integer = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red)
                    betaCell.Font.Color = redOle
                    etaCell.Font.Color = redOle
                End If
            End If
        Catch
            ' A formatting failure must not discard the fitted beta/eta values.
        End Try
    End Sub

    Private Sub CalculateAndWriteScope(xlSheet As Worksheet,
                                       rowIdx As Integer,
                                       codeCombList As List(Of Tuple(Of String, String)),
                                       warrantyData As Object,
                                       salesData As Object,
                                       analysisMode As LoadExcelData.BatchAnalysisMode,
                                       analysisLabel As String,
                                       year As Integer,
                                       month As Integer,
                                       analysisEndDate As DateTime)
        Dim weibullDataList As New List(Of LoadExcelData.WeibullData)
        Dim calculableCount As Integer = 0
        Dim rrxCandidateCount As Integer = 0
        Dim mleCandidateCount As Integer = 0

        For Each comb In codeCombList
            Dim filter As New LoadExcelData.WeibullFilter With {
                .RepairCode = comb.Item1,
                .PartCode = comb.Item2,
                .Year = year,
                .Month = month,
                .AnalysisMode = analysisMode,
                .AnalysisEndDate = analysisEndDate
            }
            Dim weibullData = LoadExcelData.GetWeibullDataFromBuffer(filter, warrantyData, salesData)
            weibullDataList.Add(weibullData)

            Dim failCount As Integer = If(weibullData.TTFList IsNot Nothing, weibullData.TTFList.Count, 0)
            If failCount >= LoadExcelData.MinFailures Then
                calculableCount += 1
                If failCount < LoadExcelData.SmallSampleRRXThreshold Then
                    rrxCandidateCount += 1
                Else
                    mleCandidateCount += 1
                End If
            End If
        Next

        Dim recurrentFailureCount As Integer = 0
        For Each scopeData In weibullDataList
            recurrentFailureCount += scopeData.RecurrentFailureCount
        Next

        If weibullDataList.Count > 0 Then
            Dim sampleData = weibullDataList(0)
            AppLog.Info($"{analysisLabel}: life unit=days; observation end={analysisEndDate:yyyy-MM-dd}; same-mode recurrent intervals={sampleData.RecurrentIntervalCount}; recurrent failures across combinations={recurrentFailureCount}; invalid recurrent intervals={sampleData.InvalidRecurrentIntervalCount}; added unobserved suspensions={sampleData.AddedUnobservedSuspensionCount}; excluded invalid/nonpositive lifetimes={sampleData.InvalidLifetimeRowCount}; excluded Warranty rows without a Sales month={sampleData.OutOfSalesScopeWarrantyRowCount}; future-sales suspensions skipped={sampleData.FutureSalesSuspensionCount}.")
        End If
        AppLog.Info($"{analysisLabel}: {calculableCount} combinations meet MinFailures={LoadExcelData.MinFailures}; {rrxCandidateCount} will try RRX (<{LoadExcelData.SmallSampleRRXThreshold}), {mleCandidateCount} will use MLE (>= {LoadExcelData.SmallSampleRRXThreshold}).")

        Dim rrxSuccessCount As Integer = 0
        Dim mleSuccessCount As Integer = 0
        Dim fallbackSuccessCount As Integer = 0
        Dim skippedCount As Integer = 0
        Dim failedCount As Integer = 0

        For i = 0 To codeCombList.Count - 1
            Dim weibullData = weibullDataList(i)
            Dim fitResult = FitWeibullData(weibullData, codeCombList(i).Item1, codeCombList(i).Item2, analysisLabel)

            If fitResult.Failed Then
                failedCount += 1
            ElseIf fitResult.MethodName = "Skipped" Then
                skippedCount += 1
            ElseIf fitResult.FallbackUsed Then
                fallbackSuccessCount += 1
            ElseIf fitResult.MethodName = "RRX" Then
                rrxSuccessCount += 1
            ElseIf fitResult.MethodName = "MLE" Then
                mleSuccessCount += 1
            End If

            WriteFitResult(xlSheet, rowIdx, i, weibullData, fitResult)
        Next

        AppLog.Info($"{analysisLabel}: RRX success={rrxSuccessCount}, MLE success={mleSuccessCount}, MLE fallback success={fallbackSuccessCount}, skipped(<MinFailures)={skippedCount}, failed={failedCount}.")
    End Sub

    Sub Main()
        ' 获取所有计算参数
        Dim calculationParams = LoadExcelData.GetCalculationParameters()

        ' V09: start from RepairCode/PartCode pairs that actually appear together.
        Dim candidateCodeCombList As New List(Of Tuple(Of String, String))(calculationParams.CodeCombinationList)
        If candidateCodeCombList.Count = 0 Then
            Throw New InvalidOperationException("No valid RepairCode/PartCode combinations were found in the source Warranty sheet.")
        End If

        ' 一次性批量加载原始数据，避免多次打开Excel
        Dim allWarrantyData As Object = Nothing
        Dim allSalesData As Object = Nothing
        LoadExcelData.LoadAllData(allWarrantyData, allSalesData)
        Dim analysisEndDate As DateTime
        If Not LoadExcelData.TryGetLatestRepairDate(allWarrantyData, analysisEndDate) Then
            Throw New InvalidOperationException("No valid Repair Created Date was found in Warranty column 3.")
        End If
        AppLog.Info($"V16.01 life unit=days; first same-mode occurrence uses Warranty column 3 minus column 7; later same-serial/same-mode occurrences use current repair date minus previous same-mode repair date; observation end={analysisEndDate:yyyy-MM-dd}.")

        Dim analysisMode As LoadExcelData.BatchAnalysisMode = LoadExcelData.SelectedBatchAnalysisMode
        Dim codeCombList As List(Of Tuple(Of String, String)) =
            LoadExcelData.GetValidFailureCombinationsFromBuffer(candidateCodeCombList, allWarrantyData, allSalesData)
        Dim excludedCombinationCount As Integer = candidateCodeCombList.Count - codeCombList.Count
        AppLog.Info($"V16.01 valid-failure combination precheck: source combinations={candidateCodeCombList.Count}; retained with TTF>0={codeCombList.Count}; excluded with no valid failures={excludedCombinationCount}; mode={analysisMode}.")
        If codeCombList.Count = 0 Then
            Throw New InvalidOperationException("No RepairCode/PartCode combination has a valid failure after date, positive-TTF and Sales-month validation.")
        End If

        Dim requiredColumns As Integer = 1 + codeCombList.Count * 2
        If requiredColumns > 16384 Then
            Throw New InvalidOperationException($"The result needs {requiredColumns} Excel columns for {codeCombList.Count} valid-failure RepairCode/PartCode combinations, exceeding Excel's 16,384-column limit. Use a long-table output format for this dataset.")
        End If
        AppLog.Info($"Batch calculation uses {codeCombList.Count} valid-failure RepairCode/PartCode combinations; output columns={requiredColumns}.")

        ' 创建 Excel 应用
        Dim xlApp As New Application
        Dim xlBook As Workbook = xlApp.Workbooks.Add()
        Dim xlSheet As Worksheet = xlBook.Sheets(1)

        Dim isOverall As Boolean = (analysisMode = LoadExcelData.BatchAnalysisMode.Overall)
        AppLog.Info($"Batch calculation mode={analysisMode}.")

        ' Write headers. Overall has one result row, while Monthly keeps the sales-month rows.
        xlSheet.Cells(1, 1) = If(isOverall, "Analysis Scope", "Year-Month")
        Dim colIdx As Integer = 2
        For Each comb In codeCombList
            xlSheet.Cells(1, colIdx) = $"{comb.Item1}-{comb.Item2} Beta"
            xlSheet.Cells(1, colIdx + 1) = $"{comb.Item1}-{comb.Item2} Eta"
            colIdx += 2
        Next

        If isOverall Then
            xlSheet.Cells(2, 1) = "Overall"
            CalculateAndWriteScope(xlSheet, 2, codeCombList, allWarrantyData, allSalesData,
                                   LoadExcelData.BatchAnalysisMode.Overall, "Overall", 0, 0, analysisEndDate)
        Else
            Dim rowIdx As Integer = 2
            For Each monthDt In calculationParams.MonthList
                Dim monthLabel As String = $"{monthDt.Year}-{monthDt.Month:00}"
                xlSheet.Cells(rowIdx, 1) = monthLabel
                CalculateAndWriteScope(xlSheet, rowIdx, codeCombList, allWarrantyData, allSalesData,
                                       LoadExcelData.BatchAnalysisMode.Monthly, monthLabel, monthDt.Year, monthDt.Month, analysisEndDate)
                rowIdx += 1
            Next
        End If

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
        Dim resultSuffix As String = If(isOverall, "_Overall", String.Empty)
        Dim outName As String = $"WeibullResults_{origName}{resultSuffix}.xlsx"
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
