Imports Microsoft.Office.Interop.Excel
Imports ReliaSoftAPI
Imports System.IO
Imports System.Runtime.InteropServices

Module Create_RBD
    Sub Main()
        ' Keep original console-oriented entry for compatibility. Adjust paths as needed.
        Dim repoPath As String = "D:\BaiduSyncdisk\01-ReliaSoft\07-After sales technical support\Anyway_China\Warranty_Data_Amway_China.rsr26"
        Dim resultFile As String = "D:\BaiduSyncdisk\01-ReliaSoft\07-After sales technical support\Anyway_China\WeibullResults.xlsx"
        RunCreateRBD(repoPath, resultFile, False)
    End Sub

    ' New API for WinForms: run the same logic but accepts repository and result file paths
    Public Sub RunCreateRBD(ByVal repoPath As String, ByVal resultFile As String, ByVal overwriteAll As Boolean)
        If String.IsNullOrWhiteSpace(repoPath) Then
            System.Windows.Forms.MessageBox.Show("Repository path is empty.")
            Return
        End If
        If Not File.Exists(repoPath) Then
            System.Windows.Forms.MessageBox.Show("Repository file not found: " & repoPath)
            Return
        End If

        If String.IsNullOrWhiteSpace(resultFile) Then
            System.Windows.Forms.MessageBox.Show("Result file path is empty.")
            Return
        End If
        If Not File.Exists(resultFile) Then
            System.Windows.Forms.MessageBox.Show("Result file not found: " & resultFile)
            Return
        End If

        Dim MyRepository As New Repository()
        Try
            MyRepository.ConnectToAccessRepository(repoPath)
        Catch exConn As Exception
            System.Windows.Forms.MessageBox.Show("Failed to open repository: " & exConn.Message)
            Return
        End Try

        ' Ensure project is selected before adding/updating models and URDs
        MyRepository.Project.SetCurrentProject(1)

            ' Use provided resultFile (already validated)

        Dim xlApp As Application = Nothing
        Dim xlBook As Workbook = Nothing
        Dim xlSheet As Worksheet = Nothing
        Dim used As Range = Nothing

        Try
            ' Load entire result sheet into memory once
            xlApp = New Application()
            xlBook = xlApp.Workbooks.Open(resultFile, ReadOnly:=True)
            xlSheet = CType(xlBook.Sheets(1), Worksheet)
            used = xlSheet.UsedRange
            Dim data(,) As Object = CType(used.Value2, Object(,))

            Dim colCount As Integer = data.GetLength(1)
            Dim rowCount As Integer = data.GetLength(0)

            ' Parse combo headers (row 1) — columns 2..n in Beta/Eta pairs
            Dim combos As New List(Of Tuple(Of String, Integer, Integer)) ' (combName, betaCol, etaCol)
            Dim c As Integer = 2
            While c <= colCount
                Dim headerBeta As Object = data(1, c)
                Dim headerEta As Object = Nothing
                If c + 1 <= colCount Then headerEta = data(1, c + 1)

                If headerBeta IsNot Nothing AndAlso headerEta IsNot Nothing Then
                    Dim combName As String = headerBeta.ToString().Replace(" Beta", "").Trim()
                    combos.Add(Tuple.Create(combName, c, c + 1))
                End If
                c += 2
            End While

            ' --- Build index of existing models and URDs once (name -> repo index) ---
            Dim existingModels As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Try
                For idx As Integer = 1 To Integer.MaxValue
                    Try
                        Dim tmp As cModel = MyRepository.Model.GetModel(idx)
                        If tmp Is Nothing Then Exit For
                        If Not existingModels.ContainsKey(tmp.Name) Then existingModels.Add(tmp.Name, idx)
                    Catch
                        Exit For
                    End Try
                Next
            Catch exIndex As Exception
                System.Diagnostics.Debug.WriteLine("Warning scanning existing models: " & exIndex.Message)
            End Try

            Dim existingURDs As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Try
                For idx As Integer = 1 To Integer.MaxValue
                    Try
                        Dim u As cURD = MyRepository.URD.GetURD(idx)
                        If u Is Nothing Then Exit For
                        If Not existingURDs.ContainsKey(u.Name) Then existingURDs.Add(u.Name, idx)
                    Catch
                        Exit For
                    End Try
                Next
            Catch exUrdScan As Exception
                System.Diagnostics.Debug.WriteLine("Warning scanning existing URDs: " & exUrdScan.Message)
            End Try

            ' Build set of target model names from the sheet (only valid two-parameter entries)
            Dim targetModelNames As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For r As Integer = 2 To rowCount
                Dim ymObj As Object = data(r, 1)
                If ymObj Is Nothing Then Continue For

                Dim ymLabel As String = String.Empty
                If IsNumeric(ymObj) Then
                    Dim dt As Date = DateTime.FromOADate(Convert.ToDouble(ymObj))
                    ymLabel = dt.ToString("yyyy-MM")
                Else
                    Dim raw As String = ymObj.ToString().Trim()
                    Dim parsed As Date
                    If Date.TryParse(raw, parsed) Then
                        ymLabel = parsed.ToString("yyyy-MM")
                    Else
                        ymLabel = raw.Replace("/", "-").Replace("\", "-").Replace(" ", "_")
                    End If
                End If

                For Each combo In combos
                    Dim combName As String = combo.Item1
                    Dim betaCol As Integer = combo.Item2
                    Dim etaCol As Integer = combo.Item3
                    Dim betaObj As Object = data(r, betaCol)
                    Dim etaObj As Object = data(r, etaCol)

                    If Not IsNumeric(betaObj) OrElse Not IsNumeric(etaObj) Then Continue For
                    Dim modelName As String = $"WB_{combName}_{ymLabel}"
                    targetModelNames.Add(modelName)
                Next
            Next

            ' Check overlaps once and ask user once whether to overwrite existing repository items
            Dim overlappingModels = targetModelNames.Intersect(existingModels.Keys).ToList()
            Dim overlappingURDs As New List(Of String)
            For Each mn In targetModelNames
                Dim urdName = mn & "URD"
                If existingURDs.ContainsKey(urdName) Then overlappingURDs.Add(urdName)
            Next

            ' honor overwriteAll parameter passed from caller (form)

            ' --- Now transfer models and create/update URDs using the single decision ---
            Dim repoBaseCount As Integer = existingModels.Count
            Dim addedModelCount As Integer = 0
            Dim addedUrdCount As Integer = 0

            For r As Integer = 2 To rowCount
                Dim ymObj As Object = data(r, 1)
                If ymObj Is Nothing Then Continue For

                Dim ymLabel As String = String.Empty
                If IsNumeric(ymObj) Then
                    Dim dt As Date = DateTime.FromOADate(Convert.ToDouble(ymObj))
                    ymLabel = dt.ToString("yyyy-MM")
                Else
                    Dim raw As String = ymObj.ToString().Trim()
                    Dim parsed As Date
                    If Date.TryParse(raw, parsed) Then
                        ymLabel = parsed.ToString("yyyy-MM")
                    Else
                        ymLabel = raw.Replace("/", "-").Replace("\", "-").Replace(" ", "_")
                    End If
                End If

                For Each combo In combos
                    Dim combName As String = combo.Item1
                    Dim betaCol As Integer = combo.Item2
                    Dim etaCol As Integer = combo.Item3

                    Dim betaObj As Object = data(r, betaCol)
                    Dim etaObj As Object = data(r, etaCol)

                    ' Skip if both not numeric
                    If (betaObj Is Nothing OrElse Not IsNumeric(betaObj)) AndAlso (etaObj Is Nothing OrElse Not IsNumeric(etaObj)) Then Continue For
                    ' Require both numeric for 2-parameter model
                    If Not IsNumeric(betaObj) OrElse Not IsNumeric(etaObj) Then Continue For

                    Dim betaVal As Double = Convert.ToDouble(betaObj)
                    Dim etaVal As Double = Convert.ToDouble(etaObj)
                    Dim modelName As String = $"WB_{combName}_{ymLabel}"

                    Dim ModelParams(1) As Double
                    ModelParams(0) = betaVal
                    ModelParams(1) = etaVal

                    Dim modelId As Integer = -1
                    Dim repoModel As cModel = Nothing

                    If existingModels.ContainsKey(modelName) Then
                        If Not overwriteAll Then
                            Console.WriteLine($"Skipping existing model '{modelName}' (overwrite disabled).")
                            modelId = existingModels(modelName)
                            Try
                                repoModel = MyRepository.Model.GetModel(modelId)
                            Catch
                                repoModel = Nothing
                            End Try
                        Else
                            ' Overwrite existing
                            modelId = existingModels(modelName)
                            Try
                                Dim AModel As cModel = MyRepository.Model.GetModel(modelId)
                                If AModel IsNot Nothing Then
                                    AModel.SetModel(ModelTypeEnum.Weibull2, ModelCategoryEnum.Reliability, modelName, ModelParams)
                                    MyRepository.Model.UpdateModel(AModel)
                                    repoModel = AModel
                                    Console.WriteLine($"Updated model '{modelName}' (id={modelId}) with Beta={betaVal}, Eta={etaVal}")
                                End If
                            Catch exUpd As Exception
                                Console.WriteLine($"Error updating existing model '{modelName}': {exUpd.Message}")
                            End Try
                        End If
                    Else
                        ' Create new model
                        Try
                            Dim newModel As New cModel(ModelTypeEnum.Weibull2, ModelCategoryEnum.Reliability, modelName, ModelParams)
                            MyRepository.Model.AddModel(newModel)
                            addedModelCount += 1

                            ' Try to resolve ID by guessed index
                            Dim guessedIdx As Integer = repoBaseCount + addedModelCount
                            Try
                                Dim tryModel As cModel = MyRepository.Model.GetModel(guessedIdx)
                                If tryModel IsNot Nothing AndAlso tryModel.Name = modelName Then
                                    modelId = guessedIdx
                                    repoModel = tryModel
                                End If
                            Catch
                                ' fallback
                            End Try

                            If modelId = -1 Then
                                ' quick scan near end
                                For idxTry As Integer = 1 To repoBaseCount + addedModelCount + 200
                                    Try
                                        Dim m As cModel = MyRepository.Model.GetModel(idxTry)
                                        If m IsNot Nothing AndAlso m.Name = modelName Then
                                            modelId = idxTry
                                            repoModel = m
                                            Exit For
                                        End If
                                    Catch
                                        Exit For
                                    End Try
                                Next
                            End If

                            If modelId <> -1 Then
                                existingModels(modelName) = modelId
                            Else
                                Try
                                    Dim possibleId As Integer = CInt(newModel.ID)
                                    modelId = possibleId
                                    repoModel = newModel
                                    If Not existingModels.ContainsKey(modelName) Then existingModels.Add(modelName, modelId)
                                Catch
                                End Try
                            End If

                            Console.WriteLine($"Added model '{modelName}' (id={modelId}) with Beta={betaVal}, Eta={etaVal}")
                        Catch exCreate As Exception
                            Console.WriteLine($"Error creating model '{modelName}': {exCreate.Message}")
                            Continue For
                        End Try
                    End If

                    If modelId = -1 Then
                        Console.WriteLine($"Warning: could not determine repository ID for model '{modelName}'. Skipping URD creation.")
                        Continue For
                    End If

                    ' URD create/update logic honoring the single overwrite choice
                    Dim urdName As String = modelName & "URD"
                    If existingURDs.ContainsKey(urdName) Then
                        If Not overwriteAll Then
                            Console.WriteLine($"Skipping existing URD '{urdName}' (overwrite disabled).")
                        Else
                            Dim urdIdx As Integer = existingURDs(urdName)
                            Try
                                Dim existingUrd As cURD = MyRepository.URD.GetURD(urdIdx)
                                If existingUrd IsNot Nothing Then
                                    existingUrd.FailureModelID = modelId
                                    existingUrd.Name = urdName
                                    MyRepository.URD.UpdateURD(existingUrd)
                                    Console.WriteLine($"Updated URD '{urdName}' (id={urdIdx}) -> FailureModelID={modelId}")
                                End If
                            Catch exUrdUpd As Exception
                                Console.WriteLine($"Error updating URD '{urdName}': {exUrdUpd.Message}")
                            End Try
                        End If
                    Else
                        ' create new URD
                        Try
                            Dim newUrd As New cURD(urdName)
                            newUrd.FailureModelID = modelId
                            MyRepository.URD.AddURD(newUrd)
                            addedUrdCount += 1

                            ' Register guessed URD index for this run
                            Dim guessedUrdIdx As Integer = existingURDs.Count + addedUrdCount
                            If Not existingURDs.ContainsKey(urdName) Then
                                Try
                                    existingURDs.Add(urdName, guessedUrdIdx)
                                Catch
                                End Try
                            End If

                            Console.WriteLine($"Added URD '{urdName}' -> FailureModelID={modelId}")
                        Catch exUrdCreate As Exception
                            Console.WriteLine($"Error creating URD '{urdName}': {exUrdCreate.Message}")
                        End Try
                    End If
                Next
            Next

        Catch exOuter As Exception
            Console.WriteLine("Error processing WeibullResults.xlsx: " & exOuter.Message)
        Finally
            ' Release COM objects in reverse order
            If used IsNot Nothing Then Marshal.ReleaseComObject(used)
            If xlSheet IsNot Nothing Then Marshal.ReleaseComObject(xlSheet)
            If xlBook IsNot Nothing Then
                xlBook.Close(False)
                Marshal.ReleaseComObject(xlBook)
            End If
            If xlApp IsNot Nothing Then
                xlApp.Quit()
                Marshal.ReleaseComObject(xlApp)
            End If
            GC.Collect()
            GC.WaitForPendingFinalizers()
        End Try

        Console.WriteLine("Import finished.")
    End Sub

    ' Helper to detect numeric values (treat "NaN" as non-numeric)
    Private Function IsNumeric(obj As Object) As Boolean
        If obj Is Nothing Then Return False
        Dim s As String = obj.ToString().Trim()
        If String.Equals(s, "NaN", StringComparison.OrdinalIgnoreCase) Then Return False
        Dim tmp As Double
        Return Double.TryParse(s, tmp)
    End Function
End Module
