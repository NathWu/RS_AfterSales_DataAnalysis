Imports System.Windows.Forms
Imports Microsoft.Office.Interop.Excel

Public Class Weibull_Batch_Process
    Private excelApp As Object

    Private Sub SetStatusMessage(message As String, Optional color As System.Drawing.Color? = Nothing)
        If lblStatus Is Nothing Then Return
        lblStatus.Text = message
        lblStatus.ForeColor = If(color.HasValue, color.Value, System.Drawing.Color.FromArgb(55, 71, 79))
        lblStatus.Refresh()
    End Sub

    Private Sub UpdateModeStyles()
        If rdoMonthly Is Nothing OrElse rdoOverall Is Nothing Then Return

        Dim selectedBackColor As System.Drawing.Color = System.Drawing.Color.FromArgb(0, 121, 107)
        Dim selectedForeColor As System.Drawing.Color = System.Drawing.Color.White
        Dim normalBackColor As System.Drawing.Color = System.Drawing.Color.White
        Dim normalForeColor As System.Drawing.Color = System.Drawing.Color.FromArgb(55, 71, 79)

        rdoMonthly.BackColor = If(rdoMonthly.Checked, selectedBackColor, normalBackColor)
        rdoMonthly.ForeColor = If(rdoMonthly.Checked, selectedForeColor, normalForeColor)
        rdoOverall.BackColor = If(rdoOverall.Checked, selectedBackColor, normalBackColor)
        rdoOverall.ForeColor = If(rdoOverall.Checked, selectedForeColor, normalForeColor)
    End Sub

    Private Sub AnalysisMode_CheckedChanged(sender As Object, e As EventArgs) Handles rdoMonthly.CheckedChanged, rdoOverall.CheckedChanged
        UpdateModeStyles()
    End Sub

    Private Function ValidateMarkVsMin() As Boolean
        Try
            If numMinFailures IsNot Nothing AndAlso numMarkThreshold IsNot Nothing Then
                Dim minv As Integer = CInt(numMinFailures.Value)
                Dim markv As Integer = CInt(numMarkThreshold.Value)
                If markv <= minv Then
                    MessageBox.Show($"Mark Count must be greater than Min Failures (Mark Count={markv}, Min Failures={minv}). Please adjust values.", "Invalid parameters", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return False
                End If
            End If
        Catch
            ' if validation cannot be performed, allow operation to continue
        End Try
        Return True
    End Function

    Private Sub MainForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' Initialise rolling log first so preflight failures are captured
        AppLog.Init()
        AppLog.Info("UI form loading")
        SetStatusMessage("Checking ReliaSoft 2026...", System.Drawing.Color.FromArgb(21, 101, 192))

        ' Run preflight before showing the rest of the form. If something is
        ' wrong (no ReliaSoft 2026 etc), show a single clear dialog and quit.
        Dim preflightErr As String = Preflight.Run()
        If preflightErr IsNot Nothing Then
            AppLog.LogError("Preflight failed: " & preflightErr)
            MessageBox.Show(preflightErr & vbCrLf & vbCrLf &
                            "A diagnostic log was written to:" & vbCrLf &
                            AppLog.LogPath(),
                            "RS Warranty - cannot start",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
            ' Exit cleanly without running any handler
            Close()
            Return
        End If

        SetStatusMessage("Ready", System.Drawing.Color.FromArgb(0, 121, 107))
        If lblLogLocation IsNot Nothing Then
            lblLogLocation.Text = "Log: " & IO.Path.GetFileName(AppLog.LogPath())
            If uiToolTip IsNot Nothing Then uiToolTip.SetToolTip(lblLogLocation, AppLog.LogPath())
        End If

        txtExcelPath.Text = LoadExcelData.SourceFilePath
        ' initialize new controls if present and attach handlers
        Try
            If txtRepoPath IsNot Nothing Then
                txtRepoPath.Text = ""
            End If
        Catch
        End Try
        Try
            If txtResultsPath IsNot Nothing Then
                txtResultsPath.Text = LoadExcelData.SourceFilePath
            End If
        Catch
        End Try

        ' Attach handlers for dynamically added buttons (avoid Handles/WithEvents mismatch)
        Try
            If btnBrowseRepo IsNot Nothing Then AddHandler btnBrowseRepo.Click, AddressOf btnBrowseRepo_Click
        Catch
        End Try
        Try
            If btnBrowseResults IsNot Nothing Then AddHandler btnBrowseResults.Click, AddressOf btnBrowseResults_Click
        Catch
        End Try
        Try
            If btnRunCreateRBD IsNot Nothing Then AddHandler btnRunCreateRBD.Click, AddressOf btnRunCreateRBD_Click
        Catch
        End Try
        Try
            If btnRunTransferRDW IsNot Nothing Then AddHandler btnRunTransferRDW.Click, AddressOf btnRunTransferRDW_Click
        Catch
        End Try
        ' initialize min failures control from module default if present
        Try
            If numMinFailures IsNot Nothing Then
                numMinFailures.Value = LoadExcelData.MinFailures
            End If
            If numMarkThreshold IsNot Nothing Then
                numMarkThreshold.Value = LoadExcelData.MarkThreshold
            End If
            If rdoOverall IsNot Nothing AndAlso rdoMonthly IsNot Nothing Then
                rdoOverall.Checked = (LoadExcelData.SelectedBatchAnalysisMode = LoadExcelData.BatchAnalysisMode.Overall)
                rdoMonthly.Checked = Not rdoOverall.Checked
                UpdateModeStyles()
            End If
        Catch
        End Try
    End Sub

    Private Sub btnBrowse_Click(sender As Object, e As EventArgs) Handles btnBrowse.Click
        Using ofd As New OpenFileDialog
            ofd.Filter = "Excel Files|*.xlsx;*.xls"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtExcelPath.Text = ofd.FileName
                LoadExcelData.SourceFilePath = ofd.FileName
                SetStatusMessage("Source workbook selected", System.Drawing.Color.FromArgb(0, 121, 107))
            End If
        End Using
    End Sub

    Private Sub btnBrowseRepo_Click(sender As Object, e As EventArgs)
        Using ofd As New OpenFileDialog
            ofd.Filter = "Repository files|*.rsr26;*.rsr25;*.mdb;*.accdb|All files|*.*"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtRepoPath.Text = ofd.FileName
                SetStatusMessage("Repository selected", System.Drawing.Color.FromArgb(0, 121, 107))
            End If
        End Using
    End Sub

    Private Sub btnBrowseResults_Click(sender As Object, e As EventArgs)
        Using ofd As New OpenFileDialog
            ofd.Filter = "Excel Files|*.xlsx;*.xls"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtResultsPath.Text = ofd.FileName
                SetStatusMessage("Results workbook selected", System.Drawing.Color.FromArgb(0, 121, 107))
            End If
        End Using
    End Sub

    Private Sub btnExecute_Click(sender As Object, e As EventArgs) Handles btnExecute.Click
        If String.IsNullOrWhiteSpace(txtExcelPath.Text) OrElse Not IO.File.Exists(txtExcelPath.Text) Then
            MessageBox.Show("Please choose the path for the target Excel first！")
            Return
        End If
        LoadExcelData.SourceFilePath = txtExcelPath.Text

        Try
            btnExecute.Enabled = False
            SetStatusMessage("Calculating Weibull...", System.Drawing.Color.FromArgb(21, 101, 192))
            If rdoOverall IsNot Nothing AndAlso rdoOverall.Checked Then
                LoadExcelData.SelectedBatchAnalysisMode = LoadExcelData.BatchAnalysisMode.Overall
            Else
                LoadExcelData.SelectedBatchAnalysisMode = LoadExcelData.BatchAnalysisMode.Monthly
            End If
            AppLog.Info("User selected batch calculation mode=" & LoadExcelData.SelectedBatchAnalysisMode.ToString())

            Dim calculationParams = LoadExcelData.GetCalculationParameters()
            ' validate relationship between mark threshold and min failures
            If Not ValidateMarkVsMin() Then Return
            ' pass UI-configured minimal failures to calculation module
            Try
                If numMinFailures IsNot Nothing Then
                    LoadExcelData.MinFailures = CInt(numMinFailures.Value)
                End If
                If numMarkThreshold IsNot Nothing Then
                    LoadExcelData.MarkThreshold = CInt(numMarkThreshold.Value)
                End If
            Catch
            End Try
            BatchCalculation.Main()
            SetStatusMessage("Calculation complete", System.Drawing.Color.FromArgb(0, 121, 107))
        Catch ex As Exception
            SetStatusMessage("Calculation failed", System.Drawing.Color.FromArgb(198, 40, 40))
            AppLog.ErrorFull("btnExecute failed", ex)
            MessageBox.Show("Calculation failed: " & ex.Message & vbCrLf & vbCrLf &
                            "Details were written to:" & vbCrLf & AppLog.LogPath(),
                            "RS Warranty - error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnExecute.Enabled = True
        End Try
    End Sub

    Private Sub btnRunCreateRBD_Click(sender As Object, e As EventArgs)
        ' Validate inputs
        Dim repoPath = If(txtRepoPath IsNot Nothing, txtRepoPath.Text, String.Empty)
        Dim resultsPath = If(txtResultsPath IsNot Nothing, txtResultsPath.Text, String.Empty)
        If String.IsNullOrWhiteSpace(repoPath) OrElse Not IO.File.Exists(repoPath) Then
            MessageBox.Show("Please choose a valid repository file first.")
            Return
        End If
        If String.IsNullOrWhiteSpace(resultsPath) OrElse Not IO.File.Exists(resultsPath) Then
            MessageBox.Show("Please choose a valid results Excel file first.")
            Return
        End If
        ' Validate thresholds
        If Not ValidateMarkVsMin() Then Return

        ' Call Create_RBD.RunCreateRBD
        Try
            btnRunCreateRBD.Enabled = False
            SetStatusMessage("Creating URD...", System.Drawing.Color.FromArgb(21, 101, 192))
            ' ensure mark threshold is applied if set in UI
            Try
                If numMarkThreshold IsNot Nothing Then
                    LoadExcelData.MarkThreshold = CInt(numMarkThreshold.Value)
                End If
            Catch
            End Try
            Create_RBD.RunCreateRBD(repoPath, resultsPath, True)
            AppLog.Info("Create URD completed for repo=" & repoPath)
            SetStatusMessage("URD creation complete", System.Drawing.Color.FromArgb(0, 121, 107))
            MessageBox.Show("Create URD completed.")
        Catch ex As Exception
            SetStatusMessage("URD creation failed", System.Drawing.Color.FromArgb(198, 40, 40))
            AppLog.ErrorFull("Create URD failed", ex)
            MessageBox.Show("Create URD failed: " & ex.Message & vbCrLf & vbCrLf &
                            "Details were written to:" & vbCrLf & AppLog.LogPath(),
                            "RS Warranty - error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnRunCreateRBD.Enabled = True
        End Try
    End Sub

    Private Sub btnRunTransferRDW_Click(sender As Object, e As EventArgs)
        Dim repoPath = If(txtRepoPath IsNot Nothing, txtRepoPath.Text, String.Empty)
        Dim sourceExcel = If(txtExcelPath IsNot Nothing, txtExcelPath.Text, String.Empty)
        If String.IsNullOrWhiteSpace(repoPath) OrElse Not IO.File.Exists(repoPath) Then
            MessageBox.Show("Please choose a valid repository file first (use Browse Repo).")
            Return
        End If
        If String.IsNullOrWhiteSpace(sourceExcel) OrElse Not IO.File.Exists(sourceExcel) Then
            MessageBox.Show("Please choose a valid source Excel file first.")
            Return
        End If
        ' Validate thresholds
        If Not ValidateMarkVsMin() Then Return
        Try
            btnRunTransferRDW.Enabled = False
            SetStatusMessage("Starting RDW transfer...", System.Drawing.Color.FromArgb(21, 101, 192))
            If numMinFailures IsNot Nothing Then
                LoadExcelData.MinFailures = CInt(numMinFailures.Value)
            End If
            If numMarkThreshold IsNot Nothing Then
                LoadExcelData.MarkThreshold = CInt(numMarkThreshold.Value)
            End If

            Dim analysisMode As LoadExcelData.BatchAnalysisMode
            If rdoOverall IsNot Nothing AndAlso rdoOverall.Checked Then
                analysisMode = LoadExcelData.BatchAnalysisMode.Overall
            Else
                analysisMode = LoadExcelData.BatchAnalysisMode.Monthly
            End If
            LoadExcelData.SelectedBatchAnalysisMode = analysisMode

            RepositoryCreation.RunTransferRawData(repoPath, sourceExcel, True, analysisMode)
            AppLog.Info($"Transfer to RDW started for repo={repoPath}; mode={analysisMode}; MinFailures={LoadExcelData.MinFailures}; MarkThreshold={LoadExcelData.MarkThreshold}")
            SetStatusMessage("RDW transfer running in background", System.Drawing.Color.FromArgb(21, 101, 192))
            MessageBox.Show($"Transfer to RDW started in {analysisMode} mode.")
        Catch ex As Exception
            SetStatusMessage("RDW transfer failed to start", System.Drawing.Color.FromArgb(198, 40, 40))
            AppLog.ErrorFull("Transfer to RDW failed", ex)
            MessageBox.Show("Transfer to RDW failed: " & ex.Message & vbCrLf & vbCrLf &
                            "Details were written to:" & vbCrLf & AppLog.LogPath(),
                            "RS Warranty - error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            btnRunTransferRDW.Enabled = True
        End Try
    End Sub

    Private Sub lblMarkThreshold_Click(sender As Object, e As EventArgs) Handles lblMarkThreshold.Click

    End Sub
End Class
