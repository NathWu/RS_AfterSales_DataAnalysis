Imports System.Windows.Forms
Imports Microsoft.Office.Interop.Excel

Public Class Weibull_Batch_Process
    Private excelApp As Object

    Private Sub MainForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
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
    End Sub

    Private Sub btnBrowse_Click(sender As Object, e As EventArgs) Handles btnBrowse.Click
        Using ofd As New OpenFileDialog
            ofd.Filter = "Excel Files|*.xlsx;*.xls"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtExcelPath.Text = ofd.FileName
                LoadExcelData.SourceFilePath = ofd.FileName
            End If
        End Using
    End Sub

    Private Sub btnBrowseRepo_Click(sender As Object, e As EventArgs)
        Using ofd As New OpenFileDialog
            ofd.Filter = "Repository files|*.rsr26;*.rsr25;*.mdb;*.accdb|All files|*.*"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtRepoPath.Text = ofd.FileName
            End If
        End Using
    End Sub

    Private Sub btnBrowseResults_Click(sender As Object, e As EventArgs)
        Using ofd As New OpenFileDialog
            ofd.Filter = "Excel Files|*.xlsx;*.xls"
            If ofd.ShowDialog() = DialogResult.OK Then
                txtResultsPath.Text = ofd.FileName
            End If
        End Using
    End Sub

    Private Sub btnExecute_Click(sender As Object, e As EventArgs) Handles btnExecute.Click
        If String.IsNullOrWhiteSpace(txtExcelPath.Text) OrElse Not IO.File.Exists(txtExcelPath.Text) Then
            MessageBox.Show("Please choose the path for the target Excel first！")
            Return
        End If
        LoadExcelData.SourceFilePath = txtExcelPath.Text

        Dim calculationParams = LoadExcelData.GetCalculationParameters()

        BatchCalculation.Main()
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

        ' Call Create_RBD.RunCreateRBD
        Try
            Create_RBD.RunCreateRBD(repoPath, resultsPath, True)
            MessageBox.Show("Create RBD completed.")
        Catch ex As Exception
            MessageBox.Show("Create RBD failed: " & ex.Message)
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
        Try
            RepositoryCreation.RunTransferRawData(repoPath, sourceExcel, True)
            MessageBox.Show("Transfer to RDW started.")
        Catch ex As Exception
            MessageBox.Show("Transfer to RDW failed: " & ex.Message)
        End Try
    End Sub

End Class