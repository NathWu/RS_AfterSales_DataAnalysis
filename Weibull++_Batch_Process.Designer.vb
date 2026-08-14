<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class Weibull_Batch_Process
    Inherits System.Windows.Forms.Form

    <System.Diagnostics.DebuggerNonUserCode()>
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then components.Dispose()
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    Private components As System.ComponentModel.IContainer

    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Me.pnlHeader = New System.Windows.Forms.Panel()
        Me.pnlHeaderAccent = New System.Windows.Forms.Panel()
        Me.lblProductName = New System.Windows.Forms.Label()
        Me.lblProductMeta = New System.Windows.Forms.Label()
        Me.lblVersion = New System.Windows.Forms.Label()
        Me.pnlAnalysis = New System.Windows.Forms.Panel()
        Me.lblAnalysisTitle = New System.Windows.Forms.Label()
        Me.pnlAnalysisDivider = New System.Windows.Forms.Panel()
        Me.lblSourceWorkbook = New System.Windows.Forms.Label()
        Me.txtExcelPath = New System.Windows.Forms.TextBox()
        Me.btnBrowse = New System.Windows.Forms.Button()
        Me.lblAnalysisMode = New System.Windows.Forms.Label()
        Me.grpAnalysisMode = New System.Windows.Forms.Panel()
        Me.rdoMonthly = New System.Windows.Forms.RadioButton()
        Me.rdoOverall = New System.Windows.Forms.RadioButton()
        Me.lblParameters = New System.Windows.Forms.Label()
        Me.lblMinFailures = New System.Windows.Forms.Label()
        Me.numMinFailures = New System.Windows.Forms.NumericUpDown()
        Me.lblMarkThreshold = New System.Windows.Forms.Label()
        Me.numMarkThreshold = New System.Windows.Forms.NumericUpDown()
        Me.btnExecute = New System.Windows.Forms.Button()
        Me.pnlRepository = New System.Windows.Forms.Panel()
        Me.lblRepositoryTitle = New System.Windows.Forms.Label()
        Me.pnlRepositoryDivider = New System.Windows.Forms.Panel()
        Me.lblRepositoryFile = New System.Windows.Forms.Label()
        Me.txtRepoPath = New System.Windows.Forms.TextBox()
        Me.btnBrowseRepo = New System.Windows.Forms.Button()
        Me.lblResultsWorkbook = New System.Windows.Forms.Label()
        Me.txtResultsPath = New System.Windows.Forms.TextBox()
        Me.btnBrowseResults = New System.Windows.Forms.Button()
        Me.lblRepositoryActions = New System.Windows.Forms.Label()
        Me.btnRunCreateRBD = New System.Windows.Forms.Button()
        Me.btnRunTransferRDW = New System.Windows.Forms.Button()
        Me.pnlFooter = New System.Windows.Forms.Panel()
        Me.lblStatus = New System.Windows.Forms.Label()
        Me.lblLogLocation = New System.Windows.Forms.Label()
        Me.uiToolTip = New System.Windows.Forms.ToolTip(Me.components)
        Me.pnlHeader.SuspendLayout()
        Me.pnlAnalysis.SuspendLayout()
        Me.grpAnalysisMode.SuspendLayout()
        CType(Me.numMinFailures, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.numMarkThreshold, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.pnlRepository.SuspendLayout()
        Me.pnlFooter.SuspendLayout()
        Me.SuspendLayout()
        '
        'pnlHeader
        '
        Me.pnlHeader.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.pnlHeader.BackColor = System.Drawing.Color.FromArgb(31, 41, 51)
        Me.pnlHeader.Controls.Add(Me.pnlHeaderAccent)
        Me.pnlHeader.Controls.Add(Me.lblProductName)
        Me.pnlHeader.Controls.Add(Me.lblProductMeta)
        Me.pnlHeader.Controls.Add(Me.lblVersion)
        Me.pnlHeader.Location = New System.Drawing.Point(0, 0)
        Me.pnlHeader.Name = "pnlHeader"
        Me.pnlHeader.Size = New System.Drawing.Size(1040, 74)
        Me.pnlHeader.TabIndex = 0
        '
        'pnlHeaderAccent
        '
        Me.pnlHeaderAccent.BackColor = System.Drawing.Color.FromArgb(0, 150, 136)
        Me.pnlHeaderAccent.Dock = System.Windows.Forms.DockStyle.Left
        Me.pnlHeaderAccent.Location = New System.Drawing.Point(0, 0)
        Me.pnlHeaderAccent.Name = "pnlHeaderAccent"
        Me.pnlHeaderAccent.Size = New System.Drawing.Size(5, 74)
        Me.pnlHeaderAccent.TabIndex = 0
        '
        'lblProductName
        '
        Me.lblProductName.AutoSize = True
        Me.lblProductName.Font = New System.Drawing.Font("Segoe UI", 15.0!, System.Drawing.FontStyle.Bold)
        Me.lblProductName.ForeColor = System.Drawing.Color.White
        Me.lblProductName.Location = New System.Drawing.Point(24, 14)
        Me.lblProductName.Name = "lblProductName"
        Me.lblProductName.Size = New System.Drawing.Size(284, 28)
        Me.lblProductName.TabIndex = 1
        Me.lblProductName.Text = "ReliaSoft Warranty Processor"
        '
        'lblProductMeta
        '
        Me.lblProductMeta.AutoSize = True
        Me.lblProductMeta.Font = New System.Drawing.Font("Segoe UI", 8.5!)
        Me.lblProductMeta.ForeColor = System.Drawing.Color.FromArgb(183, 195, 204)
        Me.lblProductMeta.Location = New System.Drawing.Point(27, 46)
        Me.lblProductMeta.Name = "lblProductMeta"
        Me.lblProductMeta.Size = New System.Drawing.Size(218, 15)
        Me.lblProductMeta.TabIndex = 2
        Me.lblProductMeta.Text = "Weibull batch analysis | ReliaSoft 2026"
        '
        'lblVersion
        '
        Me.lblVersion.Anchor = CType((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.lblVersion.Font = New System.Drawing.Font("Segoe UI", 9.0!, System.Drawing.FontStyle.Bold)
        Me.lblVersion.ForeColor = System.Drawing.Color.FromArgb(128, 203, 196)
        Me.lblVersion.Location = New System.Drawing.Point(918, 23)
        Me.lblVersion.Name = "lblVersion"
        Me.lblVersion.Size = New System.Drawing.Size(94, 24)
        Me.lblVersion.TabIndex = 3
        Me.lblVersion.Text = "VERSION 16.01"
        Me.lblVersion.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        '
        'pnlAnalysis
        '
        Me.pnlAnalysis.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) Or System.Windows.Forms.AnchorStyles.Left), System.Windows.Forms.AnchorStyles)
        Me.pnlAnalysis.BackColor = System.Drawing.Color.White
        Me.pnlAnalysis.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.pnlAnalysis.Controls.Add(Me.lblAnalysisTitle)
        Me.pnlAnalysis.Controls.Add(Me.pnlAnalysisDivider)
        Me.pnlAnalysis.Controls.Add(Me.lblSourceWorkbook)
        Me.pnlAnalysis.Controls.Add(Me.txtExcelPath)
        Me.pnlAnalysis.Controls.Add(Me.btnBrowse)
        Me.pnlAnalysis.Controls.Add(Me.lblAnalysisMode)
        Me.pnlAnalysis.Controls.Add(Me.grpAnalysisMode)
        Me.pnlAnalysis.Controls.Add(Me.lblParameters)
        Me.pnlAnalysis.Controls.Add(Me.lblMinFailures)
        Me.pnlAnalysis.Controls.Add(Me.numMinFailures)
        Me.pnlAnalysis.Controls.Add(Me.lblMarkThreshold)
        Me.pnlAnalysis.Controls.Add(Me.numMarkThreshold)
        Me.pnlAnalysis.Controls.Add(Me.btnExecute)
        Me.pnlAnalysis.Location = New System.Drawing.Point(24, 98)
        Me.pnlAnalysis.Name = "pnlAnalysis"
        Me.pnlAnalysis.Size = New System.Drawing.Size(592, 492)
        Me.pnlAnalysis.TabIndex = 1
        '
        'lblAnalysisTitle
        '
        Me.lblAnalysisTitle.AutoSize = True
        Me.lblAnalysisTitle.Font = New System.Drawing.Font("Segoe UI", 11.0!, System.Drawing.FontStyle.Bold)
        Me.lblAnalysisTitle.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.lblAnalysisTitle.Location = New System.Drawing.Point(23, 20)
        Me.lblAnalysisTitle.Name = "lblAnalysisTitle"
        Me.lblAnalysisTitle.Size = New System.Drawing.Size(69, 20)
        Me.lblAnalysisTitle.TabIndex = 0
        Me.lblAnalysisTitle.Text = "Analysis"
        '
        'pnlAnalysisDivider
        '
        Me.pnlAnalysisDivider.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.pnlAnalysisDivider.BackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.pnlAnalysisDivider.Location = New System.Drawing.Point(24, 52)
        Me.pnlAnalysisDivider.Name = "pnlAnalysisDivider"
        Me.pnlAnalysisDivider.Size = New System.Drawing.Size(542, 1)
        Me.pnlAnalysisDivider.TabIndex = 1
        '
        'lblSourceWorkbook
        '
        Me.lblSourceWorkbook.AutoSize = True
        Me.lblSourceWorkbook.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblSourceWorkbook.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblSourceWorkbook.Location = New System.Drawing.Point(23, 70)
        Me.lblSourceWorkbook.Name = "lblSourceWorkbook"
        Me.lblSourceWorkbook.Size = New System.Drawing.Size(105, 15)
        Me.lblSourceWorkbook.TabIndex = 2
        Me.lblSourceWorkbook.Text = "Source workbook"
        '
        'txtExcelPath
        '
        Me.txtExcelPath.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.txtExcelPath.AutoSize = False
        Me.txtExcelPath.BackColor = System.Drawing.Color.White
        Me.txtExcelPath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtExcelPath.Font = New System.Drawing.Font("Segoe UI", 9.0!)
        Me.txtExcelPath.Location = New System.Drawing.Point(24, 94)
        Me.txtExcelPath.Name = "txtExcelPath"
        Me.txtExcelPath.Size = New System.Drawing.Size(492, 34)
        Me.txtExcelPath.TabIndex = 0
        '
        'btnBrowse
        '
        Me.btnBrowse.Anchor = CType((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnBrowse.BackColor = System.Drawing.Color.FromArgb(238, 242, 245)
        Me.btnBrowse.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(176, 190, 197)
        Me.btnBrowse.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.btnBrowse.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnBrowse.Font = New System.Drawing.Font("Segoe UI", 10.0!, System.Drawing.FontStyle.Bold)
        Me.btnBrowse.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.btnBrowse.Location = New System.Drawing.Point(524, 94)
        Me.btnBrowse.Name = "btnBrowse"
        Me.btnBrowse.Size = New System.Drawing.Size(44, 34)
        Me.btnBrowse.TabIndex = 1
        Me.btnBrowse.Text = "..."
        Me.uiToolTip.SetToolTip(Me.btnBrowse, "Browse source workbook")
        Me.btnBrowse.UseVisualStyleBackColor = False
        '
        'lblAnalysisMode
        '
        Me.lblAnalysisMode.AutoSize = True
        Me.lblAnalysisMode.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblAnalysisMode.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblAnalysisMode.Location = New System.Drawing.Point(23, 151)
        Me.lblAnalysisMode.Name = "lblAnalysisMode"
        Me.lblAnalysisMode.Size = New System.Drawing.Size(101, 15)
        Me.lblAnalysisMode.TabIndex = 5
        Me.lblAnalysisMode.Text = "Calculation mode"
        '
        'grpAnalysisMode
        '
        Me.grpAnalysisMode.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.grpAnalysisMode.BackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.grpAnalysisMode.Controls.Add(Me.rdoMonthly)
        Me.grpAnalysisMode.Controls.Add(Me.rdoOverall)
        Me.grpAnalysisMode.Location = New System.Drawing.Point(24, 176)
        Me.grpAnalysisMode.Name = "grpAnalysisMode"
        Me.grpAnalysisMode.Padding = New System.Windows.Forms.Padding(2)
        Me.grpAnalysisMode.Size = New System.Drawing.Size(544, 46)
        Me.grpAnalysisMode.TabIndex = 6
        '
        'rdoMonthly
        '
        Me.rdoMonthly.Appearance = System.Windows.Forms.Appearance.Button
        Me.rdoMonthly.BackColor = System.Drawing.Color.White
        Me.rdoMonthly.Checked = True
        Me.rdoMonthly.FlatAppearance.BorderSize = 0
        Me.rdoMonthly.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.rdoMonthly.Font = New System.Drawing.Font("Segoe UI", 9.0!, System.Drawing.FontStyle.Bold)
        Me.rdoMonthly.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.rdoMonthly.Location = New System.Drawing.Point(2, 2)
        Me.rdoMonthly.Name = "rdoMonthly"
        Me.rdoMonthly.Size = New System.Drawing.Size(269, 42)
        Me.rdoMonthly.TabIndex = 2
        Me.rdoMonthly.TabStop = True
        Me.rdoMonthly.Text = "By Month"
        Me.rdoMonthly.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        Me.rdoMonthly.UseVisualStyleBackColor = False
        '
        'rdoOverall
        '
        Me.rdoOverall.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.rdoOverall.Appearance = System.Windows.Forms.Appearance.Button
        Me.rdoOverall.BackColor = System.Drawing.Color.White
        Me.rdoOverall.FlatAppearance.BorderSize = 0
        Me.rdoOverall.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.rdoOverall.Font = New System.Drawing.Font("Segoe UI", 9.0!, System.Drawing.FontStyle.Bold)
        Me.rdoOverall.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.rdoOverall.Location = New System.Drawing.Point(273, 2)
        Me.rdoOverall.Name = "rdoOverall"
        Me.rdoOverall.Size = New System.Drawing.Size(269, 42)
        Me.rdoOverall.TabIndex = 3
        Me.rdoOverall.Text = "Overall"
        Me.rdoOverall.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        Me.rdoOverall.UseVisualStyleBackColor = False
        '
        'lblParameters
        '
        Me.lblParameters.AutoSize = True
        Me.lblParameters.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblParameters.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblParameters.Location = New System.Drawing.Point(23, 248)
        Me.lblParameters.Name = "lblParameters"
        Me.lblParameters.Size = New System.Drawing.Size(68, 15)
        Me.lblParameters.TabIndex = 7
        Me.lblParameters.Text = "Parameters"
        '
        'lblMinFailures
        '
        Me.lblMinFailures.AutoSize = True
        Me.lblMinFailures.Font = New System.Drawing.Font("Segoe UI", 8.5!)
        Me.lblMinFailures.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.lblMinFailures.Location = New System.Drawing.Point(23, 282)
        Me.lblMinFailures.Name = "lblMinFailures"
        Me.lblMinFailures.Size = New System.Drawing.Size(75, 15)
        Me.lblMinFailures.TabIndex = 8
        Me.lblMinFailures.Text = "Min Failures"
        '
        'numMinFailures
        '
        Me.numMinFailures.BackColor = System.Drawing.Color.White
        Me.numMinFailures.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.numMinFailures.Font = New System.Drawing.Font("Segoe UI", 10.0!)
        Me.numMinFailures.Location = New System.Drawing.Point(24, 305)
        Me.numMinFailures.Maximum = New Decimal(New Integer() {12, 0, 0, 0})
        Me.numMinFailures.Minimum = New Decimal(New Integer() {2, 0, 0, 0})
        Me.numMinFailures.Name = "numMinFailures"
        Me.numMinFailures.Size = New System.Drawing.Size(150, 25)
        Me.numMinFailures.TabIndex = 4
        Me.numMinFailures.TextAlign = System.Windows.Forms.HorizontalAlignment.Center
        Me.numMinFailures.Value = New Decimal(New Integer() {5, 0, 0, 0})
        '
        'lblMarkThreshold
        '
        Me.lblMarkThreshold.AutoSize = True
        Me.lblMarkThreshold.Font = New System.Drawing.Font("Segoe UI", 8.5!)
        Me.lblMarkThreshold.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.lblMarkThreshold.Location = New System.Drawing.Point(201, 282)
        Me.lblMarkThreshold.Name = "lblMarkThreshold"
        Me.lblMarkThreshold.Size = New System.Drawing.Size(67, 15)
        Me.lblMarkThreshold.TabIndex = 10
        Me.lblMarkThreshold.Text = "Mark Count"
        '
        'numMarkThreshold
        '
        Me.numMarkThreshold.BackColor = System.Drawing.Color.White
        Me.numMarkThreshold.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.numMarkThreshold.Font = New System.Drawing.Font("Segoe UI", 10.0!)
        Me.numMarkThreshold.Location = New System.Drawing.Point(202, 305)
        Me.numMarkThreshold.Maximum = New Decimal(New Integer() {20, 0, 0, 0})
        Me.numMarkThreshold.Minimum = New Decimal(New Integer() {1, 0, 0, 0})
        Me.numMarkThreshold.Name = "numMarkThreshold"
        Me.numMarkThreshold.Size = New System.Drawing.Size(150, 25)
        Me.numMarkThreshold.TabIndex = 5
        Me.numMarkThreshold.TextAlign = System.Windows.Forms.HorizontalAlignment.Center
        Me.numMarkThreshold.Value = New Decimal(New Integer() {10, 0, 0, 0})
        '
        'btnExecute
        '
        Me.btnExecute.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnExecute.BackColor = System.Drawing.Color.FromArgb(0, 121, 107)
        Me.btnExecute.FlatAppearance.BorderSize = 0
        Me.btnExecute.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(0, 105, 92)
        Me.btnExecute.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnExecute.Font = New System.Drawing.Font("Segoe UI", 10.0!, System.Drawing.FontStyle.Bold)
        Me.btnExecute.ForeColor = System.Drawing.Color.White
        Me.btnExecute.Location = New System.Drawing.Point(24, 414)
        Me.btnExecute.Name = "btnExecute"
        Me.btnExecute.Size = New System.Drawing.Size(544, 50)
        Me.btnExecute.TabIndex = 6
        Me.btnExecute.Text = "Calculate Weibull"
        Me.btnExecute.UseVisualStyleBackColor = False
        '
        'pnlRepository
        '
        Me.pnlRepository.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.pnlRepository.BackColor = System.Drawing.Color.White
        Me.pnlRepository.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.pnlRepository.Controls.Add(Me.lblRepositoryTitle)
        Me.pnlRepository.Controls.Add(Me.pnlRepositoryDivider)
        Me.pnlRepository.Controls.Add(Me.lblRepositoryFile)
        Me.pnlRepository.Controls.Add(Me.txtRepoPath)
        Me.pnlRepository.Controls.Add(Me.btnBrowseRepo)
        Me.pnlRepository.Controls.Add(Me.lblResultsWorkbook)
        Me.pnlRepository.Controls.Add(Me.txtResultsPath)
        Me.pnlRepository.Controls.Add(Me.btnBrowseResults)
        Me.pnlRepository.Controls.Add(Me.lblRepositoryActions)
        Me.pnlRepository.Controls.Add(Me.btnRunCreateRBD)
        Me.pnlRepository.Controls.Add(Me.btnRunTransferRDW)
        Me.pnlRepository.Location = New System.Drawing.Point(632, 98)
        Me.pnlRepository.Name = "pnlRepository"
        Me.pnlRepository.Size = New System.Drawing.Size(384, 492)
        Me.pnlRepository.TabIndex = 2
        '
        'lblRepositoryTitle
        '
        Me.lblRepositoryTitle.AutoSize = True
        Me.lblRepositoryTitle.Font = New System.Drawing.Font("Segoe UI", 11.0!, System.Drawing.FontStyle.Bold)
        Me.lblRepositoryTitle.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.lblRepositoryTitle.Location = New System.Drawing.Point(23, 20)
        Me.lblRepositoryTitle.Name = "lblRepositoryTitle"
        Me.lblRepositoryTitle.Size = New System.Drawing.Size(85, 20)
        Me.lblRepositoryTitle.TabIndex = 0
        Me.lblRepositoryTitle.Text = "Repository"
        '
        'pnlRepositoryDivider
        '
        Me.pnlRepositoryDivider.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.pnlRepositoryDivider.BackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.pnlRepositoryDivider.Location = New System.Drawing.Point(24, 52)
        Me.pnlRepositoryDivider.Name = "pnlRepositoryDivider"
        Me.pnlRepositoryDivider.Size = New System.Drawing.Size(334, 1)
        Me.pnlRepositoryDivider.TabIndex = 1
        '
        'lblRepositoryFile
        '
        Me.lblRepositoryFile.AutoSize = True
        Me.lblRepositoryFile.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblRepositoryFile.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblRepositoryFile.Location = New System.Drawing.Point(23, 70)
        Me.lblRepositoryFile.Name = "lblRepositoryFile"
        Me.lblRepositoryFile.Size = New System.Drawing.Size(89, 15)
        Me.lblRepositoryFile.TabIndex = 2
        Me.lblRepositoryFile.Text = "Repository file"
        '
        'txtRepoPath
        '
        Me.txtRepoPath.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.txtRepoPath.AutoSize = False
        Me.txtRepoPath.BackColor = System.Drawing.Color.White
        Me.txtRepoPath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtRepoPath.Font = New System.Drawing.Font("Segoe UI", 9.0!)
        Me.txtRepoPath.Location = New System.Drawing.Point(24, 94)
        Me.txtRepoPath.Name = "txtRepoPath"
        Me.txtRepoPath.Size = New System.Drawing.Size(276, 34)
        Me.txtRepoPath.TabIndex = 7
        '
        'btnBrowseRepo
        '
        Me.btnBrowseRepo.Anchor = CType((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnBrowseRepo.BackColor = System.Drawing.Color.FromArgb(238, 242, 245)
        Me.btnBrowseRepo.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(176, 190, 197)
        Me.btnBrowseRepo.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.btnBrowseRepo.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnBrowseRepo.Font = New System.Drawing.Font("Segoe UI", 10.0!, System.Drawing.FontStyle.Bold)
        Me.btnBrowseRepo.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.btnBrowseRepo.Location = New System.Drawing.Point(308, 94)
        Me.btnBrowseRepo.Name = "btnBrowseRepo"
        Me.btnBrowseRepo.Size = New System.Drawing.Size(44, 34)
        Me.btnBrowseRepo.TabIndex = 8
        Me.btnBrowseRepo.Text = "..."
        Me.uiToolTip.SetToolTip(Me.btnBrowseRepo, "Browse ReliaSoft repository")
        Me.btnBrowseRepo.UseVisualStyleBackColor = False
        '
        'lblResultsWorkbook
        '
        Me.lblResultsWorkbook.AutoSize = True
        Me.lblResultsWorkbook.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblResultsWorkbook.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblResultsWorkbook.Location = New System.Drawing.Point(23, 151)
        Me.lblResultsWorkbook.Name = "lblResultsWorkbook"
        Me.lblResultsWorkbook.Size = New System.Drawing.Size(106, 15)
        Me.lblResultsWorkbook.TabIndex = 5
        Me.lblResultsWorkbook.Text = "Results workbook"
        '
        'txtResultsPath
        '
        Me.txtResultsPath.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.txtResultsPath.AutoSize = False
        Me.txtResultsPath.BackColor = System.Drawing.Color.White
        Me.txtResultsPath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.txtResultsPath.Font = New System.Drawing.Font("Segoe UI", 9.0!)
        Me.txtResultsPath.Location = New System.Drawing.Point(24, 175)
        Me.txtResultsPath.Name = "txtResultsPath"
        Me.txtResultsPath.Size = New System.Drawing.Size(276, 34)
        Me.txtResultsPath.TabIndex = 9
        '
        'btnBrowseResults
        '
        Me.btnBrowseResults.Anchor = CType((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnBrowseResults.BackColor = System.Drawing.Color.FromArgb(238, 242, 245)
        Me.btnBrowseResults.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(176, 190, 197)
        Me.btnBrowseResults.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(224, 229, 233)
        Me.btnBrowseResults.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnBrowseResults.Font = New System.Drawing.Font("Segoe UI", 10.0!, System.Drawing.FontStyle.Bold)
        Me.btnBrowseResults.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.btnBrowseResults.Location = New System.Drawing.Point(308, 175)
        Me.btnBrowseResults.Name = "btnBrowseResults"
        Me.btnBrowseResults.Size = New System.Drawing.Size(44, 34)
        Me.btnBrowseResults.TabIndex = 10
        Me.btnBrowseResults.Text = "..."
        Me.uiToolTip.SetToolTip(Me.btnBrowseResults, "Browse Weibull results workbook")
        Me.btnBrowseResults.UseVisualStyleBackColor = False
        '
        'lblRepositoryActions
        '
        Me.lblRepositoryActions.AutoSize = True
        Me.lblRepositoryActions.Font = New System.Drawing.Font("Segoe UI", 8.5!, System.Drawing.FontStyle.Bold)
        Me.lblRepositoryActions.ForeColor = System.Drawing.Color.FromArgb(84, 110, 122)
        Me.lblRepositoryActions.Location = New System.Drawing.Point(23, 246)
        Me.lblRepositoryActions.Name = "lblRepositoryActions"
        Me.lblRepositoryActions.Size = New System.Drawing.Size(47, 15)
        Me.lblRepositoryActions.TabIndex = 8
        Me.lblRepositoryActions.Text = "Actions"
        '
        'btnRunCreateRBD
        '
        Me.btnRunCreateRBD.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnRunCreateRBD.BackColor = System.Drawing.Color.White
        Me.btnRunCreateRBD.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(144, 164, 174)
        Me.btnRunCreateRBD.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(238, 242, 245)
        Me.btnRunCreateRBD.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnRunCreateRBD.Font = New System.Drawing.Font("Segoe UI", 9.5!, System.Drawing.FontStyle.Bold)
        Me.btnRunCreateRBD.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.btnRunCreateRBD.Location = New System.Drawing.Point(24, 275)
        Me.btnRunCreateRBD.Name = "btnRunCreateRBD"
        Me.btnRunCreateRBD.Size = New System.Drawing.Size(328, 46)
        Me.btnRunCreateRBD.TabIndex = 11
        Me.btnRunCreateRBD.Text = "Create URD"
        Me.btnRunCreateRBD.UseVisualStyleBackColor = False
        '
        'btnRunTransferRDW
        '
        Me.btnRunTransferRDW.Anchor = CType(((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.btnRunTransferRDW.BackColor = System.Drawing.Color.FromArgb(21, 101, 192)
        Me.btnRunTransferRDW.FlatAppearance.BorderSize = 0
        Me.btnRunTransferRDW.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(25, 86, 160)
        Me.btnRunTransferRDW.FlatStyle = System.Windows.Forms.FlatStyle.Flat
        Me.btnRunTransferRDW.Font = New System.Drawing.Font("Segoe UI", 9.5!, System.Drawing.FontStyle.Bold)
        Me.btnRunTransferRDW.ForeColor = System.Drawing.Color.White
        Me.btnRunTransferRDW.Location = New System.Drawing.Point(24, 333)
        Me.btnRunTransferRDW.Name = "btnRunTransferRDW"
        Me.btnRunTransferRDW.Size = New System.Drawing.Size(328, 46)
        Me.btnRunTransferRDW.TabIndex = 12
        Me.btnRunTransferRDW.Text = "Transfer to RDW"
        Me.btnRunTransferRDW.UseVisualStyleBackColor = False
        '
        'pnlFooter
        '
        Me.pnlFooter.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.pnlFooter.BackColor = System.Drawing.Color.FromArgb(231, 236, 240)
        Me.pnlFooter.Controls.Add(Me.lblStatus)
        Me.pnlFooter.Controls.Add(Me.lblLogLocation)
        Me.pnlFooter.Location = New System.Drawing.Point(0, 614)
        Me.pnlFooter.Name = "pnlFooter"
        Me.pnlFooter.Size = New System.Drawing.Size(1040, 36)
        Me.pnlFooter.TabIndex = 3
        '
        'lblStatus
        '
        Me.lblStatus.AutoSize = True
        Me.lblStatus.Font = New System.Drawing.Font("Segoe UI", 8.5!)
        Me.lblStatus.ForeColor = System.Drawing.Color.FromArgb(55, 71, 79)
        Me.lblStatus.Location = New System.Drawing.Point(24, 10)
        Me.lblStatus.Name = "lblStatus"
        Me.lblStatus.Size = New System.Drawing.Size(39, 15)
        Me.lblStatus.TabIndex = 0
        Me.lblStatus.Text = "Ready"
        '
        'lblLogLocation
        '
        Me.lblLogLocation.Anchor = CType((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.lblLogLocation.Font = New System.Drawing.Font("Segoe UI", 8.5!)
        Me.lblLogLocation.ForeColor = System.Drawing.Color.FromArgb(96, 125, 139)
        Me.lblLogLocation.Location = New System.Drawing.Point(790, 8)
        Me.lblLogLocation.Name = "lblLogLocation"
        Me.lblLogLocation.Size = New System.Drawing.Size(226, 20)
        Me.lblLogLocation.TabIndex = 1
        Me.lblLogLocation.Text = "Log: RS Warranty.log"
        Me.lblLogLocation.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        '
        'Weibull_Batch_Process
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(7.0!, 15.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.FromArgb(245, 247, 249)
        Me.ClientSize = New System.Drawing.Size(1040, 650)
        Me.Controls.Add(Me.pnlFooter)
        Me.Controls.Add(Me.pnlRepository)
        Me.Controls.Add(Me.pnlAnalysis)
        Me.Controls.Add(Me.pnlHeader)
        Me.Font = New System.Drawing.Font("Segoe UI", 9.0!)
        Me.ForeColor = System.Drawing.Color.FromArgb(38, 50, 56)
        Me.MinimumSize = New System.Drawing.Size(1056, 689)
        Me.Name = "Weibull_Batch_Process"
        Me.ShowIcon = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.Text = "ReliaSoft Warranty Processor"
        Me.pnlHeader.ResumeLayout(False)
        Me.pnlHeader.PerformLayout()
        Me.pnlAnalysis.ResumeLayout(False)
        Me.pnlAnalysis.PerformLayout()
        Me.grpAnalysisMode.ResumeLayout(False)
        CType(Me.numMinFailures, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.numMarkThreshold, System.ComponentModel.ISupportInitialize).EndInit()
        Me.pnlRepository.ResumeLayout(False)
        Me.pnlRepository.PerformLayout()
        Me.pnlFooter.ResumeLayout(False)
        Me.pnlFooter.PerformLayout()
        Me.ResumeLayout(False)
    End Sub

    Friend WithEvents pnlHeader As Windows.Forms.Panel
    Friend WithEvents pnlHeaderAccent As Windows.Forms.Panel
    Friend WithEvents lblProductName As Windows.Forms.Label
    Friend WithEvents lblProductMeta As Windows.Forms.Label
    Friend WithEvents lblVersion As Windows.Forms.Label
    Friend WithEvents pnlAnalysis As Windows.Forms.Panel
    Friend WithEvents lblAnalysisTitle As Windows.Forms.Label
    Friend WithEvents pnlAnalysisDivider As Windows.Forms.Panel
    Friend WithEvents lblSourceWorkbook As Windows.Forms.Label
    Friend WithEvents txtExcelPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowse As Windows.Forms.Button
    Friend WithEvents lblAnalysisMode As Windows.Forms.Label
    Friend WithEvents grpAnalysisMode As Windows.Forms.Panel
    Friend WithEvents rdoMonthly As Windows.Forms.RadioButton
    Friend WithEvents rdoOverall As Windows.Forms.RadioButton
    Friend WithEvents lblParameters As Windows.Forms.Label
    Friend WithEvents lblMinFailures As Windows.Forms.Label
    Friend WithEvents numMinFailures As Windows.Forms.NumericUpDown
    Friend WithEvents lblMarkThreshold As Windows.Forms.Label
    Friend WithEvents numMarkThreshold As Windows.Forms.NumericUpDown
    Friend WithEvents btnExecute As Windows.Forms.Button
    Friend WithEvents pnlRepository As Windows.Forms.Panel
    Friend WithEvents lblRepositoryTitle As Windows.Forms.Label
    Friend WithEvents pnlRepositoryDivider As Windows.Forms.Panel
    Friend WithEvents lblRepositoryFile As Windows.Forms.Label
    Friend WithEvents txtRepoPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowseRepo As Windows.Forms.Button
    Friend WithEvents lblResultsWorkbook As Windows.Forms.Label
    Friend WithEvents txtResultsPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowseResults As Windows.Forms.Button
    Friend WithEvents lblRepositoryActions As Windows.Forms.Label
    Friend WithEvents btnRunCreateRBD As Windows.Forms.Button
    Friend WithEvents btnRunTransferRDW As Windows.Forms.Button
    Friend WithEvents pnlFooter As Windows.Forms.Panel
    Friend WithEvents lblStatus As Windows.Forms.Label
    Friend WithEvents lblLogLocation As Windows.Forms.Label
    Friend WithEvents uiToolTip As Windows.Forms.ToolTip
End Class
