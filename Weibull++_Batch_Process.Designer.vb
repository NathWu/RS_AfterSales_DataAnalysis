<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class Weibull_Batch_Process
    Inherits System.Windows.Forms.Form

    'Form 重写 Dispose，以清理组件列表。
    <System.Diagnostics.DebuggerNonUserCode()>
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Windows 窗体设计器所必需的
    Private components As System.ComponentModel.IContainer

    '注意: 以下过程是 Windows 窗体设计器所必需的
    '可以使用 Windows 窗体设计器修改它。  
    '不要使用代码编辑器修改它。
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.txtExcelPath = New System.Windows.Forms.TextBox()
        Me.txtRepoPath = New System.Windows.Forms.TextBox()
        Me.btnBrowseRepo = New System.Windows.Forms.Button()
        Me.txtResultsPath = New System.Windows.Forms.TextBox()
        Me.btnBrowseResults = New System.Windows.Forms.Button()
        Me.btnBrowse = New System.Windows.Forms.Button()
        Me.btnExecute = New System.Windows.Forms.Button()
        Me.btnRunCreateRBD = New System.Windows.Forms.Button()
        Me.SuspendLayout()
        '
        'txtExcelPath
        '
        Me.txtExcelPath.Location = New System.Drawing.Point(129, 179)
        Me.txtExcelPath.Name = "txtExcelPath"
        Me.txtExcelPath.Size = New System.Drawing.Size(516, 31)
        Me.txtExcelPath.TabIndex = 0
        '
        'txtRepoPath
        '
        Me.txtRepoPath.Location = New System.Drawing.Point(129, 26)
        Me.txtRepoPath.Name = "txtRepoPath"
        Me.txtRepoPath.Size = New System.Drawing.Size(516, 31)
        Me.txtRepoPath.TabIndex = 10
        '
        'btnBrowseRepo
        '
        Me.btnBrowseRepo.Location = New System.Drawing.Point(698, 10)
        Me.btnBrowseRepo.Name = "btnBrowseRepo"
        Me.btnBrowseRepo.Size = New System.Drawing.Size(165, 63)
        Me.btnBrowseRepo.TabIndex = 11
        Me.btnBrowseRepo.Text = "Browse Repo..."
        Me.btnBrowseRepo.UseVisualStyleBackColor = True
        '
        'txtResultsPath
        '
        Me.txtResultsPath.Location = New System.Drawing.Point(129, 99)
        Me.txtResultsPath.Name = "txtResultsPath"
        Me.txtResultsPath.Size = New System.Drawing.Size(516, 31)
        Me.txtResultsPath.TabIndex = 12
        '
        'btnBrowseResults
        '
        Me.btnBrowseResults.Location = New System.Drawing.Point(698, 92)
        Me.btnBrowseResults.Name = "btnBrowseResults"
        Me.btnBrowseResults.Size = New System.Drawing.Size(165, 63)
        Me.btnBrowseResults.TabIndex = 13
        Me.btnBrowseResults.Text = "Browse Results..."
        Me.btnBrowseResults.UseVisualStyleBackColor = True
        '
        'btnBrowse
        '
        Me.btnBrowse.Location = New System.Drawing.Point(698, 179)
        Me.btnBrowse.Name = "btnBrowse"
        Me.btnBrowse.Size = New System.Drawing.Size(165, 63)
        Me.btnBrowse.TabIndex = 1
        Me.btnBrowse.Text = "Browse..."
        Me.btnBrowse.UseVisualStyleBackColor = True
        '
        'btnExecute
        '
        Me.btnExecute.Location = New System.Drawing.Point(142, 269)
        Me.btnExecute.Name = "btnExecute"
        Me.btnExecute.Size = New System.Drawing.Size(254, 135)
        Me.btnExecute.TabIndex = 2
        Me.btnExecute.Text = "Excute Calculate"
        Me.btnExecute.UseVisualStyleBackColor = True
        '
        'btnRunCreateRBD
        '
        Me.btnRunCreateRBD.Location = New System.Drawing.Point(427, 269)
        Me.btnRunCreateRBD.Name = "btnRunCreateRBD"
        Me.btnRunCreateRBD.Size = New System.Drawing.Size(254, 52)
        Me.btnRunCreateRBD.TabIndex = 20
        Me.btnRunCreateRBD.Text = "Run Create RBD"
        Me.btnRunCreateRBD.UseVisualStyleBackColor = True
        '
        'btnRunTransferRDW
        '
        Me.btnRunTransferRDW = New System.Windows.Forms.Button()
        Me.btnRunTransferRDW.Location = New System.Drawing.Point(427, 330)
        Me.btnRunTransferRDW.Name = "btnRunTransferRDW"
        Me.btnRunTransferRDW.Size = New System.Drawing.Size(254, 52)
        Me.btnRunTransferRDW.TabIndex = 21
        Me.btnRunTransferRDW.Text = "Run Transfer RDW"
        Me.btnRunTransferRDW.UseVisualStyleBackColor = True
        '
        'Weibull_Batch_Process
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(11.0!, 21.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(974, 456)
        Me.Controls.Add(Me.btnRunCreateRBD)
        Me.Controls.Add(Me.btnRunTransferRDW)
        Me.Controls.Add(Me.btnBrowseResults)
        Me.Controls.Add(Me.txtResultsPath)
        Me.Controls.Add(Me.btnBrowseRepo)
        Me.Controls.Add(Me.txtRepoPath)
        Me.Controls.Add(Me.btnExecute)
        Me.Controls.Add(Me.btnBrowse)
        Me.Controls.Add(Me.txtExcelPath)
        Me.Name = "Weibull_Batch_Process"
        Me.Text = "Weibull++_Batch_Process"
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Friend WithEvents txtExcelPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowse As Windows.Forms.Button
    Friend WithEvents btnExecute As Windows.Forms.Button
    Friend WithEvents txtRepoPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowseRepo As Windows.Forms.Button
    Friend WithEvents txtResultsPath As Windows.Forms.TextBox
    Friend WithEvents btnBrowseResults As Windows.Forms.Button
    Friend WithEvents btnRunCreateRBD As Windows.Forms.Button
    Friend WithEvents btnRunTransferRDW As Windows.Forms.Button
End Class
