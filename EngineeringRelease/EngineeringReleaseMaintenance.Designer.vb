<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmEngineeringReleaseMaintenance
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(frmEngineeringReleaseMaintenance))
        Dim DataGridViewCellStyle1 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim DataGridViewCellStyle2 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Dim DataGridViewCellStyle3 As System.Windows.Forms.DataGridViewCellStyle = New System.Windows.Forms.DataGridViewCellStyle()
        Me.lblProjectNo = New System.Windows.Forms.Label()
        Me.EngReleaseStatusStrip = New System.Windows.Forms.StatusStrip()
        Me.ToolStripStatusLabel1 = New System.Windows.Forms.ToolStripStatusLabel()
        Me.txtProject = New System.Windows.Forms.TextBox()
        Me.lblDateRequired = New System.Windows.Forms.Label()
        Me.txtCostCode = New System.Windows.Forms.TextBox()
        Me.lblCostCode = New System.Windows.Forms.Label()
        Me.lblFileName = New System.Windows.Forms.Label()
        Me.EngReleaseErrorProvider = New System.Windows.Forms.ErrorProvider(Me.components)
        Me.txtFileName = New System.Windows.Forms.TextBox()
        Me.dteDateRequired = New System.Windows.Forms.DateTimePicker()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.btnProcess = New System.Windows.Forms.Button()
        Me.lblProjectDesc = New System.Windows.Forms.Label()
        Me.OpenFileDialog = New System.Windows.Forms.OpenFileDialog()
        Me.txtReleaseNo = New System.Windows.Forms.TextBox()
        Me.lblReleaseNo = New System.Windows.Forms.Label()
        Me.btnDelete = New System.Windows.Forms.Button()
        Me.chkRevision = New System.Windows.Forms.CheckBox()
        Me.lblCostCodeDesc = New System.Windows.Forms.Label()
        Me.txtReleaseDesc = New System.Windows.Forms.TextBox()
        Me.lblReleaseDesc = New System.Windows.Forms.Label()
        Me.txtEngineer = New System.Windows.Forms.TextBox()
        Me.lblEngineer = New System.Windows.Forms.Label()
        Me.txtBuyer = New System.Windows.Forms.TextBox()
        Me.lblBuyer = New System.Windows.Forms.Label()
        Me.txtImportNote = New System.Windows.Forms.TextBox()
        Me.lblImportNote = New System.Windows.Forms.Label()
        Me.dgImportFiles = New System.Windows.Forms.DataGridView()
        Me.btnFileDelete = New System.Windows.Forms.Button()
        Me.btnFileAdd = New System.Windows.Forms.Button()
        Me.btnCostCodeLookup = New System.Windows.Forms.Button()
        Me.btnDirBrowse = New System.Windows.Forms.Button()
        Me.btnJobLookup = New System.Windows.Forms.Button()
        Me.OrderQuantity = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.FileName = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.Status = New System.Windows.Forms.DataGridViewTextBoxColumn()
        Me.EngReleaseStatusStrip.SuspendLayout()
        CType(Me.EngReleaseErrorProvider, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.dgImportFiles, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'lblProjectNo
        '
        Me.lblProjectNo.AutoSize = True
        Me.lblProjectNo.Location = New System.Drawing.Point(40, 18)
        Me.lblProjectNo.Name = "lblProjectNo"
        Me.lblProjectNo.Size = New System.Drawing.Size(53, 13)
        Me.lblProjectNo.TabIndex = 0
        Me.lblProjectNo.Text = "Project #:"
        '
        'EngReleaseStatusStrip
        '
        Me.EngReleaseStatusStrip.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.ToolStripStatusLabel1})
        Me.EngReleaseStatusStrip.Location = New System.Drawing.Point(0, 461)
        Me.EngReleaseStatusStrip.Name = "EngReleaseStatusStrip"
        Me.EngReleaseStatusStrip.Size = New System.Drawing.Size(831, 22)
        Me.EngReleaseStatusStrip.TabIndex = 6
        Me.EngReleaseStatusStrip.Text = "StatusStrip1"
        '
        'ToolStripStatusLabel1
        '
        Me.ToolStripStatusLabel1.Name = "ToolStripStatusLabel1"
        Me.ToolStripStatusLabel1.Size = New System.Drawing.Size(121, 17)
        Me.ToolStripStatusLabel1.Text = "ToolStripStatusLabel1"
        '
        'txtProject
        '
        Me.txtProject.Location = New System.Drawing.Point(152, 14)
        Me.txtProject.MaxLength = 20
        Me.txtProject.Name = "txtProject"
        Me.txtProject.Size = New System.Drawing.Size(147, 20)
        Me.txtProject.TabIndex = 0
        '
        'lblDateRequired
        '
        Me.lblDateRequired.AutoSize = True
        Me.lblDateRequired.Location = New System.Drawing.Point(40, 148)
        Me.lblDateRequired.Name = "lblDateRequired"
        Me.lblDateRequired.Size = New System.Drawing.Size(79, 13)
        Me.lblDateRequired.TabIndex = 3
        Me.lblDateRequired.Text = "Date Required:"
        '
        'txtCostCode
        '
        Me.txtCostCode.Location = New System.Drawing.Point(152, 170)
        Me.txtCostCode.MaxLength = 50
        Me.txtCostCode.Name = "txtCostCode"
        Me.txtCostCode.Size = New System.Drawing.Size(147, 20)
        Me.txtCostCode.TabIndex = 6
        '
        'lblCostCode
        '
        Me.lblCostCode.AutoSize = True
        Me.lblCostCode.Location = New System.Drawing.Point(40, 174)
        Me.lblCostCode.Name = "lblCostCode"
        Me.lblCostCode.Size = New System.Drawing.Size(59, 13)
        Me.lblCostCode.TabIndex = 5
        Me.lblCostCode.Text = "Cost Code:"
        '
        'lblFileName
        '
        Me.lblFileName.AutoSize = True
        Me.lblFileName.Enabled = False
        Me.lblFileName.Location = New System.Drawing.Point(541, 149)
        Me.lblFileName.Name = "lblFileName"
        Me.lblFileName.Size = New System.Drawing.Size(57, 13)
        Me.lblFileName.TabIndex = 7
        Me.lblFileName.Text = "File Name:"
        Me.lblFileName.Visible = False
        '
        'EngReleaseErrorProvider
        '
        Me.EngReleaseErrorProvider.ContainerControl = Me
        '
        'txtFileName
        '
        Me.txtFileName.Enabled = False
        Me.txtFileName.Location = New System.Drawing.Point(613, 145)
        Me.txtFileName.Name = "txtFileName"
        Me.txtFileName.Size = New System.Drawing.Size(149, 20)
        Me.txtFileName.TabIndex = 4
        Me.txtFileName.Visible = False
        '
        'dteDateRequired
        '
        Me.dteDateRequired.CustomFormat = "MM/dd/yyyy"
        Me.dteDateRequired.Location = New System.Drawing.Point(152, 144)
        Me.dteDateRequired.Name = "dteDateRequired"
        Me.dteDateRequired.Size = New System.Drawing.Size(218, 20)
        Me.dteDateRequired.TabIndex = 5
        '
        'btnCancel
        '
        Me.btnCancel.Anchor = System.Windows.Forms.AnchorStyles.Bottom
        Me.btnCancel.Location = New System.Drawing.Point(613, 426)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 8
        Me.btnCancel.Text = "&Cancel"
        Me.btnCancel.UseVisualStyleBackColor = True
        '
        'btnProcess
        '
        Me.btnProcess.Anchor = System.Windows.Forms.AnchorStyles.Bottom
        Me.btnProcess.Location = New System.Drawing.Point(703, 426)
        Me.btnProcess.Name = "btnProcess"
        Me.btnProcess.Size = New System.Drawing.Size(75, 23)
        Me.btnProcess.TabIndex = 9
        Me.btnProcess.Text = "&Process"
        Me.btnProcess.UseVisualStyleBackColor = True
        '
        'lblProjectDesc
        '
        Me.lblProjectDesc.AutoSize = True
        Me.lblProjectDesc.Location = New System.Drawing.Point(352, 18)
        Me.lblProjectDesc.Name = "lblProjectDesc"
        Me.lblProjectDesc.Size = New System.Drawing.Size(49, 13)
        Me.lblProjectDesc.TabIndex = 13
        Me.lblProjectDesc.Text = "JobDesc"
        '
        'OpenFileDialog
        '
        Me.OpenFileDialog.FileName = "OpenFileDialog"
        '
        'txtReleaseNo
        '
        Me.txtReleaseNo.HideSelection = False
        Me.txtReleaseNo.Location = New System.Drawing.Point(152, 40)
        Me.txtReleaseNo.MaxLength = 20
        Me.txtReleaseNo.Name = "txtReleaseNo"
        Me.txtReleaseNo.Size = New System.Drawing.Size(147, 20)
        Me.txtReleaseNo.TabIndex = 1
        '
        'lblReleaseNo
        '
        Me.lblReleaseNo.AutoSize = True
        Me.lblReleaseNo.Location = New System.Drawing.Point(40, 44)
        Me.lblReleaseNo.Name = "lblReleaseNo"
        Me.lblReleaseNo.Size = New System.Drawing.Size(89, 13)
        Me.lblReleaseNo.TabIndex = 16
        Me.lblReleaseNo.Text = "Release Number:"
        '
        'btnDelete
        '
        Me.btnDelete.Anchor = System.Windows.Forms.AnchorStyles.Bottom
        Me.btnDelete.Enabled = False
        Me.btnDelete.Location = New System.Drawing.Point(503, 426)
        Me.btnDelete.Name = "btnDelete"
        Me.btnDelete.Size = New System.Drawing.Size(75, 23)
        Me.btnDelete.TabIndex = 10
        Me.btnDelete.Text = "&Delete"
        Me.btnDelete.UseVisualStyleBackColor = True
        '
        'chkRevision
        '
        Me.chkRevision.AutoSize = True
        Me.chkRevision.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
        Me.chkRevision.Enabled = False
        Me.chkRevision.Location = New System.Drawing.Point(315, 42)
        Me.chkRevision.Name = "chkRevision"
        Me.chkRevision.Size = New System.Drawing.Size(109, 17)
        Me.chkRevision.TabIndex = 18
        Me.chkRevision.Text = "Release Revision"
        Me.chkRevision.UseVisualStyleBackColor = True
        '
        'lblCostCodeDesc
        '
        Me.lblCostCodeDesc.AutoSize = True
        Me.lblCostCodeDesc.Location = New System.Drawing.Point(352, 174)
        Me.lblCostCodeDesc.Name = "lblCostCodeDesc"
        Me.lblCostCodeDesc.Size = New System.Drawing.Size(78, 13)
        Me.lblCostCodeDesc.TabIndex = 20
        Me.lblCostCodeDesc.Text = "CostCodeDesc"
        '
        'txtReleaseDesc
        '
        Me.txtReleaseDesc.HideSelection = False
        Me.txtReleaseDesc.Location = New System.Drawing.Point(152, 66)
        Me.txtReleaseDesc.MaxLength = 50
        Me.txtReleaseDesc.Name = "txtReleaseDesc"
        Me.txtReleaseDesc.Size = New System.Drawing.Size(626, 20)
        Me.txtReleaseDesc.TabIndex = 2
        '
        'lblReleaseDesc
        '
        Me.lblReleaseDesc.AutoSize = True
        Me.lblReleaseDesc.Location = New System.Drawing.Point(40, 70)
        Me.lblReleaseDesc.Name = "lblReleaseDesc"
        Me.lblReleaseDesc.Size = New System.Drawing.Size(105, 13)
        Me.lblReleaseDesc.TabIndex = 22
        Me.lblReleaseDesc.Text = "Release Description:"
        '
        'txtEngineer
        '
        Me.txtEngineer.HideSelection = False
        Me.txtEngineer.Location = New System.Drawing.Point(152, 92)
        Me.txtEngineer.MaxLength = 20
        Me.txtEngineer.Name = "txtEngineer"
        Me.txtEngineer.Size = New System.Drawing.Size(147, 20)
        Me.txtEngineer.TabIndex = 3
        '
        'lblEngineer
        '
        Me.lblEngineer.AutoSize = True
        Me.lblEngineer.Location = New System.Drawing.Point(40, 96)
        Me.lblEngineer.Name = "lblEngineer"
        Me.lblEngineer.Size = New System.Drawing.Size(52, 13)
        Me.lblEngineer.TabIndex = 24
        Me.lblEngineer.Text = "Engineer:"
        '
        'txtBuyer
        '
        Me.txtBuyer.HideSelection = False
        Me.txtBuyer.Location = New System.Drawing.Point(395, 93)
        Me.txtBuyer.MaxLength = 50
        Me.txtBuyer.Name = "txtBuyer"
        Me.txtBuyer.ReadOnly = True
        Me.txtBuyer.Size = New System.Drawing.Size(383, 20)
        Me.txtBuyer.TabIndex = 25
        '
        'lblBuyer
        '
        Me.lblBuyer.AutoSize = True
        Me.lblBuyer.Location = New System.Drawing.Point(352, 95)
        Me.lblBuyer.Name = "lblBuyer"
        Me.lblBuyer.Size = New System.Drawing.Size(37, 13)
        Me.lblBuyer.TabIndex = 26
        Me.lblBuyer.Text = "Buyer:"
        '
        'txtImportNote
        '
        Me.txtImportNote.HideSelection = False
        Me.txtImportNote.Location = New System.Drawing.Point(152, 118)
        Me.txtImportNote.MaxLength = 50
        Me.txtImportNote.Name = "txtImportNote"
        Me.txtImportNote.Size = New System.Drawing.Size(626, 20)
        Me.txtImportNote.TabIndex = 4
        '
        'lblImportNote
        '
        Me.lblImportNote.AutoSize = True
        Me.lblImportNote.Location = New System.Drawing.Point(40, 122)
        Me.lblImportNote.Name = "lblImportNote"
        Me.lblImportNote.Size = New System.Drawing.Size(65, 13)
        Me.lblImportNote.TabIndex = 28
        Me.lblImportNote.Text = "Import Note:"
        '
        'dgImportFiles
        '
        Me.dgImportFiles.AllowUserToAddRows = False
        Me.dgImportFiles.AllowUserToResizeColumns = False
        Me.dgImportFiles.AllowUserToResizeRows = False
        Me.dgImportFiles.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.dgImportFiles.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize
        Me.dgImportFiles.Columns.AddRange(New System.Windows.Forms.DataGridViewColumn() {Me.OrderQuantity, Me.FileName, Me.Status})
        Me.dgImportFiles.Location = New System.Drawing.Point(43, 198)
        Me.dgImportFiles.MultiSelect = False
        Me.dgImportFiles.Name = "dgImportFiles"
        Me.dgImportFiles.Size = New System.Drawing.Size(764, 222)
        Me.dgImportFiles.TabIndex = 7
        Me.dgImportFiles.TabStop = False
        '
        'btnFileDelete
        '
        Me.btnFileDelete.Anchor = System.Windows.Forms.AnchorStyles.Bottom
        Me.btnFileDelete.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
        Me.btnFileDelete.Image = Global.EngineeringRelease.My.Resources.Resources.bCollapse2
        Me.btnFileDelete.Location = New System.Drawing.Point(69, 426)
        Me.btnFileDelete.Name = "btnFileDelete"
        Me.btnFileDelete.Size = New System.Drawing.Size(24, 23)
        Me.btnFileDelete.TabIndex = 30
        Me.btnFileDelete.TabStop = False
        Me.btnFileDelete.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageBeforeText
        Me.btnFileDelete.UseVisualStyleBackColor = True
        '
        'btnFileAdd
        '
        Me.btnFileAdd.Anchor = System.Windows.Forms.AnchorStyles.Bottom
        Me.btnFileAdd.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None
        Me.btnFileAdd.ForeColor = System.Drawing.SystemColors.ActiveCaptionText
        Me.btnFileAdd.Image = Global.EngineeringRelease.My.Resources.Resources.bExpand2
        Me.btnFileAdd.Location = New System.Drawing.Point(43, 426)
        Me.btnFileAdd.Name = "btnFileAdd"
        Me.btnFileAdd.Size = New System.Drawing.Size(24, 23)
        Me.btnFileAdd.TabIndex = 29
        Me.btnFileAdd.TabStop = False
        Me.btnFileAdd.UseVisualStyleBackColor = True
        '
        'btnCostCodeLookup
        '
        Me.btnCostCodeLookup.BackColor = System.Drawing.Color.LightGray
        Me.btnCostCodeLookup.Image = CType(resources.GetObject("btnCostCodeLookup.Image"), System.Drawing.Image)
        Me.btnCostCodeLookup.Location = New System.Drawing.Point(315, 169)
        Me.btnCostCodeLookup.Name = "btnCostCodeLookup"
        Me.btnCostCodeLookup.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.btnCostCodeLookup.Size = New System.Drawing.Size(23, 23)
        Me.btnCostCodeLookup.TabIndex = 19
        Me.btnCostCodeLookup.TabStop = False
        Me.btnCostCodeLookup.UseVisualStyleBackColor = False
        '
        'btnDirBrowse
        '
        Me.btnDirBrowse.BackColor = System.Drawing.Color.LightGray
        Me.btnDirBrowse.Enabled = False
        Me.btnDirBrowse.Image = CType(resources.GetObject("btnDirBrowse.Image"), System.Drawing.Image)
        Me.btnDirBrowse.Location = New System.Drawing.Point(768, 144)
        Me.btnDirBrowse.Name = "btnDirBrowse"
        Me.btnDirBrowse.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.btnDirBrowse.Size = New System.Drawing.Size(23, 23)
        Me.btnDirBrowse.TabIndex = 14
        Me.btnDirBrowse.TabStop = False
        Me.btnDirBrowse.UseVisualStyleBackColor = False
        Me.btnDirBrowse.Visible = False
        '
        'btnJobLookup
        '
        Me.btnJobLookup.BackColor = System.Drawing.Color.LightGray
        Me.btnJobLookup.Image = CType(resources.GetObject("btnJobLookup.Image"), System.Drawing.Image)
        Me.btnJobLookup.Location = New System.Drawing.Point(315, 13)
        Me.btnJobLookup.Name = "btnJobLookup"
        Me.btnJobLookup.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.btnJobLookup.Size = New System.Drawing.Size(23, 23)
        Me.btnJobLookup.TabIndex = 12
        Me.btnJobLookup.TabStop = False
        Me.btnJobLookup.UseVisualStyleBackColor = False
        '
        'OrderQuantity
        '
        DataGridViewCellStyle1.Format = "N0"
        DataGridViewCellStyle1.NullValue = Nothing
        Me.OrderQuantity.DefaultCellStyle = DataGridViewCellStyle1
        Me.OrderQuantity.HeaderText = "Qty"
        Me.OrderQuantity.MaxInputLength = 2
        Me.OrderQuantity.Name = "OrderQuantity"
        '
        'FileName
        '
        DataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft
        Me.FileName.DefaultCellStyle = DataGridViewCellStyle2
        Me.FileName.HeaderText = "File Name"
        Me.FileName.MaxInputLength = 512
        Me.FileName.Name = "FileName"
        Me.FileName.Width = 450
        '
        'Status
        '
        DataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft
        Me.Status.DefaultCellStyle = DataGridViewCellStyle3
        Me.Status.HeaderText = "Status"
        Me.Status.MaxInputLength = 50
        Me.Status.Name = "Status"
        Me.Status.ReadOnly = True
        Me.Status.Width = 150
        '
        'frmEngineeringReleaseMaintenance
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(831, 483)
        Me.Controls.Add(Me.btnFileDelete)
        Me.Controls.Add(Me.btnFileAdd)
        Me.Controls.Add(Me.dgImportFiles)
        Me.Controls.Add(Me.txtImportNote)
        Me.Controls.Add(Me.lblImportNote)
        Me.Controls.Add(Me.txtBuyer)
        Me.Controls.Add(Me.lblBuyer)
        Me.Controls.Add(Me.txtEngineer)
        Me.Controls.Add(Me.lblEngineer)
        Me.Controls.Add(Me.txtReleaseDesc)
        Me.Controls.Add(Me.lblReleaseDesc)
        Me.Controls.Add(Me.lblCostCodeDesc)
        Me.Controls.Add(Me.btnCostCodeLookup)
        Me.Controls.Add(Me.chkRevision)
        Me.Controls.Add(Me.btnDelete)
        Me.Controls.Add(Me.txtReleaseNo)
        Me.Controls.Add(Me.lblReleaseNo)
        Me.Controls.Add(Me.btnDirBrowse)
        Me.Controls.Add(Me.lblProjectDesc)
        Me.Controls.Add(Me.btnJobLookup)
        Me.Controls.Add(Me.btnProcess)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.dteDateRequired)
        Me.Controls.Add(Me.txtFileName)
        Me.Controls.Add(Me.lblFileName)
        Me.Controls.Add(Me.txtCostCode)
        Me.Controls.Add(Me.lblCostCode)
        Me.Controls.Add(Me.lblDateRequired)
        Me.Controls.Add(Me.txtProject)
        Me.Controls.Add(Me.EngReleaseStatusStrip)
        Me.Controls.Add(Me.lblProjectNo)
        Me.MinimumSize = New System.Drawing.Size(847, 521)
        Me.Name = "frmEngineeringReleaseMaintenance"
        Me.Text = "Engineering Release Maintenance"
        Me.EngReleaseStatusStrip.ResumeLayout(False)
        Me.EngReleaseStatusStrip.PerformLayout()
        CType(Me.EngReleaseErrorProvider, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.dgImportFiles, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents lblProjectNo As System.Windows.Forms.Label
    Friend WithEvents EngReleaseStatusStrip As System.Windows.Forms.StatusStrip
    Friend WithEvents txtProject As System.Windows.Forms.TextBox
    Friend WithEvents lblDateRequired As System.Windows.Forms.Label
    Friend WithEvents txtCostCode As System.Windows.Forms.TextBox
    Friend WithEvents lblCostCode As System.Windows.Forms.Label
    Friend WithEvents lblFileName As System.Windows.Forms.Label
    Friend WithEvents EngReleaseErrorProvider As System.Windows.Forms.ErrorProvider
    Friend WithEvents txtFileName As System.Windows.Forms.TextBox
    Friend WithEvents lblProjectDesc As System.Windows.Forms.Label
    Friend WithEvents btnJobLookup As System.Windows.Forms.Button
    Friend WithEvents btnProcess As System.Windows.Forms.Button
    Friend WithEvents btnCancel As System.Windows.Forms.Button
    Friend WithEvents dteDateRequired As System.Windows.Forms.DateTimePicker
    Friend WithEvents btnDirBrowse As System.Windows.Forms.Button
    Friend WithEvents OpenFileDialog As System.Windows.Forms.OpenFileDialog
    Friend WithEvents ToolStripStatusLabel1 As System.Windows.Forms.ToolStripStatusLabel
    Friend WithEvents txtReleaseNo As System.Windows.Forms.TextBox
    Friend WithEvents lblReleaseNo As System.Windows.Forms.Label
    Friend WithEvents chkRevision As System.Windows.Forms.CheckBox
    Friend WithEvents btnDelete As System.Windows.Forms.Button
    Friend WithEvents lblCostCodeDesc As System.Windows.Forms.Label
    Friend WithEvents btnCostCodeLookup As System.Windows.Forms.Button
    Friend WithEvents dgImportFiles As System.Windows.Forms.DataGridView
    Friend WithEvents txtImportNote As System.Windows.Forms.TextBox
    Friend WithEvents lblImportNote As System.Windows.Forms.Label
    Friend WithEvents txtBuyer As System.Windows.Forms.TextBox
    Friend WithEvents lblBuyer As System.Windows.Forms.Label
    Friend WithEvents txtEngineer As System.Windows.Forms.TextBox
    Friend WithEvents lblEngineer As System.Windows.Forms.Label
    Friend WithEvents txtReleaseDesc As System.Windows.Forms.TextBox
    Friend WithEvents lblReleaseDesc As System.Windows.Forms.Label
    Friend WithEvents btnFileAdd As System.Windows.Forms.Button
    Friend WithEvents btnFileDelete As System.Windows.Forms.Button
    Friend WithEvents OrderQuantity As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents FileName As System.Windows.Forms.DataGridViewTextBoxColumn
    Friend WithEvents Status As System.Windows.Forms.DataGridViewTextBoxColumn
End Class
