<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmStartupForm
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
        Me.lvAvailablePrograms = New ExtendedComponents.ExtendedListView()
        Me.ColumnHeader16 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
        Me.ColumnHeader17 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
        Me.ColumnHeader18 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
        Me.ColumnHeader19 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
        Me.ColumnHeader20 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
        Me.Panel1 = New System.Windows.Forms.Panel()
        Me.TextBox1 = New ExtendedComponents.ExtendedTextBox()
        Me.Panel1.SuspendLayout()
        Me.SuspendLayout()
        '
        'lvAvailablePrograms
        '
        Me.lvAvailablePrograms.AllowColumnSort = False
        Me.lvAvailablePrograms.Columns.AddRange(New System.Windows.Forms.ColumnHeader() {Me.ColumnHeader16, Me.ColumnHeader17, Me.ColumnHeader18, Me.ColumnHeader19, Me.ColumnHeader20})
        Me.lvAvailablePrograms.ColumnSortKey = 0
        Me.lvAvailablePrograms.ColumnSortOrder = System.Windows.Forms.SortOrder.None
        Me.lvAvailablePrograms.Dock = System.Windows.Forms.DockStyle.Fill
        Me.lvAvailablePrograms.FullRowSelect = True
        Me.lvAvailablePrograms.GridLines = True
        Me.lvAvailablePrograms.Location = New System.Drawing.Point(0, 32)
        Me.lvAvailablePrograms.Name = "lvAvailablePrograms"
        Me.lvAvailablePrograms.Size = New System.Drawing.Size(842, 364)
        Me.lvAvailablePrograms.TabIndex = 8
        Me.lvAvailablePrograms.UseCompatibleStateImageBehavior = False
        Me.lvAvailablePrograms.View = System.Windows.Forms.View.Details
        '
        'ColumnHeader16
        '
        Me.ColumnHeader16.Text = "ID"
        '
        'ColumnHeader17
        '
        Me.ColumnHeader17.Text = "Description"
        '
        'ColumnHeader18
        '
        Me.ColumnHeader18.Text = "Parameter"
        Me.ColumnHeader18.Width = 66
        '
        'ColumnHeader19
        '
        Me.ColumnHeader19.Text = "Required?"
        Me.ColumnHeader19.Width = 73
        '
        'ColumnHeader20
        '
        Me.ColumnHeader20.Text = "Parameter Description"
        Me.ColumnHeader20.Width = 125
        '
        'Panel1
        '
        Me.Panel1.Controls.Add(Me.TextBox1)
        Me.Panel1.Dock = System.Windows.Forms.DockStyle.Top
        Me.Panel1.Location = New System.Drawing.Point(0, 0)
        Me.Panel1.Name = "Panel1"
        Me.Panel1.Size = New System.Drawing.Size(842, 32)
        Me.Panel1.TabIndex = 7
        '
        'TextBox1
        '
        Me.TextBox1.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.TextBox1.BorderStyle = System.Windows.Forms.BorderStyle.None
        Me.TextBox1.Location = New System.Drawing.Point(7, 7)
        Me.TextBox1.Multiline = True
        Me.TextBox1.Name = "TextBox1"
        Me.TextBox1.ReadOnly = True
        Me.TextBox1.Size = New System.Drawing.Size(829, 17)
        Me.TextBox1.TabIndex = 0
        Me.TextBox1.TabStop = False
        Me.TextBox1.Text = "All programs require the following parameters: /coid, /Supplier, /Customer "
        '
        'frmStartupForm
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(842, 396)
        Me.Controls.Add(Me.lvAvailablePrograms)
        Me.Controls.Add(Me.Panel1)
        Me.Name = "frmStartupForm"
        Me.Text = "Engineering Release"
        Me.Panel1.ResumeLayout(False)
        Me.Panel1.PerformLayout()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents lvAvailablePrograms As ExtendedComponents.ExtendedListView
    Friend WithEvents ColumnHeader16 As System.Windows.Forms.ColumnHeader
    Friend WithEvents ColumnHeader17 As System.Windows.Forms.ColumnHeader
    Friend WithEvents ColumnHeader18 As System.Windows.Forms.ColumnHeader
    Friend WithEvents ColumnHeader19 As System.Windows.Forms.ColumnHeader
    Friend WithEvents ColumnHeader20 As System.Windows.Forms.ColumnHeader
    Friend WithEvents Panel1 As System.Windows.Forms.Panel
    Friend WithEvents TextBox1 As ExtendedComponents.ExtendedTextBox

End Class
