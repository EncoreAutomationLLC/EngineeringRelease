Option Explicit On
Option Strict Off

Imports CommonLookupRoutinesV4
Imports CommonRoutinesV4
Imports System
Imports System.IO

Public Class frmEngineeringReleaseMaintenance

    Private WithEvents frmJobLookup As frmJobLookup
    Private lDuplicateRelease As Boolean = False

    Public intRowQuantity As Integer = 1

    Private WithEvents frmCostCodeLookup As frmCostCodeLookup

    Private Sub frmEngineeringReleaseMaintenance_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Text = String.Format("Engineering Release Maintenance - {0} {1}", frmStartupForm.strProgramVersion.Trim, frmStartupForm.strProgramTime)

        lblProjectDesc.Text = String.Empty
        lblCostCodeDesc.Text = String.Empty

        ToolStripStatusLabel1.Text = String.Empty
        UpdateScreenLayout()

    End Sub

    Private Sub btnJobLookup_Click(sender As Object, e As EventArgs) Handles btnJobLookup.Click
        Try

            frmJobLookup = New frmJobLookup(String.Empty, "SYSPRO .NET", frmStartupForm.strPassedCompany)
            frmJobLookup.SqlWhere = " WipMaster.Complete <> 'Y' "

            Me.TopMost = False
            frmJobLookup.Show()
            Me.Enabled = False

            EngReleaseErrorProvider.SetError(txtProject, String.Empty)
            txtProject.Focus()

        Catch ex As Exception

        End Try
    End Sub

    Private Sub frmJobLookup_FormClosing(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles frmJobLookup.FormClosing
        Dim strReturn As String = String.Empty

        Try
            Me.Enabled = True
            Me.TopMost = True

            If frmJobLookup.GetReturnField("WipMaster.Job") <> String.Empty Then
                txtProject.Text = frmJobLookup.GetReturnField("WipMaster.Job").Trim
                lblProjectDesc.Text = frmJobLookup.GetReturnField("WipMaster.JobDescription").Trim
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "frmJobLookup_FormClosing Error - " & ex.Message)
        End Try

    End Sub

    Private Sub txtProject_Validating(sender As Object, e As System.ComponentModel.CancelEventArgs) Handles txtProject.Validating
        lblProjectDesc.Text = String.Empty
        lDuplicateRelease = False
        UpdateScreenLayout()

        If Not PublicSqlRoutines.ValidJob(txtProject.Text, lblProjectDesc.Text) Then
            EngReleaseErrorProvider.SetError(txtProject, "Invalid or Complete Job")
            e.Cancel = True
            txtProject.Focus()
        End If

    End Sub
    Private Sub txtProject_Validated(sender As Object, e As EventArgs) Handles txtProject.Validated
        EngReleaseErrorProvider.SetError(txtProject, String.Empty)
        ToolStripStatusLabel1.Text = String.Empty

        txtBuyer.Text = PublicSqlRoutines.GetNextBuyer()

    End Sub

    Private Sub txtReleaseNo_Validating(sender As Object, e As System.ComponentModel.CancelEventArgs) Handles txtReleaseNo.Validating
        lDuplicateRelease = False
        If txtProject.Text.Trim.Length > 0 And txtReleaseNo.Text.Trim.Length > 0 Then
            If PublicSqlRoutines.DuplicateEngReleaseHdr(txtProject.Text, txtReleaseNo.Text) Then
                lDuplicateRelease = True
            End If
        End If

    End Sub
    Private Sub txtReleaseNo_Validated(sender As Object, e As EventArgs) Handles txtReleaseNo.Validated
        EngReleaseErrorProvider.SetError(txtReleaseNo, String.Empty)
        ToolStripStatusLabel1.Text = String.Empty
        UpdateScreenLayout()
    End Sub

    Private Sub UpdateScreenLayout()
        Try
            'chkRevision.Enabled = lDuplicateRelease
            chkRevision.Checked = lDuplicateRelease
            btnDelete.Enabled = lDuplicateRelease

            txtReleaseDesc.Enabled = Not lDuplicateRelease
            txtEngineer.Enabled = Not lDuplicateRelease
            txtBuyer.Enabled = Not lDuplicateRelease
            txtImportNote.Enabled = Not lDuplicateRelease
            dteDateRequired.Enabled = Not lDuplicateRelease
            txtCostCode.Enabled = Not lDuplicateRelease

            If lDuplicateRelease Then
                Dim DuplicateData As System.Data.DataTable = PublicSqlRoutines.GetUsrEngReleaseHdr(txtProject.Text, txtReleaseNo.Text)
                If DuplicateData.Rows.Count > 0 Then
                    txtReleaseDesc.Text = DuplicateData.Rows(0).Item("DesignReleaseDesc").ToString
                    txtEngineer.Text = DuplicateData.Rows(0).Item("Engineer").ToString
                    txtBuyer.Text = DuplicateData.Rows(0).Item("Buyer").ToString
                    txtImportNote.Text = DuplicateData.Rows(0).Item("Notes").ToString
                    dteDateRequired.Value = CDate(DuplicateData.Rows(0).Item("DateRequired").ToString)
                    txtCostCode.Text = DuplicateData.Rows(0).Item("CostCode").ToString
                End If
            End If

        Catch ex As Exception
        End Try

    End Sub

    Private Sub txtProject_KeyDown(sender As Object, e As KeyEventArgs) Handles txtProject.KeyDown
        If e.KeyCode.Equals(Keys.F9) Then
            btnJobLookup.PerformClick()
        End If
    End Sub

    Private Sub txtCostCode_Validating(sender As Object, e As ComponentModel.CancelEventArgs) Handles txtCostCode.Validating
        Try
            If txtCostCode.Text.Trim.Length = 0 And Not btnDelete.Enabled Then
                EngReleaseErrorProvider.SetError(txtCostCode, "Required Value")
                e.Cancel = True
                txtCostCode.Focus()
            ElseIf Not btnDelete.Enabled Then
                If Not PublicSqlRoutines.ValidCostCode(txtCostCode.Text.Trim, lblCostCodeDesc.Text) Then
                    EngReleaseErrorProvider.SetError(txtCostCode, "Invalid Cost Code Value")
                    e.Cancel = True
                    txtCostCode.Focus()
                End If

            End If
        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "txtCostCode_Validating Error - " & ex.Message)
        End Try
    End Sub

    Private Sub txtCostCode_Validated(sender As Object, e As EventArgs) Handles txtCostCode.Validated
        Try
            EngReleaseErrorProvider.SetError(txtCostCode, String.Empty)
        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "txtCostCode_Validated Error - " & ex.Message)
        End Try
    End Sub

    Private Sub txtFileName_Validated(sender As Object, e As EventArgs) Handles txtFileName.Validated
        Try
            EngReleaseErrorProvider.SetError(txtFileName, String.Empty)
        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "txtFileName_Validating Error - " & ex.Message)
        End Try
    End Sub

    Private Sub txtFileName_Validating(sender As Object, e As ComponentModel.CancelEventArgs) Handles txtFileName.Validating
        Try
            If Not File.Exists(txtFileName.Text.Trim) Then
                If Not btnDelete.Enabled Then
                    EngReleaseErrorProvider.SetError(txtFileName, "File Not Found")
                    e.Cancel = True
                    txtFileName.Focus()
                End If
            End If
        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "txtFileName_Validated Error - " & ex.Message)
        End Try
    End Sub

    Private Sub btnDirBrowse_Click(sender As Object, e As EventArgs) Handles btnDirBrowse.Click
        Try
            EngReleaseErrorProvider.SetError(txtFileName, String.Empty)
            txtFileName.Text = String.Empty

            Dim fbDialog As New OpenFileDialog

            With fbDialog
                If .ShowDialog = DialogResult.OK Then
                    txtFileName.Text = fbDialog.FileName.Trim
                End If
            End With

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "btnDirBrowse_Click Error - " & ex.Message)
        End Try

    End Sub

    Private Sub btnCancel_Click(sender As Object, e As EventArgs) Handles btnCancel.Click
        txtProject.Text = String.Empty
        txtReleaseNo.Text = String.Empty
        lblProjectDesc.Text = String.Empty
        txtCostCode.Text = String.Empty
        txtFileName.Text = String.Empty
        lblCostCodeDesc.Text = String.Empty
        ToolStripStatusLabel1.Text = String.Empty

        txtReleaseDesc.Text = String.Empty
        txtEngineer.Text = String.Empty
        txtImportNote.Text = String.Empty

        lDuplicateRelease = False
        dgImportFiles.Rows.Clear()

        UpdateScreenLayout()
        txtProject.Focus()
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs) Handles btnDelete.Click
        Try
            If EngReleaseErrorProvider.GetError(txtProject).ToString.Length > 0 Or EngReleaseErrorProvider.GetError(txtReleaseNo).ToString.Length > 0 Then
                txtProject.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Deleting Import!"
                Exit Sub
            End If

            If txtReleaseNo.Text.Trim.Length = 0 Then
                EngReleaseErrorProvider.SetError(txtReleaseNo, "Required Value")
                txtReleaseNo.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Deleting Import!"
                Exit Sub
            ElseIf txtReleaseNo.Text.Trim.Length < 3 Then
                EngReleaseErrorProvider.SetError(txtReleaseNo, "Minimum Field Length is 3 Characters")
                txtReleaseNo.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Deleting Import!"
                Exit Sub
            End If

            If PublicSqlRoutines.DuplicateEngReleaseHdr(txtProject.Text, txtReleaseNo.Text) Then
                Dim intIssued As Integer = 0

                If dgImportFiles.Rows.Count = 0 Then
                    ToolStripStatusLabel1.Text = "No Data to Delete!"
                    Exit Sub
                Else
                    ToolStripStatusLabel1.Text = String.Empty
                    For Each row As System.Windows.Forms.DataGridViewRow In dgImportFiles.Rows
                        If (row.Cells("FileName").Value Is Nothing) Then
                            MsgBox("Invalid/Missing File Name!", MsgBoxStyle.OkOnly, Me.Text)
                        Else
                            If PublicSqlRoutines.MatAllocIssued(txtProject.Text.Trim, txtReleaseNo.Text.Trim, String.Empty, row.Cells("FileName").Value.ToString.Trim, intIssued) Then
                                MsgBox(String.Format("Material Has Been Allocated For This Job/Release In SYSPRO - Delete Not Allowed{0}{1}", vbCrLf, row.Cells("FileName").Value.ToString.Trim), MsgBoxStyle.OkOnly, Me.Text)
                                Exit Sub
                            Else

                                If MsgBox("Do You Wish To Continue With Delete?", MsgBoxStyle.YesNo, Me.Text) = MsgBoxResult.Yes Then
                                    'Process delete of Job/Release
                                    ProcessDataSwitchAdd(txtProject.Text.Trim, txtReleaseNo.Text.Trim, True)
                                End If

                            End If
                        End If
                    Next
                End If
            Else
                ToolStripStatusLabel1.Text = "No Data to Delete!"
                Exit Sub
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(txtProject.Text.Trim, txtReleaseNo.Text.Trim, String.Empty, "2", "E", "Program Error", "1", "btnDelete_Click Error - " & ex.Message)
        End Try
    End Sub

    Private Sub btnProcess_Click(sender As Object, e As EventArgs) Handles btnProcess.Click
        Dim llResult As Boolean = True

        Try
            ToolStripStatusLabel1.Text = "Processing Files..."

            If EngReleaseErrorProvider.GetError(txtProject).ToString.Length > 0 Or EngReleaseErrorProvider.GetError(txtReleaseNo).ToString.Length > 0 Then
                txtProject.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If txtReleaseNo.Text.Trim.Length = 0 Then
                EngReleaseErrorProvider.SetError(txtReleaseNo, "Required Value")
                txtReleaseNo.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            ElseIf txtReleaseNo.Text.Trim.Length < 3 Then
                EngReleaseErrorProvider.SetError(txtReleaseNo, "Minimum Field Length is 3 Characters")
                txtReleaseNo.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If txtProject.Text.Trim.Length = 0 Then
                EngReleaseErrorProvider.SetError(txtProject, "Required Value")
                txtProject.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If txtEngineer.Text.Trim.Length = 0 Then
                EngReleaseErrorProvider.SetError(txtEngineer, "Required Value")
                txtEngineer.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If txtCostCode.Text.Trim.Length = 0 Then
                EngReleaseErrorProvider.SetError(txtCostCode, "Required Value")
                txtCostCode.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            'If Not File.Exists(txtFileName.Text.Trim) Then
            '    EngReleaseErrorProvider.SetError(txtFileName, "File not found")
            '    txtFileName.Focus()
            '    ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
            '    Exit Sub
            'End If

            EngReleaseErrorProvider.SetError(dgImportFiles, String.Empty)

            If dgImportFiles.Rows.Count = 0 Then
                EngReleaseErrorProvider.SetError(dgImportFiles, "File not found")
                dgImportFiles.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If dgImportFiles.Rows(0).Cells("FileName").Value Is Nothing Then
                EngReleaseErrorProvider.SetError(dgImportFiles, "File Required")
                dgImportFiles.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            If dgImportFiles.Rows(0).Cells("FileName").Value.ToString.Trim.Length = 0 Or dgImportFiles.Rows.Count = 0 Then
                EngReleaseErrorProvider.SetError(dgImportFiles, "File Required")
                dgImportFiles.Focus()
                ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                Exit Sub
            End If

            For Each row As System.Windows.Forms.DataGridViewRow In dgImportFiles.Rows
                If Not IsNumeric(row.Cells("OrderQuantity").Value) Then
                    EngReleaseErrorProvider.SetError(dgImportFiles, "Invalid Quantity")
                    dgImportFiles.Focus()
                    ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                    Exit Sub
                ElseIf CDec(row.Cells("OrderQuantity").Value.ToString) > 99 Or CDec(row.Cells("OrderQuantity").Value.ToString) < 1 Then
                    EngReleaseErrorProvider.SetError(dgImportFiles, "Invalid Quantity")
                    dgImportFiles.Focus()
                    ToolStripStatusLabel1.Text = "Correct Data Before Processing Import!"
                    Exit Sub
                End If
            Next

            If DuplicateFileNames(dgImportFiles.Rows) Then
                EngReleaseErrorProvider.SetError(dgImportFiles, "Duplicate Import Files/Invalid Files")
                txtProject.Focus()
                ToolStripStatusLabel1.Text = "Duplicate/Invalid Import Files Entered!  Correct Data Before Processing Import!"
                Exit Sub
            End If

            If PublicSqlRoutines.DuplicateEngReleaseHdr(txtProject.Text, txtReleaseNo.Text) Then
                If Not chkRevision.Checked Then
                    EngReleaseErrorProvider.SetError(txtProject, "Duplicate Project/Release Values")
                    txtProject.Focus()
                    ToolStripStatusLabel1.Text = "Duplicate Project and Release Values Entered!  Correct Data Before Processing Import!"
                    Exit Sub
                End If
            End If

            Dim llInvalidFileFound As Boolean = False

            For Each row As System.Windows.Forms.DataGridViewRow In dgImportFiles.Rows
                If row.Cells("FileName").Value = Nothing Or row.Cells("FileName").Value.ToString.Trim.Length = 0 Then
                    dgImportFiles.Rows.Remove(row)
                Else
                    If lDuplicateRelease Then
                        'FileName
                        If Not AllFilesValid(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim, True) Then

                            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "File Validation Failed: " & row.Cells("FileName").Value.ToString.Trim)
                            ToolStripStatusLabel1.Text = "Invalid Import File Layout - Processing Aborted"

                            row.Cells("Status").Value = "Invalid File Format"
                            Refresh()

                            llInvalidFileFound = True
                        End If

                    Else
                        If Not AllFilesValid(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim) Then

                            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "2", "File Validation Failed: " & row.Cells("FileName").Value.ToString.Trim)
                            ToolStripStatusLabel1.Text = "Invalid Import File Layout - Processing Aborted"

                            row.Cells("Status").Value = "Invalid File Format"
                            Refresh()

                            llInvalidFileFound = True
                        Else
                            'Status
                            row.Cells("Status").Value = "Valid File"
                            Refresh()
                        End If

                    End If

                End If
            Next

            If llInvalidFileFound Then
                Exit Sub
            End If

            'Setup Transaction to use for data Writing
            Dim cnTranSQL As SqlClient.SqlConnection = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
            Dim command As SqlClient.SqlCommand = cnTranSQL.CreateCommand()
            'Dim transaction As SqlClient.SqlTransaction = cnTranSQL.BeginTransaction("EngReleaseInsert")
            'command.Transaction = transaction
            Dim transaction As SqlClient.SqlTransaction

            For Each row As System.Windows.Forms.DataGridViewRow In dgImportFiles.Rows
                transaction = cnTranSQL.BeginTransaction("EngReleaseInsert")
                command.Transaction = transaction

                If IsNumeric(row.Cells("OrderQuantity").Value.ToString) Then
                    intRowQuantity = CInt(row.Cells("OrderQuantity").Value.ToString)
                Else
                    intRowQuantity = 1
                End If

                If lDuplicateRelease Then

					'If Not PublicSqlRoutines.DuplicateEngReleaseHdr(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim) Then
					If Not PublicSqlRoutines.DuplicateEngReleaseHdr(txtProject.Text, txtReleaseNo.Text) Then
						PublicSqlRoutines.InsertUsrEngReleaseHdr(txtProject.Text, txtReleaseNo.Text, dteDateRequired.Value, txtCostCode.Text, txtReleaseDesc.Text, txtBuyer.Text, txtEngineer.Text, txtImportNote.Text, row.Cells("FileName").Value.ToString.Trim, row.Cells("OrderQuantity").Value, cnTranSQL, transaction)
					End If

					If Not ProcessImportFile(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim, row.Cells("OrderQuantity").Value, cnTranSQL, transaction, True) Then
                        transaction.Rollback()
                        frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "Detail Data Update Failed - Rollback!")
                        ToolStripStatusLabel1.Text = "Invalid Import File Layout - Processing Aborted"
                    Else
                        transaction.Commit()
                        ToolStripStatusLabel1.Text = "Processing Complete"
                    End If

                    'Process import data change Inventory and Post Allocations
                    ProcessDataSwitchUpdate(txtProject.Text, txtReleaseNo.Text.Trim, row.Cells("FileName").Value.ToString.Trim)
                Else
                    If PublicSqlRoutines.InsertUsrEngReleaseHdr(txtProject.Text, txtReleaseNo.Text, dteDateRequired.Value, txtCostCode.Text, txtReleaseDesc.Text, txtBuyer.Text, txtEngineer.Text, txtImportNote.Text, row.Cells("FileName").Value.ToString.Trim, row.Cells("OrderQuantity").Value, cnTranSQL, transaction) Then
                        If Not ProcessImportFile(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim, row.Cells("OrderQuantity").Value, cnTranSQL, transaction) Then
                            transaction.Rollback()
                            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "Detail Data Update Failed - Rollback!")
                            ToolStripStatusLabel1.Text = "Invalid Import File Layout - Processing Aborted"
                        Else
                            transaction.Commit()
                            ToolStripStatusLabel1.Text = "Processing Complete"
                        End If

                        'Process new import data create Inventory and Post Allocations
                        ProcessDataSwitchAdd(txtProject.Text, txtReleaseNo.Text, row.Cells("FileName").Value.ToString.Trim)
                    Else
                        ToolStripStatusLabel1.Text = "Engineering Release Header Data Output Failed!  Processing Aborted!"
                        MsgBox("Error Creating Engineering Release Processing Header Record. " & vbCrLf & "Processing Stopped.  Please Contact Support!", MsgBoxStyle.OkOnly, Me.Text)
                        transaction.Rollback()
                        frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "Header Data Update Failed - Rollback!")
                    End If
                End If

            Next

            transaction = Nothing
            command = Nothing
            cnTranSQL.Close()

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "btnProcess_Click Error - " & ex.Message)
        End Try

    End Sub

    Private Function AllFilesValid(ByVal Project As String, ByVal ReleaseNo As String, ByVal ImportFile As String, Optional ByVal RevisionProcessing As Boolean = False) As Boolean

        Dim llReturn As Boolean = True
        Dim llContinue As Boolean = False

        Dim excelDataRowsArray As Object(,) = Nothing

        Dim intRow As Integer = 1
        Dim intCol As Integer = 1
        Dim intDetailCount As Integer = 0

        Const idxItemCol As Integer = 1
        Const idxQtyCol As Integer = 2
        Const idxStkCol As Integer = 3
        Const idxRevCol As Integer = 4
        Const idxDescCol As Integer = 5
        Const idxManCol As Integer = 6
        Const idxPurchCol As Integer = 7
        Const idxDimCol As Integer = 8
        Const idxWeightCol As Integer = 9
        Const idxSpareCol As Integer = 10
        Const idxSpareQtyCol As Integer = 11
        Const idxSpareTypeCol As Integer = 12
        Const idxRowControl As Integer = 13
        Const idxRowControl2 As Integer = 14

        Dim strItemValue As String = String.Empty
        Dim strQtyValue As String = String.Empty
        Dim strStkValue As String = String.Empty
        Dim strRevValue As String = String.Empty
        Dim strDescValue As String = String.Empty
        Dim strManValue As String = String.Empty
        Dim strDimValue As String = String.Empty
        Dim strWeightValue As String = String.Empty
        Dim strSpareQtyValue As String = String.Empty
        Dim strSpareTypeValue As String = String.Empty
        Dim strPurchValue As String = String.Empty
        Dim strSpareValue As String = String.Empty
        Dim strRowControl As String = String.Empty

        Dim llPurchValue As Boolean = False
        Dim llSpareValue As Boolean = False
        Dim llInventoryInsert As Boolean = False

        Dim llValidRow As Boolean = True

        Try
            excelDataRowsArray = PublicExcelRoutines.LoadExcelDetailData(ImportFile.Trim)

            For outer = excelDataRowsArray.GetLowerBound(0) To excelDataRowsArray.GetUpperBound(0)
                strItemValue = excelDataRowsArray.GetValue(outer, idxItemCol)
                strQtyValue = excelDataRowsArray.GetValue(outer, idxQtyCol)
                strStkValue = excelDataRowsArray.GetValue(outer, idxStkCol)
                strRevValue = excelDataRowsArray.GetValue(outer, idxRevCol)
                strDescValue = excelDataRowsArray.GetValue(outer, idxDescCol)
                strManValue = excelDataRowsArray.GetValue(outer, idxManCol)
                strDimValue = excelDataRowsArray.GetValue(outer, idxDimCol)
                strWeightValue = excelDataRowsArray.GetValue(outer, idxWeightCol)
                strSpareQtyValue = excelDataRowsArray.GetValue(outer, idxSpareQtyCol)
                strSpareTypeValue = excelDataRowsArray.GetValue(outer, idxSpareTypeCol)

                strPurchValue = excelDataRowsArray.GetValue(outer, idxPurchCol)
                strSpareValue = excelDataRowsArray.GetValue(outer, idxSpareCol)

                strStkValue = excelDataRowsArray.GetValue(outer, idxStkCol)

                Try
                    strRowControl = excelDataRowsArray.GetValue(outer, idxRowControl)
                    If IsNothing(strRowControl) Then
                        strRowControl = excelDataRowsArray.GetValue(outer, idxRowControl2)
                        If IsNothing(strRowControl) Then
                            strRowControl = String.Empty
                        End If
                    End If
                Catch ex As Exception
                    strRowControl = String.Empty
                End Try

                llValidRow = False

                'Numeric means detail line not a header line
                If IsNumeric(excelDataRowsArray.GetValue(outer, idxItemCol)) Then
                    llValidRow = True

                    If Not IsNumeric(excelDataRowsArray.GetValue(outer, idxQtyCol)) Then
                        llValidRow = False
                    End If

                    'blank or invalid part number
                    If strStkValue Is Nothing Then
                        llValidRow = False
                    Else
						If strStkValue.Trim.Equals("-") Or strStkValue.Trim.Equals("*") Or strStkValue.Trim.Length = 0 Then
							llValidRow = False
						Else
							If PublicSqlRoutines.StockCodeJobMatch(Project.Trim, strStkValue.Trim) Then
								MsgBox(String.Format("Expense Item {0} Matches Job Stock Code. {1}Invalid Expense Item.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
								llValidRow = False
							End If
						End If
					End If


					If strWeightValue Is Nothing Then
                        strWeightValue = "0"
                    Else
                        If strWeightValue.Trim.Length = 0 Then
                            strWeightValue = "0"
                        ElseIf Not IsNumeric(strWeightValue.Trim) Then
                            strWeightValue = "0"
                        End If
                    End If

                    If strSpareQtyValue Is Nothing Then
                        strSpareQtyValue = "0"
                    Else
                        If strSpareQtyValue.Trim.Length = 0 Then
                            strSpareQtyValue = "0"
                        ElseIf Not IsNumeric(strSpareQtyValue.Trim) Then
                            strSpareQtyValue = "0"
                        End If
                    End If

                    If strPurchValue Is Nothing Then
                        llPurchValue = False
                    Else
                        If strPurchValue.ToString.ToUpper.Equals("Y") Then
                            llPurchValue = True
                        Else
                            llPurchValue = False
                        End If
                    End If

                    If strSpareValue Is Nothing Then
                        llSpareValue = False
                    Else
                        If strSpareValue.ToString.ToUpper.Equals("Y") Then
                            llSpareValue = True
                        Else
                            llSpareValue = False
                        End If
                    End If

                    If strStkValue Is Nothing Then
                        llValidRow = False
                    Else
                        If strStkValue.Trim.Length > 0 Then
                            If PublicSqlRoutines.VaidInventoryItem(strStkValue.Trim, llPurchValue) Then
                                llInventoryInsert = False
                            Else
                                llInventoryInsert = True
                            End If
                        Else
                            llValidRow = False
                        End If
                    End If


                    If strRevValue Is Nothing Then
                        strRevValue = String.Empty
                    End If

                    If strDimValue Is Nothing Then
                        strDimValue = String.Empty
                    End If

                    If strSpareTypeValue Is Nothing Then
                        strSpareTypeValue = String.Empty
                    End If

                    If strManValue Is Nothing Then
                        strManValue = String.Empty
                    End If

                    If strDescValue Is Nothing Then
                        strDescValue = String.Empty
                    End If

                    If IsNothing(strRowControl) Then
                        strRowControl = String.Empty
                        If RevisionProcessing Then
                            llValidRow = False
                        End If
                    ElseIf strRowControl.Trim.Length = 0 Then
                        strRowControl = String.Empty
                        If RevisionProcessing Then
                            llValidRow = False
                        End If
                    End If

                    If RevisionProcessing And llValidRow Then
                        Dim intIssued As Integer = 0
                        Dim strWarehouse As String = String.Empty
                        If strPurchValue.Equals("Y") Then
                            strWarehouse = "EA"
                        Else
                            strWarehouse = "NP"
                        End If

                        If PublicSqlRoutines.CheckMatAllocIssued(Project, strStkValue, strWarehouse, intIssued) And strRowControl.Trim.ToUpper.Equals("D") Then
                            llValidRow = False
                            MsgBox(String.Format("Unable to Delete Row For Stock Code: {0}. Inventory Already Issued.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
                        Else
                            If PublicSqlRoutines.CheckMatAllocIssued(Project, strStkValue, strWarehouse, intIssued) And strRowControl.Trim.ToUpper.Equals("C") Then
                                If intIssued > CDec(strQtyValue) Then
                                    llValidRow = False
                                    MsgBox(String.Format("Unable to Update Row For Stock Code: {0}. Inventory Issued Greater Than New Quantity.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
                                End If
                            End If
                        End If
                        If strRowControl.Trim.ToUpper.Equals("A") Then
							'If PublicSqlRoutines.DuplicateEngReleaseDtl(Project, ReleaseNo, strStkValue, ImportFile) Then
							If PublicSqlRoutines.DuplicateEngReleaseDtl(Project, ReleaseNo, strStkValue) Then
								llValidRow = False
								MsgBox(String.Format("Unable to Add Row For Stock Code: {0}. Stock Code Already Entered.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
							End If
						End If
                    End If

                    If Not llValidRow Then
                        llReturn = False
                        Exit For
                    Else
                        intDetailCount += 1
                    End If

                Else
                    If outer > 2 Then
                        If intDetailCount = 0 Then
                            MsgBox(String.Format("Invalid Import File: {0}. {1}No Valid Detail Data Found.", ImportFile.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
                            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", String.Format("AllFilesValid {0} Error - Invalid Row Data", ImportFile.Trim))
                            llReturn = False
                        End If
                        Exit For
                    End If
                End If

            Next

        Catch ex As Exception
            llReturn = False
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "AllFilesValid " & ImportFile.Trim & " Error - " & ex.Message)
        End Try

        Return llReturn

    End Function

    Private Function ProcessImportFile(ByVal Project As String, ByVal ReleaseNo As String, ByVal ImportFile As String, ByVal Qty As Integer, ByVal tranSQL As SqlClient.SqlConnection, _
                                       ByVal Transaction As SqlClient.SqlTransaction, Optional ByVal RevisionProcessing As Boolean = False) As Boolean
        Dim llReturn As Boolean = True
        Dim llContinue As Boolean = False

        Dim excelDataRowsArray As Object(,) = Nothing

        Dim intRow As Integer = 1
        Dim intCol As Integer = 1
        Dim intDetailCount As Integer = 0

        Const idxItemCol As Integer = 1
        Const idxQtyCol As Integer = 2
        Const idxStkCol As Integer = 3
        Const idxRevCol As Integer = 4
        Const idxDescCol As Integer = 5
        Const idxManCol As Integer = 6
        Const idxPurchCol As Integer = 7
        Const idxDimCol As Integer = 8
        Const idxWeightCol As Integer = 9
        Const idxSpareCol As Integer = 10
        Const idxSpareQtyCol As Integer = 11
        Const idxSpareTypeCol As Integer = 12
        Const idxRowControl As Integer = 13
        Const idxRowControl2 As Integer = 14

        Dim strItemValue As String = String.Empty
        Dim strQtyValue As String = String.Empty
        Dim strStkValue As String = String.Empty
        Dim strRevValue As String = String.Empty
        Dim strDescValue As String = String.Empty
        Dim strManValue As String = String.Empty
        Dim strDimValue As String = String.Empty
        Dim strWeightValue As String = String.Empty
        Dim strSpareQtyValue As String = String.Empty
        Dim strSpareTypeValue As String = String.Empty
        Dim strPurchValue As String = String.Empty
        Dim strSpareValue As String = String.Empty
        Dim strRowControl As String = String.Empty

        Dim llPurchValue As Boolean = False
        Dim llSpareValue As Boolean = False
        Dim llInventoryInsert As Boolean = False

        Dim llValidRow As Boolean = True

        Try
            excelDataRowsArray = PublicExcelRoutines.LoadExcelDetailData(ImportFile.Trim)

            For outer = excelDataRowsArray.GetLowerBound(0) To excelDataRowsArray.GetUpperBound(0)
                strItemValue = excelDataRowsArray.GetValue(outer, idxItemCol)
                strQtyValue = excelDataRowsArray.GetValue(outer, idxQtyCol)
                strStkValue = excelDataRowsArray.GetValue(outer, idxStkCol)
                strRevValue = excelDataRowsArray.GetValue(outer, idxRevCol)

                strDescValue = excelDataRowsArray.GetValue(outer, idxDescCol)
                'insure description is max of 50 characters
                If strDescValue IsNot Nothing Then
                    If strDescValue.Trim.Length > 50 Then
                        strDescValue = strDescValue.Trim.Substring(0, 50)
                    End If
                Else
                    strDescValue = ""
                End If

                strManValue = excelDataRowsArray.GetValue(outer, idxManCol)
                strDimValue = excelDataRowsArray.GetValue(outer, idxDimCol)
                strWeightValue = excelDataRowsArray.GetValue(outer, idxWeightCol)
                strSpareQtyValue = excelDataRowsArray.GetValue(outer, idxSpareQtyCol)
                strSpareTypeValue = excelDataRowsArray.GetValue(outer, idxSpareTypeCol)

                strPurchValue = excelDataRowsArray.GetValue(outer, idxPurchCol)
                strSpareValue = excelDataRowsArray.GetValue(outer, idxSpareCol)

                strStkValue = excelDataRowsArray.GetValue(outer, idxStkCol)

                If IsNumeric(strQtyValue) And intRowQuantity > 1 Then
                    strQtyValue = (CDec(strQtyValue) * intRowQuantity).ToString
                End If

                If IsNumeric(strSpareQtyValue) And intRowQuantity > 1 Then
                    strSpareQtyValue = (CDec(strSpareQtyValue) * intRowQuantity).ToString
                End If


                Try
                    strRowControl = excelDataRowsArray.GetValue(outer, idxRowControl)
                    If IsNothing(strRowControl) Then
                        strRowControl = excelDataRowsArray.GetValue(outer, idxRowControl2)
                        If IsNothing(strRowControl) Then
                            strRowControl = String.Empty
                        End If
                    End If
                Catch ex As Exception
                    strRowControl = String.Empty
                End Try

                llValidRow = False

                'Numeric means detail line not a header line
                If IsNumeric(excelDataRowsArray.GetValue(outer, idxItemCol)) Then
                    llValidRow = True

                    If Not IsNumeric(excelDataRowsArray.GetValue(outer, idxQtyCol)) Then
                        llValidRow = False
                    End If

                    'blank or invalid part number
                    If strStkValue Is Nothing Then
                        llValidRow = False
                    Else
                        If strStkValue.Trim.Equals("-") Or strStkValue.Trim.Equals("*") Or strStkValue.Trim.Length = 0 Then
                            llValidRow = False
                        End If
                    End If

                    If strWeightValue Is Nothing Then
                        strWeightValue = "0"
                    Else
                        If strWeightValue.Trim.Length = 0 Then
                            strWeightValue = "0"
                        ElseIf Not IsNumeric(strWeightValue.Trim) Then
                            strWeightValue = "0"
                        End If
                    End If

                    If strSpareQtyValue Is Nothing Then
                        strSpareQtyValue = "0"
                    Else
                        If strSpareQtyValue.Trim.Length = 0 Then
                            strSpareQtyValue = "0"
                        ElseIf Not IsNumeric(strSpareQtyValue.Trim) Then
                            strSpareQtyValue = "0"
                        End If
                    End If

                    If strPurchValue Is Nothing Then
                        llPurchValue = False
                    Else
                        If strPurchValue.ToString.ToUpper.Equals("Y") Then
                            llPurchValue = True
                        Else
                            llPurchValue = False
                        End If
                    End If

                    If strSpareValue Is Nothing Then
                        llSpareValue = False
                    Else
                        If strSpareValue.ToString.ToUpper.Equals("Y") Then
                            llSpareValue = True
                        Else
                            llSpareValue = False
                        End If
                    End If

                    If strStkValue Is Nothing Then
                        llValidRow = False
                    Else
                        If strStkValue.Trim.Length > 0 Then
                            'If PublicSqlRoutines.VaidInventoryItem(strStkValue.Trim) Then
                            If PublicSqlRoutines.VaidInventoryItem(strStkValue.Trim, llPurchValue) Then
                                llInventoryInsert = False
                            Else
                                llInventoryInsert = True
                            End If
                        Else
                            llValidRow = False
                        End If
                    End If


                    If strRevValue Is Nothing Then
                        strRevValue = String.Empty
                    End If

                    If strDimValue Is Nothing Then
                        strDimValue = String.Empty
                    End If

                    If strSpareTypeValue Is Nothing Then
                        strSpareTypeValue = String.Empty
                    End If

                    If strManValue Is Nothing Then
                        strManValue = String.Empty
                    End If

                    If strDescValue Is Nothing Then
                        strDescValue = String.Empty
                    End If

                    If IsNothing(strRowControl) Then
                        strRowControl = String.Empty
                        If RevisionProcessing Then
                            llValidRow = False
                        End If
                    ElseIf strRowControl.Trim.Length = 0 Then
                        strRowControl = String.Empty
                        If RevisionProcessing Then
                            llValidRow = False
                        End If
                    End If

                    If Not llValidRow Then
                        llReturn = False
                        Exit For
                    Else
                        intDetailCount += 1
                    End If

                Else
                    If outer > 2 Then
                        If intDetailCount = 0 Then
                            MsgBox(String.Format("Invalid Import File: {0}. {1}No Valid Detail Data Found.", ImportFile.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
                            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - Invalid Row Data", ImportFile.Trim))
                        End If
                        Exit For
                    End If
                End If


                If llValidRow Then
                    If strRowControl.Trim.Length > 0 Then
                        If strRowControl.Trim.ToUpper.Equals("DELETE") Then
                            strRowControl = "D"
                        ElseIf strRowControl.Trim.ToUpper.Equals("CHANGE") Then
                            strRowControl = "C"
                        ElseIf strRowControl.Trim.ToUpper.Equals("ADD") Then
                            strRowControl = "A"
                        End If
                    End If
                End If

				If RevisionProcessing And llValidRow Then
					Dim intIssued As Integer = 0
					If PublicSqlRoutines.MatAllocIssued(Project, ReleaseNo, strStkValue, ImportFile, intIssued) And strRowControl.Trim.ToUpper.Equals("D") Then
						llValidRow = False
						MsgBox(String.Format("Unable to Delete Row For Stock Code: {0}. Inventory Already Issued.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
					Else
						If PublicSqlRoutines.MatAllocIssued(Project, ReleaseNo, strStkValue, ImportFile, intIssued) Then
							If intIssued > CDec(strQtyValue) Then
								llValidRow = False
								MsgBox(String.Format("Unable to Update Row For Stock Code: {0}. Inventory Issued Greater Than New Quantity.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
							End If
						End If
					End If
					'End If

					'If llValidRow Then
					If strRowControl.Trim.ToUpper.Equals("A") Then
						If PublicSqlRoutines.DuplicateEngReleaseDtl(Project, ReleaseNo, strStkValue) Then
							llValidRow = False
							MsgBox(String.Format("Unable to Add Row For Stock Code: {0}. Stock Code Already Entered.{1}Row Skipped.", strStkValue.Trim, vbCrLf), MsgBoxStyle.OkOnly, Me.Text)
						End If
					End If
				End If

				If llValidRow Then
                    'if change row and duplicate with differnt custom data then delete orginal data as well as perfoming the change as an add to correct warehouse info
                    If strRowControl.Trim.ToUpper.Equals("C") And RevisionProcessing And PublicSqlRoutines.PurchasedChanged(txtProject.Text.Trim, txtReleaseNo.Text.Trim, strStkValue, llPurchValue, ImportFile, tranSQL, Transaction) Then
                        llReturn = PublicSqlRoutines.InsertUsrEngReleaseDtl(Project, ReleaseNo, CDec(strItemValue), CDec(strQtyValue),
                                                      strStkValue, strDescValue, strManValue,
                                                      strRevValue, (Not llPurchValue), strDimValue,
                                                      CDec(strWeightValue), llSpareValue, CDec(strSpareQtyValue),
                                                      strSpareTypeValue, llInventoryInsert, "D", PublicSqlRoutines.GetMatAllocLineValue(Project, strStkValue, llPurchValue),
                                                      ImportFile,
                                                      tranSQL, Transaction)
                        llReturn = PublicSqlRoutines.InsertUsrEngReleaseDtl(Project, ReleaseNo, CDec(strItemValue), CDec(strQtyValue),
                                                      strStkValue, strDescValue, strManValue,
                                                      strRevValue, llPurchValue, strDimValue,
                                                      CDec(strWeightValue), llSpareValue, CDec(strSpareQtyValue),
                                                      strSpareTypeValue, llInventoryInsert, "A", PublicSqlRoutines.GetMatAllocLineValue(Project, strStkValue, llPurchValue),
                                                      ImportFile,
                                                      tranSQL, Transaction)
                    Else
                        llReturn = PublicSqlRoutines.InsertUsrEngReleaseDtl(Project, ReleaseNo, CDec(strItemValue), CDec(strQtyValue),
                                                      strStkValue, strDescValue, strManValue,
                                                      strRevValue, llPurchValue, strDimValue,
                                                      CDec(strWeightValue), llSpareValue, CDec(strSpareQtyValue),
                                                      strSpareTypeValue, llInventoryInsert, strRowControl, PublicSqlRoutines.GetMatAllocLineValue(Project, strStkValue, llPurchValue),
                                                      ImportFile,
                                                      tranSQL, Transaction)
                    End If
                Else
                    If llContinue Then
                        frmStartupForm.WriteEventLog(Project, ReleaseNo, strItemValue.Trim, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - Invalid Row Data - Continue!", ImportFile.Trim))
                    Else
                        If IsNumeric(strItemValue) Then
                            If MsgBox(String.Format("Invalid Detail Data in Excel File on Row: {0}{1}Do You Wish To Continue With Import?", strItemValue, vbCrLf), MsgBoxStyle.YesNo, Me.Text) = MsgBoxResult.Yes Then
                                frmStartupForm.WriteEventLog(Project, strItemValue.Trim, String.Empty, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - Invalid Row Data - Continue!", ImportFile.Trim))
                                llContinue = True
                            Else
                                frmStartupForm.WriteEventLog(Project, ReleaseNo, strItemValue.Trim, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - Invalid Row Data - Abort Processing!", ImportFile.Trim))
                                llReturn = False
                                Exit For
                            End If
                        End If
                    End If
                End If
            Next

            If PublicSqlRoutines.InvalidDuplicateItemRow(txtProject.Text.Trim, txtReleaseNo.Text.Trim, ImportFile.Trim, tranSQL, Transaction) And Not RevisionProcessing Then
                frmStartupForm.WriteEventLog(Project, ReleaseNo, strItemValue.Trim, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - Invalid Duplicate StockCode Items - Abort Processing!", ImportFile.Trim))
                MsgBox("Invalid Import File Data - Duplicate StockCodes with Different Control Data", MsgBoxStyle.OkOnly, Me.Text)
                llReturn = False
            End If

        Catch ex As Exception
            llReturn = False
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", String.Format("ProcessImportFile {0} Error - {1}", ImportFile.Trim, ex.Message))
        End Try

        Return llReturn

    End Function

    Private Sub ProcessDataSwitchAdd(ByVal Job As String, ByVal ReleaseNo As String, ByVal FileName As String, Optional ByVal DeleteRelease As Boolean = False)
        Dim strAddInvXML As String = String.Empty
        Dim strAddInvWhXML As String = String.Empty
        Dim strAddInvWhExtraXML As String = String.Empty
        Dim strAddMatAllocXML As String = String.Empty
        Dim strAddCFFXML As String = String.Empty

        Dim llProcessInv As Boolean = False
        Dim llProcesWarehouse As Boolean = False
        Dim llProcessMatAloc As Boolean = False
        Dim llProcessCCF As Boolean = False
        Dim llProcessOK As Boolean = True

        Try
            If DeleteRelease Then
                'Setup Material Allocation XML
                strAddMatAllocXML = "<PostMaterialAllocations>"
                strAddMatAllocXML &= PublicSqlRoutines.MatAllocXML(Job, ReleaseNo, FileName.Trim, llProcessMatAloc, DeleteRelease)
                strAddMatAllocXML &= "</PostMaterialAllocations>"

                'strAddCFFXML &= "<SetupCustomFormWipMal>"
                'strAddCFFXML &= PublicSqlRoutines.MatAllocCFFXML(Job, ReleaseNo, FileName.Trim, llProcessCCF, DeleteRelease)
                'strAddCFFXML &= "</SetupCustomFormWipMal>"

            Else
                'Setup Inventory Add XML
                'strAddInvXML = "<SetupInvMaster><Parameters><ApplyProductClassDefault>1</ApplyProductClassDefault><IgnoreWarnings>Y</IgnoreWarnings><ApplyIfEntireDocumentValid>Y</ApplyIfEntireDocumentValid><ValidateOnly>N</ValidateOnly><ValidateAgainstConfiguration>Y</ValidateAgainstConfiguration></Parameters>"
                strAddInvXML = "<SetupInvMaster>"
                strAddInvXML &= PublicSqlRoutines.InventoryAddXML(Job, ReleaseNo, FileName.Trim, llProcessInv)
                strAddInvXML &= "</SetupInvMaster>"

                If llProcessInv Then  'Add warehouse entry if adding stockcode items
                    'strAddInvWhXML = "<SetupInvWarehouse><Parameters><ApplyProductClassDefault>1</ApplyProductClassDefault><IgnoreWarnings>N</IgnoreWarnings><ApplyIfEntireDocumentValid>Y</ApplyIfEntireDocumentValid><ValidateOnly>N</ValidateOnly></Parameters>"
                    strAddInvWhXML = "<SetupInvWarehouse>"
                    strAddInvWhXML &= PublicSqlRoutines.InventoryWarehouseAddXML(Job, ReleaseNo, FileName.Trim)
                    strAddInvWhXML &= "</SetupInvWarehouse>"
                Else
                    'check if existing warehouse is setup in all warehouses
                    Dim strTestXml As String = PublicSqlRoutines.InventoryWarehouseAddMissingXML(Job, ReleaseNo, FileName.Trim)
                    If strTestXml.Trim.Length > 0 Then
                        llProcesWarehouse = True
                        strAddInvWhExtraXML = "<SetupInvWarehouse>"
                        strAddInvWhExtraXML &= strTestXml
                        strAddInvWhExtraXML &= "</SetupInvWarehouse>"
                    Else
                        llProcesWarehouse = False
                    End If
                End If

                'Setup Material Allocation XML
                strAddMatAllocXML = "<PostMaterialAllocations>"
                strAddMatAllocXML &= PublicSqlRoutines.MatAllocXML(Job, ReleaseNo, FileName.Trim, llProcessMatAloc)
                strAddMatAllocXML &= "</PostMaterialAllocations>"

                'Setup CFF Inventory Values for Descriptions and Manufacturer
                'strAddCFFXML = "<SetupCustomForm><Parameters><ValidateOnly>N</ValidateOnly></Parameters>"
                strAddCFFXML = "<AllData><SetupCustomFormStk>"
                strAddCFFXML &= PublicSqlRoutines.InventoryCFFXML(Job, ReleaseNo, FileName, llProcessCCF)
                strAddCFFXML &= "</SetupCustomFormStk></AllData>"

                'Changes to create custom form fields for Material Allocation from the Post transactions. 5/1/2018 (BS)
                'strAddCFFXML &= "<SetupCustomFormWipMal>"
                'strAddCFFXML &= PublicSqlRoutines.MatAllocCFFXML(Job, ReleaseNo, FileName.Trim, llProcessCCF)
                'strAddCFFXML &= "</SetupCustomFormWipMal></AllData>"

            End If

            Dim intDSWResult As Integer = 0

            If DeleteRelease Then
				'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease70WIPTJM", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
				If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease70SPLIT", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Delete Transaction Inserted - WIPTJM")
				Else
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "WIPTJM Delete Failed OR Blank XML 2")
                End If

                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease80COMSFM", strAddCFFXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Delete Transaction Inserted - COMSFM")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "COMSFM Delete Failed OR Blank XML 2")
                End If
            Else
                'Create DataSwitch Transaction to Start Posting Process
                If llProcessInv Then
                    If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease10INVSST", strAddInvXML, String.Empty, String.Empty, intDSWResult) Then
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSST")
                    Else
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSST Add Failed OR Blank XML 2")
                    End If

                    If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease20INVSWS", strAddInvWhXML, String.Empty, String.Empty, intDSWResult) Then
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSWS")
                    Else
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSWS Add Failed OR Blank XML 2")
                    End If
                ElseIf llProcesWarehouse Then
                    If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease20INVSWS", strAddInvWhExtraXML, String.Empty, String.Empty, intDSWResult) Then
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSWS Extra Warehouses")
                    Else
                        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSWS Add Failed OR Blank XML Extra Warehouses")
                    End If
                End If

				'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease30WIPTJM", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
				If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease30SPLIT", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - WIPTJM")
				Else
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "WIPTJM Add Failed OR Blank XML 2")
                End If

                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease40COMSFM", strAddCFFXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - COMSFM")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "COMSFM Add Failed OR Blank XML 2")
                End If

            End If

            If llProcessOK Then
                MarkProjectAsProcessed(Job, ReleaseNo, FileName, DeleteRelease)
                ToolStripStatusLabel1.Text = "Process Complete!"
            Else
                frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "Mark Data As Processed - Not Run 2!")
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "Program Error", "1", "ProcessDataSwtichAdd Error - " & ex.Message)
        End Try

    End Sub

    Private Sub ProcessDataSwitchUpdate(ByVal Job As String, ByVal ReleaseNo As String, ByVal FileName As String)
        Dim strAddInvXML As String = String.Empty
        Dim strAddInvWhXML As String = String.Empty
        Dim strAddInvWhAddlXML As String = String.Empty

        Dim strAddMatAllocXML As String = String.Empty
        Dim strDeleteMatAllocXML As String = String.Empty
        Dim strUpdateMatAllocXML As String = String.Empty

        Dim strAddCFFXML As String = String.Empty
        Dim strDeleteCFFXML As String = String.Empty
        Dim strUpdateCFFXML As String = String.Empty

        Dim llProcessInv As Boolean = False

        Dim llProcessMatAloc As Boolean = False
        Dim llProcessDeleteMatAloc As Boolean = False
        Dim llProcessUpdateMatAloc As Boolean = False

        Dim llProcessCCF As Boolean = False
        Dim llProcessDeleteCCF As Boolean = False
        Dim llProcessUpdateCCF As Boolean = False
        Dim llProcessAddlWh As Boolean = False

        Dim llProcessOK As Boolean = True

        Dim intDSWResult As Integer = 0

        Try
            'Setup Inventory Add XML
            strAddInvXML = "<SetupInvMaster>"
            strAddInvXML &= PublicSqlRoutines.InventoryUpdateAddXML(Job, ReleaseNo, FileName.Trim, llProcessInv)
            strAddInvXML &= "</SetupInvMaster>"

            If llProcessInv Then  'Add warehouse entry if adding stockcode items
                strAddInvWhXML = "<SetupInvWarehouse>"
                strAddInvWhXML &= PublicSqlRoutines.InventoryWarehouseUpdateAddXML(Job, ReleaseNo, FileName.Trim)
                strAddInvWhXML &= "</SetupInvWarehouse>"
            Else
                llProcessAddlWh = False
                Dim strAddlWh As String = String.Empty
                strAddlWh = PublicSqlRoutines.InventoryWarehouseAddMissingXML(Job, ReleaseNo, FileName.Trim)
                If strAddlWh.Trim.Length > 0 Then
                    llProcessAddlWh = True
                    strAddInvWhAddlXML = "<SetupInvWarehouse>"
                    strAddInvWhAddlXML &= strAddlWh
                    strAddInvWhAddlXML &= "</SetupInvWarehouse>"
                Else
                    strAddInvWhAddlXML = String.Empty
                End If
            End If

            'Setup Material Allocation XML - DELETE
            strDeleteMatAllocXML = "<PostMaterialAllocations>"
            strDeleteMatAllocXML &= PublicSqlRoutines.MatAllocControlXML(Job, ReleaseNo, FileName.Trim, llProcessDeleteMatAloc, "D")
            strDeleteMatAllocXML &= "</PostMaterialAllocations>"

            'Setup Material Allocation XML - ADD
            strAddMatAllocXML = "<PostMaterialAllocations>"
            strAddMatAllocXML &= PublicSqlRoutines.MatAllocControlXML(Job, ReleaseNo, FileName.Trim, llProcessMatAloc, "A")
            strAddMatAllocXML &= "</PostMaterialAllocations>"

            'Setup Material Allocation XML - CHANGE
            strUpdateMatAllocXML = "<PostMaterialAllocations>"
            strUpdateMatAllocXML &= PublicSqlRoutines.MatAllocControlXML(Job, ReleaseNo, FileName.Trim, llProcessUpdateMatAloc, "C")
            strUpdateMatAllocXML &= "</PostMaterialAllocations>"


            'Setup CFF Inventory Values for Descriptions and Manufacturer
            strAddCFFXML = "<AllData><SetupCustomFormStk>"
            strAddCFFXML &= PublicSqlRoutines.InventoryCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessCCF, "A")
            strAddCFFXML &= "</SetupCustomFormStk></AllData>"

            'strAddCFFXML &= "<SetupCustomFormWipMal>"
            'strAddCFFXML &= PublicSqlRoutines.MatAllocCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessCCF, "A")
            'strAddCFFXML &= "</SetupCustomFormWipMal></AllData>"

            strDeleteCFFXML = "<AllData><SetupCustomFormStk>"
            strDeleteCFFXML &= PublicSqlRoutines.InventoryCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessDeleteCCF, "D")
            strDeleteCFFXML &= "</SetupCustomFormStk></AllData>"

            'strDeleteCFFXML &= "<SetupCustomFormWipMal>"
            'strDeleteCFFXML &= PublicSqlRoutines.MatAllocCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessDeleteCCF, "D")
            'strDeleteCFFXML &= "</SetupCustomFormWipMal></AllData>"

            strUpdateCFFXML = "<AllData><SetupCustomFormStk>"
            strUpdateCFFXML &= PublicSqlRoutines.InventoryCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessUpdateCCF, "C")
            strUpdateCFFXML &= "</SetupCustomFormStk></AllData>"

            'strUpdateCFFXML &= "<SetupCustomFormWipMal>"
            'strUpdateCFFXML &= PublicSqlRoutines.MatAllocCFFControlXML(Job, ReleaseNo, FileName.Trim, llProcessUpdateCCF, "C")
            'strUpdateCFFXML &= "</SetupCustomFormWipMal></AllData>"


            'Combine XML to master xml to be processed by DataSwtich
            If llProcessInv Then
                'Create DataSwitch Transaction to Start Posting Process
                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease10INVSST", strAddInvXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSST")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSST Add Failed OR Blank XML")
                End If

                'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease20INVSWS", strAddInvWhXML, String.Empty, String.Empty, intDSWResult) Then
                '    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSWS")
                'Else
                '    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSWS Add Failed OR Blank XML")
                'End If
            ElseIf llProcessAddlWh Then
                'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease20INVSWS", strAddInvWhAddlXML, String.Empty, String.Empty, intDSWResult) Then
                '    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSWS Additional Warehouse")
                'Else
                '    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "INVSWS Additional Warehouse Add Failed OR Blank XML")
                'End If
            End If

            If llProcessDeleteMatAloc Then 'Delete Material Allocation
				'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease70WIPTJM", strDeleteMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
				If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease70SPLIT", strDeleteMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Delete Transaction Inserted - WIPTJM")
				Else
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "WIPTJM Delete Failed OR Blank XML")
                End If
            End If

            If llProcessMatAloc Then 'Add Material Allocation

                'Adding new transaction to insert inventory warehouse information based on the material allocations as well as the Inventory transactions.
                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease25INVSWS", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - INVSWS - 2")
                End If

				'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease30WIPTJM", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
				If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease30SPLIT", strAddMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - WIPTJM")
				Else
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "WIPTJM Add Failed OR Blank XML")
                End If
            End If

            If llProcessUpdateMatAloc Then 'Update Material Allocation
				'If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease90WIPTJM", strUpdateMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
				If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease90SPLIT", strUpdateMatAllocXML, String.Empty, String.Empty, intDSWResult) Then
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Transaction Inserted - WIPTJM")
				Else
					frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "WIPTJM Add Failed OR Blank XML")
                End If
            End If

            If llProcessDeleteCCF Then

                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease80COMSFM", strUpdateCFFXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Delete Transaction Inserted - COMSFM")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "COMSFM Delete Failed OR Blank XML")
                End If

            End If

            If llProcessCCF Then
                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease40COMSFM", strAddCFFXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Add Transaction Inserted - COMSFM")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "COMSFM Add Failed OR Blank XML")
                End If
            End If

            If llProcessUpdateCCF Then
                If PublicSqlRoutines.InsertDSWTransaction("EngineeringRelease", "EngineeringRelease40COMSFM", strAddCFFXML, String.Empty, String.Empty, intDSWResult) Then
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "ProcessDataSwtichAdd - DSW Change Transaction Inserted - COMSFM")
                Else
                    frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "COMSFM Change Failed OR Blank XML")
                End If
            End If

            If llProcessOK Then
                MarkProjectAsProcessed(Job, ReleaseNo, FileName)
            Else
                frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "1", "M", "Debug", "1", "Mark Data As Processed - Not Run!")
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "Program Error", "1", "ProcessDataSwtichAdd Error - " & ex.Message)
        End Try

    End Sub

    Private Sub MarkProjectAsProcessed(ByVal Job As String, ByVal ReleaseNo As String, FileName As String, Optional DeleteRelease As Boolean = False)

        'Setup Transaction to use for data Writing
        Dim cnTranSQL As SqlClient.SqlConnection = Nothing
        cnTranSQL = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
        Dim command As SqlClient.SqlCommand = cnTranSQL.CreateCommand()
        Dim transaction As SqlClient.SqlTransaction
        transaction = cnTranSQL.BeginTransaction("EngReleaseInsert")
        command.Transaction = transaction

        Try
            If DeleteRelease Then
                If PublicSqlRoutines.DeleteUsrEngReleaseDtl(Job.Trim, ReleaseNo.Trim, FileName.Trim, cnTranSQL, transaction) Then
                    If PublicSqlRoutines.DeleteUsrEngReleaseHdr(Job.Trim, ReleaseNo.Trim, cnTranSQL, transaction) Then
                        transaction.Commit()
                    Else
                        ToolStripStatusLabel1.Text = "Engineering Release Header Data Output Failed!  Processing Aborted!"
                        transaction.Rollback()
                    End If
                Else
                    ToolStripStatusLabel1.Text = "Engineering Release Detail Data Output Failed!  Processing Aborted!"
                    transaction.Rollback()
                End If
            Else
                If PublicSqlRoutines.ProcessedUsrEngReleaseHdr(Job.Trim, ReleaseNo.Trim, FileName.Trim, cnTranSQL, transaction) Then
                    If PublicSqlRoutines.ProcessedUsrEngReleaseDtl(Job.Trim, ReleaseNo.Trim, FileName.Trim, cnTranSQL, transaction) Then
                        transaction.Commit()
                    Else
                        ToolStripStatusLabel1.Text = "Engineering Release Detail Data Output Failed!  Processing Aborted!"
                        transaction.Rollback()
                    End If
                Else
                    ToolStripStatusLabel1.Text = "Engineering Release Header Data Output Failed!  Processing Aborted!"
                    transaction.Rollback()
                End If
            End If

        Catch ex As Exception
            ToolStripStatusLabel1.Text = "Engineering Release Data Output Failed!  Processing Aborted! " & ex.Message.Trim
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "Program Error", "1", "MarkProjectAsProcessed Error - " & ex.Message)
        End Try

        transaction = Nothing
        command = Nothing
        cnTranSQL.Close()

    End Sub

    Private Sub btnCostCodeLookup_Click(sender As Object, e As EventArgs) Handles btnCostCodeLookup.Click
        Try

            frmCostCodeLookup = New frmCostCodeLookup(String.Empty, "SYSPRO .NET")

            Me.TopMost = False
            frmCostCodeLookup.Show()
            Me.Enabled = False

            EngReleaseErrorProvider.SetError(txtCostCode, String.Empty)
            txtCostCode.Focus()

        Catch ex As Exception

        End Try
    End Sub

    Private Sub frmCostCodeLookup_FormClosing(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles frmCostCodeLookup.FormClosing
        Dim strReturn As String = String.Empty

        Try
            Me.Enabled = True
            Me.TopMost = True

            If frmCostCodeLookup.GetReturnField("CostCode") <> String.Empty Then
                txtCostCode.Text = frmCostCodeLookup.GetReturnField("CostCode").Trim
                lblCostCodeDesc.Text = frmCostCodeLookup.GetReturnField("Description").Trim
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "frmCostCodeLookup_FormClosing Error - " & ex.Message)
        End Try

    End Sub

    Private Sub dgImportFiles_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgImportFiles.CellDoubleClick
        Dim fbDialog As New OpenFileDialog

        Try

            With fbDialog
                If .ShowDialog = DialogResult.OK Then

                    dgImportFiles.CurrentRow.Cells("FileName").Value = fbDialog.FileName.Trim
                    dgImportFiles.CurrentCell = dgImportFiles.CurrentRow.Cells("Status")
                    dgImportFiles.CurrentRow.Cells("Status").Value = String.Empty
                    Refresh()
                End If
            End With

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "dgImportFiles_CellContentDoubleClick Error - " & ex.Message)
        End Try

    End Sub

    Private Sub dgImportFiles_RowsAdded(sender As Object, e As DataGridViewRowsAddedEventArgs) Handles dgImportFiles.RowsAdded
        Try
            'Set devault value
            dgImportFiles.Rows(e.RowIndex).Cells(0).Value = 1
        Catch ex As Exception
        End Try

    End Sub

    Private Sub btnFileAdd_Click(sender As Object, e As EventArgs) Handles btnFileAdd.Click
        Try
            EngReleaseErrorProvider.SetError(dgImportFiles, String.Empty)
            dgImportFiles.Rows.Add()

        Catch ex As Exception

        End Try
    End Sub

    Private Sub btnFileDelete_Click(sender As Object, e As EventArgs) Handles btnFileDelete.Click
        Try
            EngReleaseErrorProvider.SetError(dgImportFiles, String.Empty)
            dgImportFiles.Rows.Remove(dgImportFiles.CurrentRow)

        Catch ex As Exception
            MsgBox("Please Select Row For Deletion", MsgBoxStyle.OkOnly, Me.Text)
        End Try
    End Sub

    Private Function DuplicateFileNames(ByRef DataGrid As System.Windows.Forms.DataGridViewRowCollection) As Boolean
        Dim llReturn As Boolean = False
        Dim CheckFileName As String = String.Empty
        Dim intRowCount As Integer = 0

        Try
            For intRowCount = 0 To DataGrid.Count - 1 Step 1
                If DataGrid(intRowCount).Cells("FileName").Value Is Nothing Then
                    Exit For
                Else
                    DataGrid(intRowCount).Cells("Status").Value = String.Empty

                    CheckFileName = DataGrid(intRowCount).Cells("FileName").Value.ToString.Trim

                    If File.Exists(CheckFileName.Trim) Then
                        For Each row As System.Windows.Forms.DataGridViewRow In DataGrid

                            If Not row.Cells("FileName").Value Is Nothing Then
                                If row.Cells("FileName").Value.ToString.Trim.Equals(CheckFileName) And (row.Index <> intRowCount) Then
                                    DataGrid(intRowCount).Cells("Status").Value = "Duplicate File Name"
                                    llReturn = True
                                    Exit For
                                End If
                            Else
                                row.Cells("Status").Value = "File Name Required!"
                                llReturn = True
                                Exit For
                            End If
                        Next
                    Else
                        If CheckFileName.Trim.Length > 0 Then
                            DataGrid(intRowCount).Cells("Status").Value = "File Name Required!"
                            llReturn = True
                            Exit For
                        End If
                    End If
                End If

                If llReturn Then
                    Exit For
                End If

            Next

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "DuplicateFileNames Error - " & ex.Message)
            llReturn = False
        End Try

        Return llReturn

    End Function

    Private Sub dgImportFiles_CellValueChanged(sender As Object, e As DataGridViewCellEventArgs) Handles dgImportFiles.CellValueChanged
        EngReleaseErrorProvider.SetError(dgImportFiles, String.Empty)
    End Sub

    Private Sub dgImportFiles_UserDeletedRow(sender As Object, e As DataGridViewRowEventArgs) Handles dgImportFiles.UserDeletedRow
        EngReleaseErrorProvider.SetError(dgImportFiles, String.Empty)
    End Sub

    Private Sub txtEngineer_TextChanged(sender As Object, e As EventArgs) Handles txtEngineer.TextChanged
        EngReleaseErrorProvider.SetError(txtEngineer, String.Empty)
    End Sub

End Class