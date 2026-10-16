Option Explicit On
Option Strict On

Imports CommonRoutinesV4
Imports System.IO

Public Class frmStartupForm

    'WARNING!!!!
    'ENCORE has source code and are making changes!  Check if we have latest version!
    Public Const strProgramVersion As String = "V01.01.22"

    Public Shared strPassedCompany As String = String.Empty
    Public Shared strPassedOperator As String
    Public Shared strDefaultWarehouse As String = "EA"
    Public Shared strProgramTime As String = ""

    Public Shared cnSyspro As SqlClient.SqlConnection

    Private frmEngineeringReleaseMaintenance As frmEngineeringReleaseMaintenance

    Private Sub frmGenericLookup_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Try
            strPassedCompany = GetCommandLineArg("coid").Trim
            strPassedOperator = GetCommandLineArg("oper").Trim
            strDefaultWarehouse = GetApplicationSetting("DefaultWarehouse", strPassedCompany)

            cnSyspro = OpenAdoSqlConnection("SYSPRO .NET", strPassedCompany)

            strProgramTime = File.GetLastWriteTime(Path.Combine(My.Application.Info.DirectoryPath, My.Application.Info.AssemblyName + ".exe")).ToShortDateString

            If Not cnSyspro Is Nothing Then
                If Command() = "/?" Then
                    ShowAvailablePrograms()
                Else
                    CallProgram()
                End If

                GetUserSettings()
            Else
                Me.Close()
            End If

        Catch ex As Exception
            MsgBox("Invalid Parameters: " & ex.Message, MsgBoxStyle.OkOnly, Me.Text)
        End Try

    End Sub

    Private Sub frmStartupForm_FormClosing(ByVal sender As Object, ByVal e As System.Windows.Forms.FormClosingEventArgs) Handles Me.FormClosing
        Try
            cnSyspro.Close()
        Catch ex As Exception
        End Try
    End Sub

    Private Sub ShowAvailablePrograms()

        AddListViewRecord(, "/coid", String.Empty, "Required",
            "Pass in the SYSPRO company letter")

        AddListViewRecord(, "/oper", String.Empty, "Optional",
            "Pass in the operator")

        AddListViewRecord()

    End Sub

    Private Sub AddListViewRecord(Optional ByVal ID As String = "", Optional ByVal Desc As String = "",
        Optional ByVal Parm As String = "", Optional ByVal ReqStr As String = "",
        Optional ByVal ParmDesc As String = "")

        Dim lv As New ListViewItem
        lv.Text = ID
        lv.SubItems.Add(Desc)
        lv.SubItems.Add(Parm)
        lv.SubItems.Add(ReqStr)
        lv.SubItems.Add(ParmDesc)
        lvAvailablePrograms.Items.Add(lv)

    End Sub

    Public Sub CallProgram()
        Try

            If strPassedCompany.Trim.Length = 0 Then
                MessageBox.Show("SYSPRO Company is required", Me.Text)
                ShowAvailablePrograms()
                Exit Sub
            End If

            Me.Visible = False

            Try
                frmEngineeringReleaseMaintenance = New frmEngineeringReleaseMaintenance()
                frmEngineeringReleaseMaintenance.ShowDialog()
            Catch ex As Exception
                Me.Close()
            End Try

            Me.Close()

        Catch ex As Exception
            MsgBox("Invalid Program: " & ex.Message, MsgBoxStyle.OkOnly, Me.Text)
        End Try

    End Sub

    Private Sub frmGenericLookup_Closing(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles MyBase.Closing
        SaveUserSettings()
    End Sub

    Private Sub GetUserSettings()
        GetFormSettings(Me)
        GetListViewSettings(lvAvailablePrograms)
    End Sub

    Private Sub SaveUserSettings()
        SaveFormSettings(Me)
        SaveListViewSettings(lvAvailablePrograms)
    End Sub

    Public Shared Sub WriteEventLog(ByVal Key1 As String, ByVal Key2 As String, ByVal Key3 As String, ByVal EventLevel As String, ByVal EventType As String, ByVal EventDesc As String, ByVal ErrNo As String, ByVal Message As String)

        'Create the sql connection
        Dim connection As SqlClient.SqlConnection = OpenAdoSqlConnection("SYSPRO .NET", strPassedCompany)
        Dim strOperName As String = strPassedOperator.Trim

        If strPassedOperator.Trim.Length = 0 Then
            strOperName = Environment.UserName.Trim
        End If

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = connection
        command.CommandText =
          "INSERT INTO UsrEventLog " &
          "(EventDate, EventTime, Operator, Program, EventLevel, EventType, EventDesc, ErrNo, Key1, Key2, Key3, Message, Version, Supervisor) " &
          "VALUES (@EventDate, @EventTime, @Operator, @Program, @EventLevel, @EventType, @EventDesc, @ErrNo, @Key1, @Key2, @Key3, @Message, @Version, @Supervisor) "

        command.Parameters.AddWithValue("@EventDate", Format(Now, "MM-dd-yyyy"))
        command.Parameters.AddWithValue("@EventTime", Format(Now, "HH:mm:ss"))
        command.Parameters.AddWithValue("@Operator", strOperName)
        command.Parameters.AddWithValue("@Program", "EngReleaseMaint")
        command.Parameters.AddWithValue("@EventLevel", EventLevel.Trim)
        command.Parameters.AddWithValue("@EventType", EventType.Trim)
        command.Parameters.AddWithValue("@EventDesc", EventDesc.Trim)
        command.Parameters.AddWithValue("@ErrNo", ErrNo.Trim)
        command.Parameters.AddWithValue("@Key1", Key1.Trim)
        command.Parameters.AddWithValue("@Key2", Key2.Trim)
        command.Parameters.AddWithValue("@Key3", Key3.Trim)
        command.Parameters.AddWithValue("@Message", Message.Trim)
        command.Parameters.AddWithValue("@Version", strProgramVersion.Trim)
        command.Parameters.AddWithValue("@Supervisor", String.Empty)

        Try

            'Execute the command.
            command.ExecuteNonQuery()

            'Close the connection.
            connection.Close()

        Catch ex As Exception
        End Try

        'Cleanup.
        command.Dispose()
        connection.Dispose()

    End Sub

End Class
