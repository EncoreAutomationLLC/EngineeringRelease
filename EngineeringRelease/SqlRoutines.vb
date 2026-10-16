Option Explicit On
Option Strict On

Imports CommonRoutinesV4
Imports System

Public Class PublicSqlRoutines
#Region "Header Routines"
    Public Shared Function GetUsrEngReleaseHdr(ByVal Project As String, ByVal ReleaseNo As String, Optional ByVal FileName As String = "") As System.Data.DataTable
        Dim result As New System.Data.DataTable()
        result.TableName = "UsrEngReleaseHdr"
        Dim cnSyspro As SqlClient.SqlConnection = Nothing

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()

        If FileName.Trim.Length > 0 Then
            command.CommandText =
                "SELECT [Project], [DesignReleaseNo], [FileName], [DateRequired], [CostCode], [Processed], [EntryDate], [Deleted], [DesignReleaseDesc], [Buyer], [Engineer], [Notes], [Qty] " &
                "FROM UsrEngReleaseHdr (nolock) " &
                "WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Deleted = 0 AND FileName = @FileName; "
        Else
            command.CommandText =
                "SELECT [Project], [DesignReleaseNo], [FileName], [DateRequired], [CostCode], [Processed], [EntryDate], [Deleted], [DesignReleaseDesc], [Buyer], [Engineer], [Notes], [Qty] " &
                "FROM UsrEngReleaseHdr (nolock) " &
                "WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Deleted = 0;  "
        End If

        'Create a dataadapter.
        Dim da As New System.Data.SqlClient.SqlDataAdapter(command)

        Try
            cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
            command.Connection = cnSyspro

            command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = ReleaseNo.Trim
            command.Parameters.Add("@FileName", SqlDbType.VarChar, 512).Value = FileName

            'Execute the command.
            da.Fill(result)

            'Close the connection.
            cnSyspro.Close()

            If result.Rows.Count = 0 Then
                result = Nothing
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "GetUsrEngReleaseHdr Error - " & ex.Message)
            result = Nothing
        Finally
            'Cleanup.
            da.Dispose()
            command.Dispose()
            cnSyspro.Dispose()
        End Try

        Return result

    End Function

    Public Shared Function DuplicateEngReleaseHdr(ByVal Project As String, ByVal ReleaseNo As String, Optional ByVal FileName As String = "") As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0
        Dim cnSyspro As SqlClient.SqlConnection = Nothing

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()

        If FileName.Trim.Length > 0 Then
            command.CommandText =
                "SELECT Count(*) " &
                "FROM UsrEngReleaseHdr (nolock) " &
                "WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Deleted = 0  AND FileName = @FileName; "
        Else
            command.CommandText =
                "SELECT Count(*) " &
                "FROM UsrEngReleaseHdr (nolock) " &
                "WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Deleted = 0;  "
        End If

        'Create a dataadapter.
        Dim da As New System.Data.SqlClient.SqlDataAdapter(command)

        Try
            cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
            command.Connection = cnSyspro

            command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = ReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            'Execute the command.
            intResult = CInt(command.ExecuteScalar)

            'Close the connection.
            cnSyspro.Close()

            If intResult > 0 Then
                llReturn = True
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "DuplicateEngReleaseHdr Error - " & ex.Message)
        Finally
            'Cleanup.
            da.Dispose()
            command.Dispose()
            cnSyspro.Dispose()
        End Try

        Return llReturn

    End Function

	Public Shared Function DuplicateEngReleaseDtl(ByVal Project As String, ByVal ReleaseNo As String, ByVal PartNumber As String, Optional ByVal FileName As String = "") As Boolean
		Dim llReturn As Boolean = False
		Dim intResult As Integer = 0
		Dim cnSyspro As SqlClient.SqlConnection = Nothing

		'Create the sql command.
		Dim command As New SqlClient.SqlCommand()

		If FileName.Trim.Length > 0 Then
			command.CommandText =
				"SELECT Count(*) " &
				"FROM UsrEngReleaseDtl (nolock) " &
				"WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND PartNumber = @PartNumber AND FileName = @FileName AND Deleted = 0 "
		Else
			command.CommandText =
				"SELECT Count(*) " &
				"FROM UsrEngReleaseDtl (nolock) " &
				"WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND PartNumber = @PartNumber AND Deleted = 0 "
		End If

		'Create a dataadapter.
		Dim da As New System.Data.SqlClient.SqlDataAdapter(command)

		Try
			cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
			command.Connection = cnSyspro

			command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
			command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = ReleaseNo.Trim
			command.Parameters.Add("@PartNumber", SqlDbType.VarChar, 30).Value = PartNumber.Trim
			command.Parameters.AddWithValue("@FileName", FileName.Trim)

			'Execute the command.
			intResult = CInt(command.ExecuteScalar)

			'Close the connection.
			cnSyspro.Close()

			If intResult > 0 Then
				llReturn = True
			End If

		Catch ex As Exception
			frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "DuplicateEngReleaseDtl Error - " & ex.Message)
		Finally
			'Cleanup.
			da.Dispose()
			command.Dispose()
			cnSyspro.Dispose()
		End Try

		Return llReturn

	End Function

	Public Shared Function InsertUsrEngReleaseHdr(ByVal Project As String, ByVal ReleaseNo As String, ByVal DateRequired As Date, _
                                                  ByVal CostCode As String, ByVal DesignReleaseDesc As String, ByVal Buyer As String, ByVal Engineer As String,
                                                  ByVal Notes As String,
                                                  ByVal FileName As String, Qty As Integer,
                                                  ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Dim cnSyspro As SqlClient.SqlConnection = Nothing
        'cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText = _
          "INSERT INTO UsrEngReleaseHdr " & _
          "(Project, DesignReleaseNo, DateRequired, CostCode, FileName, DesignReleaseDesc, Buyer, Engineer, Notes, Qty) " & _
          "VALUES (@Project, @DesignReleaseNo, @DateRequired, @CostCode, @FileName, @DesignReleaseDesc, @Buyer, @Engineer, @Notes, @Qty) "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)
        command.Parameters.AddWithValue("@DateRequired", DateRequired.ToShortDateString)
        command.Parameters.AddWithValue("@CostCode", CostCode.Trim)
        command.Parameters.AddWithValue("@DesignReleaseDesc", DesignReleaseDesc.Trim)
        command.Parameters.AddWithValue("@Buyer", Buyer.Trim)
        command.Parameters.AddWithValue("@Engineer", Engineer.Trim)
        command.Parameters.AddWithValue("@Notes", Notes.Trim)

        command.Parameters.AddWithValue("@FileName", FileName.Trim)
        command.Parameters.AddWithValue("@Qty", Qty)

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
                frmStartupForm.WriteEventLog(Project.Trim, String.Empty, intResult.ToString, "2", "E", "Program Error", "1", "InsertUsrEngReleaseHdr Error Creating Header Entry")
            End If

            'Close the connection.
            'cnSyspro.Close()

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, String.Empty, String.Empty, "2", "E", "Program Error", "1", String.Format("InsertUsrEngReleaseHdr Error - {0} - {1}", ex.Message, FileName.Trim))
            llReturn = False
        Finally
            command.Dispose()
            'cnSyspro.Dispose()
        End Try

        Return llReturn

    End Function

    Public Shared Function ProcessedUsrEngReleaseHdr(ByVal Project As String, ByVal ReleaseNo As String, ByVal FileName As String, tranSQL As SqlClient.SqlConnection, transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText = _
          "UPDATE UsrEngReleaseHdr SET Processed = 1 WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND FileName = @FileName; "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)
        command.Parameters.AddWithValue("@FileName", FileName.Trim)

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "ProcessedUsrEngReleaseHdr Error - " & ex.Message)
            llReturn = False
        Finally
            command.Dispose()
        End Try

        Return llReturn

    End Function

    Public Shared Function DeleteUsrEngReleaseHdr(ByVal Project As String, ByVal ReleaseNo As String, tranSQL As SqlClient.SqlConnection, transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText = _
          "UPDATE UsrEngReleaseHdr SET Deleted = 1 WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Deleted = 0 "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "DeleteUsrEngReleaseHdr Error - " & ex.Message)
            llReturn = False
        Finally
            command.Dispose()
        End Try

        Return llReturn

    End Function
#End Region

#Region "Detail Routines"

    Public Shared Function GetUsrEngReleaseDtl(ByVal Project As String, ByVal DesignReleaseNo As String, ByVal FileName As String, Optional ByVal Processed As Boolean = False) As System.Data.DataTable
        Dim result As New System.Data.DataTable()
        result.TableName = "UsrEngReleaseDtl"
        Dim cnSyspro As SqlClient.SqlConnection = Nothing

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.CommandText =
                "SELECT EngReleasePK, Project, DesignReleaseNo, Item, Qty, PartNumber, Revision, Description, Manufacturer, Purchased, InventoryInsert, DescriptorDim, Weight, Spare, SpareQty, SpareType, Processed, Desc1, Desc2, Desc3, Desc4, Desc5, Desc6, EntryDate, RowControl, AllocLine, FileName " &
                "FROM UsrEngReleaseDtl (nolock) " &
                "WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND Processed = @Processed AND FileName = @FileName AND Deleted = 0 "

        'Create a dataadapter.
        Dim da As New System.Data.SqlClient.SqlDataAdapter(command)

        Try
            cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
            command.Connection = cnSyspro

            command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@Processed", SqlDbType.Bit).Value = Processed
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            'Execute the command.
            da.Fill(result)

            'Close the connection.
            cnSyspro.Close()

            If result.Rows.Count = 0 Then
                result = Nothing
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, String.Empty, String.Empty, "2", "E", "Program Error", "1", "GetUsrEngReleaseDtl Error - " & ex.Message)
            result = Nothing
        Finally
            'Cleanup.
            da.Dispose()
            command.Dispose()
            cnSyspro.Dispose()
        End Try

        Return result

    End Function

    Public Shared Function InsertUsrEngReleaseDtl(ByVal Project As String, ByVal ReleaseNo As String, ByVal Item As Decimal, ByVal Qty As Decimal,
                                                  ByVal PartNumber As String, ByVal Description As String, ByVal Manufacturer As String,
                                                  ByVal Revision As String, ByVal Purchased As Boolean, ByVal DescriptorDim As String,
                                                  ByVal Weight As Decimal, ByVal Spare As Boolean, ByVal SpareQty As Decimal,
                                                  ByVal SpareType As String, ByVal InventoryInsert As Boolean, ByVal RowControl As String, ByVal AllocationLine As String,
                                                  ByVal FileName As String,
                                                  ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Dim cnSyspro As SqlClient.SqlConnection = Nothing
        'cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText =
          "INSERT INTO UsrEngReleaseDtl " &
          "(Project, DesignReleaseNo, Item, Qty, PartNumber, Description, Manufacturer, Revision, Purchased, DescriptorDim, Weight, Spare, SpareQty, SpareType, InventoryInsert, Desc1, Desc2, Desc3, Desc4, Desc5, Desc6, RowControl, AllocLine, FileName) " &
          "VALUES (@Project, @DesignReleaseNo, @Item, @Qty, @PartNumber, @Description, @Manufacturer, @Revision, @Purchased, @DescriptorDim, @Weight, @Spare, @SpareQty, @SpareType, @InventoryInsert, @Desc1, @Desc2, @Desc3, @Desc4, @Desc5, @Desc6, @RowControl, @AllocationLine, @FileName) "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)
        command.Parameters.AddWithValue("@Item", Item)
        command.Parameters.AddWithValue("@Qty", Qty)
        command.Parameters.AddWithValue("@PartNumber", PartNumber.Trim)
        command.Parameters.AddWithValue("@Description", Description.Trim)
        command.Parameters.AddWithValue("@Manufacturer", Manufacturer.Trim)
        command.Parameters.AddWithValue("@Revision", Revision.Trim)
        command.Parameters.AddWithValue("@Purchased", Purchased)
        command.Parameters.AddWithValue("@DescriptorDim", DescriptorDim.Trim)
        command.Parameters.AddWithValue("@Weight", Weight)
        command.Parameters.AddWithValue("@Spare", Spare)
        command.Parameters.AddWithValue("@SpareQty", SpareQty)
        command.Parameters.AddWithValue("@SpareType", SpareType.Trim)
        command.Parameters.AddWithValue("@InventoryInsert", InventoryInsert)
        command.Parameters.AddWithValue("@RowControl", RowControl)
        command.Parameters.AddWithValue("@AllocationLine", AllocationLine)
        command.Parameters.AddWithValue("@FileName", FileName.Trim)

        Dim strDesc1 As String = String.Empty
        Dim strDesc2 As String = String.Empty
        Dim strDesc3 As String = String.Empty
        Dim strDesc4 As String = String.Empty
        Dim strDesc5 As String = String.Empty
        Dim strDesc6 As String = String.Empty
        Dim intDescLength As Integer = Description.Trim.Length
        Dim strDescArray As Char() = Description.Trim.ToCharArray

        Try
            If intDescLength > 50 Then
                For i = 0 To (intDescLength - 1)
                    If i < 50 Then
                        strDesc1 += strDescArray(i).ToString
                    ElseIf i >= 50 And i < 150 Then
                        strDesc2 += strDescArray(i).ToString
                    ElseIf i >= 150 And i < 250 Then
                        strDesc3 += strDescArray(i).ToString
                    ElseIf i >= 250 And i < 350 Then
                        strDesc4 += strDescArray(i).ToString
                    ElseIf i >= 350 And i < 450 Then
                        strDesc5 += strDescArray(i).ToString
                    ElseIf i >= 450 Then
                        strDesc6 += strDescArray(i).ToString
                    End If
                Next
            Else
                strDesc1 = Description.Trim
            End If
        Catch ex As Exception
            'skip error
        End Try

        command.Parameters.AddWithValue("@Desc1", strDesc1.Trim) '50
        command.Parameters.AddWithValue("@Desc2", strDesc2.Trim) '100
        command.Parameters.AddWithValue("@Desc3", strDesc3.Trim) '100
        command.Parameters.AddWithValue("@Desc4", strDesc4.Trim) '100
        command.Parameters.AddWithValue("@Desc5", strDesc5.Trim) '100
        command.Parameters.AddWithValue("@Desc6", strDesc6.Trim) '100

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
            End If

            'Close the connection.
            'cnSyspro.Close()

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, String.Empty, String.Empty, "2", "E", "Program Error", "1", "InsertUsrEngReleaseDtl Error - " & ex.Message)
            llReturn = False
        Finally
            command.Dispose()
            'cnSyspro.Dispose()
        End Try

        Return llReturn

    End Function

    Public Shared Function ProcessedUsrEngReleaseDtl(ByVal Project As String, ByVal ReleaseNo As String, ByVal FileName As String, _
                                              ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText = _
          "UPDATE UsrEngReleaseDtl SET Processed = 1 WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND FileName = @FileName; "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)
        command.Parameters.AddWithValue("@FileName", FileName)

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "ProcessedUsrEngReleaseDtl Error - " & ex.Message)
            llReturn = False
        Finally
            command.Dispose()
        End Try

        Return llReturn

    End Function

    Public Shared Function ValidCostCode(ByVal CostCode As String, ByRef Description As String) As Boolean
        Dim llReturn As Boolean = True
        Dim strReturn As String = String.Empty
        Dim cnSyspro As SqlClient.SqlConnection = Nothing

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.CommandText = _
                "SELECT isnull(Description, '') " & _
                "FROM UsrCostCode (nolock) " & _
                "WHERE CostCode = @CostCode "

        'Create a dataadapter.
        Dim da As New System.Data.SqlClient.SqlDataAdapter(command)

        Try
            cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
            command.Connection = cnSyspro

            command.Parameters.Add("@CostCode", SqlDbType.VarChar, 10).Value = CostCode.Trim

            'Execute the command.
            strReturn = command.ExecuteScalar.ToString

            'Close the connection.
            cnSyspro.Close()

            If strReturn.Trim.Length > 0 Then
                llReturn = True
                Description = strReturn.Trim
            Else
                llReturn = False
            End If

        Catch ex As Exception
            'frmStartupForm.WriteEventLog(CostCode, "", "", "2", "E", "Program Error", "1", "ValidCostCode Error - " & ex.Message)
            llReturn = False
        Finally
            'Cleanup.
            da.Dispose()
            command.Dispose()
            cnSyspro.Dispose()
        End Try

        Return llReturn

    End Function

    Public Shared Function DeleteUsrEngReleaseDtl(ByVal Project As String, ByVal ReleaseNo As String, ByVal FileName As String, _
                                          ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = True
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText = _
          "UPDATE UsrEngReleaseDtl SET Deleted = 1 WHERE Project = @Project AND DesignReleaseNo = @DesignReleaseNo AND FileName = @FileName AND Deleted = 0 "

        command.Parameters.AddWithValue("@Project", Project.Trim)
        command.Parameters.AddWithValue("@DesignReleaseNo", ReleaseNo.Trim)
        command.Parameters.AddWithValue("@FileName", FileName.Trim)

        Try

            'Execute the command.
            intResult = CInt(command.ExecuteNonQuery())

            If intResult < 1 Then
                llReturn = False
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project, ReleaseNo, String.Empty, "2", "E", "Program Error", "1", "DeleteUsrEngReleaseDtl Error - " & ex.Message)
            llReturn = False
        Finally
            command.Dispose()
        End Try

        Return llReturn

    End Function
#End Region

#Region "Get MiscData Routines"

    Public Shared Function GetMatAllocLineValue(ByVal Job As String, ByVal StockCode As String, ByVal Purchased As Boolean) As String
        Dim strReturn As String = "00"
        Dim intResult As Integer = 0

        Dim strWarehouseValue As String = "EA"
        If Purchased Then
            strWarehouseValue = "EA"
        Else
            strWarehouseValue = "NP"
        End If

        Dim strSelect As String = "SELECT TOP 1 Line FROM [WipJobAllMat] " & _
                                  "WHERE Job = @Job AND StockCode = @StockCode AND Warehouse = @Warehouse " & _
                                  "ORDER BY Line Desc "

        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Dim cmdProcessData As New SqlClient.SqlCommand(strSelect, cnSyspro)

        Try

            cmdProcessData.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            cmdProcessData.Parameters.Add("@StockCode", SqlDbType.VarChar, 30).Value = StockCode.Trim
            cmdProcessData.Parameters.Add("@Warehouse", SqlDbType.VarChar, 10).Value = strWarehouseValue.Trim

            cmdProcessData.CommandText = strSelect

            Try
                intResult = CInt(cmdProcessData.ExecuteScalar.ToString)
                If intResult >= 0 Then
                    intResult += 1
                    strReturn = intResult.ToString.PadLeft(2, CChar("0"))
                End If
            Catch ex As Exception
                strReturn = "00"
            End Try

        Catch ex As Exception
            frmStartupForm.WriteEventLog(StockCode.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "GetMatAllocLineValue Error - " & ex.Message)
        Finally
            cmdProcessData.Dispose()
            cmdProcessData = Nothing
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function MatAllocIssued(ByVal Job As String, ByVal DesignRelease As String, ByVal StockCode As String, ByVal FileName As String, ByRef IssuedQty As Integer) As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0
        Dim strSelect As String = String.Empty

        If StockCode.Trim.Length > 0 Then
            strSelect = "SELECT TOP 1 d.QtyIssued " &
                                      "FROM [UsrEngReleaseDtl] ud  " &
                                      "JOIN [WipJobAllMat+] ccf ON ud.Project = ccf.Job AND ud.PartNumber = ccf.StockCode AND " &
                                      "ccf.Warehouse = CASE ud.Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AND ccf.DesignReleaseNumbe = ud.DesignReleaseNo  " &
                                      "JOIN [WipJobAllMat] d ON ccf.Job = d.Job AND ccf.StockCode = d.StockCode AND ccf.Warehouse = d.Warehouse AND ccf.Line = d.Line  " &
                                      "WHERE ud.Deleted = 0 AND ud.Processed = 1 AND " &
                                      "ud.Project = @Job AND ud.DesignReleaseNo = @DesignRelease AND ud.FileName = @FileName " &
                                      "AND d.StockCode = @StockCode " &
                                      "ORDER BY d.QtyIssued desc, ud.PartNumber "

        Else

            strSelect = "SELECT TOP 1 d.QtyIssued " &
                                      "FROM [UsrEngReleaseDtl] ud  " &
                                      "JOIN [WipJobAllMat+] ccf ON ud.Project = ccf.Job AND ud.PartNumber = ccf.StockCode AND " &
                                      "ccf.Warehouse = CASE ud.Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AND ccf.DesignReleaseNumbe = ud.DesignReleaseNo  " &
                                      "JOIN [WipJobAllMat] d ON ccf.Job = d.Job AND ccf.StockCode = d.StockCode AND ccf.Warehouse = d.Warehouse AND ccf.Line = d.Line  " &
                                      "WHERE ud.Deleted = 0 AND ud.Processed = 1 AND AND ud.FileName = @FileName " &
                                      "ud.Project = @Job AND ud.DesignReleaseNo = @DesignRelease " &
                                      "ORDER BY d.QtyIssued desc, ud.PartNumber "

        End If


        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Dim cmdProcessData As New SqlClient.SqlCommand(strSelect, cnSyspro)

        Try

            cmdProcessData.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            cmdProcessData.Parameters.Add("@DesignRelease", SqlDbType.VarChar, 20).Value = DesignRelease.Trim
            cmdProcessData.Parameters.Add("@StockCode", SqlDbType.VarChar, 30).Value = StockCode.Trim
            cmdProcessData.Parameters.AddWithValue("@FileName", FileName.Trim)

            cmdProcessData.CommandText = strSelect

            Try
                intResult = CInt(cmdProcessData.ExecuteScalar.ToString)
                If intResult > 0 Then
                    llReturn = True
                    IssuedQty = intResult
                End If
            Catch ex As Exception
                llReturn = False
            End Try

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, DesignRelease.Trim, String.Empty, "2", "E", "SQL Error", "1", "MatAllocIssued Error - " & ex.Message)
        Finally
            cmdProcessData.Dispose()
            cmdProcessData = Nothing
            cnSyspro.Close()
        End Try

        Return llReturn
    End Function

    Public Shared Function CheckMatAllocIssued(ByVal Job As String, ByVal StockCode As String, ByVal Warehouse As String, ByRef IssuedQty As Integer) As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0
        Dim strSelect As String = String.Empty

        strSelect = "SELECT TOP 1 d.QtyIssued " &
                      "FROM [WipJobAllMat] d  " &
                      "JOIN [WipJobAllMat+] ccf ON d.Job = ccf.Job AND d.StockCode = ccf.StockCode AND " &
                      "ccf.Warehouse = d.Warehouse AND ccf.Line = d.Line  " &
                      "WHERE d.Job = @Job  " &
                      " And d.StockCode = @StockCode " &
                      " AND d.Warehouse = @Warehouse " &
                      "ORDER BY d.Line Desc, d.QtyIssued desc, d.StockCode "

        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Dim cmdProcessData As New SqlClient.SqlCommand(strSelect, cnSyspro)

        Try

            cmdProcessData.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            cmdProcessData.Parameters.Add("@Warehouse", SqlDbType.VarChar, 10).Value = Warehouse.Trim
            cmdProcessData.Parameters.Add("@StockCode", SqlDbType.VarChar, 30).Value = StockCode.Trim

            cmdProcessData.CommandText = strSelect

            Try
                intResult = CInt(cmdProcessData.ExecuteScalar.ToString)
                If intResult > 0 Then
                    llReturn = True
                    IssuedQty = intResult
                End If
            Catch ex As Exception
                llReturn = False
            End Try

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, StockCode.Trim, String.Empty, "2", "E", "SQL Error", "1", "CheckMatAllocIssued Error - " & ex.Message)
        Finally
            cmdProcessData.Dispose()
            cmdProcessData = Nothing
            cnSyspro.Close()
        End Try

        Return llReturn
    End Function


    Public Shared Function VaidInventoryItem(ByVal StockCode As String, ByVal Purchased As Boolean) As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0

        Dim strSelectCriteria As String = String.Empty
        'Dim strSelect As String = "SELECT Count(*) FROM InvMaster " &
        '                          "WHERE StockCode = @StockCode "
        Dim strSelect As String = "SELECT Count(*) FROM InvWarehouse " &
                                  "WHERE StockCode = @StockCode AND Warehouse = @Warehouse;"



        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Dim cmdProcessData As New SqlClient.SqlCommand(strSelect, cnSyspro)

        Try

            cmdProcessData.Parameters.Add("@StockCode", SqlDbType.VarChar, 30).Value = StockCode.Trim

            'Set warehouse to check based on the purchase setting in the import file. (Purchased = EA, NonPurchased = NP)
            Dim strWarehouse As String = frmStartupForm.strDefaultWarehouse
            If Not Purchased Then
                strWarehouse = "NP"
            End If
            cmdProcessData.Parameters.Add("@Warehouse", SqlDbType.VarChar, 10).Value = strWarehouse.Trim

            cmdProcessData.CommandText = strSelect

            intResult = CInt(cmdProcessData.ExecuteScalar)
            If intResult > 0 Then
                llReturn = True
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(StockCode.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "VaidInventoryItem Error - " & ex.Message)
        Finally
            cmdProcessData.Dispose()
            cmdProcessData = Nothing
            cnSyspro.Close()
        End Try

        Return llReturn
    End Function

	Public Shared Function ValidJob(ByVal Job As String, ByRef JobDescription As String) As Boolean
		Dim llReturn As Boolean = False
        Dim strSelect As String = "SELECT CASE WHEN JobDescription = '' THEN Job WHEN JobDescription <> '' THEN JobDescription END AS JobDescription FROM WipMaster WHERE Job = @Job AND Complete <> 'Y' "
        Dim command As New SqlClient.SqlCommand
		Dim cnSyspro As SqlClient.SqlConnection = Nothing
		cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

		Try
			If Job.Trim.Length = 0 Then
				Return True
			End If

			command.Connection = cnSyspro
			command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim

            JobDescription = command.ExecuteScalar.ToString
			If IsNothing(JobDescription) Then
				llReturn = False
			Else
				If JobDescription.Trim.Length > 0 Then
					llReturn = True
				End If
			End If

		Catch ex As Exception
			frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "ValidJob Error - " & ex.Message)
		Finally
			command.Dispose()
			cnSyspro.Close()
		End Try

		Return llReturn
	End Function

	Public Shared Function StockCodeJobMatch(ByVal Project As String, ByVal StockCode As String) As Boolean
		Dim llReturn As Boolean = False
		Dim strResult As String = ""
        Dim strSelect As String = "SELECT StockCode FROM WipMaster WHERE Job = @Job; "
        Dim command As New SqlClient.SqlCommand
		Dim cnSyspro As SqlClient.SqlConnection = Nothing
		cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

		Try
			If Project.Trim.Length = 0 Then
				Return True
			End If

			command.Connection = cnSyspro
			command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Project.Trim

            strResult = command.ExecuteScalar.ToString
			If IsNothing(strResult) Then
				llReturn = False
			Else
				If strResult.Trim.ToUpper.Equals(StockCode.Trim.ToUpper) Then
					llReturn = True
				End If
			End If

		Catch ex As Exception
			frmStartupForm.WriteEventLog(Project.Trim, StockCode, String.Empty, "2", "E", "SQL Error", "1", "StkCodeJobMatch Error - " & ex.Message)
		Finally
			command.Dispose()
			cnSyspro.Close()
		End Try

		Return llReturn
	End Function

	Public Shared Function InvalidDuplicateItemRow(ByVal Project As String, ByVal DesignReleaseNo As String, ByVal FileName As String,
                                               ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText =
                "select count(*) " &
                "from (select * from UsrEngReleaseDtl where Project = @Project and DesignReleaseNo = @DesignReleaseNo and FileName = @FileName) c1 " &
                "full outer join (select * from UsrEngReleaseDtl where Project = @Project and DesignReleaseNo = @DesignReleaseNo and FileName = @FileName) c2 on c1.PartNumber = c2.PartNumber " &
                "where (c1.Purchased <> c2.Purchased) or (c1.Spare <> c2.Spare) or (c1.SpareQty <> c2.SpareQty) or (c1.SpareType <> c2.SpareType) "

        'Dim cnSyspro As SqlClient.SqlConnection = Nothing
        'cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try

            command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            intResult = CInt(command.ExecuteScalar)
            If intResult > 0 Then
                llReturn = True
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project.Trim, DesignReleaseNo.Trim, String.Empty, "2", "E", "SQL Error", "1", "InvalidDuplicateItemRow Error - " & ex.Message)
        Finally
            command.Dispose()
            command = Nothing
        End Try

        Return llReturn
    End Function

    Public Shared Function PurchasedChanged(ByVal Project As String, ByVal DesignReleaseNo As String, ByVal StockCode As String, ByVal Purchased As Boolean, ByVal FileName As String,
                                                   ByVal tranSQL As SqlClient.SqlConnection, ByVal transaction As SqlClient.SqlTransaction) As Boolean
        Dim llReturn As Boolean = False
        Dim intResult As Integer = 0

        'Create the sql command.
        Dim command As New SqlClient.SqlCommand()
        command.Connection = tranSQL
        command.Transaction = transaction
        command.CommandText =
                "select count(*) " &
                "from UsrEngReleaseDtl " &
                "where Project = @Project and DesignReleaseNo = @DesignReleaseNo and PartNumber = @PartNumber and Purchased <> @Purchased and FileName = @FileName "

        'Dim cnSyspro As SqlClient.SqlConnection = Nothing
        'cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try

            command.Parameters.Add("@Project", SqlDbType.VarChar, 20).Value = Project.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@PartNumber", SqlDbType.VarChar, 30).Value = StockCode.Trim
            command.Parameters.Add("@Purchased", SqlDbType.Bit).Value = Purchased
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            intResult = CInt(command.ExecuteScalar)
            If intResult > 0 Then
                llReturn = True
            End If

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Project.Trim, DesignReleaseNo.Trim, String.Empty, "2", "E", "SQL Error", "1", "PurchasedChanged Error - " & ex.Message)
        Finally
            command.Dispose()
            command = Nothing
        End Try

        Return llReturn
    End Function

#End Region

#Region "SQL XML Routines"

    Public Shared Function InventoryCFFXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessCFF As Boolean) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON001' AS 'FieldName', [Item].Desc3 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc3 <> '' " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON002' AS 'FieldName', [Item].Desc4 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc4 <> '' " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON003' AS 'FieldName', [Item].Desc5 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc5 <> '' " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON004' AS 'FieldName', [Item].Desc6 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc6 <> '' " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'MAN001' AS 'FieldName', [Item].Manufacturer AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Manufacturer <> '' " &
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessCFF = True
            Else
                ProcessCFF = False
            End If

        Catch ex As Exception
            ProcessCFF = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryCFFXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryCFFControlXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessCFF As Boolean, ByVal RowControl As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON001' AS 'FieldName', [Item].Desc3 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc3 <> '' " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON002' AS 'FieldName', [Item].Desc4 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc4 <> '' " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON003' AS 'FieldName', [Item].Desc5 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc5 <> '' " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'CON004' AS 'FieldName', [Item].Desc6 AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Desc6 <> '' " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'STK' AS 'FormType', [Item].PartNumber AS 'KeyField', 'MAN001' AS 'FieldName', [Item].Manufacturer AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].Manufacturer <> '' " &
                        "AND [Item].RowControl = @RowControl " &
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@RowControl", SqlDbType.VarChar, 10).Value = RowControl.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessCFF = True
            Else
                ProcessCFF = False
            End If

        Catch ex As Exception
            ProcessCFF = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryCFFControlXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    'Public Shared Function MatAllocCFFXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessCFF As Boolean, Optional DeleteData As Boolean = False) As String
    '    Dim strReturn As String = String.Empty

    '    Dim strSelect As String = String.Empty
    '    Dim command As New SqlClient.SqlCommand
    '    Dim cnSyspro As SqlClient.SqlConnection = Nothing
    '    cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

    '    Try
    '        strSelect = "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'COS001' AS 'FieldName', (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'AlphaValue' " & _
    '                    "FROM UsrEngReleaseDtl [Item] " & _
    '                    "WHERE [Item].Project = @Job " & _
    '                    "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
    '                    "AND [Item].FileName = @FileName " & _
    '                    "AND [Item].Processed = @DeleteData " & _
    '                    "AND [Item].Deleted = 0 " & _
    '                    "UNION ALL " & _
    '                    "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'SPA001' AS 'FieldName', CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'AlphaValue' " & _
    '                    "FROM UsrEngReleaseDtl [Item] " & _
    '                    "WHERE [Item].Project = @Job " & _
    '                    "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
    '                    "AND [Item].FileName = @FileName " & _
    '                    "AND [Item].Processed = @DeleteData " & _
    '                    "AND [Item].Deleted = 0 " & _
    '                    "UNION ALL " & _
    '                    "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField',  'SPA002' AS 'FieldName', CONVERT(varchar(50),[Item].SpareQty) AS 'NumericValue' " & _
    '                    "FROM UsrEngReleaseDtl [Item] " & _
    '                    "WHERE [Item].Project = @Job " & _
    '                    "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
    '                    "AND [Item].FileName = @FileName " & _
    '                    "AND [Item].Processed = @DeleteData " & _
    '                    "AND [Item].Deleted = 0 " & _
    '                    "UNION ALL " & _
    '                    "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'SPA003' AS 'FieldName', [Item].SpareType AS 'AlphaValue' " & _
    '                    "FROM UsrEngReleaseDtl [Item] " & _
    '                    "WHERE [Item].Project = @Job " & _
    '                    "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
    '                    "AND [Item].FileName = @FileName " & _
    '                    "AND [Item].Processed = @DeleteData " & _
    '                    "AND [Item].Deleted = 0 " & _
    '                    "UNION ALL " & _
    '                    "SELECT 'WIPMAL' AS 'FormType', (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine  As 'KeyField', 'DES001' AS 'FieldName', [Item].DesignReleaseNo AS 'AlphaValue' " & _
    '                    "FROM UsrEngReleaseDtl [Item] " & _
    '                    "WHERE [Item].Project = @Job " & _
    '                    "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
    '                    "AND [Item].FileName = @FileName " & _
    '                    "AND [Item].Processed = @DeleteData " & _
    '                    "AND [Item].Deleted = 0 " & _
    '                    "FOR XML AUTO,TYPE"

    '        command.Connection = cnSyspro
    '        command.CommandText = strSelect
    '        command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
    '        command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
    '        command.Parameters.Add("@DefaultWarehouse", SqlDbType.VarChar, 10).Value = frmStartupForm.strDefaultWarehosue.Trim.PadRight(10, CChar(" "))
    '        command.Parameters.Add("@DeleteData", SqlDbType.Bit).Value = DeleteData
    '        command.Parameters.AddWithValue("@FileName", FileName.Trim)

    '        strReturn = command.ExecuteScalar.ToString
    '        If strReturn.Trim.Length > 0 Then
    '            ProcessCFF = True
    '        Else
    '            ProcessCFF = False
    '        End If

    '    Catch ex As Exception
    '        ProcessCFF = False
    '        frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "MatAllocCFFXML Error - " & ex.Message)
    '    Finally
    '        command.Dispose()
    '        cnSyspro.Close()
    '    End Try

    '    Return strReturn
    'End Function

    Public Shared Function MatAllocCFFControlXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessCFF As Boolean, ByVal RowControl As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'COS001' AS 'FieldName', (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'SPA001' AS 'FieldName', CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField',  'SPA002' AS 'FieldName', CONVERT(varchar(50),[Item].SpareQty) AS 'NumericValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'WIPMAL' AS 'FormType', RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber)) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine As 'KeyField', 'SPA003' AS 'FieldName', [Item].SpareType AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = @RowControl " &
                        "UNION ALL " &
                        "SELECT 'WIPMAL' AS 'FormType', (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END + [Item].AllocLine  As 'KeyField', 'DES001' AS 'FieldName', [Item].DesignReleaseNo AS 'AlphaValue' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = @RowControl " &
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@DefaultWarehouse", SqlDbType.VarChar, 10).Value = frmStartupForm.strDefaultWarehouse.Trim.PadRight(10, CChar(" "))
            command.Parameters.Add("@RowControl", SqlDbType.VarChar, 10).Value = RowControl
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessCFF = True
            Else
                ProcessCFF = False
            End If

        Catch ex As Exception
            ProcessCFF = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "MatAllocCFFControlXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryAddXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessInv As Boolean) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "SELECT [Item].PartNumber AS 'StockCode'  " & _
                        ",[Item].Desc1 AS 'Description' " & _
                        ",[Item].Desc2 AS 'LongDesc' " & _
                        ",[Item].Weight AS 'Mass' " & _
                        ",'B' AS 'PartCategory' " & _
                        ",CASE WHEN [Item].Purchased = 1 THEN 'A' WHEN [Item].Purchased = 0 THEN 'P' END AS 'BuyingRule' " & _
                        ",CASE [Item].Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'WarehouseToUse' " & _
                        ",'EA' AS 'StockUom' " & _
                        ",'TBD' AS 'TaxCode' " & _
                        ",'1' AS 'ProductClass' " & _
                        "FROM UsrEngReleaseDtl [Item] " & _
                        "WHERE [Item].Project = @Job " & _
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
                        "AND [Item].FileName = @FileName " & _
                        "AND [Item].InventoryInsert = 1 " & _
                        "AND [Item].Processed = 0 " & _
                        "AND [Item].Deleted = 0 " & _
                       "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessInv = True
            Else
                ProcessInv = False
            End If

        Catch ex As Exception
            ProcessInv = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryAddXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryUpdateAddXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessInv As Boolean) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "SELECT [Item].PartNumber AS 'StockCode'  " & _
                        ",[Item].Desc1 AS 'Description' " & _
                        ",[Item].Desc2 AS 'LongDesc' " & _
                        ",[Item].Weight AS 'Mass' " & _
                        ",'B' AS 'PartCategory' " & _
                        ",CASE WHEN [Item].Purchased = 1 THEN 'A' WHEN [Item].Purchased = 0 THEN 'P' END AS 'BuyingRule' " & _
                        ",CASE [Item].Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'WarehouseToUse' " & _
                        ",'EA' AS 'StockUom' " & _
                        ",'TBD' AS 'TaxCode' " & _
                        ",'1' AS 'ProductClass' " & _
                        "FROM UsrEngReleaseDtl [Item] " & _
                        "WHERE [Item].Project = @Job " & _
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
                        "AND [Item].FileName = @FileName " & _
                        "AND [Item].InventoryInsert = 1 " & _
                        "AND [Item].Processed = 0 " & _
                        "AND [Item].Deleted = 0 " & _
                        "AND [Item].RowControl = 'A' " & _
                       "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessInv = True
            Else
                ProcessInv = False
            End If

        Catch ex As Exception
            ProcessInv = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryUpdateAddXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryWarehouseAddXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            'warehouse NP = non purchased
            strSelect = "SELECT [Item].PartNumber AS 'StockCode'  " & _
                        ", 'EA' AS 'Warehouse' " & _
                        "FROM UsrEngReleaseDtl [Item] " & _
                        "WHERE [Item].Project = @Job " & _
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
                        "AND [Item].FileName = @FileName " & _
                        "AND [Item].InventoryInsert = 1 " & _
                        "AND [Item].Processed = 0 " & _
                        "AND [Item].Deleted = 0 " & _
                        "UNION ALL " & _
                        "SELECT [Item].PartNumber AS 'StockCode'  " & _
                        ",'NP' AS 'Warehouse' " & _
                        "FROM UsrEngReleaseDtl [Item] " & _
                        "WHERE [Item].Project = @Job " & _
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " & _
                        "AND [Item].FileName = @FileName " & _
                        "AND [Item].InventoryInsert = 1 " & _
                        "AND [Item].Purchased = 0 " & _
                        "AND [Item].Processed = 0 " & _
                        "AND [Item].Deleted = 0 " & _
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryWarehouseAddXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryWarehouseAddMissingXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            'warehouse NP = non purchased
            strSelect = "SELECT [Item].PartNumber AS 'StockCode'  " &
                        ", 'EA' AS 'Warehouse' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "LEFT OUTER JOIN InvWarehouse [Iw] ON [Iw].StockCode = [Item].PartNumber AND [Iw].Warehouse = 'EA' " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Iw].StockCode is null " &
                        "UNION ALL " &
                        "SELECT [Item].PartNumber AS 'StockCode'  " &
                        ",'NP' AS 'Warehouse' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "LEFT OUTER JOIN InvWarehouse [Iw] ON [Iw].StockCode = [Item].PartNumber AND [Iw].Warehouse = 'NP' " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Purchased = 0 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Iw].StockCode is null " &
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryWarehouseAddMissingXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function InventoryWarehouseUpdateAddXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            'warehouse NP = non purchased
            strSelect = "SELECT [Item].PartNumber AS 'StockCode'  " &
                        ", 'EA' AS 'Warehouse' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = 'A' " &
                        "UNION ALL " &
                        "SELECT [Item].PartNumber AS 'StockCode'  " &
                        ",'NP' AS 'Warehouse' " &
                        "FROM UsrEngReleaseDtl [Item] " &
                        "WHERE [Item].Project = @Job " &
                        "AND [Item].DesignReleaseNo = @DesignReleaseNo " &
                        "AND [Item].FileName = @FileName " &
                        "AND [Item].InventoryInsert = 1 " &
                        "AND [Item].Purchased = 0 " &
                        "AND [Item].Processed = 0 " &
                        "AND [Item].Deleted = 0 " &
                        "AND [Item].RowControl = 'A' " &
                        "FOR XML AUTO,TYPE"

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString

        Catch ex As Exception
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InventoryWarehouseUpdateAddXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function MatAllocXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessMat As Boolean, Optional DeleteData As Boolean = False) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty

        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            If DeleteData Then
				strSelect = "SELECT [Item].Project AS 'Job' " &
							",[Item].PartNumber AS 'StockCode'  " &
							",[Item].Item AS 'SequenceNum' " &
							",SUM([Item].Qty) AS 'QtyReqd' " &
							",'N' AS 'NonStocked' " &
							", CASE Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'Warehouse' " &
							",'EA' AS 'Uom' " &
							",'N' AS 'ExplodeIfPhantomPart' " &
							",'N' AS 'ExplodeIfKitPart' " &
							",'U' AS 'QtyReqdType' " &
							",'N' AS 'FixedQtyPerFlag' " &
							",'D' AS 'OpOffsetFlag' " &
							", DATEDIFF(dd, (SELECT JobStartDate FROM WipMaster WHERE WipMaster.Job = @Job), (SELECT DateRequired FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName)) AS 'OperationOffset' " &
							", 'DR' + LEFT(DesignReleaseNo,3) AS 'HierHead' " &
							", ISNULL(WipJobAllMat.Line, 0) AS 'Line' " &
							", (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'CostCode' " &
							", CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'SpareFlag' " &
							", CONVERT(VARCHAR(50), [Item].SpareQty) AS 'SpareQty' " &
							", [Item].SpareType AS 'SpareType' " &
							", [Item].DesignReleaseNo AS 'CustomReleaseNo' " &
							", 'COS001' AS 'NameCostCode' " &
							", 'SPA001' AS 'NameSpareFlag' " &
							", 'SPA002' AS 'NameSpareQty' " &
							", 'SPA003' AS 'NameSpareType' " &
							", 'DES001' AS 'NameCustomReleaseNo' " &
							", [Item].Description AS 'Description' " &
							", (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END  As 'KeyField' " &
							"FROM UsrEngReleaseDtl [Item] " &
							"JOIN WipJobAllMat ON [Item].PartNumber = WipJobAllMat.StockCode AND [Item].Project = WipJobAllMat.Job " &
							"WHERE [Item].Project = @Job " &
							"AND [Item].DesignReleaseNo = @DesignReleaseNo " &
							"AND [Item].FileName = @FileName " &
							"AND [Item].Processed = @DeleteData " &
							"AND [Item].Deleted = 0 " &
							"GROUP BY [Item].Project, [Item].PartNumber, [Item].Item, [Item].Purchased, [Item].DesignReleaseNo, WipJobAllMat.Line, [Item].Spare, [Item].SpareQty, [Item].SpareType, [Item].Description " &
							"FOR XML AUTO,TYPE"
			Else
				strSelect = "SELECT [Item].Project AS 'Job' " &
							",[Item].PartNumber AS 'StockCode'  " &
							",[Item].Item AS 'SequenceNum' " &
							",SUM([Item].Qty) AS 'QtyReqd' " &
							",'N' AS 'NonStocked' " &
							", CASE Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'Warehouse' " &
							",'EA' AS 'Uom' " &
							",'N' AS 'ExplodeIfPhantomPart' " &
							",'N' AS 'ExplodeIfKitPart' " &
							",'U' AS 'QtyReqdType' " &
							",'N' AS 'FixedQtyPerFlag' " &
							",'D' AS 'OpOffsetFlag' " &
							", DATEDIFF(dd, (SELECT JobStartDate FROM WipMaster WHERE WipMaster.Job = @Job), (SELECT DateRequired FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName)) AS 'OperationOffset' " &
							", 'DR' + LEFT(DesignReleaseNo,3) AS 'HierHead' " &
							", (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'CostCode' " &
							", CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'SpareFlag' " &
							", CONVERT(VARCHAR(50), [Item].SpareQty) AS 'SpareQty' " &
							", [Item].SpareType AS 'SpareType' " &
							", [Item].DesignReleaseNo AS 'CustomReleaseNo' " &
							", 'COS001' AS 'NameCostCode' " &
							", 'SPA001' AS 'NameSpareFlag' " &
							", 'SPA002' AS 'NameSpareQty' " &
							", 'SPA003' AS 'NameSpareType' " &
							", 'DES001' AS 'NameCustomReleaseNo' " &
							", [Item].Description AS 'Description' " &
							", (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END  As 'KeyField' " &
							"FROM UsrEngReleaseDtl [Item] " &
							"WHERE [Item].Project = @Job " &
							"AND [Item].DesignReleaseNo = @DesignReleaseNo " &
							"AND [Item].FileName = @FileName " &
							"AND [Item].Processed = @DeleteData " &
							"AND [Item].Deleted = 0 " &
							"GROUP BY [Item].Project, [Item].PartNumber, [Item].Item, [Item].Purchased, [Item].DesignReleaseNo, [Item].Spare, [Item].SpareQty, [Item].SpareType, [Item].Description " &
							"FOR XML AUTO,TYPE"
			End If

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@DeleteData", SqlDbType.Bit).Value = DeleteData
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessMat = True
            Else
                ProcessMat = False
            End If

        Catch ex As Exception
            ProcessMat = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "MatAllocXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function MatAllocControlXML(ByVal Job As String, ByVal DesignReleaseNo As String, ByVal FileName As String, ByRef ProcessMat As Boolean, ByVal RowControl As String) As String
        Dim strReturn As String = String.Empty

        Dim strSelect As String = String.Empty

        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            Select Case RowControl

                Case "D", "C", "DELETE", "CHANGE"
					strSelect = "SELECT [Item].Project AS 'Job' " &
								",[Item].PartNumber AS 'StockCode'  " &
								",SUM([Item].Qty) AS 'QtyReqd' " &
								",'N' AS 'NonStocked' " &
								", CASE Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'Warehouse' " &
								",'EA' AS 'Uom' " &
								",'N' AS 'ExplodeIfPhantomPart' " &
								",'N' AS 'ExplodeIfKitPart' " &
								",'U' AS 'QtyReqdType' " &
								",'N' AS 'FixedQtyPerFlag' " &
								",'D' AS 'OpOffsetFlag' " &
								", DATEDIFF(dd, (SELECT JobStartDate FROM WipMaster WHERE WipMaster.Job = @Job), (SELECT DateRequired FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName)) AS 'OperationOffset' " &
								", 'DR' + LEFT(DesignReleaseNo,3) AS 'HierHead' " &
								", (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'CostCode' " &
								", CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'SpareFlag' " &
								", CONVERT(VARCHAR(50), [Item].SpareQty) AS 'SpareQty' " &
								", [Item].SpareType AS 'SpareType' " &
								", [Item].DesignReleaseNo AS 'CustomReleaseNo' " &
								", 'COS001' AS 'NameCostCode' " &
								", 'SPA001' AS 'NameSpareFlag' " &
								", 'SPA002' AS 'NameSpareQty' " &
								", 'SPA003' AS 'NameSpareType' " &
								", 'DES001' AS 'NameCustomReleaseNo' " &
								", [Item].Description AS 'Description' " &
								", (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END  As 'KeyField' " &
								"FROM UsrEngReleaseDtl [Item] " &
								"JOIN WipJobAllMat ON [Item].PartNumber = WipJobAllMat.StockCode AND [Item].Project = WipJobAllMat.Job " &
								"WHERE [Item].Project = @Job " &
								"AND [Item].DesignReleaseNo = @DesignReleaseNo " &
								"AND [Item].FileName = @FileName " &
								"AND [Item].Processed = 0 " &
								"AND [Item].Deleted = 0 " &
								"AND [Item].RowControl = @RowControl " &
								"GROUP BY [Item].Project, [Item].PartNumber, [Item].Purchased, [Item].DesignReleaseNo, WipJobAllMat.Line, [Item].Spare, [Item].SpareQty, [Item].SpareType, [Item].Description " &
								"FOR XML AUTO,TYPE"

				Case Else
					strSelect = "SELECT [Item].Project AS 'Job' " &
								",[Item].PartNumber AS 'StockCode'  " &
								",SUM([Item].Qty) AS 'QtyReqd' " &
								",'N' AS 'NonStocked' " &
								", CASE Purchased WHEN 1 THEN 'EA' ELSE 'NP' END AS 'Warehouse' " &
								",'EA' AS 'Uom' " &
								",'N' AS 'ExplodeIfPhantomPart' " &
								",'N' AS 'ExplodeIfKitPart' " &
								",'U' AS 'QtyReqdType' " &
								",'N' AS 'FixedQtyPerFlag' " &
								",'D' AS 'OpOffsetFlag' " &
								", DATEDIFF(dd, (SELECT JobStartDate FROM WipMaster WHERE WipMaster.Job = @Job), (SELECT DateRequired FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName)) AS 'OperationOffset' " &
								", 'DR' + LEFT(DesignReleaseNo,3) AS 'HierHead' " &
								", (SELECT UsrEngReleaseHdr.CostCode FROM UsrEngReleaseHdr WHERE UsrEngReleaseHdr.Project = @Job AND UsrEngReleaseHdr.DesignReleaseNo = @DesignReleaseNo AND UsrEngReleaseHdr.FileName = @FileName) AS 'CostCode' " &
								", CASE WHEN [Item].Spare = 0 THEN 'N' WHEN [Item].Spare = 1 THEN 'Y' END AS 'SpareFlag' " &
								", CONVERT(VARCHAR(50), [Item].SpareQty) AS 'SpareQty' " &
								", [Item].SpareType AS 'SpareType' " &
								", [Item].DesignReleaseNo AS 'CustomReleaseNo' " &
								", 'COS001' AS 'NameCostCode' " &
								", 'SPA001' AS 'NameSpareFlag' " &
								", 'SPA002' AS 'NameSpareQty' " &
								", 'SPA003' AS 'NameSpareType' " &
								", 'DES001' AS 'NameCustomReleaseNo' " &
								", [Item].Description AS 'Description' " &
								", (RTRIM([Item].Project) + space(20 - LEN([Item].Project)) + RTRIM([Item].PartNumber) + space(30 - LEN([Item].PartNumber))) + CASE [Item].Purchased WHEN 1 THEN 'EA        ' ELSE 'NP        ' END  As 'KeyField' " &
								"FROM UsrEngReleaseDtl [Item] " &
								"WHERE [Item].Project = @Job " &
								"AND [Item].DesignReleaseNo = @DesignReleaseNo " &
								"AND [Item].FileName = @FileName " &
								"AND [Item].Processed = 0 " &
								"AND [Item].Deleted = 0 " &
								"AND [Item].RowControl = @RowControl " &
								"GROUP BY [Item].Project, [Item].PartNumber, [Item].Purchased, [Item].DesignReleaseNo, [Item].Spare, [Item].SpareQty, [Item].SpareType, [Item].Description " &
								"FOR XML AUTO,TYPE"
			End Select

            command.Connection = cnSyspro
            command.CommandText = strSelect
            command.Parameters.Add("@Job", SqlDbType.VarChar, 20).Value = Job.Trim
            command.Parameters.Add("@DesignReleaseNo", SqlDbType.VarChar, 20).Value = DesignReleaseNo.Trim
            command.Parameters.Add("@RowControl", SqlDbType.VarChar, 10).Value = RowControl.Trim
            command.Parameters.AddWithValue("@FileName", FileName.Trim)

            strReturn = command.ExecuteScalar.ToString
            If strReturn.Trim.Length > 0 Then
                ProcessMat = True
            Else
                ProcessMat = False
            End If

        Catch ex As Exception
            ProcessMat = False
            frmStartupForm.WriteEventLog(Job.Trim, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "MatAllocControlXML Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function

    Public Shared Function GetNextBuyer() As String
        Dim strReturn As String = String.Empty
        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        Dim cnSyspro As SqlClient.SqlConnection = Nothing
        cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try
            strSelect = "declare @RC int;declare @NewBuyer varchar(20);set @RC = 0;set @NewBuyer = '';EXECUTE @RC = [dbo].[Proc_UsrGetNextBuyer] @NewBuyer OUTPUT Print @NewBuyer;select @NewBuyer; "

            command.Connection = cnSyspro
            command.CommandText = strSelect
            strReturn = command.ExecuteScalar.ToString

        Catch ex As Exception
            strReturn = String.Empty
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "GetNextBuyer Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro.Close()
        End Try

        Return strReturn
    End Function
#End Region

#Region "DataSwitch Routines"

    Public Shared Function InsertDSWTransaction(ByVal AppletName As String, ByVal TransCode As String, ByVal XMLIN As String, ByVal Area As String, ByVal TransChain As String, ByRef intResult As Integer) As Boolean
        Dim llReturn As Boolean = True
        Dim intReturn As Integer = 0
        Dim strSelect As String = String.Empty
        Dim command As New SqlClient.SqlCommand
        'Dim cnSyspro As SqlClient.SqlConnection = Nothing
        Dim cnSyspro2 As SqlClient.SqlConnection = Nothing
        'cnSyspro = OpenAdoSqlConnectionAppName("SYSPRO .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")
        cnSyspro2 = OpenAdoSqlConnectionAppName("DSW .NET", frmStartupForm.strPassedCompany, True, "EngineeringRelease")

        Try

            If XMLIN.Contains("Item") Then
                strSelect = "K3_SP_TransactionInsert"
                'command.Connection = cnSyspro
                command.Connection = cnSyspro2
                command.CommandText = strSelect
                command.CommandType = CommandType.StoredProcedure

                'command.Parameters.Add("@APPLETNAME", SqlDbType.VarChar, 40).Value = AppletName.Trim
                'command.Parameters.Add("@TRANSCODE", SqlDbType.VarChar, 100).Value = TransCode.Trim
                'command.Parameters.Add("@XMLIN", SqlDbType.VarChar, -1).Value = XMLIN.Trim
                'command.Parameters.Add("@AREA", SqlDbType.VarChar, 15).Value = Area.Trim
                'command.Parameters.Add("@TRANSCHAIN", SqlDbType.VarChar, 500).Value = TransChain.Trim

                command.Parameters.Add("@TransactionCodeId", SqlDbType.VarChar, 100).Value = TransCode.Trim
                command.Parameters.Add("@ShortDescription", SqlDbType.VarChar, 400).Value = AppletName.Trim
                command.Parameters.Add("@XMLIn", SqlDbType.VarChar, -1).Value = XMLIN.Trim
                command.Parameters.Add("@TransChain", SqlDbType.VarChar, -1).Value = TransChain.Trim

                intReturn = CInt(command.ExecuteNonQuery)
            Else
                llReturn = False
            End If

        Catch ex As Exception
            llReturn = False
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "SQL Error", "1", "InsertDSWTransaction Error - " & ex.Message)
        Finally
            command.Dispose()
            cnSyspro2.Close()
        End Try

        Return llReturn
    End Function

#End Region

End Class
