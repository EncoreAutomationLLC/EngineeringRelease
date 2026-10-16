Option Explicit On
Option Strict On

Imports Microsoft.Office.Interop
Imports Microsoft.Office.Interop.Excel
Imports System
Imports System.Runtime.InteropServices

Public Class PublicExcelRoutines

    Public Shared Function LoadExcelDetailData(ByVal FileName As String) As Object(,)
        Dim objReturn As Object(,) = Nothing

        Dim application = New Excel.Application()
        Dim workbook As Excel.Workbook = application.Workbooks.Open(FileName)
        Dim worksheet As Excel.Worksheet = CType(workbook.Sheets(1), Excel.Worksheet)



        Try
            Dim usedRange = worksheet.UsedRange
            objReturn = CType(usedRange.Value2, Object(,))

        Catch ex As Exception
            frmStartupForm.WriteEventLog(String.Empty, String.Empty, String.Empty, "2", "E", "Program Error", "1", "LoadExcelDetailData " & FileName.Trim & " Error - " & ex.Message)
        End Try

        'workbook.Save()
        workbook.Close()
        application.Quit()

        Marshal.ReleaseComObject(application)

        Return objReturn

    End Function

End Class
