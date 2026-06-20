Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Data.SqlClient
Imports Excel = Microsoft.Office.Interop.Excel
Imports System.Threading

Public Class Form1
    ReadOnly APP As New Excel.Application
    Dim worksheet As Excel.Worksheet
    Dim workbook As Excel.Workbook
    Private Sub Form1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Dim ApplicationPath = UCase(Directory.GetCurrentDirectory) + "\"
        Dim SaveFilePath = "P:\AlphaBetaIndex\2026\062026\"
        Dim myWebClient As WebClient = New WebClient
        Dim oldpass = "P:\AlphaBetaIndex\2026\062026\old\"
        Dim Filelist As String() = Directory.GetFiles(SaveFilePath, "*.xlsx")
        For Each File_list As String In Filelist
            Dim SQLCommon As String = "data source=praedicta-sql ;Integrated Security =True;initial catalog=dbCommon"
            Dim conn As New SqlConnection(SQLCommon)
            Dim SQL As SqlCommand = New SqlCommand
            Dim FileName As String = SaveFilePath + IO.Path.GetFileName(File_list)
            Dim old_name As String = oldpass + IO.Path.GetFileName(File_list)
            Dim IndexNumber As Int32
            Dim IndexName As String
            Dim istrindexdate() As String
            Dim istrFailedate() As String
            Dim indexdate As String
            Dim Filedate As String
            Dim fileord As String
            Dim price As Double
            Dim i As Int16 = 0
            Dim j As Int16 = 0
            Dim cmdStr As String = ""
            Try
                Thread.Sleep(100)
                workbook = APP.Workbooks.Open(FileName)
                worksheet = workbook.Worksheets("Prices")
                conn.Open()
                IndexNumber = Convert.ToInt32(worksheet.Cells(1, 2 + i).Value)
                istrFailedate = worksheet.Cells(1, 1).Value.ToString.Replace("'", "").Split("/")
                'If istrFailedate(0) < 10 Then
                '    istrFailedate(0) = "0" + istrFailedate(0)
                'End If
                'If istrFailedate(1) < 10 Then
                '    istrFailedate(1) = "0" + istrFailedate(1)
                'End If
                Filedate = istrFailedate(2) + "-" + istrFailedate(1) + "-" + istrFailedate(0)
                fileord = istrFailedate(3)
                While IndexNumber <> 0
                    Thread.Sleep(100)
                    IndexName = worksheet.Cells(2, 2 + i).Value
                    istrindexdate = worksheet.Cells(3 + j, 1).Value.ToString.Replace("'", "").Split("/")
                    If istrindexdate(0) < 10 Then
                        istrindexdate(0) = "0" + istrindexdate(0)
                    End If
                    If istrindexdate(1) < 10 Then
                        istrindexdate(1) = "0" + istrindexdate(1)
                    End If
                    indexdate = istrindexdate(2) + "-" + istrindexdate(1) + "-" + istrindexdate(0)
                    While indexdate <> Nothing
                        Thread.Sleep(100)
                        price = (worksheet.Cells(3 + j, 2 + i).Value)
                        If price <> 0 Then
                            SQL.CommandType = CommandType.StoredProcedure
                            SQL.CommandText = "SaveAlfaBetaPrise"
                            SQL.Connection = conn
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@IndexNumber", IndexNumber))
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@ReportDate", indexdate))
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@IndexName", IndexName))
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@Price", price))
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@FileDate", Filedate))
                            SQL.Parameters.Add(New SqlClient.SqlParameter("@OrderFile", fileord))
                            Dim da As SqlDataAdapter = New SqlDataAdapter

                            da.SelectCommand = SQL
                            SQL.ExecuteNonQuery()
                            ' SQL.Connection.Close()

                            SQL.Parameters.Clear()
                            'da.Dispose()
                            'SQL.Dispose()
                            'conn.Dispose()

                        End If
                        j = j + 1
                        If worksheet.Cells(3 + j, 1).Value <> Nothing Then
                            istrindexdate = worksheet.Cells(3 + j, 1).Value.ToString.Replace(" '", "").Split("/")
                            If istrindexdate(0) < 10 Then
                                istrindexdate(0) = "0" + istrindexdate(0)
                            End If
                            If istrindexdate(1) < 10 Then
                                istrindexdate(1) = "0" + istrindexdate(1)
                            End If
                            indexdate = istrindexdate(2) + "-" + istrindexdate(1) + "-" + istrindexdate(0)
                        Else
                            indexdate = Nothing
                        End If
                    End While
                    i = i + 1
                    j = 0
                    IndexNumber = Convert.ToInt32(worksheet.Cells(1, 2 + i).Value)
                End While
                ExecuteQuery("exec  [dbCommon].dbo.copyAlfaBetaPrice", SQLCommon)

                conn.Close()
                File.Copy(File_list, old_name)
                workbook.Close()
                File.Delete(File_list)
                Application.DoEvents()
            Catch ex As Exception
                MessageBox.Show(ex.ToString)
                conn.Close()
                APP.Workbooks.Close()
            End Try
            Me.Cursor = Cursors.Default
            APP.Workbooks.Close()
            Application.DoEvents()
        Next
        Me.Cursor = Cursors.Default
        APP.Workbooks.Close()
        Application.DoEvents()
        APP.Quit()

    End Sub

    Public Sub ExecuteQuery(ByVal cmdStr As String, ByVal conStr As String)
        Dim conn As New SqlConnection(conStr)
        Dim SQLCmd As SqlCommand
        conn.Open()
        SQLCmd = New SqlCommand(cmdStr, conn)
        SQLCmd.CommandText = cmdStr
        SQLCmd.CommandTimeout = 720000
        Try
            SQLCmd.ExecuteNonQuery()
        Catch e As Exception
            'Stop
        End Try

        conn.Close()
    End Sub
End Class

