Imports System.Collections.Generic
Imports System.Data.OleDb
Imports System.Data
Imports System.DataType
Imports System.IO
Imports System.Text
Imports System.Data.SqlClient
Imports Interop.SqlServer.SQLTask

Public Class ExcelObject
    Private excelObject As String = "Provider=Microsoft.{0}.OLEDB.{1};Data Source={2}; Extended Properties=""Excel {3};HDR=YES"""
    Private filepath As String = ""
    Private con As OleDbConnection = Nothing

    'OleDbConnection to the current File
    Public ReadOnly Property Connection() As OleDbConnection
        Get
            If con Is Nothing Then
                Dim _con As New OleDbConnection(GetConnectionString())
                Me.con = _con
            End If
            Return Me.con
        End Get
    End Property

    Public Sub New(path As String)
        Me.filepath = path
        con = Connection()
    End Sub

    Public Function CloseConnection() As OleDbConnection
        If ConnectionState.Open = 1 Then
            Me.con.Close()
        End If
        Return Me.con
    End Function
    Public Function StartConnection() As OleDbConnection
        If ConnectionState.Open = 0 Then
            Me.con.Open()
        End If
        Return Me.con
    End Function
    'ConnectionString
    Public Function GetConnectionString() As String
        If Trim(Me.filepath) = "" Then Return ""
        'Check for File Format
        Dim fi As New FileInfo(Me.filepath)
        If fi.Extension.Equals(".xls") Then
            ' For Excel Below 2007 Format
            Return String.Format(Me.excelObject, "Ace", "12.0", Me.filepath, "12.0")
        ElseIf fi.Extension.Equals(".xlsx") Then
            ' For Excel 2007 File  Format
            Return String.Format(Me.excelObject, "Ace", "12.0", Me.filepath, "12.0")
        End If
        Return ""
    End Function

    ' Reads the Schema Information
    Public Function GetSchema() As DataTable
        Dim dtSchema As DataTable = Nothing

        If Me.Connection.State <> ConnectionState.Open Then
            Me.Connection.Open()
        End If
        dtSchema = Me.Connection.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, New Object() {Nothing, Nothing, Nothing, "TABLE"})
        Me.Connection.Close()
        Me.con.Close()
        Return dtSchema
    End Function

    'Reads table and returns the DataTable
    Public Function ReadTable(ByVal tableName As String) As DataTable
        Return Me.ReadTable(tableName, "")
    End Function

    Public Function ReadTable(ByVal tableName As String, ByVal criteria As String) As DataTable
        Dim resultTable As DataTable = Nothing
        Try
            If Me.Connection.State <> ConnectionState.Open Then Me.Connection.Open()

            Dim cmdText As String = "Select * from [{0}]"
            If Not String.IsNullOrEmpty(criteria) Then
                cmdText += " Where " & criteria
            End If
            Dim cmd As New OleDbCommand(String.Format(cmdText, tableName))
            cmd.Connection = Me.Connection
            Dim adpt As New OleDbDataAdapter(cmd)
            Dim ds As New DataSet()
            adpt.Fill(ds, tableName)
            If ds.Tables.Count = 1 Then
                Return ds.Tables(0)
                Me.Connection.Close()
                Me.con.Close()
            Else
                Return Nothing
            End If
        Catch
            Return Nothing
            Me.Connection.Close()
            Me.con.Close()
        End Try
    End Function
End Class
