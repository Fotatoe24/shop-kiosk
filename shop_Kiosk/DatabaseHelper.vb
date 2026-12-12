Option Strict On
Option Explicit On

Imports System.Data
Imports System.Data.OleDb
Imports System.IO

''' <summary>
''' Central point of contact for all database access.
''' Wraps OleDbConnection and uses parameterized queries everywhere
''' to keep things safe and to avoid manual string concatenation of SQL.
''' </summary>
Public Class DatabaseHelper

    ' Database file lives next to the .exe (in the app's DataDirectory).
    Private Shared ReadOnly DbFileName As String = "LocaDeMocha.mdb"

    Public Shared ReadOnly Property DbFilePath As String
        Get
            Return Path.Combine(AppDomain.CurrentDomain.GetData("DataDirectory").ToString(), DbFileName)
        End Get
    End Property

    Private Shared ReadOnly Property ConnectionString As String
        Get
            Return "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DbFilePath & ";"
            ' If you're on a 64-bit machine without the Jet driver, install the
            ' "Microsoft Access Database Engine" and switch to:
            ' "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & DbFilePath & ";"
        End Get
    End Property

    Private Shared Function GetConnection() As OleDbConnection
        Return New OleDbConnection(ConnectionString)
    End Function

    ''' <summary>
    ''' Runs a SELECT and returns the results as a DataTable.
    ''' </summary>
    Public Shared Function ExecuteQuery(sql As String, ParamArray parameters() As OleDbParameter) As DataTable
        Dim table As New DataTable()

        Using conn As OleDbConnection = GetConnection()
            Using cmd As New OleDbCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                Using adapter As New OleDbDataAdapter(cmd)
                    adapter.Fill(table)
                End Using
            End Using
        End Using

        Return table
    End Function

    ''' <summary>
    ''' Runs an INSERT / UPDATE / DELETE. Returns the number of rows affected.
    ''' </summary>
    Public Shared Function ExecuteNonQuery(sql As String, ParamArray parameters() As OleDbParameter) As Integer
        Using conn As OleDbConnection = GetConnection()
            Using cmd As New OleDbCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                Return cmd.ExecuteNonQuery()
            End Using
        End Using
    End Function

    ''' <summary>
    ''' Runs a query that returns a single value (e.g. COUNT(*), MAX(ID), a computed total).
    ''' </summary>
    Public Shared Function ExecuteScalar(sql As String, ParamArray parameters() As OleDbParameter) As Object
        Using conn As OleDbConnection = GetConnection()
            Using cmd As New OleDbCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                Return cmd.ExecuteScalar()
            End Using
        End Using
    End Function

    ''' <summary>
    ''' Runs an INSERT and returns the newly generated AutoNumber ID (Access-specific trick).
    ''' </summary>
    Public Shared Function ExecuteInsertAndGetId(sql As String, ParamArray parameters() As OleDbParameter) As Integer
        Using conn As OleDbConnection = GetConnection()
            Using cmd As New OleDbCommand(sql, conn)
                If parameters IsNot Nothing Then
                    cmd.Parameters.AddRange(parameters)
                End If

                conn.Open()
                cmd.ExecuteNonQuery()

                cmd.CommandText = "SELECT @@IDENTITY"
                cmd.Parameters.Clear()
                Dim result As Object = cmd.ExecuteScalar()
                Return Convert.ToInt32(result)
            End Using
        End Using
    End Function

    ''' <summary>
    ''' Small helper so calling code reads a bit cleaner:
    ''' DatabaseHelper.Param("@Name", productName)
    '''
    ''' Explicitly sets OleDbType based on the .NET value's type instead of
    ''' letting ADO.NET guess it. Left to its own inference, ADO.NET sometimes
    ''' picks a type that doesn't match the Access column (most commonly:
    ''' System.Decimal gets inferred as OleDbType.Decimal instead of the
    ''' Currency type our Price/TotalAmount/UnitPrice columns actually use),
    ''' which Jet/ACE rejects with "Data type mismatch in criteria expression".
    ''' </summary>
    Public Shared Function Param(name As String, value As Object) As OleDbParameter
        Dim safeValue As Object = If(value, DBNull.Value)
        Dim p As New OleDbParameter(name, safeValue)

        If value IsNot Nothing Then
            Select Case True
                Case TypeOf value Is Decimal
                    p.OleDbType = OleDbType.Currency
                Case TypeOf value Is DateTime
                    p.OleDbType = OleDbType.Date
                Case TypeOf value Is Boolean
                    p.OleDbType = OleDbType.Boolean
                Case TypeOf value Is Integer
                    p.OleDbType = OleDbType.Integer
                Case TypeOf value Is String
                    p.OleDbType = OleDbType.VarWChar
            End Select
        End If

        Return p
    End Function

End Class