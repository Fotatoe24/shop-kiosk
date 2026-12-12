' Option Strict is OFF in this file only, because ADOX is used via late binding
' (CreateObject) so the project does not need a COM reference added manually.
' Every other file in the project keeps Option Strict On.
Option Strict Off
Option Explicit On

Imports System.IO

''' <summary>
''' Creates LocaDeMocha.mdb and its tables the first time the application runs.
''' Call DatabaseInitializer.EnsureDatabaseExists() once at startup (e.g. in
''' Sub Main or the splash/first form's Load event) before any other database call.
'''
''' Self-healing: checks each table (and, for Orders, each column) individually
''' rather than just checking whether the .mdb file exists, so an interrupted
''' first run, or an older database from before a schema change, repairs/
''' upgrades itself on the next launch instead of needing manual cleanup.
'''
''' Orders.[Status] doubles as the order's workflow status (Submitted /
''' Preparing / Ready / Served) - the column was originally just called
''' "Status" before the Cashier/Preparation workflow existed, so it's reused
''' rather than renamed to avoid an extra migration step.
''' </summary>
Public Class DatabaseInitializer

    Private Shared ReadOnly ConnString As String =
        "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DatabaseHelper.DbFilePath & ";"

    Public Shared Sub EnsureDatabaseExists()
        Dim isNewFile As Boolean = Not File.Exists(DatabaseHelper.DbFilePath)

        If isNewFile Then
            CreateDatabaseFile()
        End If

        Dim catalog As Object = CreateObject("ADOX.Catalog")
        catalog.ActiveConnection = ConnString

        Dim productsCreated As Boolean = EnsureTable(catalog, "Products", AddressOf DefineProductsTable, "ProductID")
        EnsureTable(catalog, "Orders", AddressOf DefineOrdersTable, "OrderID")
        EnsureTable(catalog, "OrderDetails", AddressOf DefineOrderDetailsTable, "OrderDetailID")

        ' Upgrade path: add the Cashier/Preparation workflow columns to an Orders
        ' table that already existed from before this workflow was introduced.
        Dim addedPaymentStatus As Boolean = EnsureColumn(catalog, "Orders", "PaymentStatus", 202, 10)
        Dim addedPaymentMethod As Boolean = EnsureColumn(catalog, "Orders", "PaymentMethod", 202, 20)

        catalog = Nothing

        If productsCreated Then
            SeedSampleProducts()
        End If

        ' Backfill legacy rows so old orders don't vanish from every screen that
        ' now filters by these columns: treat pre-existing orders as already
        ' paid and fully served (they were saved under the old "pay at kiosk,
        ' instant receipt" flow).
        If addedPaymentStatus Then
            DatabaseHelper.ExecuteNonQuery(
                "UPDATE Orders SET [PaymentStatus] = @Status WHERE [PaymentStatus] IS NULL",
                DatabaseHelper.Param("@Status", "Paid"))
        End If
        If addedPaymentMethod Then
            DatabaseHelper.ExecuteNonQuery(
                "UPDATE Orders SET [PaymentMethod] = @Method WHERE [PaymentMethod] IS NULL",
                DatabaseHelper.Param("@Method", "Cash"))
        End If
        ' Idempotent regardless of whether the columns were just added - safe to
        ' run every startup, since after the first pass there's nothing left
        ' with the old "Completed" value to match.
        DatabaseHelper.ExecuteNonQuery(
            "UPDATE Orders SET [Status] = @New WHERE [Status] = @Old",
            DatabaseHelper.Param("@New", "Served"),
            DatabaseHelper.Param("@Old", "Completed"))
    End Sub

    Private Shared Sub CreateDatabaseFile()
        Dim catalog As Object = CreateObject("ADOX.Catalog")
        catalog.Create(ConnString)
        catalog = Nothing
    End Sub

    ''' <summary>
    ''' Creates the named table (via the supplied "define columns" delegate) and
    ''' promotes its primary key column to AutoNumber, but only if the table
    ''' doesn't already exist. Returns True if it actually created the table.
    ''' </summary>
    Private Shared Function EnsureTable(catalog As Object, tableName As String,
                                         defineColumns As Action(Of Object), pkColumn As String) As Boolean
        If TableExists(catalog, tableName) Then
            Return False
        End If

        Dim table As Object = CreateObject("ADOX.Table")
        table.Name = tableName
        defineColumns(table)
        catalog.Tables.Append(table)
        MakeAutoNumberPrimaryKey(catalog, tableName, pkColumn)

        Return True
    End Function

    Private Shared Function TableExists(catalog As Object, tableName As String) As Boolean
        For Each tbl As Object In catalog.Tables
            If String.Equals(CStr(tbl.Name), tableName, StringComparison.OrdinalIgnoreCase) Then
                Return True
            End If
        Next
        Return False
    End Function

    ''' <summary>
    ''' Adds a column to an existing table if it isn't already there. Used to
    ''' upgrade an Orders table that was created before the Cashier/Preparation
    ''' workflow existed. Returns True if it actually added the column, so the
    ''' caller knows whether a one-time backfill of existing rows is needed.
    ''' </summary>
    Private Shared Function EnsureColumn(catalog As Object, tableName As String, columnName As String,
                                          adoxTypeCode As Integer, Optional definedSize As Integer = 0) As Boolean
        Dim table As Object = Nothing
        For Each t As Object In catalog.Tables
            If String.Equals(CStr(t.Name), tableName, StringComparison.OrdinalIgnoreCase) Then
                table = t
                Exit For
            End If
        Next
        If table Is Nothing Then Return False

        For Each c As Object In table.Columns
            If String.Equals(CStr(c.Name), columnName, StringComparison.OrdinalIgnoreCase) Then
                Return False ' already exists - nothing to do
            End If
        Next

        Dim column As Object = CreateObject("ADOX.Column")
        column.Name = columnName
        column.Type = adoxTypeCode
        If definedSize > 0 Then column.DefinedSize = definedSize
        table.Columns.Append(column)

        Return True
    End Function

    ' ---------------- Table column definitions ----------------
    ' Type codes used: 3 = adInteger, 6 = adCurrency, 7 = adDate,
    ' 11 = adBoolean, 202 = adVarWChar (Unicode text - required by Jet/ACE).

    Private Shared Sub DefineProductsTable(table As Object)
        table.Columns.Append("ProductID", 3) ' promoted to AutoNumber below
        table.Columns.Append("ProductName", 202, 100)
        table.Columns.Append("Category", 202, 50)
        table.Columns.Append("Price", 6)
        table.Columns.Append("ImagePath", 202, 255)
        table.Columns.Append("IsActive", 11)
    End Sub

    Private Shared Sub DefineOrdersTable(table As Object)
        table.Columns.Append("OrderID", 3) ' promoted to AutoNumber below
        table.Columns.Append("OrderNumber", 202, 20)
        table.Columns.Append("OrderDate", 7)
        table.Columns.Append("TotalAmount", 6)
        table.Columns.Append("Status", 202, 20)         ' order workflow: Submitted/Preparing/Ready/Served
        table.Columns.Append("PaymentStatus", 202, 10)  ' Unpaid/Paid
        table.Columns.Append("PaymentMethod", 202, 20)  ' blank until paid, then "Cash" (cash-only kiosk)
    End Sub

    Private Shared Sub DefineOrderDetailsTable(table As Object)
        table.Columns.Append("OrderDetailID", 3) ' promoted to AutoNumber below
        table.Columns.Append("OrderID", 3)
        table.Columns.Append("ProductID", 3)
        table.Columns.Append("ProductName", 202, 100)  ' snapshot of name at time of sale
        table.Columns.Append("Size", 202, 20)
        table.Columns.Append("AddOns", 202, 200)
        table.Columns.Append("UnitPrice", 6)             ' snapshot of price at time of sale
        table.Columns.Append("Quantity", 3)
    End Sub

    ''' <summary>
    ''' ADOX doesn't expose AutoNumber directly via Columns.Append, so the column
    ''' is created as a normal integer and then promoted to AutoNumber + Primary Key
    ''' via a direct SQL statement (Access supports this through Jet SQL DDL).
    ''' </summary>
    Private Shared Sub MakeAutoNumberPrimaryKey(catalog As Object, tableName As String, columnName As String)
        Dim conn As Object = catalog.ActiveConnection
        Dim sql As String = "ALTER TABLE [" & tableName & "] ALTER COLUMN [" & columnName & "] COUNTER"
        conn.Execute(sql)

        Dim pkSql As String = "ALTER TABLE [" & tableName & "] ADD CONSTRAINT PK_" & tableName &
                               " PRIMARY KEY ([" & columnName & "])"
        conn.Execute(pkSql)
    End Sub

    ''' <summary>
    ''' Adds a few starter products so the catalog isn't empty on first launch.
    ''' Safe to delete/edit later through the admin screen (Phase 5).
    ''' </summary>
    Private Shared Sub SeedSampleProducts()
        InsertProduct("Espresso", "Coffee", 89D, "")
        InsertProduct("Cappuccino", "Coffee", 109D, "")
        InsertProduct("Caramel Macchiato", "Coffee", 129D, "")
        InsertProduct("Iced Mocha", "Coffee", 129D, "")
        InsertProduct("Matcha Latte", "Non-Coffee", 119D, "")
        InsertProduct("Croissant", "Pastry", 79D, "")
    End Sub

    Private Shared Sub InsertProduct(name As String, category As String, price As Decimal, imagePath As String)
        Dim sql As String = "INSERT INTO Products (ProductName, Category, Price, ImagePath, IsActive) " &
                             "VALUES (@ProductName, @Category, @Price, @ImagePath, @IsActive)"

        DatabaseHelper.ExecuteNonQuery(sql,
            DatabaseHelper.Param("@ProductName", name),
            DatabaseHelper.Param("@Category", category),
            DatabaseHelper.Param("@Price", price),
            DatabaseHelper.Param("@ImagePath", imagePath),
            DatabaseHelper.Param("@IsActive", True))
    End Sub

End Class