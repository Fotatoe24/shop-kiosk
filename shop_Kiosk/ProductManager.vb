Option Strict On
Option Explicit On

Imports System.Data

''' <summary>
''' All database operations the admin screen needs for managing products.
''' Column names are bracketed in every statement to avoid any chance of
''' colliding with a Jet SQL reserved word (as "Size" and "Status" did
''' elsewhere in this project).
''' </summary>
Public Class ProductManager

    ''' <summary>
    ''' Returns every product (active and inactive), for the admin grid.
    ''' The kiosk catalog itself only ever queries IsActive = True separately.
    ''' </summary>
    Public Shared Function GetAllProducts() As DataTable
        Return DatabaseHelper.ExecuteQuery(
            "SELECT [ProductID], [ProductName], [Category], [Price], [ImagePath], [IsActive] " &
            "FROM Products ORDER BY [Category], [ProductName]")
    End Function

    Public Shared Function InsertProduct(productName As String, category As String, price As Decimal,
                                          imagePath As String, isActive As Boolean) As Integer
        Return DatabaseHelper.ExecuteInsertAndGetId(
            "INSERT INTO Products ([ProductName], [Category], [Price], [ImagePath], [IsActive]) " &
            "VALUES (@ProductName, @Category, @Price, @ImagePath, @IsActive)",
            DatabaseHelper.Param("@ProductName", productName),
            DatabaseHelper.Param("@Category", category),
            DatabaseHelper.Param("@Price", price),
            DatabaseHelper.Param("@ImagePath", imagePath),
            DatabaseHelper.Param("@IsActive", isActive))
    End Function

    Public Shared Sub UpdateProduct(productId As Integer, productName As String, category As String,
                                     price As Decimal, imagePath As String, isActive As Boolean)
        DatabaseHelper.ExecuteNonQuery(
            "UPDATE Products SET [ProductName] = @ProductName, [Category] = @Category, " &
            "[Price] = @Price, [ImagePath] = @ImagePath, [IsActive] = @IsActive " &
            "WHERE [ProductID] = @ProductID",
            DatabaseHelper.Param("@ProductName", productName),
            DatabaseHelper.Param("@Category", category),
            DatabaseHelper.Param("@Price", price),
            DatabaseHelper.Param("@ImagePath", imagePath),
            DatabaseHelper.Param("@IsActive", isActive),
            DatabaseHelper.Param("@ProductID", productId))
    End Sub

    Public Shared Sub SetActive(productId As Integer, isActive As Boolean)
        DatabaseHelper.ExecuteNonQuery(
            "UPDATE Products SET [IsActive] = @IsActive WHERE [ProductID] = @ProductID",
            DatabaseHelper.Param("@IsActive", isActive),
            DatabaseHelper.Param("@ProductID", productId))
    End Sub

    ''' <summary>
    ''' Permanently removes a product. Safe to use even after it's been ordered
    ''' before, because OrderDetails stores its own copy of the product name and
    ''' price at the time of sale - past receipts and order history are
    ''' unaffected. Prefer SetActive(False) for a product you might bring back.
    ''' </summary>
    Public Shared Sub DeleteProduct(productId As Integer)
        DatabaseHelper.ExecuteNonQuery(
            "DELETE FROM Products WHERE [ProductID] = @ProductID",
            DatabaseHelper.Param("@ProductID", productId))
    End Sub

End Class