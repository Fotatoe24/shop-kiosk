Option Strict On
Option Explicit On

''' <summary>
''' Represents a single product record from the Products table.
''' </summary>
Public Class Product

    Public Property ProductID As Integer
    Public Property ProductName As String
    Public Property Category As String
    Public Property Price As Decimal
    Public Property ImagePath As String
    Public Property IsActive As Boolean

    Public Sub New()
        ProductName = String.Empty
        Category = String.Empty
        ImagePath = String.Empty
        IsActive = True
    End Sub

    Public Sub New(productID As Integer, productName As String, category As String,
                   price As Decimal, imagePath As String, isActive As Boolean)
        Me.ProductID = productID
        Me.ProductName = productName
        Me.Category = category
        Me.Price = price
        Me.ImagePath = imagePath
        Me.IsActive = isActive
    End Sub

    Public Overrides Function ToString() As String
        Return ProductName
    End Function

End Class