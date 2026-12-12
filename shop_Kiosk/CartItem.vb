Option Strict On
Option Explicit On

''' <summary>
''' Represents one line item in the shopping cart before checkout.
''' Kept separate from Product so we can freeze the price and size/add-ons
''' at the moment the item is added, independent of later product edits.
''' </summary>
Public Class CartItem

    Public Property ProductID As Integer
    Public Property ProductName As String
    Public Property Size As String          ' e.g. "Small", "Medium", "Large"
    Public Property AddOns As String         ' e.g. "Extra Shot, Whipped Cream" (comma separated, kept simple)
    Public Property UnitPrice As Decimal     ' price INCLUDING size/add-on adjustments
    Public Property Quantity As Integer

    Public ReadOnly Property LineTotal As Decimal
        Get
            Return UnitPrice * Quantity
        End Get
    End Property

    Public Sub New()
        ProductName = String.Empty
        Size = String.Empty
        AddOns = String.Empty
        Quantity = 1
    End Sub

    Public Sub New(productID As Integer, productName As String, size As String,
                   addOns As String, unitPrice As Decimal, quantity As Integer)
        Me.ProductID = productID
        Me.ProductName = productName
        Me.Size = size
        Me.AddOns = addOns
        Me.UnitPrice = unitPrice
        Me.Quantity = quantity
    End Sub

End Class