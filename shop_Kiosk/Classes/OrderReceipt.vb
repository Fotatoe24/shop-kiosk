Option Strict On
Option Explicit On

''' <summary>
''' Snapshot of an order, built either right after it's saved (for the initial
''' ticket) or reconstructed from the database (for History/Cashier/Prep), so
''' the receipt/ticket screen doesn't need to re-query anything itself.
''' </summary>
Public Class OrderReceipt

    Public Property OrderNumber As String
    Public Property OrderDate As DateTime
    Public Property Items As List(Of CartItem)
    Public Property Total As Decimal

    ''' <summary>"Unpaid" or "Paid". Empty when not loaded/relevant.</summary>
    Public Property PaymentStatus As String

    ''' <summary>"Submitted" / "Preparing" / "Ready" / "Served". Empty when not loaded/relevant.</summary>
    Public Property OrderStatus As String

    Public Sub New()
        OrderNumber = String.Empty
        Items = New List(Of CartItem)
        PaymentStatus = String.Empty
        OrderStatus = String.Empty
    End Sub

End Class