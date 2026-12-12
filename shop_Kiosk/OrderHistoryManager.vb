Option Strict On
Option Explicit On

Imports System.Data

''' <summary>
''' Read-only queries for the Order History screen. Column names are
''' bracketed throughout, same precaution as ProductManager/OrderManager.
''' </summary>
Public Class OrderHistoryManager

    ''' <summary>
    ''' Returns saved orders, newest first. Pass todayOnly:=True to restrict
    ''' to orders placed since midnight today.
    ''' </summary>
    Public Shared Function GetOrders(todayOnly As Boolean) As DataTable
        If todayOnly Then
            Return DatabaseHelper.ExecuteQuery(
                "SELECT [OrderID], [OrderNumber], [OrderDate], [TotalAmount], [Status], [PaymentStatus] " &
                "FROM Orders WHERE [OrderDate] >= @StartOfToday ORDER BY [OrderDate] DESC",
                DatabaseHelper.Param("@StartOfToday", DateTime.Today))
        Else
            Return DatabaseHelper.ExecuteQuery(
                "SELECT [OrderID], [OrderNumber], [OrderDate], [TotalAmount], [Status], [PaymentStatus] " &
                "FROM Orders ORDER BY [OrderDate] DESC")
        End If
    End Function

    Public Shared Function GetTodayTotal() As Decimal
        Dim result As Object = DatabaseHelper.ExecuteScalar(
            "SELECT SUM([TotalAmount]) FROM Orders WHERE [OrderDate] >= @StartOfToday",
            DatabaseHelper.Param("@StartOfToday", DateTime.Today))

        If result Is Nothing OrElse result Is DBNull.Value Then Return 0D
        Return Convert.ToDecimal(result)
    End Function

    Public Shared Function GetTodayOrderCount() As Integer
        Dim result As Object = DatabaseHelper.ExecuteScalar(
            "SELECT COUNT(*) FROM Orders WHERE [OrderDate] >= @StartOfToday",
            DatabaseHelper.Param("@StartOfToday", DateTime.Today))

        If result Is Nothing OrElse result Is DBNull.Value Then Return 0
        Return Convert.ToInt32(result)
    End Function

    ''' <summary>
    ''' Rebuilds a full OrderReceipt (order info + line items) for a past order
    ''' by its OrderID, so the existing ReceiptForm can display it unchanged.
    ''' </summary>
    Public Shared Function GetOrderReceipt(orderId As Integer) As OrderReceipt
        Dim orderTable As DataTable = DatabaseHelper.ExecuteQuery(
            "SELECT [OrderNumber], [OrderDate], [TotalAmount], [Status], [PaymentStatus] " &
            "FROM Orders WHERE [OrderID] = @OrderID",
            DatabaseHelper.Param("@OrderID", orderId))

        If orderTable.Rows.Count = 0 Then Return Nothing

        Dim orderRow As DataRow = orderTable.Rows(0)

        Dim detailsTable As DataTable = DatabaseHelper.ExecuteQuery(
            "SELECT [ProductID], [ProductName], [Size], [AddOns], [UnitPrice], [Quantity] " &
            "FROM OrderDetails WHERE [OrderID] = @OrderID",
            DatabaseHelper.Param("@OrderID", orderId))

        Dim items As New List(Of CartItem)
        For Each row As DataRow In detailsTable.Rows
            items.Add(New CartItem(
                Convert.ToInt32(row("ProductID")),
                row("ProductName").ToString(),
                row("Size").ToString(),
                row("AddOns").ToString(),
                Convert.ToDecimal(row("UnitPrice")),
                Convert.ToInt32(row("Quantity"))))
        Next

        Return New OrderReceipt() With {
            .OrderNumber = orderRow("OrderNumber").ToString(),
            .OrderDate = Convert.ToDateTime(orderRow("OrderDate")),
            .Items = items,
            .Total = Convert.ToDecimal(orderRow("TotalAmount")),
            .OrderStatus = orderRow("Status").ToString(),
            .PaymentStatus = orderRow("PaymentStatus").ToString()
        }
    End Function

End Class