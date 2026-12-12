Option Strict On
Option Explicit On

''' <summary>
''' Handles turning a submitted cart into saved Orders/OrderDetails rows.
''' Orders are saved as PaymentStatus="Unpaid", Status(OrderStatus)="Submitted"
''' - no money changes hands at the kiosk. The Cashier screen (see
''' OrderQueueManager.MarkPaid) is what marks an order Paid, at which point it
''' becomes visible to the Preparation queue.
''' </summary>
Public Class OrderManager

    ''' <summary>
    ''' Saves the given cart items as a new, unpaid order and returns a ticket
    ''' snapshot (order/queue number, items, total) for the kiosk to display.
    ''' Does NOT clear the cart itself - the caller decides when to do that.
    ''' </summary>
    Public Shared Function SaveOrder(items As List(Of CartItem)) As OrderReceipt
        Dim orderNumber As String = GenerateQueueNumber()
        Dim orderDate As DateTime = DateTime.Now

        Dim total As Decimal = 0D
        For Each item As CartItem In items
            total += item.LineTotal
        Next

        Dim orderId As Integer = DatabaseHelper.ExecuteInsertAndGetId(
            "INSERT INTO Orders ([OrderNumber], [OrderDate], [TotalAmount], [Status], [PaymentStatus], [PaymentMethod]) " &
            "VALUES (@OrderNumber, @OrderDate, @TotalAmount, @Status, @PaymentStatus, @PaymentMethod)",
            DatabaseHelper.Param("@OrderNumber", orderNumber),
            DatabaseHelper.Param("@OrderDate", orderDate),
            DatabaseHelper.Param("@TotalAmount", total),
            DatabaseHelper.Param("@Status", "Submitted"),
            DatabaseHelper.Param("@PaymentStatus", "Unpaid"),
            DatabaseHelper.Param("@PaymentMethod", ""))

        For Each item As CartItem In items
            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO OrderDetails ([OrderID], [ProductID], [ProductName], [Size], [AddOns], [UnitPrice], [Quantity]) " &
                "VALUES (@OrderID, @ProductID, @ProductName, @Size, @AddOns, @UnitPrice, @Quantity)",
                DatabaseHelper.Param("@OrderID", orderId),
                DatabaseHelper.Param("@ProductID", item.ProductID),
                DatabaseHelper.Param("@ProductName", item.ProductName),
                DatabaseHelper.Param("@Size", item.Size),
                DatabaseHelper.Param("@AddOns", item.AddOns),
                DatabaseHelper.Param("@UnitPrice", item.UnitPrice),
                DatabaseHelper.Param("@Quantity", item.Quantity))
        Next

        Return New OrderReceipt() With {
            .OrderNumber = orderNumber,
            .OrderDate = orderDate,
            .Items = items,
            .Total = total,
            .PaymentStatus = "Unpaid",
            .OrderStatus = "Submitted"
        }
    End Function

    ''' <summary>
    ''' Builds a short, customer-friendly queue number: "Q" plus today's order
    ''' count so far, e.g. "Q001", "Q002". Resets naturally each day since it's
    ''' based on a same-day count. Good enough for a single offline kiosk -
    ''' if two orders land in the exact same instant the count could in theory
    ''' repeat, but that's not a realistic risk for one till taking orders
    ''' one at a time.
    ''' </summary>
    Private Shared Function GenerateQueueNumber() As String
        Dim countToday As Object = DatabaseHelper.ExecuteScalar(
            "SELECT COUNT(*) FROM Orders WHERE [OrderDate] >= @StartOfToday",
            DatabaseHelper.Param("@StartOfToday", DateTime.Today))

        Dim nextNumber As Integer = Convert.ToInt32(countToday) + 1
        Return "Q" & nextNumber.ToString("000")
    End Function

End Class