Option Strict On
Option Explicit On

Imports System.Data

''' <summary>
''' Everything the Cashier and Preparation screens need: which orders are
''' waiting to be paid, which paid orders are waiting to be prepared, and the
''' status transitions between Submitted -> Preparing -> Ready -> Served.
'''
''' Important invariant enforced here: the Preparation queue only ever
''' includes orders where PaymentStatus = 'Paid'. An unpaid order can never
''' appear in it, no matter its Status value.
''' </summary>
Public Class OrderQueueManager

    ''' <summary>Orders waiting for the cashier to collect cash and mark Paid.</summary>
    Public Shared Function GetUnpaidOrders() As DataTable
        Return DatabaseHelper.ExecuteQuery(
            "SELECT [OrderID], [OrderNumber], [OrderDate], [TotalAmount] " &
            "FROM Orders WHERE [PaymentStatus] = @PaymentStatus ORDER BY [OrderDate] ASC",
            DatabaseHelper.Param("@PaymentStatus", "Unpaid"))
    End Function

    ''' <summary>
    ''' Paid orders not yet Served, oldest first (first-in-first-out queue) -
    ''' this is the Preparation screen's queue. Unpaid orders never appear
    ''' here regardless of their Status.
    ''' </summary>
    Public Shared Function GetPrepQueueOrders() As DataTable
        Return DatabaseHelper.ExecuteQuery(
            "SELECT [OrderID], [OrderNumber], [OrderDate], [TotalAmount], [Status] " &
            "FROM Orders WHERE [PaymentStatus] = @PaymentStatus AND [Status] <> @Served " &
            "ORDER BY [OrderDate] ASC",
            DatabaseHelper.Param("@PaymentStatus", "Paid"),
            DatabaseHelper.Param("@Served", "Served"))
    End Function

    ''' <summary>Line items for one order - used by both Cashier and Preparation detail panels.</summary>
    Public Shared Function GetOrderItems(orderId As Integer) As DataTable
        Return DatabaseHelper.ExecuteQuery(
            "SELECT [ProductName], [Size], [AddOns], [UnitPrice], [Quantity] " &
            "FROM OrderDetails WHERE [OrderID] = @OrderID",
            DatabaseHelper.Param("@OrderID", orderId))
    End Function

    ''' <summary>
    ''' Cashier action: marks an order Paid (cash only, per this kiosk's design)
    ''' without changing its workflow Status - it simply becomes visible to the
    ''' Preparation queue afterward, still at whatever Status it already had
    ''' (normally "Submitted").
    ''' </summary>
    Public Shared Sub MarkPaid(orderId As Integer)
        DatabaseHelper.ExecuteNonQuery(
            "UPDATE Orders SET [PaymentStatus] = @PaymentStatus, [PaymentMethod] = @PaymentMethod " &
            "WHERE [OrderID] = @OrderID",
            DatabaseHelper.Param("@PaymentStatus", "Paid"),
            DatabaseHelper.Param("@PaymentMethod", "Cash"),
            DatabaseHelper.Param("@OrderID", orderId))
    End Sub

    ''' <summary>Preparation staff action: advance an order to the given workflow status.</summary>
    Public Shared Sub UpdateOrderStatus(orderId As Integer, newStatus As String)
        DatabaseHelper.ExecuteNonQuery(
            "UPDATE Orders SET [Status] = @Status WHERE [OrderID] = @OrderID",
            DatabaseHelper.Param("@Status", newStatus),
            DatabaseHelper.Param("@OrderID", orderId))
    End Sub

End Class