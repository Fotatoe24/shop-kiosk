Option Strict On
Option Explicit On

''' <summary>
''' Holds the current order's cart items in memory for the duration of one
''' transaction. Not persisted - Phase 4 (checkout) is what writes to Orders/
''' OrderDetails and then calls Clear().
''' </summary>
Public Class CartManager

    Private Shared _items As New List(Of CartItem)

    Public Shared ReadOnly Property Items As List(Of CartItem)
        Get
            Return _items
        End Get
    End Property

    ''' <summary>
    ''' Adds an item to the cart. If a line with the same product, size, and
    ''' add-ons already exists, its quantity is increased instead of creating
    ''' a duplicate row.
    ''' </summary>
    Public Shared Sub AddItem(newItem As CartItem)
        Dim existing As CartItem = _items.Find(
            Function(i) i.ProductID = newItem.ProductID AndAlso
                        i.Size = newItem.Size AndAlso
                        i.AddOns = newItem.AddOns)

        If existing IsNot Nothing Then
            existing.Quantity += newItem.Quantity
        Else
            _items.Add(newItem)
        End If
    End Sub

    Public Shared Sub RemoveAt(index As Integer)
        If index >= 0 AndAlso index < _items.Count Then
            _items.RemoveAt(index)
        End If
    End Sub

    ''' <summary>
    ''' Sets a line's quantity directly. A quantity of 0 or less removes the line.
    ''' </summary>
    Public Shared Sub UpdateQuantity(index As Integer, newQuantity As Integer)
        If index < 0 OrElse index >= _items.Count Then Exit Sub

        If newQuantity <= 0 Then
            _items.RemoveAt(index)
        Else
            _items(index).Quantity = newQuantity
        End If
    End Sub

    Public Shared Function GetTotal() As Decimal
        Dim total As Decimal = 0D
        For Each item As CartItem In _items
            total += item.LineTotal
        Next
        Return total
    End Function

    Public Shared Function GetItemCount() As Integer
        Dim count As Integer = 0
        For Each item As CartItem In _items
            count += item.Quantity
        Next
        Return count
    End Function

    Public Shared Sub Clear()
        _items.Clear()
    End Sub

End Class