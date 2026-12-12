Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Text

''' <summary>
''' Shows a simple, printable-looking receipt for a past order - used by
''' Order History (and Cashier/Preparation, if they want to show a full
''' breakdown) to review what was ordered, its total, and its current
''' payment/workflow status.
''' </summary>
Public Class ReceiptForm
    Inherits Form

    Private Const ReceiptWidth As Integer = 34

    Public Sub New(receipt As OrderReceipt, Optional closeButtonText As String = "Close")
        BuildUi(receipt, closeButtonText)
    End Sub

    Private Sub BuildUi(receipt As OrderReceipt, closeButtonText As String)
        Me.Text = "Order Receipt"
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 420
        Me.Height = 600
        Me.BackColor = BrandCream

        Dim txtReceipt As New TextBox() With {
            .Multiline = True,
            .ReadOnly = True,
            .ScrollBars = ScrollBars.Vertical,
            .Font = New Font("Consolas", 11.0!),
            .Location = New Point(15, 15),
            .Width = 380,
            .Height = 460,
            .Text = BuildReceiptText(receipt),
            .BackColor = Color.White
        }

        Dim btnDone As New Button() With {
            .Text = closeButtonText,
            .Location = New Point(15, 485),
            .Width = 380,
            .Height = 55,
            .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnDone)
        AddHandler btnDone.Click, Sub()
                                      Me.DialogResult = DialogResult.OK
                                      Me.Close()
                                  End Sub

        Me.Controls.Add(txtReceipt)
        Me.Controls.Add(btnDone)
        Me.AcceptButton = btnDone
    End Sub

    ''' <summary>
    ''' Formats the receipt as fixed-width monospace text, similar to a printed
    ''' till receipt: header, order info, one block per item, then the total.
    ''' </summary>
    Private Function BuildReceiptText(receipt As OrderReceipt) As String
        Dim sb As New StringBuilder()
        Dim divider As String = New String("-"c, ReceiptWidth)

        sb.AppendLine(CenterText("LOCA DE MOCHA", ReceiptWidth))
        sb.AppendLine(divider)
        sb.AppendLine("Order #: " & receipt.OrderNumber)
        sb.AppendLine("Date: " & receipt.OrderDate.ToString("MM/dd/yyyy hh:mm tt"))
        If Not String.IsNullOrWhiteSpace(receipt.PaymentStatus) Then
            sb.AppendLine("Payment: " & receipt.PaymentStatus)
        End If
        If Not String.IsNullOrWhiteSpace(receipt.OrderStatus) Then
            sb.AppendLine("Status: " & receipt.OrderStatus)
        End If
        sb.AppendLine(divider)

        For Each item As CartItem In receipt.Items
            sb.AppendLine(item.ProductName & " (" & item.Size & ")")

            If Not String.IsNullOrWhiteSpace(item.AddOns) Then
                sb.AppendLine("  + " & item.AddOns)
            End If

            Dim qtyLine As String = "  " & item.Quantity.ToString() & " x " & item.UnitPrice.ToString("N2")
            sb.AppendLine(PadTwoColumns(qtyLine, item.LineTotal.ToString("N2")))
            sb.AppendLine()
        Next

        sb.AppendLine(divider)
        sb.AppendLine(PadTwoColumns("TOTAL", receipt.Total.ToString("N2")))
        sb.AppendLine(divider)
        sb.AppendLine()
        sb.AppendLine(CenterText("Thank you!", ReceiptWidth))

        Return sb.ToString()
    End Function

    Private Function PadTwoColumns(leftText As String, rightText As String) As String
        Dim spaces As Integer = ReceiptWidth - leftText.Length - rightText.Length
        If spaces < 1 Then spaces = 1
        Return leftText & New String(" "c, spaces) & rightText
    End Function

    Private Function CenterText(text As String, width As Integer) As String
        If text.Length >= width Then Return text
        Dim leftPad As Integer = (width - text.Length) \ 2
        Return New String(" "c, leftPad) & text
    End Function

End Class