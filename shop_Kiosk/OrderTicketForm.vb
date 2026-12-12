Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Text

''' <summary>
''' Shown right after a customer submits an order at the kiosk. No payment has
''' happened yet - this is a "here's your number, go pay" ticket, not a paid
''' receipt. It shows the queue number prominently, followed by an itemized
''' summary and a clear instruction to pay at the cashier.
''' </summary>
Public Class OrderTicketForm
    Inherits Form

    Private Const TicketWidth As Integer = 34

    Public Sub New(receipt As OrderReceipt)
        BuildUi(receipt)
    End Sub

    Private Sub BuildUi(receipt As OrderReceipt)
        Me.Text = "Order Placed"
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 440
        Me.Height = 700
        Me.BackColor = BrandCream

        Dim lblQueueLabel As New Label() With {
            .Text = "YOUR ORDER NUMBER",
            .Location = New Point(20, 10),
            .Width = 380,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim lblQueueNumber As New Label() With {
            .Text = receipt.OrderNumber,
            .Location = New Point(20, 30),
            .Width = 380,
            .Height = 80,
            .AutoSize = False,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 40.0!, FontStyle.Bold),
            .ForeColor = BrandPrimary
        }

        Dim lblInstruction As New Label() With {
            .Text = "Please pay at the cashier counter." & vbCrLf & "Wait for your number to be called.",
            .Location = New Point(20, 115),
            .Width = 380,
            .Height = 50,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Italic),
            .ForeColor = BrandDark
        }

        Dim txtSummary As New TextBox() With {
            .Multiline = True,
            .ReadOnly = True,
            .ScrollBars = ScrollBars.Vertical,
            .Font = New Font("Consolas", 11.0!),
            .Location = New Point(20, 175),
            .Width = 380,
            .Height = 400,
            .Text = BuildTicketText(receipt),
            .BackColor = Color.White
        }

        Dim btnDone As New Button() With {
            .Text = "New Order",
            .Location = New Point(20, 585),
            .Width = 380,
            .Height = 55,
            .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnDone)
        AddHandler btnDone.Click, Sub()
                                      Me.DialogResult = DialogResult.OK
                                      Me.Close()
                                  End Sub

        Me.Controls.Add(txtSummary)
        Me.Controls.Add(lblInstruction)
        Me.Controls.Add(lblQueueNumber)
        Me.Controls.Add(lblQueueLabel)
        Me.Controls.Add(btnDone)
        Me.AcceptButton = btnDone
    End Sub

    Private Function BuildTicketText(receipt As OrderReceipt) As String
        Dim sb As New StringBuilder()
        Dim divider As String = New String("-"c, TicketWidth)

        sb.AppendLine("Date: " & receipt.OrderDate.ToString("MM/dd/yyyy hh:mm tt"))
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
        sb.AppendLine(PadTwoColumns("TOTAL TO PAY", receipt.Total.ToString("N2")))
        sb.AppendLine(divider)

        Return sb.ToString()
    End Function

    Private Function PadTwoColumns(leftText As String, rightText As String) As String
        Dim spaces As Integer = TicketWidth - leftText.Length - rightText.Length
        If spaces < 1 Then spaces = 1
        Return leftText & New String(" "c, spaces) & rightText
    End Function

End Class