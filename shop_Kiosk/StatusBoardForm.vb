Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

''' <summary>
''' Customer-facing status board, meant for a TV or monitor customers can see
''' while they wait (not a staff work screen). Shows two columns: queue
''' numbers currently being prepared, and queue numbers ready to collect.
''' Only ever shows PAID orders (via OrderQueueManager.GetPrepQueueOrders,
''' the same query Preparation uses) and never shows Served ones - once
''' staff mark an order Served on the Preparation screen, it drops off here
''' automatically on the next refresh.
'''
''' Runs borderless/fullscreen like a real signage board. Press Esc to exit
''' back to the kiosk.
''' </summary>
Public Class StatusBoardForm
    Inherits Form

    Private flpPreparing As FlowLayoutPanel
    Private flpReady As FlowLayoutPanel
    Private refreshTimer As Timer

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub StatusBoardForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshBoard()
    End Sub

    Private Sub StatusBoardForm_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        refreshTimer.Stop()
        refreshTimer.Dispose()
    End Sub

    Private Sub BuildUi()
        Me.Text = "LOCA DE MOCHA — Order Status"
        Me.FormBorderStyle = FormBorderStyle.None
        Me.WindowState = FormWindowState.Maximized
        Me.BackColor = BrandDark
        Me.KeyPreview = True
        AddHandler Me.KeyDown, Sub(sender As Object, e As KeyEventArgs)
                                   If e.KeyCode = Keys.Escape Then Me.Close()
                               End Sub

        Dim lblTitle As New Label() With {
            .Text = "LOCA DE MOCHA — Order Status",
            .Dock = DockStyle.Top,
            .Height = 90,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 30.0!, FontStyle.Bold),
            .ForeColor = Color.White,
            .BackColor = BrandDark
        }

        ' ---- Left column: Preparing ----
        Dim pnlPreparing As New Panel() With {
            .Dock = DockStyle.Left,
            .Width = 640,
            .BackColor = BrandDark
        }

        Dim lblPreparingHeader As New Label() With {
            .Text = "PREPARING...",
            .Dock = DockStyle.Top,
            .Height = 80,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 24.0!, FontStyle.Bold),
            .ForeColor = Color.White,
            .BackColor = BrandPrimary
        }

        flpPreparing = New FlowLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.TopDown,
            .WrapContents = True,
            .AutoScroll = True,
            .Padding = New Padding(20),
            .BackColor = BrandDark
        }

        pnlPreparing.Controls.Add(flpPreparing)
        pnlPreparing.Controls.Add(lblPreparingHeader)

        ' ---- Right: Please Collect ----
        Dim pnlReady As New Panel() With {
            .Dock = DockStyle.Fill,
            .BackColor = BrandDark
        }

        Dim lblReadyHeader As New Label() With {
            .Text = "PLEASE COLLECT",
            .Dock = DockStyle.Top,
            .Height = 80,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 24.0!, FontStyle.Bold),
            .ForeColor = Color.White,
            .BackColor = Color.FromArgb(46, 125, 50) ' distinct "ready" green, separate from the brand palette on purpose
        }

        flpReady = New FlowLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.TopDown,
            .WrapContents = True,
            .AutoScroll = True,
            .Padding = New Padding(20),
            .BackColor = BrandDark
        }

        pnlReady.Controls.Add(flpReady)
        pnlReady.Controls.Add(lblReadyHeader)

        Me.Controls.Add(pnlReady)
        Me.Controls.Add(pnlPreparing)
        Me.Controls.Add(lblTitle)

        refreshTimer = New Timer() With {.Interval = 3000}
        AddHandler refreshTimer.Tick, Sub() RefreshBoard()
        refreshTimer.Start()
    End Sub

    Private Sub RefreshBoard()
        flpPreparing.Controls.Clear()
        flpReady.Controls.Clear()

        Dim table As DataTable = OrderQueueManager.GetPrepQueueOrders() ' Paid, not-yet-Served, oldest first

        For Each row As DataRow In table.Rows
            Dim orderNumber As String = row("OrderNumber").ToString()
            Dim status As String = row("Status").ToString()

            If status = "Ready" Then
                flpReady.Controls.Add(MakeNumberLabel(orderNumber, Color.FromArgb(129, 199, 132)))
            Else ' Submitted or Preparing both read as "being worked on" to the customer
                flpPreparing.Controls.Add(MakeNumberLabel(orderNumber, Color.White))
            End If
        Next

        If flpPreparing.Controls.Count = 0 Then
            flpPreparing.Controls.Add(MakeEmptyLabel("No orders in progress"))
        End If
        If flpReady.Controls.Count = 0 Then
            flpReady.Controls.Add(MakeEmptyLabel("—"))
        End If
    End Sub

    Private Function MakeNumberLabel(orderNumber As String, textColor As Color) As Label
        Return New Label() With {
            .Text = orderNumber,
            .AutoSize = True,
            .Font = New Font("Segoe UI", 44.0!, FontStyle.Bold),
            .ForeColor = textColor,
            .Margin = New Padding(15)
        }
    End Function

    Private Function MakeEmptyLabel(text As String) As Label
        Return New Label() With {
            .Text = text,
            .AutoSize = True,
            .Font = New Font("Segoe UI", 16.0!, FontStyle.Italic),
            .ForeColor = Color.Gainsboro,
            .Margin = New Padding(15)
        }
    End Function

End Class