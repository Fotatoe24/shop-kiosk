Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

''' <summary>
''' Browse past orders. Reached from the admin screen (password-gated, since
''' order totals are business-sensitive). Toggle between "Today" and "All
''' Orders", and double-click (or use View Receipt) to see any order's
''' full receipt again, reusing ReceiptForm.
''' </summary>
Public Class OrderHistoryForm
    Inherits Form

    Private dgvOrders As DataGridView
    Private lblSummary As Label
    Private showTodayOnly As Boolean = True
    Private btnToday As Button
    Private btnAll As Button

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub OrderHistoryForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshGrid()
    End Sub

    Private Sub BuildUi()

        Me.WindowState = FormWindowState.Maximized
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = Color.White
        Me.ControlBox = False

        Dim lblTitle As New Label() With {
            .Text = "Order History",
            .Dock = DockStyle.Top,
            .Height = 55,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 18.0!, FontStyle.Bold),
            .ForeColor = BrandDark,
            .BackColor = BrandCream
        }

        Dim pnlSummary As New Panel() With {
            .Dock = DockStyle.Top,
            .Height = 60,
            .BackColor = BrandLightTan
        }

        lblSummary = New Label() With {
            .Location = New Point(15, 15),
            .Width = 500,
            .Height = 30,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }
        pnlSummary.Controls.Add(lblSummary)

        Dim pnlFilter As New FlowLayoutPanel() With {
            .Dock = DockStyle.Top,
            .Height = 60,
            .Padding = New Padding(15, 10, 15, 10),
            .BackColor = Color.White
        }

        btnToday = New Button() With {.Text = "Today", .Width = 140, .Height = 40, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        AddHandler btnToday.Click, Sub()
                                       showTodayOnly = True
                                       RefreshGrid()
                                   End Sub

        btnAll = New Button() With {.Text = "All Orders", .Width = 140, .Height = 40, .Font = New Font("Segoe UI", 11.0!)}
        AddHandler btnAll.Click, Sub()
                                     showTodayOnly = False
                                     RefreshGrid()
                                 End Sub

        pnlFilter.Controls.AddRange({btnToday, btnAll})

        Dim pnlButtons As New FlowLayoutPanel() With {
            .Dock = DockStyle.Bottom,
            .Height = 80,
            .Padding = New Padding(15),
            .BackColor = BrandLightTan
        }

        Dim btnViewReceipt As New Button() With {.Text = "View Receipt", .Width = 170, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StyleSecondaryButton(btnViewReceipt)
        AddHandler btnViewReceipt.Click, AddressOf BtnViewReceipt_Click

        Dim btnClose As New Button() With {
            .Text = "Back to Admin",
            .Width = 170,
            .Height = 50,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnClose)
        AddHandler btnClose.Click, Sub() Me.Close()

        pnlButtons.Controls.AddRange({btnViewReceipt, btnClose})

        dgvOrders = New DataGridView() With {
            .Dock = DockStyle.Fill,
            .ReadOnly = True,
            .AllowUserToAddRows = False,
            .AllowUserToDeleteRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .Font = New Font("Segoe UI", 11.0!),
            .RowTemplate = New DataGridViewRow() With {.Height = 36},
            .BackgroundColor = Color.White,
            .BorderStyle = BorderStyle.None,
            .GridColor = BrandTan
        }
        dgvOrders.EnableHeadersVisualStyles = False
        dgvOrders.ColumnHeadersDefaultCellStyle.BackColor = BrandPrimary
        dgvOrders.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgvOrders.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        dgvOrders.ColumnHeadersHeight = 40
        dgvOrders.DefaultCellStyle.SelectionBackColor = BrandTanHover
        dgvOrders.DefaultCellStyle.SelectionForeColor = BrandDark
        dgvOrders.AlternatingRowsDefaultCellStyle.BackColor = BrandCream
        AddHandler dgvOrders.CellDoubleClick, AddressOf DgvOrders_CellDoubleClick

        Me.Controls.Add(dgvOrders)
        Me.Controls.Add(pnlButtons)
        Me.Controls.Add(pnlFilter)
        Me.Controls.Add(pnlSummary)
        Me.Controls.Add(lblTitle)

        UpdateFilterButtonStyles()
    End Sub

    Private Sub UpdateFilterButtonStyles()
        btnToday.BackColor = If(showTodayOnly, BrandPrimary, Color.White)
        btnToday.ForeColor = If(showTodayOnly, Color.White, BrandDark)
        btnAll.BackColor = If(Not showTodayOnly, BrandPrimary, Color.White)
        btnAll.ForeColor = If(Not showTodayOnly, Color.White, BrandDark)
    End Sub

    Private Sub RefreshGrid()
        UpdateFilterButtonStyles()

        Dim table As DataTable = OrderHistoryManager.GetOrders(showTodayOnly)
        dgvOrders.DataSource = table

        If dgvOrders.Columns.Contains("OrderID") Then
            dgvOrders.Columns("OrderID").Visible = False
        End If
        If dgvOrders.Columns.Contains("TotalAmount") Then
            dgvOrders.Columns("TotalAmount").DefaultCellStyle.Format = "N2"
            dgvOrders.Columns("TotalAmount").HeaderText = "Total (₱)"
        End If
        If dgvOrders.Columns.Contains("OrderDate") Then
            dgvOrders.Columns("OrderDate").DefaultCellStyle.Format = "MM/dd/yyyy hh:mm tt"
        End If
        If dgvOrders.Columns.Contains("Status") Then
            dgvOrders.Columns("Status").HeaderText = "Order Status"
        End If
        If dgvOrders.Columns.Contains("PaymentStatus") Then
            dgvOrders.Columns("PaymentStatus").HeaderText = "Payment"
        End If

        lblSummary.Text = "Today: " & OrderHistoryManager.GetTodayOrderCount().ToString() &
                           " order(s) — ₱" & OrderHistoryManager.GetTodayTotal().ToString("N2")
    End Sub

    Private Sub BtnViewReceipt_Click(sender As Object, e As EventArgs)
        ShowReceiptForSelectedRow()
    End Sub

    Private Sub DgvOrders_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex >= 0 Then ShowReceiptForSelectedRow()
    End Sub

    Private Sub ShowReceiptForSelectedRow()
        If dgvOrders.SelectedRows.Count = 0 Then
            MessageBox.Show("Select an order first.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        Dim orderId As Integer = Convert.ToInt32(dgvOrders.SelectedRows(0).Cells("OrderID").Value)
        Dim receipt As OrderReceipt = OrderHistoryManager.GetOrderReceipt(orderId)

        If receipt Is Nothing Then
            MessageBox.Show("Could not load that order.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Using dlg As New ReceiptForm(receipt, "Close")
            dlg.ShowDialog(Me)
        End Using
    End Sub

End Class