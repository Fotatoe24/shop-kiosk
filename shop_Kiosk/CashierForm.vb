Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

''' <summary>
''' Cashier station: shows orders placed at the kiosk that haven't been paid
''' yet, lets the cashier review the items, and marks an order Paid (cash
''' only) once money changes hands. Marking Paid is what makes an order
''' eligible for the Preparation queue - nothing else does.
''' </summary>
Public Class CashierForm
    Inherits Form

    Private dgvUnpaid As DataGridView
    Private dgvItems As DataGridView
    Private lblSelectedOrder As Label
    Private lblSelectedTotal As Label
    Private btnMarkPaid As Button
    Private refreshTimer As Timer

    Private selectedOrderId As Integer = 0

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub CashierForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshUnpaidList()
    End Sub

    Private Sub CashierForm_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        refreshTimer.Stop()
        refreshTimer.Dispose()
    End Sub

    Private Sub BuildUi()
        Me.WindowState = FormWindowState.Maximized
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = Color.White
        Me.ControlBox = False

        Dim lblTitle As New Label() With {
            .Text = "Cashier — Unpaid Orders",
            .Dock = DockStyle.Top,
            .Height = 55,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 18.0!, FontStyle.Bold),
            .ForeColor = BrandDark,
            .BackColor = BrandCream
        }

        Dim pnlButtons As New FlowLayoutPanel() With {
            .Dock = DockStyle.Bottom,
            .Height = 80,
            .Padding = New Padding(15),
            .BackColor = BrandLightTan
        }

        Dim btnHistory As New Button() With {.Text = "Payment History", .Width = 170, .Height = 50, .Font = New Font("Segoe UI", 11.0!)}
        StyleSecondaryButton(btnHistory)
        AddHandler btnHistory.Click, Sub()
                                         Using dlg As New OrderHistoryForm()
                                             dlg.ShowDialog(Me)
                                         End Using
                                     End Sub

        Dim btnBack As New Button() With {.Text = "Back", .Width = 170, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StylePrimaryButton(btnBack)
        AddHandler btnBack.Click, Sub() Me.Close()

        pnlButtons.Controls.AddRange({btnHistory, btnBack})

        ' ---- Left: unpaid orders list ----
        Dim pnlLeft As New Panel() With {
            .Dock = DockStyle.Left,
            .Width = 480,
            .Padding = New Padding(15)
        }

        dgvUnpaid = New DataGridView() With {
            .Dock = DockStyle.Fill,
            .ReadOnly = True,
            .AllowUserToAddRows = False,
            .AllowUserToDeleteRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .Font = New Font("Segoe UI", 12.0!),
            .RowTemplate = New DataGridViewRow() With {.Height = 40},
            .BackgroundColor = Color.White,
            .BorderStyle = BorderStyle.None,
            .GridColor = BrandTan
        }
        dgvUnpaid.EnableHeadersVisualStyles = False
        dgvUnpaid.ColumnHeadersDefaultCellStyle.BackColor = BrandPrimary
        dgvUnpaid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgvUnpaid.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        dgvUnpaid.ColumnHeadersHeight = 40
        dgvUnpaid.DefaultCellStyle.SelectionBackColor = BrandTanHover
        dgvUnpaid.DefaultCellStyle.SelectionForeColor = BrandDark
        dgvUnpaid.AlternatingRowsDefaultCellStyle.BackColor = BrandCream
        AddHandler dgvUnpaid.SelectionChanged, AddressOf DgvUnpaid_SelectionChanged

        pnlLeft.Controls.Add(dgvUnpaid)

        ' ---- Right: selected order detail + Mark Paid ----
        Dim pnlRight As New Panel() With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(15)
        }

        lblSelectedOrder = New Label() With {
            .Text = "Select an order on the left",
            .Dock = DockStyle.Top,
            .Height = 40,
            .Font = New Font("Segoe UI", 15.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        dgvItems = New DataGridView() With {
            .Dock = DockStyle.Fill,
            .ReadOnly = True,
            .AllowUserToAddRows = False,
            .AllowUserToDeleteRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .Font = New Font("Segoe UI", 11.0!),
            .RowTemplate = New DataGridViewRow() With {.Height = 34},
            .BackgroundColor = Color.White,
            .BorderStyle = BorderStyle.None,
            .GridColor = BrandTan
        }
        dgvItems.EnableHeadersVisualStyles = False
        dgvItems.ColumnHeadersDefaultCellStyle.BackColor = BrandTan
        dgvItems.ColumnHeadersDefaultCellStyle.ForeColor = BrandDark
        dgvItems.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)

        Dim pnlBottomRight As New Panel() With {
            .Dock = DockStyle.Bottom,
            .Height = 110
        }

        lblSelectedTotal = New Label() With {
            .Text = "Total: ₱0.00",
            .Dock = DockStyle.Top,
            .Height = 40,
            .Font = New Font("Segoe UI", 16.0!, FontStyle.Bold),
            .ForeColor = BrandPrimary
        }

        btnMarkPaid = New Button() With {
            .Text = "Mark as PAID (Cash)",
            .Dock = DockStyle.Top,
            .Height = 55,
            .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold),
            .Enabled = False
        }
        StylePrimaryButton(btnMarkPaid)
        AddHandler btnMarkPaid.Click, AddressOf BtnMarkPaid_Click

        pnlBottomRight.Controls.Add(btnMarkPaid)
        pnlBottomRight.Controls.Add(lblSelectedTotal)

        pnlRight.Controls.Add(dgvItems)
        pnlRight.Controls.Add(pnlBottomRight)
        pnlRight.Controls.Add(lblSelectedOrder)

        Me.Controls.Add(pnlRight)
        Me.Controls.Add(pnlLeft)
        Me.Controls.Add(pnlButtons)
        Me.Controls.Add(lblTitle)

        refreshTimer = New Timer() With {.Interval = 5000}
        AddHandler refreshTimer.Tick, Sub() RefreshUnpaidList()
        refreshTimer.Start()
    End Sub

    ''' <summary>
    ''' Reloads the unpaid-orders grid. If the currently selected order is
    ''' still unpaid, keeps it selected; if it's gone (paid, e.g. from another
    ''' station), clears the detail panel instead of pointing at stale data.
    ''' </summary>
    Private Sub RefreshUnpaidList()
        Dim table As DataTable = OrderQueueManager.GetUnpaidOrders()
        dgvUnpaid.DataSource = table

        If dgvUnpaid.Columns.Contains("OrderID") Then dgvUnpaid.Columns("OrderID").Visible = False
        If dgvUnpaid.Columns.Contains("OrderNumber") Then dgvUnpaid.Columns("OrderNumber").HeaderText = "Order #"
        If dgvUnpaid.Columns.Contains("OrderDate") Then
            dgvUnpaid.Columns("OrderDate").HeaderText = "Placed"
            dgvUnpaid.Columns("OrderDate").DefaultCellStyle.Format = "hh:mm tt"
        End If
        If dgvUnpaid.Columns.Contains("TotalAmount") Then
            dgvUnpaid.Columns("TotalAmount").HeaderText = "Total (₱)"
            dgvUnpaid.Columns("TotalAmount").DefaultCellStyle.Format = "N2"
        End If

        Dim stillPresent As Boolean = False
        If selectedOrderId <> 0 Then
            For Each row As DataGridViewRow In dgvUnpaid.Rows
                If Convert.ToInt32(row.Cells("OrderID").Value) = selectedOrderId Then
                    row.Selected = True
                    stillPresent = True
                    Exit For
                End If
            Next
        End If

        If Not stillPresent Then
            selectedOrderId = 0
            ClearDetail()
        End If
    End Sub

    Private Sub DgvUnpaid_SelectionChanged(sender As Object, e As EventArgs)
        If dgvUnpaid.SelectedRows.Count = 0 Then
            selectedOrderId = 0
            ClearDetail()
            Exit Sub
        End If

        Dim row As DataGridViewRow = dgvUnpaid.SelectedRows(0)
        selectedOrderId = Convert.ToInt32(row.Cells("OrderID").Value)
        Dim orderNumber As String = row.Cells("OrderNumber").Value.ToString()
        Dim total As Decimal = Convert.ToDecimal(row.Cells("TotalAmount").Value)

        lblSelectedOrder.Text = "Order " & orderNumber
        lblSelectedTotal.Text = "Total: ₱" & total.ToString("N2")
        btnMarkPaid.Enabled = True

        Dim itemsTable As DataTable = OrderQueueManager.GetOrderItems(selectedOrderId)
        dgvItems.DataSource = itemsTable
        If dgvItems.Columns.Contains("ProductName") Then dgvItems.Columns("ProductName").HeaderText = "Item"
        If dgvItems.Columns.Contains("UnitPrice") Then
            dgvItems.Columns("UnitPrice").HeaderText = "Price"
            dgvItems.Columns("UnitPrice").DefaultCellStyle.Format = "N2"
        End If
        If dgvItems.Columns.Contains("Quantity") Then dgvItems.Columns("Quantity").HeaderText = "Qty"
    End Sub

    Private Sub ClearDetail()
        lblSelectedOrder.Text = "Select an order on the left"
        lblSelectedTotal.Text = "Total: ₱0.00"
        btnMarkPaid.Enabled = False
        dgvItems.DataSource = Nothing
    End Sub

    Private Sub BtnMarkPaid_Click(sender As Object, e As EventArgs)
        If selectedOrderId = 0 Then Exit Sub

        Dim confirm As DialogResult = MessageBox.Show(
            lblSelectedOrder.Text & vbCrLf & lblSelectedTotal.Text & vbCrLf & vbCrLf &
            "Confirm cash payment received and mark this order PAID?",
            "Confirm Payment", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If confirm <> DialogResult.Yes Then Exit Sub

        OrderQueueManager.MarkPaid(selectedOrderId)
        selectedOrderId = 0
        RefreshUnpaidList()
        ClearDetail()
    End Sub

End Class