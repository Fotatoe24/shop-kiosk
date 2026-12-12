Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

''' <summary>
''' Preparation/assembly station: shows the queue of PAID orders (oldest
''' first) that aren't Served yet, with each order's items, sizes and
''' add-ons, and lets staff advance an order through Submitted -> Preparing
''' -> Ready -> Served. Unpaid orders never appear here - the query behind
''' this screen (OrderQueueManager.GetPrepQueueOrders) filters on
''' PaymentStatus = 'Paid' no matter what else changes.
''' </summary>
Public Class PrepForm
    Inherits Form

    Private dgvQueue As DataGridView
    Private dgvItems As DataGridView
    Private lblSelectedOrder As Label
    Private lblSelectedStatus As Label
    Private btnStartPreparing As Button
    Private btnMarkReady As Button
    Private btnMarkServed As Button
    Private refreshTimer As Timer

    Private selectedOrderId As Integer = 0
    Private selectedStatus As String = ""

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub PrepForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshQueue()
    End Sub

    Private Sub PrepForm_FormClosed(sender As Object, e As FormClosedEventArgs) Handles MyBase.FormClosed
        refreshTimer.Stop()
        refreshTimer.Dispose()
    End Sub

    Private Sub BuildUi()
        Me.WindowState = FormWindowState.Maximized
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = Color.White
        Me.ControlBox = False

        Dim lblTitle As New Label() With {
            .Text = "Preparation Queue",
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

        Dim btnBack As New Button() With {.Text = "Back", .Width = 170, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StylePrimaryButton(btnBack)
        AddHandler btnBack.Click, Sub() Me.Close()
        pnlButtons.Controls.Add(btnBack)

        ' ---- Left: paid orders queue, oldest first ----
        Dim pnlLeft As New Panel() With {
            .Dock = DockStyle.Left,
            .Width = 480,
            .Padding = New Padding(15)
        }

        dgvQueue = New DataGridView() With {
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
        dgvQueue.EnableHeadersVisualStyles = False
        dgvQueue.ColumnHeadersDefaultCellStyle.BackColor = BrandPrimary
        dgvQueue.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgvQueue.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        dgvQueue.ColumnHeadersHeight = 40
        dgvQueue.DefaultCellStyle.SelectionBackColor = BrandTanHover
        dgvQueue.DefaultCellStyle.SelectionForeColor = BrandDark
        dgvQueue.AlternatingRowsDefaultCellStyle.BackColor = BrandCream
        AddHandler dgvQueue.SelectionChanged, AddressOf DgvQueue_SelectionChanged

        pnlLeft.Controls.Add(dgvQueue)

        ' ---- Right: selected order's items + status buttons ----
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
            .Height = 150
        }

        lblSelectedStatus = New Label() With {
            .Text = "Status: —",
            .Dock = DockStyle.Top,
            .Height = 35,
            .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold),
            .ForeColor = BrandPrimary
        }

        Dim pnlStatusButtons As New FlowLayoutPanel() With {
            .Dock = DockStyle.Top,
            .Height = 60,
            .WrapContents = False
        }

        btnStartPreparing = New Button() With {.Text = "Start Preparing", .Width = 175, .Height = 55, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold), .Enabled = False}
        StylePrimaryButton(btnStartPreparing)
        AddHandler btnStartPreparing.Click, Sub() AdvanceStatus("Preparing")

        btnMarkReady = New Button() With {.Text = "Mark Ready", .Width = 175, .Height = 55, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold), .Enabled = False}
        StylePrimaryButton(btnMarkReady)
        AddHandler btnMarkReady.Click, Sub() AdvanceStatus("Ready")

        btnMarkServed = New Button() With {.Text = "Mark Served", .Width = 175, .Height = 55, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold), .Enabled = False}
        StylePrimaryButton(btnMarkServed)
        AddHandler btnMarkServed.Click, Sub() AdvanceStatus("Served")

        pnlStatusButtons.Controls.AddRange({btnStartPreparing, btnMarkReady, btnMarkServed})

        pnlBottomRight.Controls.Add(pnlStatusButtons)
        pnlBottomRight.Controls.Add(lblSelectedStatus)

        pnlRight.Controls.Add(dgvItems)
        pnlRight.Controls.Add(pnlBottomRight)
        pnlRight.Controls.Add(lblSelectedOrder)

        Me.Controls.Add(pnlRight)
        Me.Controls.Add(pnlLeft)
        Me.Controls.Add(pnlButtons)
        Me.Controls.Add(lblTitle)

        refreshTimer = New Timer() With {.Interval = 5000}
        AddHandler refreshTimer.Tick, Sub() RefreshQueue()
        refreshTimer.Start()
    End Sub

    ''' <summary>
    ''' Reloads the paid/not-yet-served queue. If the selected order was just
    ''' marked Served (and so drops out of this query), clears the detail
    ''' panel instead of pointing at stale data.
    ''' </summary>
    Private Sub RefreshQueue()
        Dim table As DataTable = OrderQueueManager.GetPrepQueueOrders()
        dgvQueue.DataSource = table

        If dgvQueue.Columns.Contains("OrderID") Then dgvQueue.Columns("OrderID").Visible = False
        If dgvQueue.Columns.Contains("TotalAmount") Then dgvQueue.Columns("TotalAmount").Visible = False
        If dgvQueue.Columns.Contains("OrderNumber") Then dgvQueue.Columns("OrderNumber").HeaderText = "Order #"
        If dgvQueue.Columns.Contains("OrderDate") Then
            dgvQueue.Columns("OrderDate").HeaderText = "Placed"
            dgvQueue.Columns("OrderDate").DefaultCellStyle.Format = "hh:mm tt"
        End If
        If dgvQueue.Columns.Contains("Status") Then dgvQueue.Columns("Status").HeaderText = "Status"

        Dim stillPresent As Boolean = False
        If selectedOrderId <> 0 Then
            For Each row As DataGridViewRow In dgvQueue.Rows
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

    Private Sub DgvQueue_SelectionChanged(sender As Object, e As EventArgs)
        If dgvQueue.SelectedRows.Count = 0 Then
            selectedOrderId = 0
            ClearDetail()
            Exit Sub
        End If

        Dim row As DataGridViewRow = dgvQueue.SelectedRows(0)
        selectedOrderId = Convert.ToInt32(row.Cells("OrderID").Value)
        Dim orderNumber As String = row.Cells("OrderNumber").Value.ToString()
        selectedStatus = row.Cells("Status").Value.ToString()

        lblSelectedOrder.Text = "Order " & orderNumber
        lblSelectedStatus.Text = "Status: " & selectedStatus
        UpdateStatusButtons()

        Dim itemsTable As DataTable = OrderQueueManager.GetOrderItems(selectedOrderId)
        dgvItems.DataSource = itemsTable
        If dgvItems.Columns.Contains("ProductName") Then dgvItems.Columns("ProductName").HeaderText = "Item"
        If dgvItems.Columns.Contains("UnitPrice") Then dgvItems.Columns("UnitPrice").Visible = False
        If dgvItems.Columns.Contains("Quantity") Then dgvItems.Columns("Quantity").HeaderText = "Qty"
    End Sub

    ''' <summary>
    ''' Only the button for the correct next step is enabled, so staff can't
    ''' skip a stage or go backward by mistake.
    ''' </summary>
    Private Sub UpdateStatusButtons()
        btnStartPreparing.Enabled = (selectedStatus = "Submitted")
        btnMarkReady.Enabled = (selectedStatus = "Preparing")
        btnMarkServed.Enabled = (selectedStatus = "Ready")
    End Sub

    Private Sub ClearDetail()
        lblSelectedOrder.Text = "Select an order on the left"
        lblSelectedStatus.Text = "Status: —"
        selectedStatus = ""
        UpdateStatusButtons()
        dgvItems.DataSource = Nothing
    End Sub

    Private Sub AdvanceStatus(newStatus As String)
        If selectedOrderId = 0 Then Exit Sub

        OrderQueueManager.UpdateOrderStatus(selectedOrderId, newStatus)
        selectedStatus = newStatus
        lblSelectedStatus.Text = "Status: " & selectedStatus
        UpdateStatusButtons()

        ' Served orders drop out of this queue entirely, so refresh the list;
        ' RefreshQueue's stillPresent check will clear the detail panel for us.
        If newStatus = "Served" Then
            RefreshQueue()
        End If
    End Sub

End Class