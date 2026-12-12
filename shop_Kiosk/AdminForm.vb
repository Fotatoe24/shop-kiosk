Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

''' <summary>
''' Product management screen, reached from the kiosk via the password-gated
''' admin shortcut (Ctrl+Alt+A). Lists every product (active and inactive) in
''' a grid and lets staff add, edit, activate/deactivate, or delete products.
''' </summary>
Public Class AdminForm
    Inherits Form

    Private dgvProducts As DataGridView

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub AdminForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        RefreshGrid()
    End Sub

    Private Sub BuildUi()
        Me.WindowState = FormWindowState.Maximized
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = Color.White
        Me.ControlBox = False


        Dim lblTitle As New Label() With {
            .Text = "Manage Products",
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
            .FlowDirection = FlowDirection.LeftToRight,
            .Padding = New Padding(15),
            .BackColor = BrandLightTan
        }

        Dim btnAdd As New Button() With {.Text = "Add New", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StylePrimaryButton(btnAdd)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click

        Dim btnEdit As New Button() With {.Text = "Edit Selected", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!)}
        StyleSecondaryButton(btnEdit)
        AddHandler btnEdit.Click, AddressOf BtnEdit_Click

        Dim btnToggleActive As New Button() With {.Text = "Toggle Active", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!)}
        StyleSecondaryButton(btnToggleActive)
        AddHandler btnToggleActive.Click, AddressOf BtnToggleActive_Click

        Dim btnDelete As New Button() With {.Text = "Delete Selected", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!)}
        StyleDangerButton(btnDelete)
        AddHandler btnDelete.Click, AddressOf BtnDelete_Click

        Dim btnHistory As New Button() With {.Text = "Order History", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StyleSecondaryButton(btnHistory)
        AddHandler btnHistory.Click, AddressOf BtnHistory_Click

        Dim btnCashier As New Button() With {.Text = "Cashier", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StyleSecondaryButton(btnCashier)
        AddHandler btnCashier.Click, Sub()
                                         Using dlg As New CashierForm()
                                             dlg.ShowDialog(Me)
                                         End Using
                                     End Sub

        Dim btnPrep As New Button() With {.Text = "Preparation", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StyleSecondaryButton(btnPrep)
        AddHandler btnPrep.Click, Sub()
                                      Using dlg As New PrepForm()
                                          dlg.ShowDialog(Me)
                                      End Using
                                  End Sub

        Dim btnBoard As New Button() With {.Text = "Status Board", .Width = 150, .Height = 50, .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)}
        StyleSecondaryButton(btnBoard)
        AddHandler btnBoard.Click, Sub()
                                       Using dlg As New StatusBoardForm()
                                           dlg.ShowDialog(Me)
                                       End Using
                                   End Sub

        Dim btnClose As New Button() With {
            .Text = "Back to Kiosk",
            .Width = 170,
            .Height = 50,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnClose)
        AddHandler btnClose.Click, Sub() Me.Close()

        pnlButtons.Controls.AddRange({btnAdd, btnEdit, btnToggleActive, btnDelete, btnHistory, btnCashier, btnPrep, btnBoard, btnClose})

        dgvProducts = New DataGridView() With {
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
        dgvProducts.EnableHeadersVisualStyles = False
        dgvProducts.ColumnHeadersDefaultCellStyle.BackColor = BrandPrimary
        dgvProducts.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgvProducts.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        dgvProducts.ColumnHeadersHeight = 40
        dgvProducts.DefaultCellStyle.SelectionBackColor = BrandTanHover
        dgvProducts.DefaultCellStyle.SelectionForeColor = BrandDark
        dgvProducts.AlternatingRowsDefaultCellStyle.BackColor = BrandCream

        Me.Controls.Add(dgvProducts)
        Me.Controls.Add(pnlButtons)
        Me.Controls.Add(lblTitle)
    End Sub

    Private Sub RefreshGrid()
        Dim table As DataTable = ProductManager.GetAllProducts()
        dgvProducts.DataSource = table

        If dgvProducts.Columns.Contains("ImagePath") Then
            dgvProducts.Columns("ImagePath").Visible = False
        End If
        If dgvProducts.Columns.Contains("ProductID") Then
            dgvProducts.Columns("ProductID").Width = 70
        End If
        If dgvProducts.Columns.Contains("Price") Then
            dgvProducts.Columns("Price").DefaultCellStyle.Format = "N2"
        End If
    End Sub

    ''' <summary>
    ''' Reads the currently selected grid row back into a Product object, or
    ''' returns Nothing (with a message) if nothing is selected.
    ''' </summary>
    Private Function GetSelectedProduct() As Product
        If dgvProducts.SelectedRows.Count = 0 Then
            MessageBox.Show("Select a product first.", "No selection", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return Nothing
        End If

        Dim row As DataGridViewRow = dgvProducts.SelectedRows(0)

        Return New Product(
            Convert.ToInt32(row.Cells("ProductID").Value),
            row.Cells("ProductName").Value.ToString(),
            row.Cells("Category").Value.ToString(),
            Convert.ToDecimal(row.Cells("Price").Value),
            If(row.Cells("ImagePath").Value Is DBNull.Value, "", row.Cells("ImagePath").Value.ToString()),
            Convert.ToBoolean(row.Cells("IsActive").Value))
    End Function

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        Using dlg As New ProductEditForm(Nothing)
            If dlg.ShowDialog(Me) = DialogResult.OK Then
                ProductManager.InsertProduct(dlg.ResultProductName, dlg.ResultCategory, dlg.ResultPrice,
                                              dlg.ResultImagePath, dlg.ResultIsActive)
                RefreshGrid()
            End If
        End Using
    End Sub

    Private Sub BtnEdit_Click(sender As Object, e As EventArgs)
        Dim product As Product = GetSelectedProduct()
        If product Is Nothing Then Exit Sub

        Using dlg As New ProductEditForm(product)
            If dlg.ShowDialog(Me) = DialogResult.OK Then
                ProductManager.UpdateProduct(dlg.ProductID, dlg.ResultProductName, dlg.ResultCategory,
                                              dlg.ResultPrice, dlg.ResultImagePath, dlg.ResultIsActive)
                RefreshGrid()
            End If
        End Using
    End Sub

    Private Sub BtnToggleActive_Click(sender As Object, e As EventArgs)
        Dim product As Product = GetSelectedProduct()
        If product Is Nothing Then Exit Sub

        ProductManager.SetActive(product.ProductID, Not product.IsActive)
        RefreshGrid()
    End Sub

    Private Sub BtnDelete_Click(sender As Object, e As EventArgs)
        Dim product As Product = GetSelectedProduct()
        If product Is Nothing Then Exit Sub

        Dim confirm As DialogResult = MessageBox.Show(
            "Permanently delete '" & product.ProductName & "'?" & vbCrLf &
            "(Past orders that included it are unaffected - consider Toggle Active instead if you might bring it back.)",
            "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)

        If confirm = DialogResult.Yes Then
            ProductManager.DeleteProduct(product.ProductID)
            RefreshGrid()
        End If
    End Sub

    Private Sub BtnHistory_Click(sender As Object, e As EventArgs)
        Using dlg As New OrderHistoryForm()
            dlg.ShowDialog(Me)
        End Using
    End Sub

End Class