Option Strict On
Option Explicit On

Imports System.Data
Imports System.Drawing

Public Class Form1

    ' Brand colors (BrandPrimary, BrandDark, BrandCream, etc.) come from the
    ' shared UITheme module - see UITheme.vb. Every form in the project pulls
    ' from that same palette instead of each defining its own.

    Private pnlCategories As FlowLayoutPanel
    Private pnlProducts As FlowLayoutPanel
    Private pnlCart As Panel
    Private pnlCartItems As FlowLayoutPanel
    Private lblCartTotal As Label
    Private lblTitle As Label
    Private lblTagLine As Label

    Private currentCategory As String = "All"

    Public Sub New()
        ' WinForms apps don't set "DataDirectory" automatically (unlike ClickOnce/
        ' ASP.NET apps), so DatabaseHelper.DbFilePath would otherwise crash with a
        ' NullReferenceException. Point it at the folder the .exe is running from
        ' (bin\Debug while developing) before anything touches the database.
        AppDomain.CurrentDomain.SetData("DataDirectory", Application.StartupPath)

        InitializeComponent()
        BuildUi()
    End Sub

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' First-run setup: creates LocaDeMocha.mdb + tables + sample products if missing.
        DatabaseInitializer.EnsureDatabaseExists()

        LoadCategoryButtons()
        LoadProducts(currentCategory)
        RefreshCartDisplay()
    End Sub

    ''' <summary>
    ''' Builds the kiosk layout entirely in code: a header (logo, title,
    ''' tagline - no visible Admin button, that's a hidden keyboard shortcut
    ''' now), a row of category filter buttons, a wrapping/scrollable grid of
    ''' product tiles, and a cart panel docked to the right.
    ''' </summary>
    Private Sub BuildUi()
        Me.WindowState = FormWindowState.Maximized
        Me.BackColor = BrandCream
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.KeyPreview = True ' lets the form see key presses before any focused control does
        AddHandler Me.KeyDown, AddressOf Form1_KeyDown

        Dim logoPath As String = IO.Path.Combine(Application.StartupPath, "Images", "logo.jpg")
        If IO.File.Exists(logoPath) Then
            Try
                Using bmp As New Bitmap(logoPath)
                    Me.Icon = Icon.FromHandle(bmp.GetHicon())
                End Using
            Catch
                ' Window icon is a nice-to-have - if it can't be set, just carry on.
            End Try
        End If

        Dim pnlHeader As New Panel() With {
            .Dock = DockStyle.Top,
            .Height = 120
        }

        lblTitle = New Label() With {
            .Text = "LOCA DE MOCHA",
            .Dock = DockStyle.Top,
            .Height = 55,
            .TextAlign = ContentAlignment.BottomLeft,
            .Padding = New Padding(10, 0, 0, 0),
            .Font = New Font("Segoe UI", 24.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        lblTagLine = New Label() With {
            .Text = "Our Coffee is like a Hug in a Mug",
            .Dock = DockStyle.Top,
            .Height = 30,
            .TextAlign = ContentAlignment.TopLeft,
            .Padding = New Padding(10, 0, 0, 0),
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Italic),
            .ForeColor = BrandDark
        }

        ' Container so Title/Tagline can stack vertically while still filling the
        ' space next to the logo. (Two siblings both set to Dock=Fill would draw
        ' on top of each other - this is the fix for that.)
        Dim pnlTitleText As New Panel() With {
            .Dock = DockStyle.Fill
        }
        pnlTitleText.Controls.Add(lblTagLine) ' added first = ends up below
        pnlTitleText.Controls.Add(lblTitle)   ' added last = ends up on top

        Dim picLogo As New PictureBox() With {
            .Dock = DockStyle.Left,
            .Width = 100,
            .SizeMode = PictureBoxSizeMode.Zoom,
            .Padding = New Padding(5)
        }
        If IO.File.Exists(logoPath) Then
            picLogo.Image = Image.FromFile(logoPath)
        End If

        pnlHeader.Controls.Add(pnlTitleText)
        pnlHeader.Controls.Add(picLogo)

        pnlCategories = New FlowLayoutPanel() With {
            .Dock = DockStyle.Top,
            .Height = 90,
            .FlowDirection = FlowDirection.LeftToRight,
            .Padding = New Padding(10),
            .BackColor = BrandTan
        }

        pnlProducts = New FlowLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.LeftToRight,
            .AutoScroll = True,
            .Padding = New Padding(15),
            .BackColor = Color.White
        }

        BuildCartPanel()

        Me.Controls.Add(pnlProducts)
        Me.Controls.Add(pnlCart)
        Me.Controls.Add(pnlCategories)
        Me.Controls.Add(pnlHeader)
    End Sub

    ''' <summary>
    ''' Hidden shortcut so staff can reach the admin screen without a button
    ''' cluttering the customer-facing UI: Ctrl+Alt+A (Admin), Ctrl+Alt+C
    ''' (Cashier), Ctrl+Alt+P (Preparation queue), Ctrl+Alt+D (public status
    ''' board - meant for a TV/monitor, not a staff work screen). Cashier/
    ''' Preparation/the board are not password-gated the way Admin is - just
    ''' hidden from the customer-facing UI.
    ''' </summary>
    Private Sub Form1_KeyDown(sender As Object, e As KeyEventArgs)
        If e.Control AndAlso e.Alt AndAlso e.KeyCode = Keys.A Then
            e.Handled = True
            OpenAdminScreen()
        ElseIf e.Control AndAlso e.Alt AndAlso e.KeyCode = Keys.C Then
            e.Handled = True
            Using dlg As New CashierForm()
                dlg.ShowDialog(Me)
            End Using
        ElseIf e.Control AndAlso e.Alt AndAlso e.KeyCode = Keys.P Then
            e.Handled = True
            Using dlg As New PrepForm()
                dlg.ShowDialog(Me)
            End Using
        ElseIf e.Control AndAlso e.Alt AndAlso e.KeyCode = Keys.D Then
            e.Handled = True
            Using dlg As New StatusBoardForm()
                dlg.ShowDialog(Me)
            End Using
        End If
    End Sub

    ''' <summary>
    ''' Password-gates the admin screen. On successful login, opens AdminForm;
    ''' once it's closed, reloads categories and products in case anything
    ''' changed (prices, new items, deactivations).
    ''' </summary>
    Private Sub OpenAdminScreen()
        Using loginDlg As New AdminLoginForm()
            If loginDlg.ShowDialog(Me) <> DialogResult.OK Then Exit Sub
        End Using

        Using adminDlg As New AdminForm()
            adminDlg.ShowDialog(Me)
        End Using

        LoadCategoryButtons()
        LoadProducts(currentCategory)
    End Sub

    ''' <summary>
    ''' Builds the right-hand cart panel: a scrollable list of cart lines on top,
    ''' and a fixed footer with the grand total and a Checkout button.
    ''' </summary>
    Private Sub BuildCartPanel()
        pnlCart = New Panel() With {
            .Dock = DockStyle.Right,
            .Width = 340,
            .BackColor = BrandLightTan
        }

        Dim lblCartTitle As New Label() With {
            .Text = "Current Order",
            .Dock = DockStyle.Top,
            .Height = 40,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 14.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim pnlFooter As New Panel() With {
            .Dock = DockStyle.Bottom,
            .Height = 130,
            .BackColor = BrandTan
        }

        lblCartTotal = New Label() With {
            .Text = "Total: ₱0.00",
            .Location = New Point(15, 10),
            .Width = 300,
            .Height = 35,
            .Font = New Font("Segoe UI", 15.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim btnCheckout As New Button() With {
            .Text = "Place Order",
            .Location = New Point(15, 55),
            .Width = 300,
            .Height = 55,
            .Font = New Font("Segoe UI", 13.0!, FontStyle.Bold),
            .BackColor = BrandPrimary,
            .ForeColor = Color.White,
            .FlatStyle = FlatStyle.Flat,
            .Cursor = Cursors.Hand
        }
        btnCheckout.FlatAppearance.BorderSize = 0
        btnCheckout.FlatAppearance.MouseOverBackColor = BrandPrimaryDark
        btnCheckout.FlatAppearance.MouseDownBackColor = BrandDark
        AddHandler btnCheckout.Click, AddressOf BtnCheckout_Click

        pnlFooter.Controls.Add(lblCartTotal)
        pnlFooter.Controls.Add(btnCheckout)

        pnlCartItems = New FlowLayoutPanel() With {
            .Dock = DockStyle.Fill,
            .FlowDirection = FlowDirection.TopDown,
            .WrapContents = False,
            .AutoScroll = True,
            .Padding = New Padding(10)
        }

        pnlCart.Controls.Add(pnlCartItems)
        pnlCart.Controls.Add(pnlFooter)
        pnlCart.Controls.Add(lblCartTitle)
    End Sub

    ''' <summary>
    ''' Reads distinct categories from Products and adds an "All" button plus one
    ''' button per category. Large touch targets, no dropdowns.
    ''' </summary>
    Private Sub LoadCategoryButtons()
        pnlCategories.Controls.Clear()

        pnlCategories.Controls.Add(MakeCategoryButton("All"))

        Dim table As DataTable = DatabaseHelper.ExecuteQuery(
            "SELECT DISTINCT Category FROM Products WHERE IsActive = True ORDER BY Category")

        For Each row As DataRow In table.Rows
            Dim categoryName As String = row("Category").ToString()
            pnlCategories.Controls.Add(MakeCategoryButton(categoryName))
        Next
    End Sub

    Private Function MakeCategoryButton(categoryName As String) As Button
        Dim isSelected As Boolean = (categoryName = currentCategory)

        Dim btn As New Button() With {
            .Text = categoryName,
            .Tag = categoryName,
            .Width = 150,
            .Height = 60,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold),
            .FlatStyle = FlatStyle.Flat,
            .BackColor = If(isSelected, BrandPrimary, Color.White),
            .ForeColor = If(isSelected, Color.White, BrandDark),
            .Cursor = Cursors.Hand
        }
        btn.FlatAppearance.BorderColor = BrandPrimary
        btn.FlatAppearance.BorderSize = If(isSelected, 0, 1)
        btn.FlatAppearance.MouseOverBackColor = If(isSelected, BrandPrimaryDark, BrandTanHover)
        btn.FlatAppearance.MouseDownBackColor = BrandPrimaryDark
        AddHandler btn.Click, AddressOf CategoryButton_Click
        Return btn
    End Function

    Private Sub CategoryButton_Click(sender As Object, e As EventArgs)
        Dim clicked As Button = DirectCast(sender, Button)
        currentCategory = DirectCast(clicked.Tag, String)
        LoadCategoryButtons()
        LoadProducts(currentCategory)
    End Sub

    ''' <summary>
    ''' Loads active products (optionally filtered by category) and renders one
    ''' tile per product into the wrapping FlowLayoutPanel.
    ''' </summary>
    Private Sub LoadProducts(category As String)
        pnlProducts.Controls.Clear()

        Dim sql As String
        Dim table As DataTable

        If category = "All" Then
            sql = "SELECT ProductID, ProductName, Price, ImagePath FROM Products " &
                  "WHERE IsActive = True ORDER BY ProductName"
            table = DatabaseHelper.ExecuteQuery(sql)
        Else
            sql = "SELECT ProductID, ProductName, Price, ImagePath FROM Products " &
                  "WHERE IsActive = True AND Category = @Category ORDER BY ProductName"
            table = DatabaseHelper.ExecuteQuery(sql, DatabaseHelper.Param("@Category", category))
        End If

        For Each row As DataRow In table.Rows
            Dim product As New Product() With {
                .ProductID = Convert.ToInt32(row("ProductID")),
                .ProductName = row("ProductName").ToString(),
                .Price = Convert.ToDecimal(row("Price")),
                .ImagePath = row("ImagePath").ToString()
            }
            pnlProducts.Controls.Add(MakeProductTile(product))
        Next

        If table.Rows.Count = 0 Then
            pnlProducts.Controls.Add(New Label() With {
                .Text = "No products in this category yet.",
                .AutoSize = True,
                .Font = New Font("Segoe UI", 12.0!, FontStyle.Italic),
                .Margin = New Padding(20)
            })
        End If
    End Sub

    ''' <summary>
    ''' Builds one product tile: image/placeholder, name, price, and an Add button.
    ''' The whole tile is clickable, not just the button, to keep it touch-friendly.
    ''' </summary>
    Private Function MakeProductTile(product As Product) As Panel
        Dim tile As New Panel() With {
            .Width = 240,
            .Height = 310,
            .Margin = New Padding(14),
            .BackColor = Color.FromArgb(250, 250, 250),
            .BorderStyle = BorderStyle.FixedSingle,
            .Cursor = Cursors.Hand,
            .Tag = product
        }

        Dim picBox As New PictureBox() With {
            .Width = 220,
            .Height = 220,
            .Location = New Point(10, 10),
            .SizeMode = PictureBoxSizeMode.Zoom,
            .BackColor = Color.FromArgb(230, 230, 230),
            .Tag = product
        }

        If Not String.IsNullOrWhiteSpace(product.ImagePath) AndAlso IO.File.Exists(product.ImagePath) Then
            picBox.Image = Image.FromFile(product.ImagePath)
        End If

        Dim lblName As New Label() With {
            .Text = product.ProductName,
            .Location = New Point(10, 238),
            .Width = 220,
            .Height = 30,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold),
            .Tag = product
        }

        Dim lblPrice As New Label() With {
            .Text = "₱" & product.Price.ToString("N2"),
            .Location = New Point(10, 270),
            .Width = 130,
            .Height = 30,
            .Font = New Font("Segoe UI", 12.0!),
            .ForeColor = BrandPrimary,
            .Tag = product
        }

        Dim btnAdd As New Button() With {
            .Text = "Add",
            .Location = New Point(150, 265),
            .Width = 80,
            .Height = 40,
            .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold),
            .BackColor = BrandPrimary,
            .ForeColor = Color.White,
            .FlatStyle = FlatStyle.Flat,
            .Cursor = Cursors.Hand,
            .Tag = product
        }
        btnAdd.FlatAppearance.BorderSize = 0
        btnAdd.FlatAppearance.MouseOverBackColor = BrandPrimaryDark
        btnAdd.FlatAppearance.MouseDownBackColor = BrandDark
        AddHandler btnAdd.Click, AddressOf ProductTile_Click

        tile.Controls.Add(picBox)
        tile.Controls.Add(lblName)
        tile.Controls.Add(lblPrice)
        tile.Controls.Add(btnAdd)

        ' Make the whole tile (and its child controls) clickable, not just the Add button.
        AddHandler tile.Click, AddressOf ProductTile_Click
        AddHandler picBox.Click, AddressOf ProductTile_Click
        AddHandler lblName.Click, AddressOf ProductTile_Click
        AddHandler lblPrice.Click, AddressOf ProductTile_Click

        ' Subtle highlight on hover so the whole card reads as one tappable unit.
        AddHandler tile.MouseEnter, Sub() tile.BackColor = BrandCream
        AddHandler tile.MouseLeave, Sub() tile.BackColor = Color.FromArgb(250, 250, 250)

        Return tile
    End Function

    ''' <summary>
    ''' Opens the size/add-on/quantity picker for the tapped product. If the
    ''' customer confirms, the resulting cart item is merged into the cart and
    ''' the cart panel refreshes.
    ''' </summary>
    Private Sub ProductTile_Click(sender As Object, e As EventArgs)
        Dim ctrl As Control = DirectCast(sender, Control)
        Dim product As Product = DirectCast(ctrl.Tag, Product)

        Using dlg As New SelectionForm(product)
            If dlg.ShowDialog(Me) = DialogResult.OK AndAlso dlg.ResultCartItem IsNot Nothing Then
                CartManager.AddItem(dlg.ResultCartItem)
                RefreshCartDisplay()
            End If
        End Using
    End Sub

    ''' <summary>
    ''' Rebuilds the cart panel's line items from CartManager.Items and updates
    ''' the running total. Called after any add/remove/quantity change.
    ''' </summary>
    Private Sub RefreshCartDisplay()
        pnlCartItems.Controls.Clear()

        For i As Integer = 0 To CartManager.Items.Count - 1
            pnlCartItems.Controls.Add(MakeCartRow(CartManager.Items(i), i))
        Next

        If CartManager.Items.Count = 0 Then
            pnlCartItems.Controls.Add(New Label() With {
                .Text = "Cart is empty.",
                .AutoSize = True,
                .Font = New Font("Segoe UI", 10.0!, FontStyle.Italic),
                .Margin = New Padding(10)
            })
        End If

        lblCartTotal.Text = "Total: ₱" & CartManager.GetTotal().ToString("N2")
    End Sub

    ''' <summary>
    ''' Builds one row in the cart list: name/size/add-ons, a quantity stepper
    ''' (- / +), the line total, and a Remove button. The row index is baked
    ''' into each control's Tag so handlers know which cart line to change.
    ''' </summary>
    Private Function MakeCartRow(item As CartItem, index As Integer) As Panel
        Dim row As New Panel() With {
            .Width = 300,
            .Height = 100,
            .Margin = New Padding(0, 0, 0, 8),
            .BackColor = Color.White,
            .BorderStyle = BorderStyle.FixedSingle
        }

        Dim detailText As String = item.Size
        If Not String.IsNullOrWhiteSpace(item.AddOns) Then
            detailText &= " + " & item.AddOns
        End If

        Dim lblName As New Label() With {
            .Text = item.ProductName,
            .Location = New Point(8, 5),
            .Width = 220,
            .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        }

        Dim lblDetail As New Label() With {
            .Text = detailText,
            .Location = New Point(8, 25),
            .Width = 284,
            .Height = 30,
            .Font = New Font("Segoe UI", 8.5!),
            .ForeColor = Color.Gray
        }

        Dim btnMinus As New Button() With {
            .Text = "-",
            .Location = New Point(8, 62),
            .Width = 30,
            .Height = 30,
            .Tag = index
        }
        AddHandler btnMinus.Click, AddressOf BtnCartMinus_Click

        Dim lblQty As New Label() With {
            .Text = item.Quantity.ToString(),
            .Location = New Point(42, 62),
            .Width = 30,
            .Height = 30,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold)
        }

        Dim btnPlus As New Button() With {
            .Text = "+",
            .Location = New Point(76, 62),
            .Width = 30,
            .Height = 30,
            .Tag = index
        }
        AddHandler btnPlus.Click, AddressOf BtnCartPlus_Click

        Dim lblLineTotal As New Label() With {
            .Text = "₱" & item.LineTotal.ToString("N2"),
            .Location = New Point(115, 62),
            .Width = 90,
            .Height = 30,
            .TextAlign = ContentAlignment.MiddleRight,
            .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold),
            .ForeColor = BrandPrimary
        }

        Dim btnRemove As New Button() With {
            .Text = "Remove",
            .Location = New Point(210, 62),
            .Width = 82,
            .Height = 30,
            .Tag = index,
            .ForeColor = Color.DarkRed
        }
        AddHandler btnRemove.Click, AddressOf BtnCartRemove_Click

        row.Controls.AddRange({lblName, lblDetail, btnMinus, lblQty, btnPlus, lblLineTotal, btnRemove})
        Return row
    End Function

    Private Sub BtnCartMinus_Click(sender As Object, e As EventArgs)
        Dim index As Integer = CInt(DirectCast(sender, Button).Tag)
        Dim item As CartItem = CartManager.Items(index)
        CartManager.UpdateQuantity(index, item.Quantity - 1)
        RefreshCartDisplay()
    End Sub

    Private Sub BtnCartPlus_Click(sender As Object, e As EventArgs)
        Dim index As Integer = CInt(DirectCast(sender, Button).Tag)
        Dim item As CartItem = CartManager.Items(index)
        CartManager.UpdateQuantity(index, item.Quantity + 1)
        RefreshCartDisplay()
    End Sub

    Private Sub BtnCartRemove_Click(sender As Object, e As EventArgs)
        Dim index As Integer = CInt(DirectCast(sender, Button).Tag)
        CartManager.RemoveAt(index)
        RefreshCartDisplay()
    End Sub

    ''' <summary>
    ''' Confirms with the customer, submits the order to the database as
    ''' Unpaid/Submitted (no payment happens here), shows the order ticket
    ''' with instructions to pay at the cashier, then clears the cart so the
    ''' kiosk is ready for the next order.
    ''' </summary>
    Private Sub BtnCheckout_Click(sender As Object, e As EventArgs)
        If CartManager.Items.Count = 0 Then
            MessageBox.Show("Your cart is empty.", "Nothing to order", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        Dim confirm As DialogResult = MessageBox.Show(
            CartManager.GetItemCount().ToString() & " item(s) — Total ₱" & CartManager.GetTotal().ToString("N2") &
            vbCrLf & vbCrLf & "Place this order? You'll pay at the cashier counter.",
            "Confirm Order", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If confirm <> DialogResult.Yes Then Exit Sub

        Dim receipt As OrderReceipt
        Try
            receipt = OrderManager.SaveOrder(CartManager.Items)
        Catch ex As Exception
            MessageBox.Show("Could not save the order: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End Try

        Using dlg As New OrderTicketForm(receipt)
            dlg.ShowDialog(Me)
        End Using

        CartManager.Clear()
        RefreshCartDisplay()
    End Sub

End Class