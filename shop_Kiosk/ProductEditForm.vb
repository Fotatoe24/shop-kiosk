Option Strict On
Option Explicit On

Imports System.Drawing

''' <summary>
''' Add/Edit form for one product. Pass Nothing to New() for "Add", or an
''' existing Product to pre-fill the fields for "Edit". After ShowDialog()
''' returns OK, read the public properties for the values to save - this
''' form does not touch the database itself; the caller (AdminForm) does,
''' via ProductManager, so it can decide whether to Insert or Update.
''' </summary>
Public Class ProductEditForm
    Inherits Form

    Public ReadOnly IsEditMode As Boolean
    Public ProductID As Integer

    Public ResultProductName As String
    Public ResultCategory As String
    Public ResultPrice As Decimal
    Public ResultImagePath As String
    Public ResultIsActive As Boolean

    Private txtName As TextBox
    Private txtCategory As TextBox
    Private txtPrice As TextBox
    Private txtImagePath As TextBox
    Private chkIsActive As CheckBox
    Private lblError As Label

    Public Sub New(existingProduct As Product)
        IsEditMode = existingProduct IsNot Nothing
        BuildUi()

        If IsEditMode Then
            ProductID = existingProduct.ProductID
            txtName.Text = existingProduct.ProductName
            txtCategory.Text = existingProduct.Category
            txtPrice.Text = existingProduct.Price.ToString("0.##")
            txtImagePath.Text = existingProduct.ImagePath
            chkIsActive.Checked = existingProduct.IsActive
            Me.Text = "Edit Product"
        Else
            chkIsActive.Checked = True
            Me.Text = "Add Product"
        End If
    End Sub

    Private Sub BuildUi()
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 440
        Me.Height = 480
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = BrandCream

        Dim y As Integer = 20

        Dim lblName As New Label() With {.Text = "Product Name", .Location = New Point(20, y), .Width = 380, .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold), .ForeColor = BrandDark}
        y += 25
        txtName = New TextBox() With {.Location = New Point(20, y), .Width = 380, .Height = 30, .Font = New Font("Segoe UI", 12.0!)}
        y += 45

        Dim lblCategory As New Label() With {.Text = "Category", .Location = New Point(20, y), .Width = 380, .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold), .ForeColor = BrandDark}
        y += 25
        txtCategory = New TextBox() With {.Location = New Point(20, y), .Width = 380, .Height = 30, .Font = New Font("Segoe UI", 12.0!)}
        y += 45

        Dim lblPrice As New Label() With {.Text = "Price (₱)", .Location = New Point(20, y), .Width = 380, .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold), .ForeColor = BrandDark}
        y += 25
        txtPrice = New TextBox() With {.Location = New Point(20, y), .Width = 380, .Height = 30, .Font = New Font("Segoe UI", 12.0!)}
        y += 45

        Dim lblImage As New Label() With {.Text = "Image Path (optional)", .Location = New Point(20, y), .Width = 380, .Font = New Font("Segoe UI", 10.0!, FontStyle.Bold), .ForeColor = BrandDark}
        y += 25
        txtImagePath = New TextBox() With {.Location = New Point(20, y), .Width = 280, .Height = 30, .Font = New Font("Segoe UI", 10.0!)}
        Dim btnBrowse As New Button() With {.Text = "Browse...", .Location = New Point(305, y - 2), .Width = 95, .Height = 32}
        StyleSecondaryButton(btnBrowse)
        AddHandler btnBrowse.Click, AddressOf BtnBrowse_Click
        y += 45

        chkIsActive = New CheckBox() With {
            .Text = "Active (visible on the kiosk)",
            .Location = New Point(20, y),
            .Width = 380,
            .Font = New Font("Segoe UI", 11.0!),
            .ForeColor = BrandDark
        }
        y += 40

        lblError = New Label() With {.Text = "", .Location = New Point(20, y), .Width = 380, .Height = 25, .ForeColor = BrandError}
        y += 30

        Dim btnSave As New Button() With {
            .Text = "Save",
            .Location = New Point(20, y),
            .Width = 180,
            .Height = 50,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnSave)
        AddHandler btnSave.Click, AddressOf BtnSave_Click

        Dim btnCancel As New Button() With {
            .Text = "Cancel",
            .Location = New Point(220, y),
            .Width = 180,
            .Height = 50,
            .Font = New Font("Segoe UI", 12.0!)
        }
        StyleSecondaryButton(btnCancel)
        AddHandler btnCancel.Click, Sub()
                                        Me.DialogResult = DialogResult.Cancel
                                        Me.Close()
                                    End Sub

        Me.Controls.AddRange({lblName, txtName, lblCategory, txtCategory, lblPrice, txtPrice,
                               lblImage, txtImagePath, btnBrowse, chkIsActive, lblError, btnSave, btnCancel})
    End Sub

    Private Sub BtnBrowse_Click(sender As Object, e As EventArgs)
        Using dlg As New OpenFileDialog()
            dlg.Filter = "Image files|*.jpg;*.jpeg;*.png;*.bmp|All files|*.*"
            If dlg.ShowDialog(Me) = DialogResult.OK Then
                txtImagePath.Text = dlg.FileName
            End If
        End Using
    End Sub

    Private Sub BtnSave_Click(sender As Object, e As EventArgs)
        If String.IsNullOrWhiteSpace(txtName.Text) Then
            lblError.Text = "Product name is required."
            Return
        End If

        If String.IsNullOrWhiteSpace(txtCategory.Text) Then
            lblError.Text = "Category is required."
            Return
        End If

        Dim price As Decimal
        If Not Decimal.TryParse(txtPrice.Text, price) OrElse price < 0 Then
            lblError.Text = "Enter a valid, non-negative price."
            Return
        End If

        ResultProductName = txtName.Text.Trim()
        ResultCategory = txtCategory.Text.Trim()
        ResultPrice = price
        ResultImagePath = txtImagePath.Text.Trim()
        ResultIsActive = chkIsActive.Checked

        Me.DialogResult = DialogResult.OK
        Me.Close()
    End Sub

End Class