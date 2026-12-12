Option Strict On
Option Explicit On

Imports System.Drawing

''' <summary>
''' Pops up when a product tile is tapped. Lets the customer choose a size,
''' any add-ons, and a quantity, then builds a CartItem with the final unit
''' price (base product price + size delta + sum of add-on prices) baked in.
'''
''' Sizes/add-ons are a fixed, simple list on purpose (per the "no complicated
''' inventory management" requirement) rather than their own database tables.
''' </summary>
Public Class SelectionForm
    Inherits Form

    ''' <summary>
    ''' A simple name/price pair. Used instead of VB tuple literals, since the
    ''' VS2015 compiler (language version 14) doesn't support tuple syntax.
    ''' </summary>
    Private Structure OptionItem
        Public Name As String
        Public Value As Decimal

        Public Sub New(name As String, value As Decimal)
            Me.Name = name
            Me.Value = value
        End Sub
    End Structure

    ' ---- Fixed pricing rules, kept simple on purpose ----
    Private Shared ReadOnly SizeOptions As New List(Of OptionItem) From {
        New OptionItem("Small", 0D),
        New OptionItem("Medium", 15D),
        New OptionItem("Large", 30D)
    }

    Private Shared ReadOnly AddOnOptions As New List(Of OptionItem) From {
        New OptionItem("Extra Shot", 15D),
        New OptionItem("Oat Milk", 20D),
        New OptionItem("Whipped Cream", 10D),
        New OptionItem("Extra Syrup", 10D)
    }

    Private ReadOnly product As Product

    Private radioButtons As New List(Of RadioButton)
    Private checkBoxes As New List(Of CheckBox)
    Private numQuantity As NumericUpDown
    Private lblTotal As Label

    Public ResultCartItem As CartItem

    Public Sub New(selectedProduct As Product)
        product = selectedProduct
        BuildUi()
    End Sub

    Private Sub BuildUi()
        Me.Text = "Customize"
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 440
        Me.Height = 620
        Me.Font = New Font("Segoe UI", 10.0!)
        Me.BackColor = BrandCream

        Dim lblName As New Label() With {
            .Text = product.ProductName,
            .Height = 35,
            .AutoSize = False,
            .Location = New Point(20, 15),
            .Width = 380,
            .Font = New Font("Segoe UI", 16.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim lblBasePrice As New Label() With {
            .Text = "Base price: ₱" & product.Price.ToString("N2"),
            .Location = New Point(20, 50),
            .Width = 380,
            .ForeColor = BrandPrimary
        }

        Dim grpSize As New GroupBox() With {
            .Text = "Size",
            .Location = New Point(20, 85),
            .Width = 380,
            .Height = 130,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim sizeY As Integer = 30
        For Each opt As OptionItem In SizeOptions
            Dim label As String = opt.Name
            If opt.Value > 0 Then label &= "  (+₱" & opt.Value.ToString("N2") & ")"

            Dim rb As New RadioButton() With {
                .Text = label,
                .Location = New Point(15, sizeY),
                .Width = 340,
                .Height = 30,
                .Font = New Font("Segoe UI", 11.0!),
                .Tag = opt.Value,
                .Checked = (opt.Name = "Small")
            }
            AddHandler rb.CheckedChanged, AddressOf Option_Changed
            grpSize.Controls.Add(rb)
            radioButtons.Add(rb)
            sizeY += 32
        Next

        Dim grpAddOns As New GroupBox() With {
            .Text = "Add-ons",
            .Location = New Point(20, 225),
            .Width = 380,
            .Height = 160,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim addOnY As Integer = 30
        For Each opt As OptionItem In AddOnOptions
            Dim cb As New CheckBox() With {
                .Text = opt.Name & "  (+₱" & opt.Value.ToString("N2") & ")",
                .Location = New Point(15, addOnY),
                .Width = 340,
                .Height = 30,
                .Font = New Font("Segoe UI", 11.0!),
                .Tag = opt.Value
            }
            AddHandler cb.CheckedChanged, AddressOf Option_Changed
            grpAddOns.Controls.Add(cb)
            checkBoxes.Add(cb)
            addOnY += 32
        Next

        Dim lblQty As New Label() With {
            .Text = "Quantity",
            .Location = New Point(20, 400),
            .Width = 100,
            .Height = 30,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        numQuantity = New NumericUpDown() With {
            .Location = New Point(130, 397),
            .Width = 80,
            .Height = 30,
            .Minimum = 1,
            .Maximum = 20,
            .Value = 1,
            .Font = New Font("Segoe UI", 11.0!)
        }
        AddHandler numQuantity.ValueChanged, AddressOf Option_Changed

        lblTotal = New Label() With {
            .Location = New Point(20, 445),
            .Width = 380,
            .Height = 35,
            .AutoSize = False,
            .TextAlign = ContentAlignment.MiddleLeft,
            .Font = New Font("Segoe UI", 14.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        Dim btnAdd As New Button() With {
            .Text = "Add to Cart",
            .Location = New Point(20, 485),
            .Width = 180,
            .Height = 50,
            .Font = New Font("Segoe UI", 11.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnAdd)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click

        Dim btnCancel As New Button() With {
            .Text = "Cancel",
            .Location = New Point(220, 485),
            .Width = 180,
            .Height = 50,
            .Font = New Font("Segoe UI", 11.0!)
        }
        StyleSecondaryButton(btnCancel)
        AddHandler btnCancel.Click, Sub()
                                        Me.DialogResult = DialogResult.Cancel
                                        Me.Close()
                                    End Sub

        Me.Controls.AddRange({lblName, lblBasePrice, grpSize, grpAddOns, lblQty, numQuantity, lblTotal, btnAdd, btnCancel})

        UpdateTotalDisplay()
    End Sub

    Private Sub Option_Changed(sender As Object, e As EventArgs)
        UpdateTotalDisplay()
    End Sub

    Private Function CalculateUnitPrice() As Decimal
        Dim unitPrice As Decimal = product.Price

        Dim checkedSize As RadioButton = radioButtons.Find(Function(r) r.Checked)
        If checkedSize IsNot Nothing Then
            unitPrice += CDec(checkedSize.Tag)
        End If

        For Each cb As CheckBox In checkBoxes
            If cb.Checked Then
                unitPrice += CDec(cb.Tag)
            End If
        Next

        Return unitPrice
    End Function

    Private Sub UpdateTotalDisplay()
        If lblTotal Is Nothing Then Exit Sub ' guard against firing during initial control setup

        Dim unitPrice As Decimal = CalculateUnitPrice()
        Dim qty As Integer = CInt(numQuantity.Value)
        lblTotal.Text = "Line total: ₱" & (unitPrice * qty).ToString("N2")
    End Sub

    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        Dim checkedSize As RadioButton = radioButtons.Find(Function(r) r.Checked)
        Dim sizeName As String = If(checkedSize IsNot Nothing, checkedSize.Text.Split("("c)(0).Trim(), "Small")

        Dim selectedAddOns As New List(Of String)
        For Each cb As CheckBox In checkBoxes
            If cb.Checked Then
                selectedAddOns.Add(cb.Text.Split("("c)(0).Trim())
            End If
        Next
        Dim addOnsText As String = String.Join(", ", selectedAddOns)

        ResultCartItem = New CartItem(
            product.ProductID,
            product.ProductName,
            sizeName,
            addOnsText,
            CalculateUnitPrice(),
            CInt(numQuantity.Value))

        Me.DialogResult = DialogResult.OK
        Me.Close()
    End Sub

End Class