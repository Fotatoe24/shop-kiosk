Option Strict On
Option Explicit On

Imports System.Drawing

''' <summary>
''' Simple password gate for the admin screen. The password is a hardcoded
''' constant on purpose, matching the "keep it simple" requirement - there's
''' no user account system in this project. Change AdminPassword below to
''' whatever you want the staff PIN/password to be.
''' </summary>
Public Class AdminLoginForm
    Inherits Form

    Private Const AdminPassword As String = "admin1234"

    Private txtPassword As TextBox
    Private lblError As Label

    Public Sub New()
        BuildUi()
    End Sub

    Private Sub BuildUi()
        Me.Text = "Admin Login"
        Me.StartPosition = FormStartPosition.CenterParent
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 380
        Me.Height = 260
        Me.Font = New Font("Segoe UI", 11.0!)
        Me.BackColor = BrandCream

        Dim lblPrompt As New Label() With {
            .Text = "Enter admin password:",
            .Location = New Point(20, 20),
            .Width = 320,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold),
            .ForeColor = BrandDark
        }

        txtPassword = New TextBox() With {
            .Location = New Point(20, 55),
            .Width = 320,
            .Height = 35,
            .Font = New Font("Segoe UI", 14.0!),
            .PasswordChar = "•"c
        }
        AddHandler txtPassword.KeyDown, AddressOf TxtPassword_KeyDown

        lblError = New Label() With {
            .Text = "",
            .Location = New Point(20, 95),
            .Width = 320,
            .Height = 25,
            .ForeColor = BrandError
        }

        Dim btnOk As New Button() With {
            .Text = "Login",
            .Location = New Point(20, 130),
            .Width = 150,
            .Height = 50,
            .Font = New Font("Segoe UI", 12.0!, FontStyle.Bold)
        }
        StylePrimaryButton(btnOk)
        AddHandler btnOk.Click, AddressOf BtnOk_Click

        Dim btnCancel As New Button() With {
            .Text = "Cancel",
            .Location = New Point(190, 130),
            .Width = 150,
            .Height = 50,
            .Font = New Font("Segoe UI", 12.0!)
        }
        StyleSecondaryButton(btnCancel)
        AddHandler btnCancel.Click, Sub()
                                        Me.DialogResult = DialogResult.Cancel
                                        Me.Close()
                                    End Sub

        Me.Controls.AddRange({lblPrompt, txtPassword, lblError, btnOk, btnCancel})
        Me.AcceptButton = btnOk
    End Sub

    Private Sub TxtPassword_KeyDown(sender As Object, e As KeyEventArgs)
        If e.KeyCode = Keys.Enter Then
            TryLogin()
        End If
    End Sub

    Private Sub BtnOk_Click(sender As Object, e As EventArgs)
        TryLogin()
    End Sub

    Private Sub TryLogin()
        If txtPassword.Text = AdminPassword Then
            Me.DialogResult = DialogResult.OK
            Me.Close()
        Else
            lblError.Text = "Incorrect password."
            txtPassword.SelectAll()
            txtPassword.Focus()
        End If
    End Sub

End Class