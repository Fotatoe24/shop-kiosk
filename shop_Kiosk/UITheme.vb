Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' One shared palette (matched to the shop logo) and a couple of styling
''' helpers, so every screen in the app looks consistent instead of each
''' form picking its own colors. Add new colors here rather than inlining
''' Color.FromArgb(...) in a form.
''' </summary>
Public Module UITheme

    Public ReadOnly BrandPrimary As Color = Color.FromArgb(140, 90, 60)     ' logo ring brown - buttons, accents
    Public ReadOnly BrandPrimaryDark As Color = Color.FromArgb(110, 68, 44) ' hover/pressed state
    Public ReadOnly BrandDark As Color = Color.FromArgb(75, 45, 30)         ' logo line-art brown - headings/text
    Public ReadOnly BrandCream As Color = Color.FromArgb(250, 245, 238)     ' main background
    Public ReadOnly BrandTan As Color = Color.FromArgb(235, 220, 200)       ' toolbars / footers
    Public ReadOnly BrandLightTan As Color = Color.FromArgb(245, 238, 228)  ' secondary panels
    Public ReadOnly BrandTanHover As Color = Color.FromArgb(222, 204, 180)  ' hover for unselected/light buttons
    Public ReadOnly BrandError As Color = Color.FromArgb(178, 34, 34)       ' delete/error actions (firebrick)

    ''' <summary>
    ''' Styles a button as the primary/filled action on a screen (Save, Login,
    ''' Add to Cart, Checkout, etc.): solid brand-brown fill, white text, and
    ''' hover/press feedback baked in.
    ''' </summary>
    Public Sub StylePrimaryButton(btn As Button)
        btn.FlatStyle = FlatStyle.Flat
        btn.BackColor = BrandPrimary
        btn.ForeColor = Color.White
        btn.Cursor = Cursors.Hand
        btn.FlatAppearance.BorderSize = 0
        btn.FlatAppearance.MouseOverBackColor = BrandPrimaryDark
        btn.FlatAppearance.MouseDownBackColor = BrandDark
    End Sub

    ''' <summary>
    ''' Styles a button as a secondary/outline action (Cancel, Close, Back):
    ''' white fill, brand-colored border and text, with a light hover state.
    ''' </summary>
    Public Sub StyleSecondaryButton(btn As Button)
        btn.FlatStyle = FlatStyle.Flat
        btn.BackColor = Color.White
        btn.ForeColor = BrandDark
        btn.Cursor = Cursors.Hand
        btn.FlatAppearance.BorderColor = BrandPrimary
        btn.FlatAppearance.BorderSize = 1
        btn.FlatAppearance.MouseOverBackColor = BrandTanHover
        btn.FlatAppearance.MouseDownBackColor = BrandTan
    End Sub

    ''' <summary>
    ''' Styles a button as a destructive action (Delete): white fill, red
    ''' border/text, light red hover so it still reads as intentional to tap
    ''' without looking like the primary action on the screen.
    ''' </summary>
    Public Sub StyleDangerButton(btn As Button)
        btn.FlatStyle = FlatStyle.Flat
        btn.BackColor = Color.White
        btn.ForeColor = BrandError
        btn.Cursor = Cursors.Hand
        btn.FlatAppearance.BorderColor = BrandError
        btn.FlatAppearance.BorderSize = 1
        btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(250, 225, 225)
        btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(240, 200, 200)
    End Sub

End Module