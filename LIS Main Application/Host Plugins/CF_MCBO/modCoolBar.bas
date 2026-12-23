Attribute VB_Name = "modCoolBar"

'**************************************************
'* AUTHOR: Rob S    rjs9565@aol.com               *
'* DATE: 24/7/02                                  *
'* DESCRIPTION: Replacement for ProgressBar       *
'*              control with optional label and   *
'*              color settings with either block  *
'*              or blended colors.                *
'*              (See CoolBarColor.xls for colors  *
'**************************************************

' Draw ProgressBar with blend or block color
' control and inverted label colors
Public Function DrawBar(Perc As Byte, picBox As PictureBox, lblInfo As Label, Optional UseLabel As Boolean = True, Optional DirectionX As Boolean = True, Optional iColorA As Long = vbWhite, Optional iColorB As Long = vbBlue, Optional lColorA As Long = vbBlue, Optional lColorB As Long = vbBlue) As Long

    Dim X As Long: Dim Y As Long    ' XY Pixels
    Dim conv As Long                ' Twips/Pixels
    Dim aR As Byte: Dim aG As Byte: Dim aB As Byte ' ColorA
    Dim bR As Byte: Dim bG As Byte: Dim bB As Byte ' ColorB
    Dim cR As Byte: Dim cG As Byte: Dim cB As Byte ' Color
    Dim Num(1 To 3) As Integer      ' Inverter
    Dim lColor As Long              ' Color

    On Error GoTo errHandle

    ' If iColorA or B = -1 Then set iColor(#) to
    ' inverted bar Color(<>#)
    If iColorA = -1 Then iColorA = Invert(lColorA)
    If iColorB = -1 Then iColorB = Invert(lColorB)
    
    ' Make sure Perc Remains a percentage
    If Perc > 100 Then Perc = 100
    
    conv = Screen.TwipsPerPixelX ' Get conversion factor
    picBox.Cls  ' Clear

    ' If Horizontal Then
    If DirectionX = True Then

        ' Set to min size if too small
        If picBox.Width < 3015 Then picBox.Width = 3015
        If picBox.Height < 255 Then picBox.Height = 255
        
        ' Set label position and caption
        lblInfo.Left = (picBox.Width / 2) / conv - (lblInfo.Width / 4)
        lblInfo.Top = (picBox.Height / 2) / conv - (lblInfo.Height / 2)
    
        ' Update label if set
        If UseLabel = True Then lblInfo.Caption = Perc & "%"
    
        ' Determine color change of label
        If Perc >= 49 Then
            lblInfo.ForeColor = iColorA
        Else
            lblInfo.ForeColor = iColorB
        End If

        ' Loop Width * Percentage
            ' Loop Height
        For X = 0 To ((picBox.Width \ conv) * (Perc / 100))
            For Y = 0 To picBox.Height \ conv
                On Error Resume Next ' << Required for some
                                     '    colors
            
                ' If Colors are same bypass blending
                If lColorA = lColorB Then lColor = lColorA: GoTo DrawPixH:
        
                ' Split colors into RGB
                SplitColorRGB lColorA, aR, aG, aB
                SplitColorRGB lColorB, bR, bG, bB
        
                ' Determine addition or subtraction of RGB
                ' colors
                If aR < bR Then Num(1) = 1 Else Num(1) = -1
                If aG < bG Then Num(2) = 1 Else Num(2) = -1
                If aB < bB Then Num(3) = 1 Else Num(3) = -1
        
                ' Calculate RGB color
                cR = aR + (Num(1) * (X * (bR / (picBox.ScaleWidth + 5))))
                cG = aG + (Num(2) * (X * (bG / (picBox.ScaleWidth + 5))))
                cB = aB + (Num(3) * (X * (bB / (picBox.ScaleWidth + 5))))
        
                ' Set lColor from RGB
                lColor = RGB(cR, cG, cB)
DrawPixH:
                ' Draw Pixels
                picBox.PSet (X, Y), lColor
            Next Y
        Next X
        
        DrawBar = CLng(False)   ' Return OK
        Err.Clear               ' Clear Error
        Exit Function
    
    Else    ' If Vertical Then
    
        ' Set to min size if too small
        If picBox.Height < 3015 Then picBox.Height = 3015
        If picBox.Width < 495 Then picBox.Width = 495

        ' Set label position and caption
        lblInfo.Left = 0: lblInfo.Width = picBox.Width \ conv
        lblInfo.Top = (picBox.Height / 2) / conv - (lblInfo.Height / 2)
    
        ' Update label if set
        If UseLabel = True Then lblInfo.Caption = Perc & "%"
    
        ' Determine color change of label
        If Perc >= 47 Then
            lblInfo.ForeColor = iColorA
        Else
            lblInfo.ForeColor = iColorB
        End If

        ' Loop Width
            ' Loop Height * Percentage
        For X = 0 To picBox.Width \ conv
            For Y = 0 To ((picBox.Height \ conv) * (Perc / 100))
                On Error Resume Next ' << Required for some
                                     '    colors
            
                ' If Colors are same bypass blending
                If lColorA = lColorB Then lColor = lColorA: GoTo DrawPixV:
        
                ' Split colors into RGB
                SplitColorRGB lColorA, aR, aG, aB
                SplitColorRGB lColorB, bR, bG, bB
        
                ' Determine addition or subtraction of RGB
                ' colors
                If aR < bR Then Num(1) = 1 Else Num(1) = -1
                If aG < bG Then Num(2) = 1 Else Num(2) = -1
                If aB < bB Then Num(3) = 1 Else Num(3) = -1
        
                ' Calculate RGB color
                cR = aR + (Num(1) * (Y * (bR / (picBox.ScaleHeight + 5))))
                cG = aG + (Num(2) * (Y * (bG / (picBox.ScaleHeight + 5))))
                cB = aB + (Num(3) * (Y * (bB / (picBox.ScaleHeight + 5))))
        
                ' Set lColor from RGB
                lColor = RGB(cR, cG, cB)
DrawPixV:
                ' Draw Pixels
                picBox.PSet (X, picBox.ScaleHeight - Y), lColor
            Next Y
        Next X
        
        DrawBar = CLng(False)   ' Return OK
        Err.Clear               ' Clear Error
        Exit Function

    End If
    
errHandle:
    DrawBar = CLng(True)        ' Return Error
    Err.Clear                   ' Clear Error
    
End Function

' Convert lColor into RGB
Public Function SplitColorRGB(lColor As Long, R As Byte, G As Byte, B As Byte) As Long

    On Error GoTo errHdl:
    R = lColor And 255          ' Get Red
    G = lColor \ 256 And 255    ' Get Green
    B = lColor \ 65536 And 255  ' Get Blue
    SplitColorRGB = CLng(False) ' Return OK
    Exit Function

errHdl:
    SplitColorRGB = CLng(True)  ' Return Error
    
End Function

' Basic long color invertion
Public Function Invert(lColor As Long) As Long
    Invert = vbWhite - lColor
End Function
