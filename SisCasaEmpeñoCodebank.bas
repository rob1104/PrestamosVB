Attribute VB_Name = "Module2"
'********************************************************************************************
'
'   FORMA       : Module2
'   ARCHIVO     : SisCasaEmpeñoCodebank.frm
'   FUNCION     : FUNCIONES DEL CODE BANK
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 10-ABR-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
'----- Funciones de paneles
Type Rect
    Left As Integer
    Top As Integer
    Right As Integer
    Bottom As Integer
End Type
'----- Constantes para Momento
Public Const WM_SYSCOMMAND = &H112
Public Const SC_RESTORE = &HF120
Public Const SWP_NOMOVE = 2
Public Const SWP_NOSIZE = 1
Public Const FLAGS = SWP_NOMOVE Or SWP_NOSIZE
Public Const HWND_TOPMOST = -1
Public Const HWND_NOTOPMOST = -2
'----- Llamadas al API de Windows para crear la ventana Topmost
Declare Function SetWindowPos Lib "User32" (ByVal H&, ByVal hb&, ByVal X&, ByVal Y&, ByVal cx&, ByVal cy&, ByVal F&) As Long
Declare Function FindWindow Lib "User32" (ByVal lpClassName As Any, ByVal lpWindowName As Any) As Long
Declare Function SendMessage Lib "User32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Declare Function SetParent Lib "User32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Public Sub PanelCreate(Ctl As Object, BevelWidth As Integer, Caption As String, xPlacement As Integer, yPlacement As Integer)
    '----- Creates a raised 3d Panel from a Picture control.
    On Error Resume Next
    Dim HoldMode As Integer, foo As Integer
    Dim X As Integer, Y As Integer
    HoldMode = Ctl.ScaleMode
    Ctl.ScaleMode = 3
    Ctl3dInterior Ctl, 0, -1, &HC0C0C0, &H808080, &HFFFFFF, BevelWidth
    If Caption > "" Then
        Select Case xPlacement
               Case 0 '----- Center
                    X = (Ctl.ScaleWidth - Ctl.TextWidth(Caption)) / 2
               Case 1 '----- Left
                    X = 4 + BevelWidth
               Case 2 '----- Right
                    X = Ctl.ScaleWidth - (Ctl.TextWidth(Caption) + 4)
        End Select
        Select Case yPlacement
               Case 0 '----- Center
                    Y = (Ctl.ScaleHeight - Ctl.TextHeight(Caption)) / 2
               Case 1 '----- Top
                    Y = BevelWidth
               Case 2 '----- Bottom
                    Y = Ctl.ScaleHeight - (Ctl.TextHeight(Caption) + BevelWidth)
        End Select
        Ctl.CurrentX = X
        Ctl.CurrentY = Y
        Ctl.Print Caption
    End If
    Ctl.ScaleMode = HoldMode
End Sub
Public Sub ExplodePanel(Ctl As Object, Left As Integer, Top As Integer, width As Integer, height As Integer, Steps As Integer)
    '----- Opens a panel by exploding it horizontally and vertically from a point.
    Dim foo As Integer, ChangeX As Double, ChangeY As Double
    ChangeX = width / Steps
    ChangeY = height / Steps
    Ctl.Move Left + width \ 2, Top + height \ 2, 15, 15
    Ctl.Visible = True
    For foo = 1 To Steps - 1
        Ctl.Move (Left + width \ 2) - (ChangeX * foo) / 2, (Top + height \ 2) - (ChangeY * foo) / 2, ChangeX * foo, ChangeY * foo
        DoEvents
    Next foo
    Ctl.Move Left, Top, width, height
End Sub
Public Sub ImplodePanel(Ctl As Object, Steps As Integer)
    '----- Closes a panel by collapsing it to a point.
    Dim foo As Integer, ChangeX As Double, ChangeY As Double, height As Integer, Top As Integer
    ChangeX = Ctl.width / Steps
    ChangeY = Ctl.height / Steps
    height = Ctl.height
    Top = Ctl.Top
    For foo = Steps To 1 Step -1
        Ctl.Move (Ctl.Left + Ctl.width \ 2) - (ChangeX * foo) / 2, (Top + height \ 2) - (ChangeY * foo) / 2, ChangeX * foo, ChangeY * foo
        DoEvents
    Next foo
    Ctl.Visible = False
    DoEvents
End Sub
Public Sub PopDownPanel(Ctl As Object, Steps As Integer)
    '----- Panel will disappear downward - use to close panel opened with PopUpPanel
    Dim foo As Integer, ChangeY As Double, Top As Integer, height As Integer
    ChangeY = Ctl.height / Steps
    Top = Ctl.Top
    height = Ctl.height
    For foo = 1 To Steps - 1
        Ctl.Move Ctl.Left, Top + foo * ChangeY, Ctl.width, height - (foo * ChangeY)
        DoEvents
    Next foo
    Ctl.Visible = False
    DoEvents
End Sub
Public Sub PopUpPanel(Ctl As Object, Left As Integer, Top As Integer, width As Integer, height As Integer, Steps As Integer)
    '----- Makes panel appear to pop up from given coordinates.
    Dim foo As Integer, ChangeY As Double
    ChangeY = height / Steps
    Ctl.Move Left, Top + height, width, 15
    Ctl.Visible = True
    For foo = 1 To Steps
        Ctl.Move Left, (Top + height) - ChangeY * foo, width, foo * ChangeY
        DoEvents
    Next foo
    DoEvents
End Sub
Public Sub RollDownPanel(Ctl As Object, Left As Integer, Top As Integer, width As Integer, height As Integer, Steps As Integer)
    '----- Rolls a panel open downward, like a graphic combo box or menu.
    Dim foo As Integer, ChangeY As Double
    ChangeY = height / Steps
    Ctl.Move Left, Top, width, 15
    Ctl.Visible = True
    For foo = 1 To Steps
        Ctl.Move Left, Top, width, foo * ChangeY
        DoEvents
    Next foo
    DoEvents
End Sub
Public Sub RollUpPanel(Ctl As Object, Steps As Integer)
    '----- Closes a panel opened with RollDownPanel
    Dim foo As Integer, ChangeY As Double
    ChangeY = Ctl.height / Steps
    For foo = Steps To 1 Step -1
        Ctl.Move Ctl.Left, Ctl.Top, Ctl.width, foo * ChangeY
        DoEvents
    Next foo
    Ctl.Visible = False
    DoEvents
End Sub
Public Sub TransparentPanel(BckCtl As Object, Ctl As Object)
    '----- Copies form background bitmap to panel, to make it appear transparent.
    If Ctl.BorderStyle = 0 Then
       Ctl.PaintPicture BckCtl.Picture, 0, 0, Ctl.ScaleWidth, Ctl.ScaleHeight, Ctl.Left, Ctl.Top, Ctl.ScaleWidth, Ctl.ScaleHeight
    Else
       Ctl.PaintPicture BckCtl.Picture, 0, 0, Ctl.ScaleWidth, Ctl.ScaleHeight, Ctl.Left + ((Ctl.width - Ctl.ScaleWidth) / 2), Ctl.Top + ((Ctl.height - Ctl.ScaleHeight) / 2), Ctl.ScaleWidth, Ctl.ScaleHeight
    End If
End Sub
Public Sub Ctl3dInterior(Ctl As Object, Mode3d As Integer, FillMode As Integer, FillColor As Long, DarkColor As Long, LightColor As Long, bWidth As Integer)
    '----- Draws a 3d outline on the inside boundary of a form or picturebox
    '----- Ctl3dInterior Picture1, 0, -1, &HC0C0C0&, &H808080&, &HFFFFFF, 2
    On Error Resume Next
    Dim topshade As Long, bottomshade As Long
    Dim cRect As Rect
    Dim HoldMode As Integer
    Dim foo As Integer
    Dim ctop As Integer, cleft As Integer, cright As Integer, cbottom As Integer, cright2 As Integer, cbottom2 As Integer
    HoldMode = Ctl.ScaleMode
    Ctl.ScaleMode = 3
    cRect.Left = bWidth
    cRect.Top = bWidth
    cRect.Right = Ctl.ScaleWidth - bWidth
    cRect.Bottom = Ctl.ScaleHeight - bWidth
    If Mode3d = 0 Then         '----- Raised
       topshade = LightColor
       bottomshade = DarkColor
    Else                       '----- Indented
       bottomshade = LightColor
       topshade = DarkColor
    End If
    If FillMode = True Then
       Ctl.Line (cRect.Left, cRect.Top)-(cRect.Right, cRect.Bottom), FillColor, BF
    End If
    For foo = 0 To bWidth - 1
        ctop = cRect.Top - foo
        cleft = cRect.Left - foo
        cright = cRect.Right + foo - 1
        cbottom = cRect.Bottom + foo - 1
        cright2 = cRect.Right + foo
        cbottom2 = cRect.Bottom + foo
        Ctl.Line (cleft, ctop)-(cright2, ctop), topshade
        Ctl.Line (cleft, ctop)-(cleft, cbottom2), topshade
        Ctl.Line (cleft, cbottom)-(cright2, cbottom), bottomshade
        Ctl.Line (cright, ctop)-(cright, cbottom2), bottomshade
    Next foo
    '----- Reset if needed
    Ctl.ScaleMode = HoldMode
End Sub
Public Sub FeatherShadow(DestObj As Object, ShadowCtl As Object, FeatherWidth As Integer, Color As Long)
    '-----Draws a feathered shade around control
    Dim foo As Integer, foobar As Integer
    Dim DrawFrom As Integer, DrawTo As Integer, twipsx As Integer, twipsy As Integer
    twipsx = Screen.TwipsPerPixelX
    twipsy = Screen.TwipsPerPixelY
    DestObj.DrawStyle = 0
    DrawFrom = ShadowCtl.Left + ShadowCtl.width
    DrawTo = ShadowCtl.Top + ShadowCtl.height
    For foo = ShadowCtl.Top + 120 To DrawTo Step twipsy
        For foobar = 0 To FeatherWidth
            If Rnd > foobar / FeatherWidth Then
               DestObj.PSet (DrawFrom + (foobar * twipsx), foo), Color
            End If
        Next foobar
    Next foo
    DrawFrom = ShadowCtl.Left + ShadowCtl.width
    DrawTo = ShadowCtl.Top + ShadowCtl.height
    For foo = 0 To FeatherWidth
        For foobar = FeatherWidth To 0 Step -1
            If Rnd > (foobar / FeatherWidth) And Rnd > (foo / FeatherWidth) Then
               DestObj.PSet (DrawFrom + (foobar * twipsx), DrawTo + (foo * twipsy)), Color
            End If
        Next foobar
    Next foo
    DrawFrom = ShadowCtl.Top + ShadowCtl.height
    DrawTo = ShadowCtl.Left + ShadowCtl.width
    For foo = ShadowCtl.Left + 120 To DrawTo Step twipsx
        For foobar = 0 To FeatherWidth
            If Rnd > foobar / FeatherWidth Then
               DestObj.PSet (foo, DrawFrom + (foobar * twipsy)), Color
            End If
        Next foobar
    Next foo
End Sub
Public Sub GradateBackGround(DestObj As Object, BackColor As Variant, ForeColor As Variant, GradStyle As Variant, X As Long, Y As Long)
    '----- Paints a gradated background, fading from one color into another
    Dim foo As Integer, foobar As Integer
    Dim DestWidth As Integer, DestHeight As Integer, DestMode As Integer
    Dim StartPnt As Integer, EndPnt As Integer, DrawHeight As Double, DrawWidth As Double
    Dim dblG As Double, dblR As Double, dblB As Double
    Dim addg As Double, addr As Double, addb As Double
    Dim Mask As Long, Mask2 As Long, colorstep As Integer
    Dim bckR As Double, bckG As Double, bckB As Double
    Dim Linecolor As Long, PixelStep As Long, LineHeight As Integer
    Dim PixelCount As Integer, aspect As Single
    Dim CenterX As Long, CenterY As Long
    On Error Resume Next
    Screen.MousePointer = 11
    '----- set up rgb bitmask
    Mask = 255
    Mask = Mask ^ 2
    Mask2 = 255
    Mask2 = 255 ^ 3
    '----- Init dimensions in twips, set backcolor, set modes
    DestMode = DestObj.ScaleMode
    DestObj.ScaleMode = 1
    DestHeight = DestObj.ScaleHeight
    DestWidth = DestObj.ScaleWidth
    DestObj.BackColor = BackColor
    DestObj.AutoRedraw = True
    DestObj.DrawStyle = 5 '----- Transparent
    DestObj.DrawMode = 13 '----- CopyPen
    '----- Solid offset
    Select Case GradStyle
           Case 2 '-----Horizontal
               StartPnt = DestWidth * 0.05
               EndPnt = DestWidth * 0.95
           Case Else
               StartPnt = DestHeight * 0.05
               EndPnt = DestHeight * 0.95
               Select Case GradStyle
                      Case 3 '----- Ellipse from upper left
                           CenterX = 0
                           CenterY = 0
                      Case 4 '----- Ellipse from upper right
                           CenterX = DestWidth
                           CenterY = 0
                      Case 5 '----- Ellipse from lower right
                           CenterX = DestWidth
                           CenterY = DestHeight
                      Case 6 '----- Ellipse from lower left
                           CenterX = 0
                           CenterY = DestHeight
                      Case 7 '----- Ellipse from upper center
                           CenterX = DestWidth / 2
                           CenterY = 0
                      Case 8 '----- Ellipse from right center
                           CenterX = DestWidth
                           CenterY = DestHeight / 2
                      Case 9 '----- Ellipse from lower center
                           CenterX = DestWidth / 2
                           CenterY = DestHeight
                      Case 10 '----- Ellipse from left center
                           CenterX = 0
                           CenterY = DestHeight / 2
                      Case 11 '----- Ellipse from x,y - twips
                           CenterX = X
                           CenterY = Y
               End Select
    End Select
    aspect = DestHeight / DestWidth
    Select Case GradStyle
           Case 0
                DrawHeight = EndPnt - StartPnt
           Case 1
                DrawHeight = Sqr((DestHeight / 2) ^ 2 + (DestWidth / 2) ^ 2)
           Case 2
                DrawWidth = EndPnt - StartPnt
           Case 3, 4, 5, 6
                DrawHeight = Sqr((DestHeight) ^ 2 + (DestWidth) ^ 2)
           Case 7, 8, 9, 10
                If DestHeight >= DestWidth Then
                   DrawHeight = DestHeight
                Else
                   DrawHeight = DestWidth
                End If
           Case 11
                DrawHeight = CenterX
                If Sqr(CenterY ^ 2 + CenterX ^ 2) > DrawHeight Then DrawHeight = Sqr(CenterY ^ 2 + CenterX ^ 2)
                If Sqr(CenterY ^ 2 + (DestWidth - CenterX) ^ 2) > DrawHeight Then DrawHeight = Sqr(CenterY ^ 2 + (DestWidth - CenterX) ^ 2)
                If Sqr((DestHeight - CenterY) ^ 2 + (DestWidth - CenterX) ^ 2) > DrawHeight Then DrawHeight = Sqr((DestHeight - CenterY) ^ 2 + (DestWidth - CenterX) ^ 2)
                If Sqr((DestHeight - CenterY) ^ 2 + CenterX ^ 2) > DrawHeight Then DrawHeight = Sqr((DestHeight - CenterY) ^ 2 + CenterX ^ 2)
                'DrawHeight = DrawHeight * .9
    End Select
    dblR = CDbl(BackColor And &HFF)
    dblG = CDbl(BackColor And &HFF00&) / 255
    dblB = CDbl(BackColor And &HFF0000) / &HFF00&
    bckR = CDbl(ForeColor And &HFF&)
    bckG = CDbl(ForeColor And &HFF00&) / 255
    bckB = CDbl(ForeColor And &HFF0000) / &HFF00&
    If GradStyle = 2 Then
       addr = (bckR - dblR) / (DrawWidth / Screen.TwipsPerPixelY)
       addg = (bckG - dblG) / (DrawWidth / Screen.TwipsPerPixelY)
       addb = (bckB - dblB) / (DrawWidth / Screen.TwipsPerPixelY)
    Else
       addr = (bckR - dblR) / (DrawHeight / Screen.TwipsPerPixelY)
       addg = (bckG - dblG) / (DrawHeight / Screen.TwipsPerPixelY)
       addb = (bckB - dblB) / (DrawHeight / Screen.TwipsPerPixelY)
    End If
    DestObj.Cls
    PixelStep = Screen.TwipsPerPixelY
    LineHeight = PixelStep * 2
    Select Case GradStyle
           Case 0 'Vertical
                For foo = 1 To DrawHeight Step PixelStep
                    dblR = dblR + addr
                    dblG = dblG + addg
                    dblB = dblB + addb
                    If dblR > 255 Then dblR = 255
                    If dblG > 255 Then dblG = 255
                    If dblB > 255 Then dblB = 255
                    If dblR < 0 Then dblR = 0
                    If dblG < 0 Then dblG = 0
                    If dblB < 0 Then dblB = 0
                    Linecolor = RGB(dblR, dblG, dblB)
                    DestObj.Line (0, foo + StartPnt)-(DestWidth, foo + StartPnt + LineHeight), Linecolor, BF
                Next foo
                For foo = EndPnt To DestHeight Step PixelStep
                    DestObj.Line (0, foo)-(DestWidth, foo + LineHeight), ForeColor, BF
                Next foo
           Case 2 'horizontal
                For foo = 1 To DrawWidth Step PixelStep
                    dblR = dblR + addr
                    dblG = dblG + addg
                    dblB = dblB + addb
                    If dblR > 255 Then dblR = 255
                    If dblG > 255 Then dblG = 255
                    If dblB > 255 Then dblB = 255
                    If dblR < 0 Then dblR = 0
                    If dblG < 0 Then dblG = 0
                    If dblB < 0 Then dblB = 0
                    Linecolor = RGB(dblR, dblG, dblB)
                    DestObj.Line (foo + StartPnt, 0)-(foo + StartPnt + LineHeight, DestHeight), Linecolor, BF
                Next foo
                For foo = EndPnt To DestWidth Step PixelStep
                    DestObj.Line (foo, 0)-(foo + LineHeight, DestHeight), ForeColor, BF
                Next foo
           Case 1 'circular
                Screen.MousePointer = 11
                DestObj.FillStyle = 0
                PixelCount = 5
                PixelStep = PixelStep * -1 * PixelCount
                For foo = DrawHeight To 1 Step PixelStep
                    dblR = dblR + (addr * PixelCount)
                    dblG = dblG + (addg * PixelCount)
                    dblB = dblB + (addb * PixelCount)
                    If dblR > 255 Then dblR = 255
                    If dblG > 255 Then dblG = 255
                    If dblB > 255 Then dblB = 255
                    If dblR < 0 Then dblR = 0
                    If dblG < 0 Then dblG = 0
                    If dblB < 0 Then dblB = 0
                    Linecolor = RGB(dblR, dblG, dblB)
                    DestObj.FillColor = Linecolor
                    DestObj.Circle (DestWidth / 2, DestHeight / 2), foo, Linecolor, , , aspect
                Next foo
                Screen.MousePointer = 0
           Case Else 'elliptical from various points
                DestObj.FillStyle = 0
                PixelCount = 5
                PixelStep = PixelStep * -1 * PixelCount
                For foo = DrawHeight To 1 Step PixelStep
                    dblR = dblR + (addr * PixelCount)
                    dblG = dblG + (addg * PixelCount)
                    dblB = dblB + (addb * PixelCount)
                    If dblR > 255 Then dblR = 255
                    If dblG > 255 Then dblG = 255
                    If dblB > 255 Then dblB = 255
                    If dblR < 0 Then dblR = 0
                    If dblG < 0 Then dblG = 0
                    If dblB < 0 Then dblB = 0
                    Linecolor = RGB(dblR, dblG, dblB)
                    DestObj.FillColor = Linecolor
                    DestObj.Circle (CenterX, CenterY), foo, Linecolor, , , aspect
                Next foo
    End Select
    DestObj.ScaleMode = DestMode
    Screen.MousePointer = 0
End Sub
Public Sub Starscape(DestObj As Object, Stars As Integer)
    '----- Sprinkles random stars on a background
    Dim foo As Integer, foobar As Integer
    DestObj.ForeColor = &HFFFFFF
    DestObj.FontName = "Arial"
    DestObj.FontSize = 5
    For foo = 0 To Stars
        If foo Mod 3 = 1 Then
           DestObj.FontSize = 6
        Else
           DestObj.FontSize = 4
        End If
        If foo Mod 5 = 1 Then
           DestObj.ForeColor = &H80&
        Else
           DestObj.ForeColor = &HFFFFFF
        End If
        DestObj.CurrentX = Rnd * DestObj.ScaleWidth
        DestObj.CurrentY = Rnd * DestObj.ScaleHeight
        DestObj.Print "*"
    Next foo
End Sub
Sub StarScapeArch(DestObj As Object, Stars As Integer)
    '----- Sprinkles random stars in an arch over top of background object
    Dim foo As Integer, foobar As Integer
    Dim PosRatio As Double, AdjRatio As Double
    DestObj.ForeColor = &HFFFFFF
    DestObj.FontName = "Arial"
    DestObj.FontSize = 5
    For foo = 0 To Stars
        If foo Mod 3 = 1 Then
           DestObj.FontSize = 6
        Else
           DestObj.FontSize = 4
        End If
        If foo Mod 5 = 1 Then
           DestObj.ForeColor = &H80
        Else
           DestObj.ForeColor = &HFFFFFF
        End If
        DestObj.CurrentX = Rnd * DestObj.ScaleWidth
        PosRatio = DestObj.CurrentX / DestObj.ScaleWidth
        AdjRatio = 0.5 - PosRatio
        If AdjRatio < 0 Then AdjRatio = AdjRatio * -1
        If AdjRatio < 0.25 Then AdjRatio = 0.25
        DestObj.CurrentY = 100 + Rnd * (DestObj.ScaleHeight * 0.7) * AdjRatio
        DestObj.Print "*"
    Next foo
End Sub
Public Sub TileWallpaper(Dest As Object, Src As Object)
    '----- Tiles a source bitmap Picture to a Form or PictureBox
    Dim foo As Integer, foobar As Integer
    Dim checkit As Integer, DestHld As Integer, SrcHld As Integer
    DestHld = Dest.ScaleMode
    SrcHld = Src.ScaleMode
    Dest.ScaleMode = 3
    Src.ScaleMode = 3
    For foo = 0 To Dest.ScaleHeight Step Src.ScaleHeight
        For foobar = 0 To Dest.ScaleWidth Step Src.ScaleWidth
            Dest.PaintPicture Src.Picture, foobar, foo, Src.ScaleWidth, Src.ScaleHeight
        Next foobar
    Next foo
    Dest.ScaleMode = DestHld
    Src.ScaleMode = SrcHld
End Sub



