Attribute VB_Name = "LectureTimelineModule"
Option Explicit

Private Const SizePercent As Long = 100
Private Const WordBefore As String = "last time"
Private Const WordAfter As String = "next time"
Private Const LabelTop As String = "LECTURE"
Private Const LabelBottom As String = "CONTENT"
Private Const FontMac As String = "Menlo"
Private Const FontWindows As String = "Consolas"

Private f As Single
Private g As Single
Private h As Single

Sub LectureTimeline()
    Dim pres As Presentation, sld As Slide
    Dim i As Long, k As Long, n As Long, s As Long
    Dim ids() As Long, part() As String, act() As String
    Set pres = ActivePresentation
    f = pres.PageSetup.SlideWidth / 1920
    h = pres.PageSetup.SlideHeight / f
    g = SizePercent / 100
    For Each sld In pres.Slides
        For s = sld.Shapes.Count To 1 Step -1
            If Left(sld.Shapes(s).Name, 3) = "tl_" Then sld.Shapes(s).Delete
        Next s
        If sld.SlideShowTransition.Hidden = msoFalse Then
            n = n + 1
            ReDim Preserve ids(1 To n)
            ReDim Preserve part(1 To n)
            ReDim Preserve act(1 To n)
            ids(n) = sld.SlideIndex
            part(n) = Tag(sld, "part:")
            act(n) = Tag(sld, "activity:")
            If part(n) = "" And n > 1 Then part(n) = part(n - 1)
        End If
    Next sld
    If n < 2 Then Exit Sub
    For k = 1 To n
        DrawOne pres.Slides(ids(k)), k, n, part, act
    Next k
End Sub

Private Sub DrawOne(sld As Slide, k As Long, n As Long, part() As String, act() As String)
    Dim i As Long, a As Long, b As Long
    Dim c As Long, black As Long, grey As Long, dim1 As Long, white As Long
    Dim lft As Single, wd As Single, edge As Single
    black = RGB(0, 0, 0)
    grey = RGB(140, 140, 140)
    dim1 = RGB(110, 110, 110)
    white = RGB(255, 255, 255)
    Legend sld
    Bar sld, PosX(1, n), PosX(n, n), RGB(171, 171, 171), False
    Bar sld, PosX(1, n), PosX(k, n), black, False
    Bar sld, StartX(), PosX(1, n), black, True
    Bar sld, PosX(n, n), EndX(), grey, True
    Dot sld, msoShapeOval, StartX(), 16, white, black, 3
    Dot sld, msoShapeOval, EndX(), 16, white, grey, 3
    PutWord sld, WordBefore, StartX() - 80 * g, 964, 160 * g, 22, black, False
    PutWord sld, WordAfter, EndX() - 80 * g, 964, 160 * g, 22, dim1, False
    For i = 1 To n
        If i <> k Then
            If i < k Then c = black Else c = grey
            If act(i) = "" Then
                Dot sld, msoShapeOval, PosX(i, n), 10, c, c, 0
            Else
                Dot sld, msoShapeDiamond, PosX(i, n), 18, c, c, 0
            End If
        End If
    Next i
    Dot sld, msoShapeOval, PosX(k, n), 28, white, black, 3
    Dot sld, msoShapeOval, PosX(k, n), 14, black, black, 0
    a = 1
    Do While a <= n
        b = a
        Do While b < n
            If part(b + 1) <> part(a) Then Exit Do
            b = b + 1
        Loop
        If part(a) <> "" Then
            If a <= k Then c = black Else c = dim1
            PutWord sld, part(a), (PosX(a, n) + PosX(b, n)) / 2 - 95 * g, 964, 190 * g, 22, c, (k >= a And k <= b)
        End If
        a = b + 1
    Loop
    edge = 0
    For i = 1 To n
        If act(i) <> "" Then
            wd = (Len(act(i)) * 11 + 4) * g
            lft = PosX(i, n) - wd / 2
            If lft < edge + 8 Then lft = edge + 8
            edge = lft + wd
            If i <= k Then c = black Else c = dim1
            PutWord sld, act(i), lft, 1034, wd, 18, c, (i = k)
        End If
    Next i
End Sub

Private Function PosX(i As Long, n As Long) As Single
    PosX = StartX() + 110 * g + (i - 1) * (EndX() - StartX() - 240 * g) / (n - 1)
End Function

Private Function StartX() As Single
    StartX = 150
    If g > 1 Then StartX = 150 + 100 * (g - 1)
End Function

Private Function EndX() As Single
    EndX = 1790
    If g > 1 Then EndX = 1790 - 60 * (g - 1)
End Function

Private Function PosY(y As Single) As Single
    PosY = h - (1080 - y) * g
End Function

Private Function Tag(sld As Slide, key As String) As String
    Dim shp As Shape, rows() As String, t As String, j As Long
    If Not sld.HasNotesPage Then Exit Function
    For Each shp In sld.NotesPage.Shapes
        If shp.HasTextFrame Then
            t = shp.TextFrame.TextRange.Text
            t = Replace(Replace(t, Chr(11), vbCr), vbLf, vbCr)
            rows = Split(t, vbCr)
            For j = LBound(rows) To UBound(rows)
                If LCase(Left(Trim(rows(j)), Len(key))) = key Then
                    Tag = Trim(Mid(Trim(rows(j)), Len(key) + 1))
                    Exit Function
                End If
            Next j
        End If
    Next shp
End Function

Private Sub Legend(sld As Slide)
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeRectangle, (26 - 31 * g) * f, PosY(1023) * f - 26 * g * f, 114 * g * f, 52 * g * f)
    shp.Name = "tl_" & sld.Shapes.Count
    shp.Line.Visible = msoFalse
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(228, 228, 228)
    shp.Shadow.Visible = msoFalse
    Style shp, LabelTop & vbCr & LabelBottom, 16 * g, RGB(74, 74, 74), False
    shp.Rotation = 270
End Sub

Private Sub Bar(sld As Slide, x1 As Single, x2 As Single, clr As Long, dashed As Boolean)
    Dim shp As Shape
    If x2 <= x1 Then Exit Sub
    Set shp = sld.Shapes.AddLine(x1 * f, PosY(1014) * f, x2 * f, PosY(1014) * f)
    shp.Name = "tl_" & sld.Shapes.Count
    shp.Line.ForeColor.RGB = clr
    shp.Line.Weight = 3 * g * f
    If dashed Then shp.Line.DashStyle = msoLineDash
    shp.Shadow.Visible = msoFalse
End Sub

Private Sub Dot(sld As Slide, kind As MsoAutoShapeType, x As Single, d As Single, fillClr As Long, lineClr As Long, lw As Single)
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(kind, (x - d * g / 2) * f, (PosY(1014) - d * g / 2) * f, d * g * f, d * g * f)
    shp.Name = "tl_" & sld.Shapes.Count
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = fillClr
    If lw > 0 Then
        shp.Line.ForeColor.RGB = lineClr
        shp.Line.Weight = lw * g * f
    Else
        shp.Line.Visible = msoFalse
    End If
    shp.Shadow.Visible = msoFalse
End Sub

Private Sub PutWord(sld As Slide, txt As String, x As Single, y As Single, wd As Single, sz As Single, clr As Long, bold As Boolean)
    Dim shp As Shape
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x * f, PosY(y) * f, wd * f, 28 * g * f)
    shp.Name = "tl_" & sld.Shapes.Count
    Style shp, txt, sz * g, clr, bold
End Sub

Private Sub Style(shp As Shape, txt As String, sz As Single, clr As Long, bold As Boolean)
    With shp.TextFrame
        .AutoSize = ppAutoSizeNone
        .WordWrap = msoFalse
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .TextRange.Text = txt
        #If Mac Then
        .TextRange.Font.Name = FontMac
        #Else
        .TextRange.Font.Name = FontWindows
        #End If
        .TextRange.Font.Size = sz * f
        .TextRange.Font.Color.RGB = clr
        If bold Then .TextRange.Font.Bold = msoTrue Else .TextRange.Font.Bold = msoFalse
        .TextRange.ParagraphFormat.Alignment = ppAlignCenter
    End With
End Sub
