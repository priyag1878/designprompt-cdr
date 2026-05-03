Attribute VB_Name = "LayoutRenderer"
Option Explicit

' Renders a DesignPrompt layout (see schemas/layout.schema.json) onto a fresh CorelDRAW document.
'
' Coordinate convention in the schema:
'   Origin = top-left of page. Y axis points DOWN.
'   Units  = millimeters everywhere except `size_pt` (font size).
'
' CorelDRAW's native coords are bottom-left origin, Y up. This module flips internally;
' callers and LLM prompts always work in the schema's top-left convention.
'
' Container conventions (matches what VBA-JSON emits):
'   JSON object  -> Scripting.Dictionary  (use d("key"), d.Exists("key"))
'   JSON array   -> VBA Collection        (1-based: c(1) .. c(c.Count))

Public Sub RenderLayout(layout As Object)
    Dim doc As Document, pg As Page
    Dim pageDict As Object
    Dim pageW As Double, pageH As Double
    Dim els As Object
    Dim el As Object
    Dim i As Long

    Set pageDict = layout("page")
    pageW = CDbl(pageDict("width_mm"))
    pageH = CDbl(pageDict("height_mm"))

    Set doc = CreateDocument
    doc.Unit = cdrMillimeter
    Set pg = doc.ActivePage
    pg.SetSize pageW, pageH

    Set els = layout("elements")
    For i = 1 To els.Count
        Set el = els(i)
        Select Case CStr(el("type"))
            Case "rectangle": RenderRectangle el, pageH
            Case "text":      RenderText el, pageH
            Case Else:        Debug.Print "[LayoutRenderer] Unknown element type: " & el("type")
        End Select
    Next i

    ActiveWindow.ActiveView.ToFitPage
End Sub

Private Sub RenderRectangle(el As Object, pageH As Double)
    Dim x As Double, y As Double, w As Double, h As Double
    Dim corelTop As Double, corelBottom As Double
    Dim s As Shape

    x = CDbl(el("x_mm")):     y = CDbl(el("y_mm"))
    w = CDbl(el("width_mm")): h = CDbl(el("height_mm"))

    corelTop = pageH - y
    corelBottom = pageH - y - h

    Set s = ActiveLayer.CreateRectangle(x, corelTop, x + w, corelBottom)

    If el.Exists("fill_cmyk") Then ApplyCmykFill s, el("fill_cmyk")

    If el.Exists("outline_cmyk") Then
        ApplyCmykOutline s, el("outline_cmyk"), GetOptionalNumber(el, "outline_width_mm", 0.1)
    Else
        s.Outline.SetNoOutline
    End If
End Sub

Private Sub RenderText(el As Object, pageH As Double)
    Dim x As Double, y As Double
    Dim content As String, font As String
    Dim sizePt As Double
    Dim s As Shape

    x = CDbl(el("x_mm")):  y = CDbl(el("y_mm"))
    content = CStr(el("content"))
    font = GetOptionalString(el, "font", "Arial")
    sizePt = GetOptionalNumber(el, "size_pt", 12)

    ' Schema y is baseline-from-top; CorelDRAW expects baseline-from-bottom.
    Set s = ActiveLayer.CreateArtisticText(x, pageH - y, content)
    s.Text.Story.Font = font
    s.Text.Story.Size = sizePt

    If el.Exists("fill_cmyk") Then ApplyCmykFill s, el("fill_cmyk")
End Sub

Private Sub ApplyCmykFill(s As Shape, cmyk As Object)
    s.Fill.UniformColor.CMYKAssign _
        CDbl(cmyk(1)), CDbl(cmyk(2)), CDbl(cmyk(3)), CDbl(cmyk(4))
End Sub

Private Sub ApplyCmykOutline(s As Shape, cmyk As Object, widthMm As Double)
    s.Outline.Color.CMYKAssign _
        CDbl(cmyk(1)), CDbl(cmyk(2)), CDbl(cmyk(3)), CDbl(cmyk(4))
    s.Outline.Width = widthMm
End Sub

Private Function GetOptionalString(d As Object, key As String, dflt As String) As String
    If d.Exists(key) Then GetOptionalString = CStr(d(key)) Else GetOptionalString = dflt
End Function

Private Function GetOptionalNumber(d As Object, key As String, dflt As Double) As Double
    If d.Exists(key) Then GetOptionalNumber = CDbl(d(key)) Else GetOptionalNumber = dflt
End Function
