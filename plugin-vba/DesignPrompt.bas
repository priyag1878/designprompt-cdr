Attribute VB_Name = "DesignPrompt"
Option Explicit

' DesignPrompt for CorelDRAW
' Entry-point macros. Run any of these from Tools -> Macros -> Run Macro.

' --- Sprint 1: hard-coded card via direct API calls. ---
' Validates that the CorelDRAW VBA pipeline can produce editable vector output.
' Kept as a regression check; the JSON-driven path below replaces it for real use.
Public Sub DrawTestBusinessCard()
    Dim doc As Document, pg As Page, s As Shape, txt As Shape

    Set doc = CreateDocument
    doc.Unit = cdrMillimeter
    Set pg = doc.ActivePage
    pg.SetSize 88.9, 50.8

    Set s = ActiveLayer.CreateRectangle(0, 50.8, 88.9, 0)
    s.Fill.UniformColor.CMYKAssign 90, 70, 0, 60
    s.Outline.SetNoOutline

    Set s = ActiveLayer.CreateRectangle(0, 50.8, 6, 0)
    s.Fill.UniformColor.CMYKAssign 0, 35, 90, 0
    s.Outline.SetNoOutline

    Set txt = ActiveLayer.CreateArtisticText(12, 32, "Arjun Sharma")
    txt.Text.Story.Font = "Arial": txt.Text.Story.Size = 18
    txt.Fill.UniformColor.CMYKAssign 0, 0, 0, 0

    Set txt = ActiveLayer.CreateArtisticText(12, 26, "Founder & Creative Director")
    txt.Text.Story.Font = "Arial": txt.Text.Story.Size = 9
    txt.Fill.UniformColor.CMYKAssign 0, 35, 90, 0

    Set txt = ActiveLayer.CreateArtisticText(12, 14, "+91 98765 43210")
    txt.Text.Story.Font = "Arial": txt.Text.Story.Size = 8
    txt.Fill.UniformColor.CMYKAssign 0, 0, 0, 0

    Set txt = ActiveLayer.CreateArtisticText(12, 9, "hello@printigly.com")
    txt.Text.Story.Font = "Arial": txt.Text.Story.Size = 8
    txt.Fill.UniformColor.CMYKAssign 0, 0, 0, 0

    Set txt = ActiveLayer.CreateArtisticText(12, 4, "www.printigly.com")
    txt.Text.Story.Font = "Arial": txt.Text.Story.Size = 8
    txt.Fill.UniformColor.CMYKAssign 0, 0, 0, 0

    ActiveWindow.ActiveView.ToFitPage
End Sub

' --- Sprint 2: same card, but built from a layout dict and rendered via LayoutRenderer. ---
' This proves the JSON-driven pipeline. The dict mirrors examples/layouts/business-card-navy-gold.json.
' Once VBA-JSON is added, the dict will come from JsonConverter.ParseJson(http_response_body).
Public Sub DrawCardFromLayout()
    Dim layout As Object: Set layout = CreateObject("Scripting.Dictionary")
    Dim page As Object:   Set page = CreateObject("Scripting.Dictionary")

    page.Add "width_mm", 88.9
    page.Add "height_mm", 50.8
    page.Add "bleed_mm", 3

    layout.Add "version", 1
    layout.Add "page", page

    Dim els As New Collection
    els.Add MakeRect(0,  0,  88.9, 50.8, MakeCmyk(90, 70, 0, 60))
    els.Add MakeRect(0,  0,  6,    50.8, MakeCmyk(0, 35, 90, 0))
    els.Add MakeText(12, 19, "Arjun Sharma",                "Arial", 18, MakeCmyk(0, 0, 0, 0))
    els.Add MakeText(12, 25, "Founder & Creative Director", "Arial", 9,  MakeCmyk(0, 35, 90, 0))
    els.Add MakeText(12, 37, "+91 98765 43210",             "Arial", 8,  MakeCmyk(0, 0, 0, 0))
    els.Add MakeText(12, 42, "hello@printigly.com",         "Arial", 8,  MakeCmyk(0, 0, 0, 0))
    els.Add MakeText(12, 47, "www.printigly.com",           "Arial", 8,  MakeCmyk(0, 0, 0, 0))
    layout.Add "elements", els

    LayoutRenderer.RenderLayout layout
End Sub

' --- Helpers used by the Sprint 2 macro. They mirror the JSON schema, so the same
'     dict shape is what VBA-JSON will produce when parsing an LLM response.

Private Function MakeRect(x As Double, y As Double, w As Double, h As Double, cmyk As Collection) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.Add "type", "rectangle"
    d.Add "x_mm", x: d.Add "y_mm", y
    d.Add "width_mm", w: d.Add "height_mm", h
    d.Add "fill_cmyk", cmyk
    Set MakeRect = d
End Function

Private Function MakeText(x As Double, y As Double, content As String, font As String, sizePt As Double, cmyk As Collection) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.Add "type", "text"
    d.Add "x_mm", x: d.Add "y_mm", y
    d.Add "content", content
    d.Add "font", font: d.Add "size_pt", sizePt
    d.Add "fill_cmyk", cmyk
    Set MakeText = d
End Function

Private Function MakeCmyk(c As Double, m As Double, y As Double, k As Double) As Collection
    Dim col As New Collection
    col.Add c: col.Add m: col.Add y: col.Add k
    Set MakeCmyk = col
End Function
