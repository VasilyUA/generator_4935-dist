Attribute VB_Name = "Module1"
' Витяг з бойового розпорядження. Батальйон, підрозділи, посади й ПІБ - з
' книги налаштувань (модуль Налаштування.bas): у цьому макросі їх немає.
Option Explicit


' Витяг з відкритого документа (назва історична: макрос робить увесь витяг).
Sub МаскуватиКоординати()
    LoadSettings
    ЗробитиВитяг ActiveDocument
    MsgBox "Макрос виконано", vbInformation
End Sub


' Увесь витяг для doc. Налаштування вже прочитані (LoadSettings) - так
' ОбробитиВСіФайлиВДиректорії читає книгу один раз на всі файли.
Public Sub ЗробитиВитяг(ByVal doc As Document)
    SetPageAndFont doc
    MaskCoordinatesInExtract doc
    DeleteServiceTextBeforeTasks doc
    RenameTitle doc
    If InStr(doc.Content.Text, "Згідно з оригіналом:") = 0 Then InsertCertification doc
    DeleteTextAfterCertification doc
    SetFont doc ' перестрахування: вставлений текст - теж Times New Roman
End Sub


Private Sub SetPageAndFont(ByVal doc As Document)
    With doc.PageSetup
        .TopMargin = CentimetersToPoints(2)
        .BottomMargin = CentimetersToPoints(2)
        .LeftMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(1)
    End With
    doc.Content.Font.Name = "Times New Roman"
End Sub


' Координати MGRS (напр. "00X XX 12345 67890") - останні дві цифри кожного
' числа замінюються на "**". Зона будь-яка: у коді її немає.
Private Sub MaskCoordinatesInExtract(ByVal doc As Document)
    Dim regex As Object, matches As Object, found As Object, rng As Range
    Dim i As Long

    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.Pattern = "\b(\d{1,2}[C-X])\s+([A-Z]{2})\s+(\d{3})\d{2}\s+(\d{3})\d{2}\b"

    Set matches = regex.Execute(doc.Content.Text)
    For i = matches.Count - 1 To 0 Step -1 ' з кінця: заміна не зсуває ще не замінені
        Set found = matches(i)
        Set rng = doc.Range(found.FirstIndex, found.FirstIndex + Len(found.Value))
        rng.Text = UCase(found.SubMatches(0)) & " " & UCase(found.SubMatches(1)) & " " & _
                   found.SubMatches(2) & "** " & found.SubMatches(3) & "**"
        rng.Font.Name = "Times New Roman"
    Next i
End Sub


' Службовий текст від "Для службового користування" (чи "Прим.№") до першого
' абзацу завдань - зі словом "командиру" чи назвою підрозділу - видаляється.
Private Sub DeleteServiceTextBeforeTasks(ByVal doc As Document)
    Dim firstDeleted As Long, firstKept As Long, i As Long
    Dim paragraphText As String

    For i = 1 To doc.Paragraphs.Count
        paragraphText = LCase(Trim(doc.Paragraphs(i).Range.Text))
        If InStr(paragraphText, "для службового користування") > 0 Or InStr(paragraphText, "прим.№") > 0 Then
            firstDeleted = i
            Exit For
        End If
    Next i
    If firstDeleted = 0 Then Exit Sub

    Dim taskWords As Variant
    taskWords = SettingList("SUBDIVISIONS")
    For i = firstDeleted + 1 To doc.Paragraphs.Count
        paragraphText = LCase(Trim(doc.Paragraphs(i).Range.Text))
        If InStr(paragraphText, "командиру") > 0 Or ContainsAny(paragraphText, taskWords) Then
            firstKept = i
            Exit For
        End If
    Next i
    If firstKept = 0 Then firstKept = doc.Paragraphs.Count + 1

    For i = firstKept - 1 To firstDeleted Step -1
        doc.Paragraphs(i).Range.Delete
    Next i
End Sub


Private Function ContainsAny(ByVal lowerText As String, ByVal fragments As Variant) As Boolean
    Dim fragment As Variant
    For Each fragment In fragments
        If InStr(lowerText, LCase(fragment)) > 0 Then
            ContainsAny = True
            Exit Function
        End If
    Next fragment
End Function


Private Sub RenameTitle(ByVal doc As Document)
    Dim battalion As String
    battalion = SettingText("BR_TITLE_BATTALION")
    With doc.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "БОЙОВЕ РОЗПОРЯДЖЕННЯ КОМАНДИРА " & battalion & " №"
        .Replacement.Text = "ВИТЯГ З БОЙОВОГО РОЗПОРЯДЖЕННЯ КОМАНДИРА " & battalion & " №"
        .Execute Replace:=wdReplaceAll
    End With
End Sub


' "Згідно з оригіналом:": БР підписав командир - засвідчує начальник штабу;
' БР підписав начальник штабу як ТВО командира - засвідчує ТВО начальника штабу.
Private Sub InsertCertification(ByVal doc As Document)
    Dim rng As Range
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = SettingText("COMMANDER_NAME")
        .Forward = True
        .Wrap = wdFindStop
        If .Execute Then
            InsertSignatureBlock rng, SettingText("CHIEF_OF_STAFF_POSITION"), SettingText("CHIEF_OF_STAFF_RANK"), _
                                 SettingText("CHIEF_OF_STAFF_NAME")
            Exit Sub
        End If
    End With

    Dim actingCommander As String, chiefOfStaffName As String, i As Long
    actingCommander = SettingText("ACTING_COMMANDER_POSITION")
    chiefOfStaffName = SettingText("CHIEF_OF_STAFF_NAME")
    For i = 1 To doc.Paragraphs.Count - 1
        If InStr(1, doc.Paragraphs(i).Range.Text, actingCommander, vbTextCompare) > 0 And _
           InStr(1, doc.Paragraphs(i + 1).Range.Text, chiefOfStaffName, vbTextCompare) > 0 Then
            InsertSignatureBlock doc.Paragraphs(i + 1).Range, SettingText("ACTING_CHIEF_OF_STAFF_POSITION"), _
                                 SettingText("ACTING_CHIEF_OF_STAFF_RANK"), SettingText("ACTING_CHIEF_OF_STAFF_NAME")
            Exit Sub
        End If
    Next i
End Sub


' Усе після блоку "Згідно з оригіналом:" (посада начальника штабу чи його ТВО,
' звання й ім'я, "Б/П") видаляється.
Private Sub DeleteTextAfterCertification(ByVal doc As Document)
    Dim signerRanks As Variant, signerNames As Variant
    signerRanks = Array(SettingText("CHIEF_OF_STAFF_RANK"), SettingText("ACTING_CHIEF_OF_STAFF_RANK"))
    signerNames = Array(SettingText("CHIEF_OF_STAFF_NAME"), SettingText("ACTING_CHIEF_OF_STAFF_NAME"))

    Dim i As Long, firstDeleted As Long
    Dim line1 As String, line2 As String, line3 As String, line4 As String
    For i = 1 To doc.Paragraphs.Count - 3
        line1 = LCase(Trim(doc.Paragraphs(i).Range.Text))
        line2 = LCase(Trim(doc.Paragraphs(i + 1).Range.Text))
        line3 = LCase(Trim(doc.Paragraphs(i + 2).Range.Text))
        line4 = LCase(Trim(doc.Paragraphs(i + 3).Range.Text))
        If InStr(line1, "згідно з оригіналом") > 0 And _
           (InStr(line2, "начальник штабу") > 0 Or InStr(line2, "тво начальника штабу") > 0) And _
           ContainsAny(line3, signerRanks) And ContainsAny(line3, signerNames) And _
           InStr(line4, "б/п") > 0 Then
            firstDeleted = i + 4
            Exit For
        End If
    Next i
    If firstDeleted = 0 Or firstDeleted > doc.Paragraphs.Count Then Exit Sub

    For i = doc.Paragraphs.Count To firstDeleted Step -1
        doc.Paragraphs(i).Range.Delete
    Next i
End Sub


Private Sub SetFont(ByVal doc As Document)
    Dim para As Paragraph
    For Each para In doc.Paragraphs
        para.Range.Font.Name = "Times New Roman"
    Next para
End Sub


Private Sub InsertSignatureBlock(ByVal rngInsert As Range, ByVal roleLine As String, ByVal rank As String, _
                                 ByVal personName As String)
    rngInsert.Collapse Direction:=wdCollapseEnd
    rngInsert.InsertParagraphAfter
    rngInsert.Move Unit:=wdParagraph, Count:=1
    rngInsert.Collapse Direction:=wdCollapseStart

    rngInsert.Text = vbCrLf & "Згідно з оригіналом:" & vbCrLf & _
                     roleLine & vbCrLf & _
                     rank & vbTab & personName & vbCrLf & "Б/П"

    Dim p As Paragraph
    For Each p In rngInsert.Paragraphs
        With p.Range
            .Font.Size = 14
            .Font.Name = "Times New Roman"
        End With
        With p.Format
            .LineSpacingRule = wdLineSpaceSingle
            .Alignment = wdAlignParagraphLeft
            .SpaceBefore = 0
            .SpaceAfter = 0
        End With
        p.TabStops.ClearAll
        p.TabStops.Add Position:=CentimetersToPoints(16.3), Alignment:=wdAlignTabRight
    Next p
End Sub
