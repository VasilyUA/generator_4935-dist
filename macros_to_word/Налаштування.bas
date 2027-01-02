Attribute VB_Name = "MacroSettings"
' Налаштування макросів - книга macros_to_word\resources\НАЛАШТУВАННЯ.xlsx,
' аркуш «Загальні» (Назва | Значення | Пояснення | Параметр), як у програм
' generator_4935. Назви підрозділів, посади й ПІБ пишуться лише там - у
' макросах їх немає. Зразок книги: python resources_example\generate_sample.py.
'
' Шлях до книги запам'ятовується (реєстр Windows); якщо книги там уже немає,
' макрос просить вибрати її. Інша книга - макрос ChooseSettingsBook.
' Модуль працює і у Word, і в Excel.
Option Explicit

Private Const SHEET_NAME As String = "Загальні"
Private Const KEY_HEADER As String = "Параметр"
Private Const VALUE_HEADER As String = "Значення"
Private Const REGISTRY_APP As String = "generator_4935"
Private Const REGISTRY_SECTION As String = "macros_to_word"
Private Const REGISTRY_KEY As String = "settings_book"
Private Const FILE_PICKER As Long = 3 ' msoFileDialogFilePicker

Private loadedSettings As Object ' Scripting.Dictionary: Параметр -> Значення


' Читає книгу заново. Викликається на початку макросу, щоб діяли щойно
' вписані значення.
Public Sub LoadSettings()
    Dim bookPath As String
    bookPath = SettingsBookPath()

    Dim excelApp As Object, book As Object
    Dim ownExcel As Boolean, ownBook As Boolean
    Dim failed As Boolean, errorText As String

    On Error GoTo Failed
    If Application.Name = "Microsoft Excel" Then
        Set excelApp = Application
    Else
        Set excelApp = CreateObject("Excel.Application")
        excelApp.DisplayAlerts = False
        ownExcel = True
    End If
    Set book = OpenedBook(excelApp, bookPath)
    If book Is Nothing Then
        Set book = excelApp.Workbooks.Open(Filename:=bookPath, ReadOnly:=True, UpdateLinks:=0)
        ownBook = True
    End If
    Set loadedSettings = ReadGeneralSheet(book)

Finish:
    On Error Resume Next ' закриття книги не має сховати першу помилку
    If ownBook Then book.Close SaveChanges:=False
    If ownExcel Then excelApp.Quit
    On Error GoTo 0
    If failed Then Fail "Не вдалося прочитати книгу налаштувань " & bookPath & ":" & vbCrLf & errorText
    Exit Sub

Failed:
    failed = True
    errorText = Err.Description
    Resume Finish
End Sub


' Значення параметра; немає параметра чи він порожній - пояснення і зупинка.
Public Function SettingText(ByVal parameter As String) As String
    If loadedSettings Is Nothing Then LoadSettings
    If Not loadedSettings.Exists(parameter) Then
        Fail "У книзі налаштувань немає параметра " & parameter & " (аркуш «" & SHEET_NAME & "», колонка «" & _
             KEY_HEADER & "»). Створіть книгу заново зі зразка або допишіть рядок."
    End If
    If loadedSettings(parameter) = "" Then
        Fail "Параметр " & parameter & " у книзі налаштувань порожній - впишіть значення (аркуш «" & SHEET_NAME & "»)."
    End If
    SettingText = loadedSettings(parameter)
End Function


' Значення з кількох частин - через кому або кожна з нового рядка (Alt+Enter).
Public Function SettingList(ByVal parameter As String) As Variant
    Dim parts As Variant, items() As String
    Dim i As Long, count As Long

    parts = Split(Replace(Replace(SettingText(parameter), vbCr, ""), vbLf, ","), ",")
    ReDim items(0 To UBound(parts))
    For i = 0 To UBound(parts)
        If Trim(parts(i)) <> "" Then
            items(count) = Trim(parts(i))
            count = count + 1
        End If
    Next i
    If count = 0 Then Fail "Параметр " & parameter & " у книзі налаштувань порожній - впишіть значення (аркуш «" & SHEET_NAME & "»)."
    ReDim Preserve items(0 To count - 1)
    SettingList = items
End Function


' Вибрати іншу книгу налаштувань (напр. теку generator_4935 перенесено).
Public Sub ChooseSettingsBook()
    SaveSetting REGISTRY_APP, REGISTRY_SECTION, REGISTRY_KEY, PickSettingsBook()
    LoadSettings
    MsgBox "Книгу налаштувань вибрано.", vbInformation
End Sub


Private Function SettingsBookPath() As String
    Dim bookPath As String
    bookPath = GetSetting(REGISTRY_APP, REGISTRY_SECTION, REGISTRY_KEY, "")
    If Not CreateObject("Scripting.FileSystemObject").FileExists(bookPath) Then
        bookPath = PickSettingsBook()
        SaveSetting REGISTRY_APP, REGISTRY_SECTION, REGISTRY_KEY, bookPath
    End If
    SettingsBookPath = bookPath
End Function


Private Function PickSettingsBook() As String
    With Application.FileDialog(FILE_PICKER)
        .Title = "Оберіть книгу налаштувань макросів: macros_to_word\resources\НАЛАШТУВАННЯ.xlsx"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Книга Excel", "*.xlsx"
        If .Show <> -1 Then Fail "Книгу налаштувань не вибрано - макрос зупинено."
        PickSettingsBook = .SelectedItems(1)
    End With
End Function


' Книга, вже відкрита в цьому Excel (її не закриваємо), або Nothing.
Private Function OpenedBook(ByVal excelApp As Object, ByVal bookPath As String) As Object
    Dim candidate As Object
    For Each candidate In excelApp.Workbooks
        If StrComp(candidate.FullName, bookPath, vbTextCompare) = 0 Then
            Set OpenedBook = candidate
            Exit Function
        End If
    Next candidate
End Function


' {Параметр: Значення} з аркуша «Загальні»: рядок заголовків - перший, де є і
' «Параметр», і «Значення»; рядки без параметра пропускаються.
Private Function ReadGeneralSheet(ByVal book As Object) As Object
    Dim sheet As Object
    Set sheet = FindSheet(book, SHEET_NAME)
    If sheet Is Nothing Then Err.Raise vbObjectError + 1, , "немає аркуша «" & SHEET_NAME & "»."

    Dim table As Variant
    table = sheet.UsedRange.Value

    Dim headerRow As Long, keyColumn As Long, valueColumn As Long
    Dim rowIndex As Long, columnIndex As Long
    For rowIndex = LBound(table, 1) To UBound(table, 1)
        keyColumn = 0
        valueColumn = 0
        For columnIndex = LBound(table, 2) To UBound(table, 2)
            Select Case CellText(table(rowIndex, columnIndex))
                Case KEY_HEADER: keyColumn = columnIndex
                Case VALUE_HEADER: valueColumn = columnIndex
            End Select
        Next columnIndex
        If keyColumn > 0 And valueColumn > 0 Then
            headerRow = rowIndex
            Exit For
        End If
    Next rowIndex
    If headerRow = 0 Then
        Err.Raise vbObjectError + 2, , "на аркуші «" & SHEET_NAME & "» немає заголовків «" & KEY_HEADER & _
                  "» і «" & VALUE_HEADER & "»."
    End If

    Dim result As Object, parameter As String
    Set result = CreateObject("Scripting.Dictionary")
    For rowIndex = headerRow + 1 To UBound(table, 1)
        parameter = CellText(table(rowIndex, keyColumn))
        If parameter <> "" Then result(parameter) = CellText(table(rowIndex, valueColumn))
    Next rowIndex
    Set ReadGeneralSheet = result
End Function


Private Function FindSheet(ByVal book As Object, ByVal sheetName As String) As Object
    Dim candidate As Object
    For Each candidate In book.Worksheets
        If StrComp(Trim(candidate.Name), sheetName, vbTextCompare) = 0 Then
            Set FindSheet = candidate
            Exit Function
        End If
    Next candidate
End Function


Private Function CellText(ByVal cellValue As Variant) As String
    If IsError(cellValue) Or IsEmpty(cellValue) Then Exit Function
    CellText = Trim(CStr(cellValue))
End Function


' Пояснення і зупинка всіх макросів (End).
Private Sub Fail(ByVal message As String)
    MsgBox message, vbCritical, "Налаштування макросів"
    End
End Sub
