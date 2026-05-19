Attribute VB_Name = "Module3"
Sub Ast_Price_Processing()
Attribute Ast_Price_Processing.VB_ProcData.VB_Invoke_Func = "K\n14"
'
' AST Price Processing Макрос
'

'
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    Application.UseSystemSeparators = False
    Application.DecimalSeparator = "."
    Application.ThousandsSeparator = ","

    Dim result As Range
    Dim PriceColumn As Integer
    Dim NameColumn As Integer
    Dim SeriesColumn As Integer
    Dim BestsellersColumn As Integer
    Dim DeluxeColumn As Integer
    Dim LogisticColumn As Integer
    Dim CategoryColumn As Integer
    Dim GiftsColumn As Integer
    Dim SchoolColumn As Integer
    Dim SelfdevelopColumn As Integer
    Dim ChilddevelopColumn As Integer
    Dim AudioColumn As Integer
    Dim ChildreadingColumn As Integer
    Dim ReligionColumn As Integer
    Dim NotebooksColumn As Integer
    Dim ProducttypeColumn As Integer
    Dim СurrentRow As Integer
    Dim CurRange As Range
    Dim LastRow As Long
    Dim IsbnColumn As String
    Dim EanColumn As String
    Dim Partitions As String
    Dim csvFilename As String
    
    
    'Если на лист вставлен логотип, удаляем его
    Dim Picture As Shape
    For Each Picture In ActiveSheet.Shapes
        If InStr(1, Picture.Name, "Рисунок 3", vbTextCompare) > 0 Then
            ActiveSheet.Shapes.Range(Array("Рисунок 3")).Select
            Selection.Delete
        End If
    Next
    
    ' Если перед таблицей товаров имеются лишние строки, удаляем их
    If ActiveSheet.AutoFilterMode Then
        Set filterRange = ActiveSheet.AutoFilter.Range
        FilterCriteriaRow = filterRange.Cells(1, 1).Row
        If FilterCriteriaRow > 1 Then
        EndRow2Delete = FilterCriteriaRow - 1
            Rows("1:" & EndRow2Delete).Delete
        End If
    End If
    
    'Определяем количество товаров (заполненных строк) в получившейся таблице
    Set result = Cells.Find(What:="Стоимость", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет цен. Обработка прекращена"
        End
    Else
        result.Activate
        PriceColumn = ActiveCell.Column
        LastRow = ActiveSheet.Cells(ActiveSheet.Rows.Count, PriceColumn).End(xlUp).Row
    End If
    
    'Определеяем столбец, в котором указано Название
    Set result = Cells.Find(What:="Название", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Название'. Обработка прекращена"
        End
    Else
        result.Activate
        NameColumn = ActiveCell.Column
    End If

    Cells.Replace What:="  ", Replacement:=" ", LookAt:=xlPart, SearchOrder _
        :=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Cells.Replace What:="<не указано>, ", Replacement:="", LookAt:=xlPart, SearchOrder _
        :=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Cells.Replace What:="<не указано> ", Replacement:="", LookAt:=xlPart, SearchOrder _
        :=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Cells.Replace What:="<не указан>", Replacement:="", LookAt:=xlPart, SearchOrder _
        :=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    
    Set result = Cells.Find(What:="На собств.складе", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'На собств.складе'. Обработка прекращена"
        End
    Else
        result.Activate
        LogisticColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        ActiveCell.Value = "Логистика"
        Range(ActiveCell.Offset(1, 0), ActiveCell.End(xlDown)).Select
        Selection.Clear
        Selection.Value = "Moskau->Bremen->DE/EU"
    End If
    
    'Определеяем столбец, в котором указана Серия
    Set result = Cells.Find(What:="Серия", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Серия'. Обработка прекращена"
        End
    Else
        result.Activate
        SeriesColumn = ActiveCell.Column
    End If
    
    'Определеяем столбец, в котором указана Категория
    Set result = Cells.Find(What:="Категория", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
       xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Категория'. Обработка прекращена"
        End
    Else
        result.Activate
        CategoryColumn = ActiveCell.Column
    End If
    
    'Определеяем столбец, в котором будет Deluxe
    Set result = Cells.Find(What:="Заказ, пач.", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Заказ, пач.'. Обработка прекращена"
        End
    Else
        result.Activate
        DeluxeColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        ActiveCell.Value = "Deluxe"
    End If
    
    'Выделяем ячейки под заголовком "На складе поставищика" и заполняем их по условию
    Set result = Cells.Find(What:="На складе поставщика", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'На складе поставщика'. Обработка прекращена"
        End
    Else
        result.Activate
        BestsellersColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, BestsellersColumn).Value = "Бестселлеры"
    End If
    
    Set result = Cells.Find(What:="Заказ, шт", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Заказ, шт'. Обработка прекращена"
        End
    Else
        result.Activate
        GiftsColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, GiftsColumn).Value = "Подарки"
    End If
    
    Set result = Cells.Find(What:="Заказ ИТОГО, шт", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Заказ ИТОГО, шт'. Обработка прекращена"
        End
    Else
        result.Activate
        SchoolColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, SchoolColumn).Value = "Школа"
    End If
    
    Set result = Cells.Find(What:="Сертификаты", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Сертификаты'. Обработка прекращена"
        End
    Else
        result.Activate
        SelfdevelopColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, SelfdevelopColumn).Value = "Саморазвитие"
    End If
    
    Set result = Cells.Find(What:="Есть скан договора", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Есть скан договора'. Обработка прекращена"
        End
    Else
        result.Activate
        ChilddevelopColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, ChilddevelopColumn).Value = "Развитие"
    End If
    
    Set result = Cells.Find(What:="Вид права", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Вид права'. Обработка прекращена"
        End
    Else
        result.Activate
        AudioColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, AudioColumn).Value = "Аудиокнига"
    End If
    
    Set result = Cells.Find(What:="Номер договора", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Номер договора'. Обработка прекращена"
        End
    Else
        result.Activate
        ChildreadingColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, ChildreadingColumn).Value = "Детское чтение"
    End If
    
    Set result = Cells.Find(What:="Номер редакции", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Номер редакции'. Обработка прекращена"
        End
    Else
        result.Activate
        ReligionColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, ReligionColumn).Value = "Религия"
    End If
    
    Set result = Cells.Find(What:="ТНВЭД", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'ТНВЭД'. Обработка прекращена"
        End
    Else
        result.Activate
        NotebooksColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, NotebooksColumn).Value = "Блокноты, дневники"
    End If
    
    Set result = Cells.Find(What:="Краткое наимен.", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'Краткое наимен.'. Обработка прекращена"
        End
    Else
        result.Activate
        ProducttypeColumn = ActiveCell.Column
        'Переименовывае заголовок столбца
        Cells(1, ProducttypeColumn).Value = "Тип продукции"
    End If
    
    Set result = Cells.Find(What:="ISBN", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'ISBN'. Обработка прекращена"
        End
    Else
        result.Activate
        IsbnColumn = ActiveCell.Column
    End If
    
    Set result = Cells.Find(What:="EAN", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    If result Is Nothing Then
        MsgBox "В таблице нет колонки 'EAN'. Обработка прекращена"
        End
    Else
        result.Activate
        EanColumn = ActiveCell.Column
    End If
    
    
    'Удаляем лишние строки
'    For iRow = 2 To LastRow
'        If IsEmpty(Cells(iRow, PriceColumn)) Then
'            Rows(iRow).EntireRow.Delete 'Если нет цены
'            iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'            LastRow = LastRow - 1  ' Обновляем общее количество строк
'        End If
'        If IsEmpty(Cells(iRow, "I")) Then
'            Rows(iRow).EntireRow.Delete  'Если нет обложки
'            iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'            LastRow = LastRow - 1  ' Обновляем общее количество строк
'        End If
'        If InStr(Cells(iRow, SeriesColumn).Value, "ОГЭ") > 0 Or _
'           InStr(Cells(iRow, SeriesColumn).Value, "ЕГЭ") > 0 Then
'           Rows(iRow).EntireRow.Delete
'           iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'            LastRow = LastRow - 1  ' Обновляем общее количество строк
'        End If
'        If InStr(Cells(iRow, NameColumn).Value, "ОГЭ") > 0 Or _
'           InStr(Cells(iRow, NameColumn).Value, "ЕГЭ") > 0 Then
'           Rows(iRow).EntireRow.Delete
'           iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'            LastRow = LastRow - 1  ' Обновляем общее количество строк
'        End If
'        If IsEmpty(Cells(iRow, "X")) Then
'            Rows(iRow).EntireRow.Delete
'            iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'            LastRow = LastRow - 1  ' Обновляем общее количество строк
'        End If
'        'If IsEmpty(Cells(iRow, IsbnColumn)) And IsEmpty(Cells(iRow, EanColumn)) Then
'        '    Rows(iRow).EntireRow.Delete
'        '    iRow = iRow - 1  ' Корректировка счетчика из-за удаления строки
'        '    LastRow = LastRow - 1  ' Обновляем общее количество строк
'        'End If
'    Next iRow
    
    Dim ws As Worksheet
    Set ws = ActiveSheet ' Или укажите конкретный лист
    
    LastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row ' Определяем последнюю строку в колонке A
    
    Dim i As Long
    Dim DeleteRows As Range
    
    For i = LastRow To 2 Step -1 ' Идем снизу вверх!
        Dim ShouldDelete As Boolean
        ShouldDelete = False
        
        ' Проверяем все условия через OR'
        ShouldDelete = ShouldDelete Or IsEmpty(ws.Cells(i, PriceColumn))
        ShouldDelete = ShouldDelete Or IsEmpty(ws.Cells(i, "I"))
        ShouldDelete = ShouldDelete Or (InStr(ws.Cells(i, SeriesColumn).Value, "ОГЭ") > 0)
        ShouldDelete = ShouldDelete Or (InStr(ws.Cells(i, SeriesColumn).Value, "ЕГЭ") > 0)
        ShouldDelete = ShouldDelete Or (InStr(ws.Cells(i, NameColumn).Value, "ОГЭ") > 0)
        ShouldDelete = ShouldDelete Or (InStr(ws.Cells(i, NameColumn).Value, "ЕГЭ") > 0)
        ShouldDelete = ShouldDelete Or IsEmpty(ws.Cells(i, "X"))
        'ShouldDelete = ShouldDelete Or (IsEmpty(ws.Cells(i, IsbnColumn)) And IsEmpty(ws.Cells(i, EanColumn)))
        
        If ShouldDelete Then
            If DeleteRows Is Nothing Then
                Set DeleteRows = ws.Rows(i)
            Else
                Set DeleteRows = Union(DeleteRows, ws.Rows(i))
            End If
        End If
    Next i
    
    ' Удаляем все отмеченные строки за один раз'
    If Not DeleteRows Is Nothing Then
        DeleteRows.Delete
    End If
    
    'Определяем количество товаров (заполненных строк) в получившейся таблице
    Set result = Cells.Find(What:="Стоимость", LookIn:= _
        xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False)
    LastRow = ActiveSheet.Cells(ActiveSheet.Rows.Count, PriceColumn).End(xlUp).Row
    
    'Очищаем столбцы
'    Cells(2, BestsellersColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, DeluxeColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, GiftsColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, SchoolColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, SelfdevelopColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, ChilddevelopColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, AudioColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, ChildreadingColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, ReligionColumn).Resize(LastRow - 1).ClearContents
'    Cells(2, NotebooksColumn).Resize(LastRow - 1).ClearContents
    Dim columnsToClear As Variant
    columnsToClear = Array(BestsellersColumn, DeluxeColumn, GiftsColumn, SchoolColumn, _
                          SelfdevelopColumn, ChilddevelopColumn, AudioColumn, _
                          ChildreadingColumn, ReligionColumn, NotebooksColumn)
    
    With ActiveSheet
        For i = LBound(columnsToClear) To UBound(columnsToClear)
            .Cells(2, columnsToClear(i)).Resize(LastRow - 1).ClearContents
        Next i
    End With
    
    For iRow = 2 To LastRow
    
        'Заполняем колонки для будущих разделов на сайте по критериям
        If InStr(Cells(iRow, SeriesColumn).Value, "бестселлер") > 0 Or _
           InStr(Cells(iRow, SeriesColumn).Value, "Бестселлер") > 0 Then Cells(iRow, BestsellersColumn).Value = "Бестселлер" 'В раздел "Бестселлер"
        If InStr(Cells(iRow, SeriesColumn).Value, "Подарок") > 0 Or _
            InStr(Cells(iRow, SeriesColumn).Value, "подарок") > 0 Or _
           InStr(Cells(iRow, SeriesColumn).Value, "Подароч") > 0 Or _
           InStr(Cells(iRow, SeriesColumn).Value, "подароч") > 0 Then _
           Cells(iRow, GiftsColumn).Value = "Подарок" 'В раздел "Подарок"
        If InStr(Cells(iRow, SeriesColumn).Value, "Дорогие") > 0 Or _
           InStr(Cells(iRow, SeriesColumn).Value, "дорогие") Then _
            Cells(iRow, DeluxeColumn).Value = "Deluxe" 'В раздел "Delux"
        If Cells(iRow, PriceColumn).Value > 6000 Then _
            Cells(iRow, DeluxeColumn).Value = "Deluxe" 'В раздел "Delux"
        If Cells(iRow, CategoryColumn).Value = "1" Or Cells(iRow, CategoryColumn).Value = "2" Then _
            Cells(iRow, BestsellersColumn).Value = "Бестселлер" 'В раздел "Бестселлер"
        If InStr(Cells(iRow, SeriesColumn).Value, "блокнот") > 0 Or _
            InStr(Cells(iRow, "BI").Value, "блокнот") > 0 Then Cells(iRow, NotebooksColumn).Value = "Блокнот" 'В раздел "Блокнот,Дневник,Тетрадь"
        If InStr(Cells(iRow, "BI").Value, "Учебная литература") > 0 Then _
            Cells(iRow, SchoolColumn).Value = "Школа" 'В раздел "Школа"
        If InStr(Cells(iRow, "O").Value, "дневник") > 0 Or _
            InStr(Cells(iRow, "BI").Value, "дневник") > 0 Then Cells(iRow, NotebooksColumn).Value = "Дневник" 'В раздел "Блокнот,Дневник,Тетрадь"
        If Cells(iRow, "G").Value = "." Then Cells(iRow, "G").Value = ""
        If Cells(iRow, "O").Value = "РЕЛИГИЯ. ИСТОРИЯ РЕЛИГИИ. МОЛИТВЕННИКИ" Then _
            Cells(iRow, ReligionColumn).Value = "Религия" 'В раздел "Религия"
        If Cells(iRow, "O").Value = "РАЗВИТИЕ ДЕТЕЙ (0-3 ЛЕТ)" Then _
            Cells(iRow, ChilddevelopColumn).Value = "Развитие" 'В раздел "Развитие"
        If Cells(iRow, "O").Value = "ДЕТСКАЯ ДОСУГОВАЯ ЛИТЕРАТУРА (4 ЛЕТ И СТАРШЕ)" Then _
            Cells(iRow, ChildreadingColumn).Value = "Детям" 'В раздел "Развитие"
        If Cells(iRow, "O").Value = "Ежедневники" Or _
            Cells(iRow, "O").Value = "Дневники" Then _
            Cells(iRow, ChilddevelopColumn).Value = "Дневник" 'В раздел "Блокнот,Дневник,Тетрадь"
        If Cells(iRow, "O").Value = "Для рисования" Then _
            Cells(iRow, ChildreadingColumn).Value = "Блокнот" 'В раздел "Блокнот,Дневник,Тетрадь"
        If Cells(iRow, "O").Value = "Для рисования" Then _
            Cells(iRow, ChildreadingColumn).Value = "Блокнот" 'В раздел "Блокнот,Дневник,Тетрадь"
        If Cells(iRow, "BK").Value = "Саморазвитие" Then _
            Cells(iRow, SelfdevelopColumn).Value = "Саморазвитие" 'В раздел "Саморазвитие"
        If Cells(iRow, "BJ").Value = "Детская художественная литература" Then _
            Cells(iRow, ChildreadingColumn).Value = "Детям" 'В раздел "Детям"
        If Cells(iRow, "BG").Value = "Аудиокнига" Then _
            Cells(iRow, AudioColumn).Value = "Аудиокнига"
        If Cells(iRow, "AE").Value = "New" Then _
            Cells(iRow, "AE").Value = "Первоиздание" 'раздел "Первоиздание"
            
        ' Делаем замены некоторых значений для корректного импорта на сайт
        If Cells(iRow, "G").Value = "." Then Cells(iRow, "G").Value = "" 'Убираем одинокую точку в колонке "Автор"
        If Cells(iRow, "H").Value = "." Then Cells(iRow, "H").Value = "" 'Убираем одинокую точку в колонке "Серия"
        If Cells(iRow, "Y").Value = 0 Then Cells(iRow, "Y").Value = ""
        If Cells(iRow, "Z").Value = 0 Then Cells(iRow, "Z").Value = 0.125
        If Cells(iRow, "AA").Value = "0х0" Then Cells(iRow, "AA").Value = ""
        If Cells(iRow, "AB").Value = "бумага " Then Cells(iRow, "AB").Value = ""
        If Cells(iRow, "AD").Value = "7БЦ" Then Cells(iRow, "AD").Value = "Твердый целлоф."
        If Cells(iRow, "AD").Value = "7Б" Then Cells(iRow, "AD").Value = "Твердый кашир."
        If Cells(iRow, "AD").Value = "7" Then Cells(iRow, "AD").Value = "Твердый"
        If Cells(iRow, "AD").Value = "5" Then Cells(iRow, "AD").Value = "Плотный картон"
        If Cells(iRow, "AD").Value = "3" Then Cells(iRow, "AD").Value = "Мягкий"
        If IsEmpty(Cells(iRow, "S")) Then Cells(iRow, "S").Value = Cells(iRow, "X").Value
        If IsEmpty(Cells(iRow, "X")) Then Cells(iRow, "X").Value = Replace(Cells(iRow, "S").Value, "-", "")
    Next
    
    csvFilename = Application.ActiveWorkbook.Path & "\AST_" & Format(Now(), "yyyy-mm-dd_hh-mm-ss") & ".csv"
    Application.DisplayAlerts = False
    
    ActiveSheet.Copy
    ActiveSheet.SaveAs Filename:=csvFilename, _
                         FileFormat:=xlCSV, _
                         Local:=False, _
                         CreateBackup:=False
    
    ' Закрываем временную книгу
    ActiveWorkbook.Close SaveChanges:=False

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Обработка закончена." & "Файл сохранен в: " & csvFilename, vbInformation
    
End Sub

Sub ConvertUnicodeToUTF8(filePath As String)
    Dim ADOStream As Object
    Set ADOStream = CreateObject("ADODB.Stream")
    
    ' Читаем временный Unicode-файл
    With ADOStream
        .Type = 2 ' Text
        .Charset = "unicode"
        .Open
        .LoadFromFile filePath
        Dim textData As String
        textData = .ReadText
        .Close
    End With
    
    ' Записываем в UTF-8
    With ADOStream
        .Type = 2 ' Text
        .Charset = "utf-8"
        .Open
        .WriteText textData
        .SaveToFile filePath, 2 ' Перезаписываем файл
        .Close
    End With
End Sub
