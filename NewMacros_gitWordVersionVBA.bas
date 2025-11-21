Attribute VB_Name = "NewMacros"
Sub SearchWord()
    Dim searchTerm As String
    Dim selectedText As String
    Dim request As Variant
    Dim direction As Long
    Dim countMesage2 As VbMsgBoxResult ' переменная фиксации результата выбора (Ok или )
     ' Проверка, выделен ли текст
    If textHighlighted() = False Then
         MsgBox "Пожалуйста, выделите текст для поиска.", vbInformation
        Exit Sub
    End If
    searchTerm = CountOccurrences(0)
    countMesage = MsgBox("ВКЛЮЧАЯ ВЫДЕЛЕННЫЙ, НАЙДЕНО " & searchTerm & " ФРАГМЕНТОВ. ДЛЯ ВСТАВКИ ПЕРЕНОСА СТРОКИ ПОСЛЕ ВЫДЕЛЕННЫХ ФРАГМЕНТОВ НАЖМИТЕ - ДА (YES), ДЛЯ ВЫХОДА, НАЖМИТЕ - НЕТ (NO).", vbYesNo)   'если выбрать Yes, выполнение продолжится, а если No тогда прекратится
    If vbNo = countMesage Then 'перемещает при предварительном выборе в MsgBox - No, в строку Exit Sub для немедленного выхода из выполнения кода
    Exit Sub
    Else
    direction = СhoosingТoСontinue()
    If direction = 106 Then
    Exit Sub
    Else
    CountOccurrences (direction)
    End If
    End If
    End Sub
Public Function CountOccurrences(direct)
Dim selectedText As String
    Static direction As Long
    Static count As Long
    Dim start_mark As Long
    Dim replay As Long
    Dim foundRange As Range
          
    ' Получаем выделенный текст
    selectedText = Selection.Text
    
    ' Инициализируем счетчик и счетчик получения начального значения поиска
    If IsEmpty(count) Then
        count = 0
    End If
    
    replay = 0
    
    ' Устанавливаем начальную позицию для поиска (начальную точку предварительно выделенного фрагмента)
    Set foundRange = ActiveDocument.Content
    foundRange.Start = Selection.Start
        
    start_mark = foundRange.Start 'запоминаем начальную точку диапазона первичного выделения
    
    ' Ищем все совпадения
    Do
        With foundRange.Find
            .Text = selectedText
            .Forward = True
            .Wrap = wdFindContinue
            .Format = False
            .MatchCase = True ' Установите True, если нужна регистрозависимость
            .MatchWholeWord = False ' Установите True, если нужно искать целые слова
            .Execute
        End With
        
        ' Если совпадение найдено, увеличиваем счетчик и перемещаем позицию для следующего поиска
        If foundRange.Find.Found Then
        direction = direct
        If start_mark = foundRange.Start Or (direction <> 0 And count = 0) Then  'при попадании в диапазон начальной точки (начальной точки первичного выделения) if направляет к ниже расположенному коду replay = replay + 1, для увеличения счетчика на +1
        replay = replay + 1
        If replay = 2 Or (direction <> 0 And count = 0) Then 'когда счетчик replay фиксирует повторное обращение к начальной точке диапазона первичного выделения (replay = 2), тогда If направляет выполнение к нижестоящему коду Exit Do для немедленного выхода из цикла поиска искомого фрагмента
            Exit Do
        End If
        End If
        If direction = 0 Then
            count = count + 1
            Else
        If direction = 6 Then
        Call toTheBottomRow(foundRange)
        End If
            count = count - 1
        End If
            foundRange.Start = foundRange.End + 1
        End If
    Loop
        CountOccurrences = count
    End Function
Public Function textHighlighted() ' проверка есть ли выделение текста
 Dim YesNo As Boolean
 If Selection.Type = wdSelectionIP Then
    YesNo = False
 Else
    YesNo = True
 End If
    textHighlighted = YesNo
End Function
Public Function СhoosingТoСontinue() ' выбор продолжения с помощью MsgBox
Dim countMesage1 As VbMsgBoxResult ' переменная фиксации результата выбора (Yes или No)
Do
  countMesage1 = MsgBox("ВСТАВИТЬ ПОСЛЕ НАЙДЕННЫХ ФРАГМЕНТОВ ПЕРЕНОС СТРОКИ ?", vbYesNo)
  If vbYes = countMesage1 Then
  СhoosingТoСontinue = countMesage1
  Exit Function
  Else
  СhoosingТoСontinue = countMesage1 + 100
  Exit Function
  End If
Loop Until countMesage1 = 6 Or countMesage1 = 106
End Function
Public Sub toTheBottomRow(rng) 'перенос на нижнюю строку(следующую)
Dim rngtTBR As Range
Set rngtTBR = toTheRightOfTheWord(rng, 1)
rngtTBR.StartOf
rngtTBR.InsertBreak Type:=wdLineBreak
End Sub
Public Function toTheRightOfTheWord(rng, cnt) 'перейти к следующему слову с права через указанное в переменной step шагов
Dim rngtTROTW As Range
Dim step As Byte
step = 1
If snt > step Then
step = snt
End If
Set rngtTROTW = rng
rngtTROTW.Start = rngtTROTW.Next(Unit:=wdWord, count:=step).Start
Set toTheRightOfTheWord = rngtTROTW
End Function

Sub DeleteAllLineBreaks()
    ' Заменяет каждый символ переноса строки (^l) на пустой символ.
    Selection.Find.ClearFormatting
    Selection.Find.Replacement.ClearFormatting
    With Selection.Find
        .Text = "^l"
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With
    Selection.Find.Execute Replace:=wdReplaceAll
End Sub

