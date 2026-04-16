Option Explicit

' --- ZMIENNE MODUŁOWE (potrzebne do symulacji domknięć w rekurencji VBA) ---
Private m_Slots As Collection
Private m_Skills As Object
Private m_History As Object
Private m_Available As Collection
Private m_UsedEmps As Object
Private m_CurrentAssignment As Object
Private m_BestAssignment As Object
Private m_MaxAssigned As Integer
Private m_Randomness As Integer

' Zaciągamy surowe dane z bazy (arkusz "lista"). Bez tego ani rusz.
Private Function GetData() As Variant
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("lista")
    GetData = ws.UsedRange.Value
End Function

/** PARSE SKILLS **/
' Przemielenie "x" i "xx" na cyferki (1 i 2). Skrypt musi wiedzieć, kto w czym jest dobry.
Private Function ParseSkills(lista As Variant) As Object
    Dim skills As Object
    Set skills = CreateObject("Scripting.Dictionary")
    
    Dim col As Long, row As Long
    Dim skillName As String, empName As String, v As String
    
    For col = 3 To UBound(lista, 2)
        empName = Trim(CStr(lista(3, col)))
        If empName <> "" Then
            If Not skills.Exists(empName) Then
                skills.Add empName, CreateObject("Scripting.Dictionary")
            End If
        End If
    Next col
    
    For row = 5 To UBound(lista, 1)
        skillName = LCase(Trim(CStr(lista(row, 2))))
        If skillName <> "" Then
            For col = 3 To UBound(lista, 2)
                empName = Trim(CStr(lista(3, col)))
                If empName <> "" Then
                    v = LCase(Trim(CStr(lista(row, col))))
                    If v = "xx" Then
                        skills(empName)(skillName) = 2
                    ElseIf v = "x" Then
                        skills(empName)(skillName) = 1
                    Else
                        skills(empName)(skillName) = 0
                    End If
                End If
            Next col
        End If
    Next row

    Set ParseSkills = skills
End Function

/** WYMAGANIA **/
' ---> TUTAJ MOŻESZ ZMIENIAĆ <---
Private Function GetRequirements(total As Integer) As Object
    ' Ilu ludzi to u was pełen skład na zmianie?
    Const IDEALNA_OBSADA As Integer = 13
    
    Dim reqs As Object
    Set reqs = CreateObject("Scripting.Dictionary")
    
    Dim missing As Integer
    missing = IDEALNA_OBSADA - total
    
    ' Zamiast pisać "komplet" czy "minus1", używamy po prostu liczby brakujących osób.
    ' 0 = komplet, 1 = brakuje jednej osoby, 5 = brakuje 5 osób, itd.
    If missing < 0 Then missing = 0
    If missing > 4 Then missing = 4 ' Bezpiecznik: ładuje najcięższe przewidziane cięcia
    
    Select Case missing
        Case 0
            reqs.Add "naprawy", 2: reqs.Add "stolik", 4: reqs.Add "równanie", 2
            reqs.Add "paskowane", 2: reqs.Add "wózek", 1: reqs.Add "prowadzący", 2
        Case 1
            reqs.Add "naprawy", 2: reqs.Add "stolik", 4: reqs.Add "równanie", 2
            reqs.Add "paskowane", 2: reqs.Add "wózek", 1: reqs.Add "prowadzący", 1
        Case 2
            reqs.Add "naprawy", 1: reqs.Add "stolik", 4: reqs.Add "równanie", 2
            reqs.Add "paskowane", 2: reqs.Add "wózek", 1: reqs.Add "prowadzący", 1
        Case 3
            reqs.Add "naprawy", 1: reqs.Add "stolik", 4: reqs.Add "równanie", 2
            reqs.Add "paskowane", 2: reqs.Add "wózek", 1: reqs.Add "prowadzący", 0
        Case 4
            reqs.Add "naprawy", 1: reqs.Add "stolik", 4: reqs.Add "równanie", 2
            reqs.Add "paskowane", 1: reqs.Add "wózek", 1: reqs.Add "prowadzący", 0
        ' Case 5
        '    reqs.Add "naprawy", 1: reqs.Add "stolik", 3: reqs.Add "równanie", 2 ...
    End Select
    
    ' jakbyś kiedyś potrzebował dodać nowe stanowisko, nie wiem np. magazyn do tej tabeli
    ' to wpisujesz je też tu u góry tak jak bedziesz potrzebował i na dole w function clearDayAssignments()
    
    Set GetRequirements = reqs
End Function

/** DOSTĘPNI **/
' Wyłapywanie tych, co ich dzisiaj nie ma.
Private Function GetAvailableEmployees(ws As Worksheet, col As Long, allEmps As Variant) As Collection
    Dim available As New Collection
    Dim bad As Object
    Set bad = CreateObject("Scripting.Dictionary")
    
    Dim i As Long
    Dim v As String, emp As String
    
    For i = 5 To 54
        v = UCase(Trim(CStr(ws.Cells(i, col).Value)))
        emp = Trim(CStr(ws.Cells(i, 2).Value))
        
        ' ---> TUTAJ MOŻESZ ZMIENIAĆ <---
        ' Jeśli kiedyś dodasz sobie nowy kod nieobecności (np. "OPIEKA" albo "BUNT"), dopisz go do tej listy,
        ' żeby algorytm nie próbował wsadzić tego kogoś do grafiku.
        If v = "KREW" Or v = "UW" Or v = "BADANIA" Or v = "CH" Or v = "TATUSIOWE" Then
            If emp <> "" Then bad(emp) = True
        End If
    Next i
    
    Dim name As Variant
    For Each name In allEmps
        If Not bad.Exists(CStr(name)) Then
            available.Add CStr(name)
        End If
    Next name
    
    Set GetAvailableEmployees = available
End Function

/** PRZYDZIAŁ DNIA **/
' Rdzeń całego systemu (algorytm z nawrotami). Szuka optymalnego ułożenia, a jak zabrnie w ślepą uliczkę, to cofa i próbuje inaczej.
Private Function AssignDay(skills As Object, ws As Worksheet, col As Long, history As Object, randomness As Integer) As Object
    Dim allEmps() As Variant
    Dim keys As Variant, k As Variant
    Dim i As Integer, r As Long
    
    keys = skills.keys
    ReDim allEmps(0 To skills.Count - 1)
    For i = 0 To skills.Count - 1
        allEmps(i) = keys(i)
    Next i
    
    Dim available As Collection
    Set available = GetAvailableEmployees(ws, col, allEmps)
    
    Dim req As Object
    Set req = GetRequirements(available.Count)
    
    ' LOKOWANIE SZTYWNYCH ZMIAN (komórki z wykrzyknikiem, np. "!WÓZEK")
    Dim preAssignedEmps As Object
    Set preAssignedEmps = CreateObject("Scripting.Dictionary")
    
    Dim preAssignedResult As Object
    Set preAssignedResult = CreateObject("Scripting.Dictionary")
    
    Dim pos As Variant
    For Each pos In req.keys
        Set preAssignedResult(pos) = New Collection
    Next pos
    
    Dim v As String, emp As String, posName As String
    For r = 5 To 54
        v = Trim(CStr(ws.Cells(r, col).Value))
        emp = Trim(CStr(ws.Cells(r, 2).Value))
        
        If Left(v, 1) = "!" Then
            posName = LCase(Mid(v, 2))
            If emp <> "" And req.Exists(posName) Then
                If req(posName) > 0 Then req(posName) = req(posName) - 1
                If Not preAssignedEmps.Exists(emp) Then preAssignedEmps.Add emp, True
                preAssignedResult(posName).Add emp
            End If
        End If
    Next r
    
    Dim slots As New Collection
    For Each pos In req.keys
        For i = 1 To req(pos)
            slots.Add CStr(pos)
        Next i
    Next pos
    
    ' Sortujemy dziury do załatania. Najpierw obstawiamy te stanowiska, na które mamy najmniej chętnych.
    SortSlots slots, available, skills, preAssignedEmps
    
    ' Inicjalizacja stanu dla Backtrackingu
    Set m_Slots = slots
    Set m_Skills = skills
    Set m_History = history
    Set m_Available = available
    Set m_CurrentAssignment = CreateObject("Scripting.Dictionary")
    Set m_BestAssignment = CreateObject("Scripting.Dictionary")
    m_MaxAssigned = -1
    m_Randomness = randomness
    
    Set m_UsedEmps = CreateObject("Scripting.Dictionary")
    Dim preEmp As Variant
    For Each preEmp In preAssignedEmps.keys
        m_UsedEmps.Add preEmp, True
    Next preEmp
    
    Backtrack 1
    
    ' Pakujemy wynik do eleganckiego obiektu, z którym reszta kodu sobie poradzi
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    For Each pos In req.keys
        Set result(pos) = New Collection
        ' Ładujemy najpierw sztywno przypisanych
        Dim pEmp As Variant
        For Each pEmp In preAssignedResult(pos)
            result(pos).Add pEmp
        Next pEmp
    Next pos
    
    Dim slotIdx As Variant
    For Each slotIdx In m_BestAssignment.keys
        emp = m_BestAssignment(slotIdx)
        pos = m_Slots(slotIdx)
        result(pos).Add emp
    Next slotIdx
    
    Set AssignDay = result
End Function

Private Function Backtrack(slotIndex As Integer) As Boolean
    ' Zapamiętujemy najlepszy wynik, żeby nie wyjść z pustymi rękami, jak brakuje ludzi do kompletu
    If m_UsedEmps.Count > m_MaxAssigned Then
        m_MaxAssigned = m_UsedEmps.Count
        Set m_BestAssignment = CreateObject("Scripting.Dictionary")
        Dim k As Variant
        For Each k In m_CurrentAssignment.keys
            m_BestAssignment.Add k, m_CurrentAssignment(k)
        Next k
    End If

    If slotIndex > m_Slots.Count Then
        Backtrack = True
        Exit Function
    End If
    
    Dim pos As String
    pos = m_Slots(slotIndex)
    
    Dim candidates As New Collection
    Dim emp As Variant
    For Each emp In m_Available
        If Not m_UsedEmps.Exists(CStr(emp)) Then
            If m_Skills(CStr(emp)).Exists(pos) Then
                If m_Skills(CStr(emp))(pos) > 0 Then
                    candidates.Add CStr(emp)
                End If
            End If
        End If
    Next emp
    
    SortCandidates candidates, pos
    
    ' Puste miejsce? Trudno, lecimy dalej, ratujemy resztę dniówki.
    If candidates.Count = 0 Then
        If Backtrack(slotIndex + 1) Then
            Backtrack = True
            Exit Function
        End If
    End If
    
    ' Sprawdzanie kolejnych kandydatów z listy
    For Each emp In candidates
        m_CurrentAssignment.Add CStr(slotIndex), CStr(emp)
        m_UsedEmps.Add CStr(emp), True
        
        If Backtrack(slotIndex + 1) Then
            Backtrack = True
            Exit Function
        End If
        
        ' Ślepa uliczka - wywalamy chłopa i próbujemy z następnym
        m_UsedEmps.Remove CStr(emp)
        m_CurrentAssignment.Remove CStr(slotIndex)
    Next emp
    
    Backtrack = False
End Function

/** POMOCNICZE SORTOWANIA **/
Private Sub SortSlots(slots As Collection, available As Collection, skills As Object, preAssignedEmps As Object)
    Dim i As Integer, j As Integer
    Dim countA As Integer, countB As Integer
    Dim temp As String
    
    For i = 1 To slots.Count - 1
        For j = i + 1 To slots.Count
            countA = CountCandidates(slots(i), available, skills, preAssignedEmps)
            countB = CountCandidates(slots(j), available, skills, preAssignedEmps)
            If countA > countB Then
                temp = slots(i)
                slots.Remove i
                If i > slots.Count Then
                    slots.Add temp
                Else
                    slots.Add temp, before:=i
                End If
                temp = slots(j)
                slots.Remove j
                If i > slots.Count Then
                    slots.Add temp
                Else
                    slots.Add temp, before:=i
                End If
            End If
        Next j
    Next i
End Sub

Private Function CountCandidates(pos As String, available As Collection, skills As Object, preAssignedEmps As Object) As Integer
    Dim count As Integer
    Dim emp As Variant
    count = 0
    For Each emp In available
        If Not preAssignedEmps.Exists(CStr(emp)) Then
            If skills(CStr(emp)).Exists(pos) Then
                If skills(CStr(emp))(pos) > 0 Then count = count + 1
            End If
        End If
    Next emp
    CountCandidates = count
End Function

Private Sub SortCandidates(candidates As Collection, pos As String)
    Dim i As Integer, j As Integer
    Dim temp As String
    
    For i = 1 To candidates.Count - 1
        For j = i + 1 To candidates.Count
            If CompareCandidates(candidates(i), candidates(j), pos) > 0 Then
                temp = candidates(i)
                candidates.Remove i
                If i > candidates.Count Then
                    candidates.Add temp
                Else
                    candidates.Add temp, before:=i
                End If
                
                temp = candidates(j)
                candidates.Remove j
                If i > candidates.Count Then
                    candidates.Add temp
                Else
                    candidates.Add temp, before:=i
                End If
            End If
        Next j
    Next i
End Sub

Private Function CompareCandidates(empA As String, empB As String, pos As String) As Integer
    Dim flexA As Integer, flexB As Integer
    flexA = GetFlex(empA): flexB = GetFlex(empB)
    
    ' ---> KLUCZOWA ZASADA <---
    ' Jednoskillowcy jak np. Kamil mają wjazd bez kolejki na swoje jedyne stanowisko. 
    ' Mają w dupie tasowanie i historię – robią to, co umieją, byle w ogóle pracować.
    If flexA = 1 And flexB <> 1 Then CompareCandidates = -1: Exit Function
    If flexB = 1 And flexA <> 1 Then CompareCandidates = 1: Exit Function
    
    Dim skillA As Integer, skillB As Integer
    If m_Skills(empA).Exists(pos) Then skillA = m_Skills(empA)(pos) Else skillA = 0
    If m_Skills(empB).Exists(pos) Then skillB = m_Skills(empB)(pos) Else skillB = 0
    
    Dim histA As Integer, histB As Integer
    If m_History.Exists(empA & "_" & pos) Then histA = m_History(empA & "_" & pos) Else histA = 0
    If m_History.Exists(empB & "_" & pos) Then histB = m_History(empB & "_" & pos) Else histB = 0
    
    ' Filtry decyzyjne zależne od ustawionego poziomu rotacji. Odpalają się po kolei.
    If m_Randomness >= 2 And histA <> histB Then
        If histA < histB Then CompareCandidates = -1 Else CompareCandidates = 1
        Exit Function
    End If
    
    If m_Randomness <= 3 And flexA <> flexB Then
        If flexA < flexB Then CompareCandidates = -1 Else CompareCandidates = 1
        Exit Function
    End If
    
    If m_Randomness <= 4 And skillA <> skillB Then
        If skillA > skillB Then CompareCandidates = -1 Else CompareCandidates = 1
        Exit Function
    End If
    
    If Rnd() > 0.5 Then CompareCandidates = -1 Else CompareCandidates = 1
End Function

Private Function GetFlex(emp As String) As Integer
    Dim count As Integer
    count = 0
    Dim pos As Variant
    For Each pos In m_Skills(emp).keys
        If m_Skills(emp)(pos) > 0 Then count = count + 1
    Next pos
    GetFlex = count
End Function

/** ZAPIS **/
' Wrzuca ostateczny werdykt do excela. Pilnuje, żeby nadpisać tylko puste komórki 
' (nie tyka tych, gdzie wcześniej wpisałeś wolne albo sztywne przypisania z !).
Private Sub WriteDayToSheet(ws As Worksheet, dayResult As Object, col As Long)
    Dim i As Long
    Dim pos As Variant, emp As Variant
    Dim empName As String
    
    For Each pos In dayResult.keys
        For Each emp In dayResult(pos)
            For i = 5 To 54
                empName = Trim(CStr(ws.Cells(i, 2).Value))
                If empName = CStr(emp) Then
                    If Trim(CStr(ws.Cells(i, col).Value)) = "" Then
                        ws.Cells(i, col).Value = UCase(pos)
                    End If
                    Exit For
                End If
            Next i
        Next emp
    Next pos
End Sub

/** CZYSZCZENIE DNIA (Zostawia UW, CH itp. w spokoju) **/
' Robi porządek przed nałożeniem nowego grafiku. Kasuje same robocze przydziały.
Private Sub ClearDayAssignments(ws As Worksheet, col As Long)
    Dim i As Long
    Dim v As String
    
    ' ---> TUTAJ MOŻESZ ZMIENIAĆ <---
    ' Lista tagów, które program ma prawo wykasować. Jeśli w getRequirements() dodasz 
    ' np. "MAGAZYN", to musisz to słowo dopisać tutaj (wielkimi literami objęte pionowymi kreskami).
    Const ASSIGNMENTS As String = "|NAPRAWY|STOLIK|RÓWNANIE|PASKOWANE|WÓZEK|PROWADZĄCY|BRAK|"
    
    For i = 5 To 54
        v = UCase(Trim(CStr(ws.Cells(i, col).Value)))
        If v <> "" Then
            ' Wywalamy tylko stanowiska robocze, nieobecności i zablokowane z "!" zostają
            If InStr(ASSIGNMENTS, "|" & v & "|") > 0 Then
                ws.Cells(i, col).Value = "" 
            End If
        End If
    Next i
End Sub

/** NANOSZENIE / NAPRAWA **/
' Główny wyzwalacz akcji. Podpinasz to pod guzik albo odpalasz z menu.
Public Sub NaniesGrafik()
    Randomize ' Odpalenie silnika losowości w VBA
    
    ' ---> TUTAJ MOŻESZ ZMIENIAĆ <---
    ' Ustawienie balansu tasowania ludzi w grafiku. 
    ' 1 = beton (ci sami na tych samych stanowiskach o ile to możliwe)
    ' 5 = max rotacja (codziennie inna robota o ile skille pozwalają)
    Const ROTACJA_LVL As Integer = 5
    
    Dim wsObsada As Worksheet
    On Error Resume Next
    Set wsObsada = ThisWorkbook.Worksheets("obsada stanowisk 2026")
    On Error GoTo 0
    
    If wsObsada Is Nothing Then
        MsgBox "Brak arkusza o nazwie 'obsada stanowisk 2026'!", vbCritical
        Exit Sub
    End If
    
    Dim selRange As Range
    Set selRange = Selection
    If selRange.Worksheet.Name <> "obsada stanowisk 2026" Then
        MsgBox "Zaznacz dni w arkuszu 'obsada stanowisk 2026' przed uruchomieniem!", vbExclamation
        Exit Sub
    End If
    
    Dim startCol As Long, days As Long
    startCol = selRange.Column
    days = selRange.Columns.Count
    
    Dim listaData As Variant
    listaData = GetData()
    
    Dim skills As Object
    Set skills = ParseSkills(listaData)
    
    Dim history As Object
    Set history = CreateObject("Scripting.Dictionary")
    
    Dim d As Long, col As Long
    Dim dayResult As Object
    Dim pos As Variant, emp As Variant, histKey As String
    
    Application.ScreenUpdating = False ' Przyspieszamy działanie Excela
    
    For d = 0 To days - 1
        col = startCol + d
        
        ' 1. Oczyszczamy przedpole (tylko robocze stanowiska lecą w kosz)
        ClearDayAssignments wsObsada, col
        
        ' 2. Silnik przelicza wszystko od nowa uwzględniając obecny stan (L4, urlopy)
        Set dayResult = AssignDay(skills, wsObsada, col, history, ROTACJA_LVL)
        
        ' 3. Zapisujemy w arkuszu na bieżąco
        WriteDayToSheet wsObsada, dayResult, col
        
        ' 4. Aktualizujemy zeszyt z historią
        For Each pos In dayResult.keys
            For Each emp In dayResult(pos)
                histKey = CStr(emp) & "_" & CStr(pos)
                If history.Exists(histKey) Then
                    history(histKey) = history(histKey) + 1
                Else
                    history.Add histKey, 1
                End If
            Next emp
        Next pos
    Next d
    
    Application.ScreenUpdating = True
    MsgBox "Grafik na zaznaczone dni został wygenerowany pomyślnie!", vbInformation, "Sukces"
End Sub