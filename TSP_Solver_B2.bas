Attribute VB_Name = "TSP_Solver_B2"
Option Explicit

Const LICZBA_URUCHOMIEN As Long = 5
Const LICZBA_URUCHOMIEN_NN As Long = 5
Const CZAS_BEZ_POPRAWY As Long = 30
Const MAKS_CZAS_URUCHOMIENIA As Long = 600
Const KONTYNUUJ_OD_POPRZEDNIEGO As Boolean = False
Const WYCZYSC_LOG_NA_POCZATKU As Boolean = False

Private mPrzerwij As Boolean

Public Sub B2_UruchomWszystko()
    UruchomListe Array(48, 76, 127)
End Sub

Public Sub B2_Tylko_48()
    UruchomListe Array(48)
End Sub

Public Sub B2_Tylko_76()
    UruchomListe Array(76)
End Sub

Public Sub B2_Tylko_127()
    UruchomListe Array(127)
End Sub

Public Sub B2_WyczyscLog()
    Dim lg As Worksheet, ost As Long
    Set lg = ThisWorkbook.Worksheets("Solver_log")
    ost = lg.Cells(lg.Rows.Count, 1).End(xlUp).Row
    If ost > 1 Then lg.Range("A2:J" & ost).ClearContents
End Sub

Private Sub UruchomListe(instancje As Variant)
    Dim inst As Variant, t0 As Double
    On Error GoTo Blad
    mPrzerwij = False
    If WYCZYSC_LOG_NA_POCZATKU Then B2_WyczyscLog
    t0 = Timer
    Application.ScreenUpdating = False
    For Each inst In instancje
        UruchomInstancje CLng(inst)
        If mPrzerwij Then Exit For
    Next inst
    Sprzataj
    MsgBox "Gotowe (" & Format((Timer - t0) / 60, "0.0") & " min)." & vbCrLf & _
           "Wyniki: arkusze Podsumowanie i Solver_log.", vbInformation, "TSP - Solver B2"
    Exit Sub
Blad:
    Sprzataj
    MsgBox "Blad " & Err.Number & ": " & Err.Description & vbCrLf & _
           "Wyniki zapisane do tej pory sa w arkuszu Solver_log.", vbExclamation, "TSP - Solver B2"
End Sub

Private Sub Sprzataj()
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ThisWorkbook.Worksheets("Podsumowanie").Activate
    Application.Calculate
End Sub

Private Sub UruchomInstancje(ByVal n As Long)
    Dim wb As Workbook, ws As Worksheet
    Dim zm As Range, cel As Range, startR As Range, nnR As Range
    Dim najlepsza As Variant, najlepszaDl As Double, i As Long

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Model_" & n)
    Set zm = wb.Names("Zmienne_" & n).RefersToRange
    Set cel = wb.Names("Cel_" & n).RefersToRange
    Set startR = wb.Names("Start_" & n).RefersToRange
    Set nnR = wb.Names("TrasaNN_" & n).RefersToRange

    ws.Activate
    UstawModel zm, cel
    najlepszaDl = -1

    For i = 1 To LICZBA_URUCHOMIEN
        If i = 1 Or Not KONTYNUUJ_OD_POPRZEDNIEGO Then zm.Value = startR.Value
        JednoUruchomienie n, "1..n", i, zm, cel, najlepsza, najlepszaDl
        If mPrzerwij Then GoTo Koniec
    Next i

    For i = 1 To LICZBA_URUCHOMIEN_NN
        If i = 1 Or Not KONTYNUUJ_OD_POPRZEDNIEGO Then zm.Value = nnR.Value
        JednoUruchomienie n, "NN", i, zm, cel, najlepsza, najlepszaDl
        If mPrzerwij Then GoTo Koniec
    Next i

Koniec:
    If najlepszaDl >= 0 Then zm.Value = najlepsza
    Application.Calculate
End Sub

Private Sub UstawModel(zm As Range, cel As Range)
    SolverReset
    SolverOk SetCell:=cel.Address, MaxMinVal:=2, ValueOf:=0, _
             ByChange:=zm.Address, Engine:=3, EngineDesc:="Evolutionary"
    SolverAdd CellRef:=zm.Address, Relation:=6
    SolverOptions MaxTime:=MAKS_CZAS_URUCHOMIENIA, MaxTimeNoImp:=CZAS_BEZ_POPRAWY
End Sub

Private Sub JednoUruchomienie(ByVal n As Long, ByVal startNazwa As String, ByVal nr As Long, _
        zm As Range, cel As Range, ByRef najlepsza As Variant, ByRef najlepszaDl As Double)
    Dim t0 As Double, czas As Double, kod As Variant, dl As Variant, dop As Boolean

    Application.StatusBar = "Solver: instancja " & n & ", start " & startNazwa & _
                            ", uruchomienie " & nr & "  (Esc = przerwij)"
    Application.Calculate
    DoEvents

    t0 = Timer
    kod = SolverSolve(UserFinish:=True, ShowRef:="B2_SolverPauza")
    SolverFinish KeepFinal:=1
    czas = Timer - t0
    If czas < 0 Then czas = czas + 86400#

    Application.Calculate
    dl = cel.Value
    dop = CzyPermutacja(zm, n)
    ZapiszLog n, startNazwa, nr, dl, czas, kod, dop, zm

    If dop And Not IsError(dl) Then
        If najlepszaDl < 0 Or dl < najlepszaDl Then
            najlepszaDl = dl
            najlepsza = zm.Value
        End If
    End If

    If Not IsError(kod) Then
        If kod = 6 Then
            If MsgBox("Uruchomienie przerwane (Esc)." & vbCrLf & _
                      "Przerwac cala serie?", vbYesNo + vbQuestion, "TSP - Solver B2") = vbYes Then
                mPrzerwij = True
            End If
        End If
    End If
End Sub

Public Function B2_SolverPauza(Reason As Integer) As Integer
    Select Case Reason
        Case 4, 5
            B2_SolverPauza = 0
        Case Else
            B2_SolverPauza = 1
    End Select
End Function

Private Function CzyPermutacja(zm As Range, ByVal n As Long) As Boolean
    Dim seen() As Boolean, c As Range, v As Variant, k As Long
    ReDim seen(1 To n)
    If zm.Cells.Count <> n Then Exit Function
    For Each c In zm.Cells
        v = c.Value
        If IsError(v) Then Exit Function
        If IsEmpty(v) Then Exit Function
        If Not IsNumeric(v) Then Exit Function
        If Abs(v - Round(v, 0)) > 0.000001 Then Exit Function
        k = CLng(Round(v, 0))
        If k < 1 Or k > n Then Exit Function
        If seen(k) Then Exit Function
        seen(k) = True
    Next c
    CzyPermutacja = True
End Function

Private Function TrasaTekst(zm As Range) As String
    Dim c As Range, s As String
    For Each c In zm.Cells
        If Len(s) > 0 Then s = s & ", "
        s = s & CStr(c.Value)
    Next c
    TrasaTekst = s
End Function

Private Sub ZapiszLog(ByVal n As Long, ByVal startNazwa As String, ByVal nr As Long, _
        ByVal dl As Variant, ByVal czas As Double, ByVal kod As Variant, ByVal dop As Boolean, zm As Range)
    Dim lg As Worksheet, r As Long
    Set lg = ThisWorkbook.Worksheets("Solver_log")
    r = lg.Cells(lg.Rows.Count, 1).End(xlUp).Row + 1
    lg.Cells(r, 1).Value = n
    lg.Cells(r, 2).Value = startNazwa
    lg.Cells(r, 3).Value = nr
    lg.Cells(r, 4).Value = dl
    lg.Cells(r, 4).NumberFormat = "#,##0.00"
    lg.Cells(r, 5).Value = Round(czas, 2)
    lg.Cells(r, 5).NumberFormat = "0.00"
    If IsError(kod) Then
        lg.Cells(r, 6).Value = "#N/A"
        lg.Cells(r, 7).Value = "Model Solvera nie jest kompletny"
    Else
        lg.Cells(r, 6).Value = kod
        lg.Cells(r, 7).Value = OpisStatusu(CLng(kod))
    End If
    lg.Cells(r, 8).Value = IIf(dop, "TAK", "NIE")
    lg.Cells(r, 9).Value = "'" & TrasaTekst(zm)
    lg.Cells(r, 10).Value = Now
    lg.Cells(r, 10).NumberFormat = "yyyy-mm-dd hh:mm:ss"
End Sub

Private Function OpisStatusu(ByVal kod As Long) As String
    Select Case kod
        Case 0: OpisStatusu = "Znaleziono rozwiazanie"
        Case 1: OpisStatusu = "Zbiezne do biezacego rozwiazania"
        Case 2: OpisStatusu = "Nie mozna poprawic rozwiazania (czas bez poprawy)"
        Case 3: OpisStatusu = "Limit iteracji"
        Case 5: OpisStatusu = "Nie znaleziono rozwiazania dopuszczalnego"
        Case 6: OpisStatusu = "Przerwane przez uzytkownika"
        Case 9: OpisStatusu = "Blad w komorce celu lub ograniczen"
        Case 10: OpisStatusu = "Limit czasu uruchomienia"
        Case 13: OpisStatusu = "Blad modelu"
        Case 14: OpisStatusu = "Znaleziono rozwiazanie calkowitoliczbowe (w tolerancji)"
        Case 15: OpisStatusu = "Limit rozwiazan dopuszczalnych"
        Case 16: OpisStatusu = "Limit podproblemow"
        Case 17: OpisStatusu = "Zbiezne w prawdopodobienstwie do rozwiazania globalnego"
        Case 18: OpisStatusu = "Zmienne wymagaja ograniczen gornych i dolnych"
        Case 19: OpisStatusu = "Konflikt granic zmiennych z ograniczeniem dif"
        Case Else: OpisStatusu = "Kod " & kod
    End Select
End Function
