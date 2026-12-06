Attribute VB_Name = "Farben_Makros"
Option Explicit

' =====================================================================
'  Farben fuer die Projektseiten (Projektbericht) - Version 2
'  Verwendet die DESIGNFARBEN von Excel (wie in der Farbpalette ausgewaehlt):
'    Kopfzeile  = Blau, Akzent 5, heller 60 %  + Schrift FRUTIGER, fett
'    Budget     = Gruen, Akzent 6, heller 60 %
'    Obligo     = Blau, Akzent 1, heller 60 %
'    IST        = Orange, Akzent 2, heller 60 %
'    PLAN       = Gold, Akzent 4, heller 60 %
'    Block 3    = Weiss, Hintergrund 1, dunkler 15 %  (Betraege: Gruen, Akzent 6, heller 60 %)
'
'  Bedienung: Bereich markieren (mehrere Bereiche mit Strg) -> Makro starten
'  Achtung: Makro-Aenderungen lassen sich NICHT mit Strg+Z rueckgaengig machen.
'           Vorher eine Kopie der Datei speichern.
' =====================================================================

' ---- Schriftart der Kopfzeile: genauen Namen mit Makro "FarbeAnzeigen" pruefen
Private Const SCHRIFT_KOPF As String = "Frutiger LT 45 Light"

Private Const HELLER_60 As Double = 0.599993896298105   ' Excel-Wert fuer "heller 60 %"
Private Const DUNKLER_15 As Double = -0.149998474074526 ' Excel-Wert fuer "dunkler 15 %"
Private Const MAX_ZEILE As Long = 80     ' Automatik: so weit nach unten suchen
Private Const MAX_SPALTE As Long = 30   ' Automatik: so weit nach rechts suchen (30 = AD)
' ---- Hilfe: Cost-Spalten in "Personal-Ressourcenplanung"
Private Const PRP_NAME As String = "Personal-Ressourcenplanung"
Private Const HILFE_MONATE As String = "10/2026,12/2026,01/2027,12/2027,01/2028"   ' Monat/Jahr, frei aenderbar
Private Const HILFE_MARKE As String = "### Hilfe PRP-Spalten ###"
Private Const HILFE_ZEILEN As Long = 18
Private Const HILFE_SPALTEN As Long = 2
' ---- Rueckgaengig: so viele Laeufe werden gemerkt (nur solange Excel offen ist)
Private Const MAX_LAEUFE As Long = 30
' ---- Summenbereich in "Personal-Ressourcenplanung"
Private Const SUMMEN_TITEL As String = "Summenbereich"
Private Const SUMMEN_ENDE As Long = 400     ' letzte Zeile des Summenbereichs in den neuen Formeln

Private mLaeufe As Collection        ' Stapel: je Lauf Array(Name, Zeit, Collection der Datensaetze)
Private mAktuell As Collection       ' Datensaetze des laufenden Makros
Private mAktuellName As String
Private mAktuellGemerkt As Boolean

Private Function AuswahlOK() As Boolean
    If TypeName(Selection) <> "Range" Then
        MsgBox "Bitte zuerst einen Zellbereich markieren.", vbExclamation
        AuswahlOK = False
    Else
        AuswahlOK = True
    End If
End Function

Private Sub Designfarbe(ByVal ziel As Range, ByVal akzent As Long)
    Merken ziel
    With ziel.Interior
        .Pattern = xlSolid
        .ThemeColor = akzent
        .TintAndShade = HELLER_60
    End With
End Sub

Private Sub FaerbeAuswahl(ByVal akzent As Long)
    If Not AuswahlOK Then Exit Sub
    LaufBeginnen KlassenName(akzent)
    Designfarbe Selection, akzent
End Sub

' ---------------- Block 2 ----------------
Sub F_Kopfzeile()
    ' Zeile mit "Gesamtbudget", "IST Ausgaben", "PLAN Ausgaben 2026" ... (z. B. A9:O9)
    If Not AuswahlOK Then Exit Sub
    LaufBeginnen "Kopfzeile"
    Designfarbe Selection, xlThemeColorAccent5
    Selection.Font.Name = SCHRIFT_KOPF
    Selection.Font.Bold = True
End Sub

Sub F_Budget()
    ' 3 Zeilen unter "Gesamtbudget" + Zeile "gesamt" + gruener Teil in Spalte O
    FaerbeAuswahl xlThemeColorAccent6
End Sub

Sub F_Obligo()
    ' Block unter "Obligo <Jahr>"
    FaerbeAuswahl xlThemeColorAccent1
End Sub

Sub F_IST()
    ' Block unter "Ausg. IST" / "IST Ausgaben"
    FaerbeAuswahl xlThemeColorAccent2
End Sub

Sub F_PLAN()
    ' Bloecke unter "PLAN <Zeitraum>" ... "PLAN Ausgaben Projektende"
    FaerbeAuswahl xlThemeColorAccent4
End Sub

' ---------------- Block 3: "IST - Vorjahre" bis "Projektende" ----------------
Sub F_Restbudget()
    ' Markieren: diese Zeilen von Spalte A bis EINSCHLIESSLICH der Spalte mit den Betraegen
    ' (z. B. A19:F21). Links: Weiss, Hintergrund 1, dunkler 15 %; Betragsspalte: Gruen, Akzent 6, heller 60 %.
    ' Schrift und Zahlenformat bleiben unveraendert.
    Dim bereich As Range, n As Long
    If Not AuswahlOK Then Exit Sub
    LaufBeginnen "Restbudget"
    For Each bereich In Selection.Areas
        n = bereich.Columns.Count
        If n < 2 Then
            MsgBox "Bitte von Spalte A bis zur Betragsspalte markieren (mind. 2 Spalten).", vbExclamation
            Exit Sub
        End If
        Merken bereich
        With bereich.Resize(, n - 1).Interior
            .Pattern = xlSolid
            .ThemeColor = xlThemeColorDark1
            .TintAndShade = DUNKLER_15
        End With
        Designfarbe bereich.Columns(n), xlThemeColorAccent6
    Next bereich
End Sub

' ---------------- Legende ----------------
Sub F_Legende()
    ' Fuegt ab der aktiven Zelle die Legende ein (z. B. Zelle O18 unten rechts).
    ' Reihenfolge wie in der Vorlage: Budget / Restbudget, (Obligo), IST, PLAN.
    ' Die Zeile "Obligo" nur, wenn die Seite einen Obligo-Block hat.
    Dim z As Range, mitObligo As Boolean, zeilen As Long, i As Long, warBelegt As Boolean
    Set z = ActiveCell
    mitObligo = (MsgBox("Legende MIT Obligo?" & vbCrLf & vbCrLf & _
                        "Ja    = Budget / Obligo / IST / PLAN" & vbCrLf & _
                        "Nein  = Budget / IST / PLAN", _
                        vbYesNo + vbQuestion, "Legende") = vbYes)
    zeilen = IIf(mitObligo, 5, 4)
    warBelegt = (Application.WorksheetFunction.CountA(z.Resize(zeilen, 1)) > 0)
    If warBelegt Then
        If MsgBox("Die Zellen sind nicht leer (z. B. alte Legende). Ueberschreiben?", _
                  vbYesNo + vbQuestion, "Legende") = vbNo Then Exit Sub
    End If
    LaufBeginnen "Legende"
    Merken z.Resize(zeilen + 1, 1), True
    If warBelegt Then z.Resize(zeilen, 1).Interior.Pattern = xlNone   ' alte Farben entfernen
    z.Value = "Legende"
    z.Font.Bold = True
    i = 1
    LegendenZeile z.Offset(i, 0), "Budget / Restbudget", xlThemeColorAccent6: i = i + 1
    If mitObligo Then
        LegendenZeile z.Offset(i, 0), "Obligo (gebunden)", xlThemeColorAccent1: i = i + 1
    End If
    LegendenZeile z.Offset(i, 0), "IST Ausgaben (gebucht)", xlThemeColorAccent2: i = i + 1
    LegendenZeile z.Offset(i, 0), "PLAN Ausgaben (Prognose)", xlThemeColorAccent4
    ' Rest einer alten, laengeren Legende entfernen (nur wenn dort wirklich Legendentext steht)
    If Not mitObligo Then
        If LCase$(CStr(z.Offset(zeilen, 0).Value)) Like "plan ausgaben*" Then
            z.Offset(zeilen, 0).ClearContents
            z.Offset(zeilen, 0).Interior.Pattern = xlNone
        End If
    End If
End Sub

Private Sub LegendenZeile(ByVal ziel As Range, ByVal txt As String, ByVal akzent As Long)
    ziel.Value = txt
    Designfarbe ziel, akzent
End Sub

Sub F_LegendeNeuFaerben()
    ' Bestehende Legende behalten, nur die Farben anpassen:
    ' die Zellen der Legende markieren (ohne "Legende"-Ueberschrift) und Makro starten.
    ' Die Farbe wird anhand des Textes gewaehlt.
    Dim c As Range, t As String
    If Not AuswahlOK Then Exit Sub
    LaufBeginnen "Legende neu faerben"
    For Each c In Selection.Cells
        t = LCase$(Trim$(CStr(c.Value)))
        If t Like "budget*" Or t Like "restbudget*" Then
            Designfarbe c, xlThemeColorAccent6
        ElseIf t Like "obligo*" Then
            Designfarbe c, xlThemeColorAccent1
        ElseIf t Like "ist*" Then
            Designfarbe c, xlThemeColorAccent2
        ElseIf t Like "plan*" Then
            Designfarbe c, xlThemeColorAccent4
        End If
    Next c
End Sub

' ---------------- Hilfen ----------------
Sub FarbeAnzeigen()
    ' Zeigt Farbe und Schrift der aktiven Zelle an (zum Vergleich mit der Vorlage)
    Dim c As Range, f As Long, info As String
    Set c = ActiveCell
    f = c.Interior.Color
    info = "Schriftart: " & c.Font.Name & vbCrLf & _
           "Fett: " & IIf(c.Font.Bold, "ja", "nein") & vbCrLf & _
           "RGB: " & (f Mod 256) & ", " & ((f \ 256) Mod 256) & ", " & (f \ 65536) & vbCrLf
    On Error Resume Next
    info = info & "Designfarbe (Akzent): " & (c.Interior.ThemeColor - 4) & vbCrLf & _
                  "Helligkeit: " & Format(c.Interior.TintAndShade * 100, "0") & " %"
    On Error GoTo 0
    MsgBox info, vbInformation, "Zelle " & c.Address(False, False)
End Sub

Sub Tastenkuerzel_An()
    Dim p As String
    p = "'" & ThisWorkbook.Name & "'!"
    Application.OnKey "^+K", p & "F_Kopfzeile"
    Application.OnKey "^+B", p & "F_Budget"
    Application.OnKey "^+O", p & "F_Obligo"
    Application.OnKey "^+I", p & "F_IST"
    Application.OnKey "^+P", p & "F_PLAN"
    Application.OnKey "^+R", p & "F_Restbudget"
    Application.OnKey "^+Z", p & "Rueckgaengig_LetzterLauf"
    MsgBox "Tastenkuerzel aktiv:" & vbCrLf & _
           "Strg+Umschalt+K  Kopfzeile (Blau Akzent 5, Frutiger, fett)" & vbCrLf & _
           "Strg+Umschalt+B  Budget (Gruen Akzent 6)" & vbCrLf & _
           "Strg+Umschalt+O  Obligo (Blau Akzent 1)" & vbCrLf & _
           "Strg+Umschalt+I  IST (Orange Akzent 2)" & vbCrLf & _
           "Strg+Umschalt+P  PLAN (Gold Akzent 4)" & vbCrLf & _
           "Strg+Umschalt+R  IST-Vorjahre bis Projektende (grau + Betraege gruen)" & vbCrLf & _
           "Strg+Umschalt+Z  letzten Lauf rueckgaengig machen", vbInformation
End Sub

Sub Tastenkuerzel_Aus()
    Application.OnKey "^+K"
    Application.OnKey "^+B"
    Application.OnKey "^+O"
    Application.OnKey "^+I"
    Application.OnKey "^+P"
    Application.OnKey "^+R"
    Application.OnKey "^+Z"
End Sub

' =====================================================================
'  AUTOMATIK: erkennt die Bloecke anhand der Beschriftungen
'    - Kopfzeile  = Zeile, in der Spalte A mit "Gesamtbudget" beginnt
'                   -> ganze Zeile Blau Akzent 5, Schrift SCHRIFT_KOPF, fett
'    - Bloecke    = jede Ueberschrift in der Kopfzeile bestimmt die Farbe der
'                   BEREITS GEFAERBTEN Zellen darunter, bis einschliesslich "gesamt":
'                     ...Budget... / ...Mittel... / Gesamt... -> Gruen Akzent 6
'                       (bei Budget/Mittel zusaetzlich alle Zellen mit Zahlen, auch ohne Farbe)
'                     ...Obligo...              -> Blau Akzent 1
'                     ...PLAN... / ...PLN...    -> Gold Akzent 4
'                     ...IST... / ...Ausg...    -> Orange Akzent 2
'                     sonst -> unveraendert, im Bericht gemeldet
'    - Zeile "gesamt" (Spalte A) -> fett
'    - Restbudget = Zeilen unter "gesamt", deren Text in Spalte A mit
'                   IST / PLAN / PLN / Restbudget / Projektmittel beginnt
'                   -> links Weiss dunkler 15 %, erste Betragsspalte Gruen Akzent 6, alles fett
'    - Legende    = Zellen unter "Legende" werden nach ihrem Text umgefaerbt
'  Nach dem Lauf oeffnet sich eine neue Arbeitsmappe mit einem Bericht.
' =====================================================================

Sub Auto_AktivesBlatt()
    ' Zum Testen: nur das gerade angezeigte Blatt bearbeiten
    Dim wb As Workbook, grund As String, sicherung As String
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    If Not IstProjektseite(ActiveSheet, grund) Then
        MsgBox "Blatt '" & ActiveSheet.Name & "' ist keine Projektseite:" & vbCrLf & grund & _
               vbCrLf & vbCrLf & "Es wurde nichts geaendert.", vbExclamation, "Automatisch faerben"
        Exit Sub
    End If
    sicherung = SicherungAnlegen(wb)
    If Len(sicherung) = 0 Then Exit Sub
    LaufBeginnen "Automatik: " & ActiveSheet.Name
    BerichtAusgeben wb.Name, "Sicherungskopie: " & sicherung & vbCrLf & vbCrLf & _
                    BlattFormatieren(ActiveSheet)
End Sub

Sub Auto_AlleProjektseiten()
    ' Bearbeitet alle PROJEKTSEITEN ab dem 3. Blatt der aktiven Arbeitsmappe.
    ' Projektseite = A1/A2 beginnt mit "Projektbericht", es gibt eine Zeile
    ' "Gesamtbudget" und darunter eine Zeile "gesamt" in Spalte A.
    Dim wb As Workbook, i As Long, ja As String, nein As String, grund As String
    Dim bericht As String, sicherung As String, anzahl As Long
    Dim auswahl() As Boolean
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    If wb.Worksheets.Count < 3 Then
        MsgBox "Diese Arbeitsmappe hat weniger als 3 Blaetter.", vbExclamation
        Exit Sub
    End If

    ReDim auswahl(1 To wb.Worksheets.Count)
    For i = 3 To wb.Worksheets.Count
        If IstProjektseite(wb.Worksheets(i), grund) Then
            auswahl(i) = True
            anzahl = anzahl + 1
            ja = ja & "  " & wb.Worksheets(i).Name & vbCrLf
        Else
            nein = nein & "  " & wb.Worksheets(i).Name & "  (" & grund & ")" & vbCrLf
        End If
    Next i
    If anzahl = 0 Then
        MsgBox "Ab Blatt 3 wurde keine Projektseite gefunden. Es wurde nichts geaendert." & _
               vbCrLf & vbCrLf & Left$(nein, 800), vbExclamation, "Automatisch faerben"
        Exit Sub
    End If
    If MsgBox("Arbeitsmappe: " & wb.Name & vbCrLf & vbCrLf & _
              "WIRD BEARBEITET (" & anzahl & "):" & vbCrLf & Left$(ja, 450) & vbCrLf & _
              "WIRD UEBERSPRUNGEN:" & vbCrLf & IIf(Len(nein) = 0, "  (keine)" & vbCrLf, Left$(nein, 350)) & vbCrLf & _
              "Vorher wird automatisch eine Sicherungskopie gespeichert. Fortfahren?", _
              vbYesNo + vbQuestion, "Automatisch faerben") = vbNo Then Exit Sub

    sicherung = SicherungAnlegen(wb)
    If Len(sicherung) = 0 Then Exit Sub
    LaufBeginnen "Automatik: alle Projektseiten in " & wb.Name

    On Error GoTo Fehler
    Application.ScreenUpdating = False
    For i = 3 To wb.Worksheets.Count
        If auswahl(i) Then bericht = bericht & BlattFormatieren(wb.Worksheets(i)) & vbCrLf
    Next i
    Application.ScreenUpdating = True
    BerichtAusgeben wb.Name, "Sicherungskopie: " & sicherung & vbCrLf & vbCrLf & bericht & _
                    IIf(Len(nein) > 0, "Nicht bearbeitet (keine Projektseite):" & vbCrLf & nein, "")
    Exit Sub
Fehler:
    Application.ScreenUpdating = True
    MsgBox "Fehler bei Blatt " & i & ": " & Err.Description & vbCrLf & _
           "Sicherungskopie: " & sicherung & vbCrLf & _
           "Bisher bearbeitet:" & vbCrLf & Left$(bericht, 600), vbCritical
End Sub

Private Function IstProjektseite(ByVal ws As Worksheet, ByRef grund As String) As Boolean
    Dim kopf As Long
    grund = ""
    If Not (LCase$(TextVon(ws.Range("A1"))) Like "projektbericht*" Or _
            LCase$(TextVon(ws.Range("A2"))) Like "projektbericht*") Then
        grund = "kein 'Projektbericht' in A1"
        Exit Function
    End If
    kopf = FindeZeileA(ws, 4, MAX_ZEILE, "gesamtbudget*")
    If kopf = 0 Then
        grund = "keine Zeile 'Gesamtbudget' in Spalte A"
        Exit Function
    End If
    If FindeZeileA(ws, kopf + 1, kopf + 20, "gesamt") = 0 Then
        grund = "keine Zeile 'gesamt' unter 'Gesamtbudget'"
        Exit Function
    End If
    If ws.ProtectContents Then
        grund = "Blatt ist geschuetzt"
        Exit Function
    End If
    IstProjektseite = True
End Function

Private Function SicherungAnlegen(ByVal wb As Workbook) As String
    ' Speichert eine Kopie (aktueller Stand) im selben Ordner; die offene Datei bleibt unveraendert.
    ' Rueckgabe: Pfad der Kopie, oder "" wenn es nicht geklappt hat (dann wird nichts gefaerbt).
    Dim basis As String, endung As String, p As String, pos As Long, ziel As String
    If Len(wb.Path) = 0 Then
        MsgBox "Die Datei wurde noch nie gespeichert, daher kann keine Sicherungskopie angelegt werden." & _
               vbCrLf & "Bitte zuerst speichern. Es wurde nichts geaendert.", vbExclamation, "Sicherungskopie"
        Exit Function
    End If
    pos = InStrRev(wb.Name, ".")
    If pos > 0 Then
        basis = Left$(wb.Name, pos - 1)
        endung = Mid$(wb.Name, pos)
    Else
        basis = wb.Name
        endung = ".xlsx"
    End If
    If InStr(wb.Path, "/") > 0 And InStr(wb.Path, "\") = 0 Then
        p = wb.Path & "/"
    Else
        p = wb.Path & Application.PathSeparator
    End If
    ziel = p & basis & "_vor_Farben_" & Format(Now, "yyyymmdd_hhnnss") & endung
    On Error Resume Next
    wb.SaveCopyAs ziel
    If Err.Number <> 0 Then
        MsgBox "Sicherungskopie konnte nicht gespeichert werden:" & vbCrLf & Err.Description & _
               vbCrLf & vbCrLf & "Ziel: " & ziel & vbCrLf & "Es wurde nichts geaendert.", vbCritical, "Sicherungskopie"
        Exit Function
    End If
    On Error GoTo 0
    SicherungAnlegen = ziel
End Function

Private Function ZielMappe() As Workbook
    Dim wb As Workbook
    On Error Resume Next
    Set wb = ActiveWorkbook
    On Error GoTo 0
    If wb Is Nothing Then
        MsgBox "Keine bearbeitbare Arbeitsmappe aktiv." & vbCrLf & _
               "Bei 'Geschuetzte Ansicht' zuerst 'Bearbeitung aktivieren' klicken.", vbExclamation
        Exit Function
    End If
    If wb.Name = ThisWorkbook.Name Then
        MsgBox "Bitte zuerst die Arbeitsmappe anklicken, die gefaerbt werden soll " & _
               "(nicht " & ThisWorkbook.Name & ").", vbExclamation
        Exit Function
    End If
    Set ZielMappe = wb
End Function

Private Function BlattFormatieren(ByVal ws As Worksheet) As String
    Dim r As String, kopf As Long, ges As Long, letzte As Long
    Dim c As Long, ende As Long, txt As String, akz As Long, n As Long

    r = "[" & ws.Name & "]" & vbCrLf
    If ws.ProtectContents Then
        BlattFormatieren = r & "  UEBERSPRUNGEN: Blatt ist geschuetzt" & vbCrLf
        Exit Function
    End If

    kopf = FindeZeileA(ws, 4, MAX_ZEILE, "gesamtbudget*")
    If kopf = 0 Then
        BlattFormatieren = r & "  UEBERSPRUNGEN: keine Zeile mit 'Gesamtbudget' in Spalte A" & vbCrLf
        Exit Function
    End If
    ges = FindeZeileA(ws, kopf + 1, kopf + 20, "gesamt")
    If ges = 0 Then
        BlattFormatieren = r & "  UEBERSPRUNGEN: keine Zeile 'gesamt' in Spalte A unter Zeile " & kopf & vbCrLf
        Exit Function
    End If
    letzte = LetzteSpalte(ws, kopf)

    ' Kopfzeile
    With ws.Range(ws.Cells(kopf, 1), ws.Cells(kopf, letzte))
        Designfarbe .Cells, xlThemeColorAccent5
        .Font.Name = SCHRIFT_KOPF
        .Font.Bold = True
    End With
    r = r & "  Kopfzeile: Zeile " & kopf & " (A:" & SpName(letzte) & ")" & vbCrLf

    ' Bloecke unter den Ueberschriften
    c = 1
    Do While c <= letzte
        txt = TextVon(ws.Cells(kopf, c))
        If Len(txt) > 0 Then
            ende = c
            Do While ende + 1 <= letzte
                If Len(TextVon(ws.Cells(kopf, ende + 1))) > 0 Then Exit Do
                ende = ende + 1
            Loop
            akz = Klasse(txt)
            If akz <> 0 Then
                n = FaerbeGefuellte(ws.Range(ws.Cells(kopf + 1, c), ws.Cells(ges, ende)), akz, _
                                    IstBudgetTitel(LCase$(txt)))
                r = r & "  " & SpName(c) & ":" & SpName(ende) & "  '" & txt & "' -> " & _
                    KlassenName(akz) & " (" & n & " Zellen)" & vbCrLf
            Else
                r = r & "  " & SpName(c) & ":" & SpName(ende) & "  '" & txt & _
                    "' -> NICHT gefaerbt (unbekannt), bitte manuell" & vbCrLf
            End If
            c = ende + 1
        Else
            c = c + 1
        End If
    Loop

    ' Zeile "gesamt" fett
    Merken ws.Range(ws.Cells(ges, 1), ws.Cells(ges, letzte))
    ws.Range(ws.Cells(ges, 1), ws.Cells(ges, letzte)).Font.Bold = True
    r = r & "  Zeile 'gesamt': " & ges & " fett" & vbCrLf

    r = r & RestbudgetFormatieren(ws, ges)
    r = r & LegendeUmfaerben(ws)
    BlattFormatieren = r
End Function

Private Function RestbudgetFormatieren(ByVal ws As Worksheet, ByVal ges As Long) As String
    Dim z As Long, erste As Long, letzteZ As Long, t As String, s As Long, wertSp As Long
    Dim weitere As String

    For z = ges + 1 To ges + 15
        t = LCase$(TextVon(ws.Cells(z, 1)))
        If t Like "ist*" Or t Like "plan*" Or t Like "pln*" Or _
           t Like "restbudget*" Or t Like "projektmittel*" Then
            If erste = 0 Then erste = z
            letzteZ = z
        ElseIf Len(t) > 0 And erste > 0 Then
            Exit For
        End If
    Next z
    If erste = 0 Then
        RestbudgetFormatieren = "  Restbudget: NICHT gefunden, bitte manuell" & vbCrLf
        Exit Function
    End If

    For s = 2 To MAX_SPALTE
        If Application.WorksheetFunction.Count(ws.Range(ws.Cells(erste, s), ws.Cells(letzteZ, s))) > 0 Then
            wertSp = s
            Exit For
        End If
    Next s
    If wertSp = 0 Then
        RestbudgetFormatieren = "  Restbudget: Zeilen " & erste & "-" & letzteZ & _
                                ", aber keine Betraege gefunden - bitte manuell" & vbCrLf
        Exit Function
    End If

    Merken ws.Range(ws.Cells(erste, 1), ws.Cells(letzteZ, wertSp))
    With ws.Range(ws.Cells(erste, 1), ws.Cells(letzteZ, wertSp - 1)).Interior
        .Pattern = xlSolid
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = DUNKLER_15
    End With
    Designfarbe ws.Range(ws.Cells(erste, wertSp), ws.Cells(letzteZ, wertSp)), xlThemeColorAccent6
    ws.Range(ws.Cells(erste, 1), ws.Cells(letzteZ, wertSp)).Font.Bold = True

    For s = wertSp + 1 To MAX_SPALTE
        If Application.WorksheetFunction.Count(ws.Range(ws.Cells(erste, s), ws.Cells(letzteZ, s))) > 0 Then
            weitere = weitere & SpName(s) & " "
        End If
    Next s
    RestbudgetFormatieren = "  Restbudget: Zeilen " & erste & "-" & letzteZ & _
        ", grau A:" & SpName(wertSp - 1) & ", Betraege " & SpName(wertSp) & " gruen, fett" & vbCrLf
    If Len(weitere) > 0 Then
        RestbudgetFormatieren = RestbudgetFormatieren & _
            "    Hinweis: weitere Betraege in Spalte " & weitere & "- nicht gefaerbt, bitte pruefen" & vbCrLf
    End If
End Function

Private Function LegendeUmfaerben(ByVal ws As Worksheet) As String
    Dim f As Range, k As Long, t As String, n As Long, akz As Long
    Set f = ws.UsedRange.Find(What:="Legende", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If f Is Nothing Then
        LegendeUmfaerben = "  Legende: keine gefunden" & vbCrLf
        Exit Function
    End If
    For k = 1 To 6
        t = LCase$(TextVon(f.Offset(k, 0)))
        If Len(t) = 0 Then Exit For
        akz = 0
        If t Like "budget*" Or t Like "restbudget*" Then
            akz = xlThemeColorAccent6
        ElseIf t Like "obligo*" Then
            akz = xlThemeColorAccent1
        ElseIf t Like "ist*" Then
            akz = xlThemeColorAccent2
        ElseIf t Like "plan*" Then
            akz = xlThemeColorAccent4
        End If
        If akz <> 0 Then
            Designfarbe f.Offset(k, 0), akz
            n = n + 1
        End If
    Next k
    LegendeUmfaerben = "  Legende: " & f.Address(False, False) & ", " & n & " Zeilen umgefaerbt" & vbCrLf
End Function

Private Function Klasse(ByVal txt As String) As Long
    Dim t As String
    t = LCase$(txt)
    If IstBudgetTitel(t) Then
        Klasse = xlThemeColorAccent6
    ElseIf InStr(t, "obligo") > 0 Then
        Klasse = xlThemeColorAccent1
    ElseIf InStr(t, "plan") > 0 Or InStr(t, "pln") > 0 Then
        Klasse = xlThemeColorAccent4
    ElseIf t Like "gesamt*" Then
        Klasse = xlThemeColorAccent6
    ElseIf InStr(t, "ist") > 0 Or InStr(t, "ausg") > 0 Then
        Klasse = xlThemeColorAccent2
    Else
        Klasse = 0
    End If
End Function

Private Function KlassenName(ByVal akz As Long) As String
    Select Case akz
        Case xlThemeColorAccent6: KlassenName = "Gruen (Budget)"
        Case xlThemeColorAccent1: KlassenName = "Blau Akzent 1 (Obligo)"
        Case xlThemeColorAccent4: KlassenName = "Gold (PLAN)"
        Case xlThemeColorAccent2: KlassenName = "Orange (IST)"
        Case Else: KlassenName = "?"
    End Select
End Function

Private Function IstBudgetTitel(ByVal t As String) As Boolean
    ' Ueberschriften mit "Budget" oder "Mittel" (z. B. Gesamtbudget, Verfuegbares Budget 2026, Mittel 2026)
    IstBudgetTitel = (InStr(t, "budget") > 0 Or InStr(t, "mittel") > 0)
End Function

Private Function FaerbeGefuellte(ByVal bereich As Range, ByVal akz As Long, _
                                 Optional ByVal auchZahlen As Boolean = False) As Long
    ' Faerbt Zellen um, die bereits eine Fuellfarbe haben (= "Originalfarbblock").
    ' Bei Budget-Bloecken (auchZahlen = True) zusaetzlich alle Zellen mit einer Zahl.
    Dim z As Range, n As Long, mitZahl As Boolean
    For Each z In bereich.Cells
        mitZahl = False
        If auchZahlen Then
            If Not IsError(z.Value) Then
                If Not IsEmpty(z.Value) And IsNumeric(z.Value) And VarType(z.Value) <> vbString Then mitZahl = True
            End If
        End If
        If IstGefuellt(z) Or mitZahl Then
            Designfarbe z, akz
            n = n + 1
        End If
    Next z
    FaerbeGefuellte = n
End Function

Private Function IstGefuellt(ByVal z As Range) As Boolean
    If z.Interior.Pattern = xlNone Then Exit Function
    If z.Interior.Color = RGB(255, 255, 255) Then Exit Function
    IstGefuellt = True
End Function

Private Function FindeZeileA(ByVal ws As Worksheet, ByVal von As Long, ByVal bis As Long, _
                             ByVal muster As String) As Long
    Dim z As Long
    For z = von To bis
        If LCase$(TextVon(ws.Cells(z, 1))) Like muster Then
            FindeZeileA = z
            Exit Function
        End If
    Next z
End Function

Private Function LetzteSpalte(ByVal ws As Worksheet, ByVal zeile As Long) As Long
    Dim c As Long
    For c = MAX_SPALTE To 1 Step -1
        If Len(TextVon(ws.Cells(zeile, c))) > 0 Or IstGefuellt(ws.Cells(zeile, c)) Then
            LetzteSpalte = c
            Exit Function
        End If
    Next c
    LetzteSpalte = 1
End Function

Private Function TextVon(ByVal z As Range) As String
    If IsError(z.Value) Then Exit Function
    TextVon = Trim$(CStr(z.Value))
End Function

Private Function SpName(ByVal spalte As Long) As String
    SpName = Split(Cells(1, spalte).Address(True, False), "$")(0)
End Function

Private Sub BerichtAusgeben(ByVal mappe As String, ByVal bericht As String)
    ' Bericht in eine NEUE Arbeitsmappe schreiben (die bearbeitete Mappe bleibt unberuehrt)
    Dim wbB As Workbook, zeilen() As String, i As Long
    Set wbB = Workbooks.Add
    zeilen = Split(bericht, vbCrLf)
    wbB.Worksheets(1).Cells(1, 1).Value = "Bericht Farben - " & mappe & " - " & Format(Now, "dd.mm.yyyy hh:nn")
    wbB.Worksheets(1).Cells(1, 1).Font.Bold = True
    For i = 0 To UBound(zeilen)
        wbB.Worksheets(1).Cells(i + 3, 1).Value = "'" & zeilen(i)
    Next i
    wbB.Worksheets(1).Columns(1).ColumnWidth = 110
End Sub

' =====================================================================
'  HILFE: In welcher Spalte von "Personal-Ressourcenplanung" steht die
'  Cost-Spalte eines Monats? (zum Pruefen der SUMME-Formeln)
'    Hilfe_PRP_AlleBlaetter  -> schreibt auf jedes Projektblatt (ab Blatt 3)
'                               rechts neben den genutzten Bereich einen kleinen Block
'    Hilfe_PRP_AktivesBlatt  -> nur fuer das angezeigte Blatt
'    Hilfe_Loeschen          -> entfernt alle diese Bloecke wieder (nur Inhalte mit Marke)
'  Es werden nur Werte geschrieben, keine Formate.
' =====================================================================

Sub Hilfe_PRP_AlleBlaetter()
    Dim wb As Workbook, prp As Worksheet, karte As Object, i As Long, txt As String
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    If Not KarteVorbereiten(wb, prp, karte) Then Exit Sub
    For i = 3 To wb.Worksheets.Count
        If wb.Worksheets(i).Name <> prp.Name Then
            txt = txt & HilfeBlatt(wb.Worksheets(i), prp, karte) & vbCrLf
        End If
    Next i
    MsgBox KartenText(karte) & vbCrLf & txt, vbInformation, "Hilfe PRP-Spalten"
End Sub

Sub Hilfe_PRP_AktivesBlatt()
    Dim wb As Workbook, prp As Worksheet, karte As Object
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    If Not KarteVorbereiten(wb, prp, karte) Then Exit Sub
    If ActiveSheet.Name = prp.Name Then
        MsgBox KartenText(karte), vbInformation, "Hilfe PRP-Spalten"
        Exit Sub
    End If
    MsgBox KartenText(karte) & vbCrLf & HilfeBlatt(ActiveSheet, prp, karte), vbInformation, "Hilfe PRP-Spalten"
End Sub

Sub Hilfe_Loeschen()
    Dim wb As Workbook, ws As Worksheet, n As Long
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    For Each ws In wb.Worksheets
        n = n + HilfeEntfernen(ws)
    Next ws
    MsgBox n & " Hilfe-Block/Bloecke entfernt.", vbInformation, "Hilfe PRP-Spalten"
End Sub

Private Function KarteVorbereiten(ByVal wb As Workbook, ByRef prp As Worksheet, ByRef karte As Object) As Boolean
    Set prp = PRPBlatt(wb)
    If prp Is Nothing Then
        MsgBox "Blatt '" & PRP_NAME & "' nicht gefunden.", vbExclamation
        Exit Function
    End If
    Set karte = MonatsKarte(prp)
    If karte.Count = 0 Then
        MsgBox "In '" & prp.Name & "' wurden in Zeile 1-8 keine Monatsueberschriften mit 'Cost' gefunden.", vbExclamation
        Exit Function
    End If
    KarteVorbereiten = True
End Function

Private Function PRPBlatt(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If LCase$(Trim$(ws.Name)) = LCase$(PRP_NAME) Then
            Set PRPBlatt = ws
            Exit Function
        End If
    Next ws
    For Each ws In wb.Worksheets
        If InStr(LCase$(ws.Name), "ressourcen") > 0 Then
            Set PRPBlatt = ws
            Exit Function
        End If
    Next ws
End Function

Private Function MonatsKarte(ByVal prp As Worksheet) As Object
    ' Ergebnis: Dictionary  JJJJMM -> Spaltennummer der Cost-Spalte
    Dim d As Object, r As Long, c As Long, lastC As Long, ym As Long, k As Long
    Dim mCol() As Long, mRow() As Long, mYM() As Long, n As Long
    Dim spEnde As Long, cc As Long, rr As Long, costCol As Long
    Set d = CreateObject("Scripting.Dictionary")
    For r = 1 To 10
        c = prp.Cells(r, prp.Columns.Count).End(xlToLeft).Column
        If c > lastC Then lastC = c
    Next r
    ReDim mCol(1 To lastC): ReDim mRow(1 To lastC): ReDim mYM(1 To lastC)
    For c = 1 To lastC
        For r = 1 To 8
            ym = MonatAus(prp.Cells(r, c))
            If ym > 0 Then
                n = n + 1
                mCol(n) = c: mRow(n) = r: mYM(n) = ym
                Exit For
            End If
        Next r
    Next c
    For k = 1 To n
        If k < n Then spEnde = mCol(k + 1) - 1 Else spEnde = mCol(k) + 2
        costCol = 0
        For cc = mCol(k) To spEnde
            For rr = mRow(k) To mRow(k) + 3
                If LCase$(TextVon(prp.Cells(rr, cc))) = "cost" Then
                    costCol = cc
                    Exit For
                End If
            Next rr
            If costCol > 0 Then Exit For
        Next cc
        If costCol > 0 And Not d.Exists(mYM(k)) Then d.Add mYM(k), costCol
    Next k
    Set MonatsKarte = d
End Function

Private Function MonatAus(ByVal z As Range) As Long
    ' Monatsueberschrift erkennen: Datum oder Text wie "Okt 26" / "Jan 2027"
    Dim v As Variant, t As String, teile() As String, m As Long, j As Long
    v = z.Value
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        MonatAus = Year(v) * 100 + Month(v)
        Exit Function
    End If
    If VarType(v) <> vbString Then Exit Function
    t = LCase$(Trim$(Replace(Replace(CStr(v), ".", " "), "'", " ")))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    teile = Split(t, " ")
    If UBound(teile) <> 1 Then Exit Function
    m = MonatsNummer(teile(0))
    If m = 0 Then Exit Function
    If Not IsNumeric(teile(1)) Then Exit Function
    j = CLng(teile(1))
    If j < 100 Then j = 2000 + j
    If j < 2000 Or j > 2100 Then Exit Function
    MonatAus = j * 100 + m
End Function

Private Function MonatsNummer(ByVal s As String) As Long
    Dim k As String
    k = Left$(s, 3)
    If Left$(k, 2) = "m" & ChrW(228) Then
        MonatsNummer = 3
        Exit Function
    End If
    Select Case k
        Case "jan": MonatsNummer = 1
        Case "feb": MonatsNummer = 2
        Case "mrz", "mar", "mae": MonatsNummer = 3
        Case "apr": MonatsNummer = 4
        Case "mai", "may": MonatsNummer = 5
        Case "jun": MonatsNummer = 6
        Case "jul": MonatsNummer = 7
        Case "aug": MonatsNummer = 8
        Case "sep": MonatsNummer = 9
        Case "okt", "oct": MonatsNummer = 10
        Case "nov": MonatsNummer = 11
        Case "dez", "dec": MonatsNummer = 12
    End Select
End Function

Private Function MonatsText(ByVal ym As Long) As String
    Dim namen As Variant
    namen = Array("Jan", "Feb", "M" & ChrW(228) & "r", "Apr", "Mai", "Jun", _
                  "Jul", "Aug", "Sep", "Okt", "Nov", "Dez")
    MonatsText = namen((ym Mod 100) - 1) & " " & Format(ym \ 100 Mod 100, "00")
End Function

Private Function SpalteFuer(ByVal karte As Object, ByVal ym As Long) As String
    If karte.Exists(ym) Then
        SpalteFuer = SpName(karte(ym))
    Else
        SpalteFuer = "nicht gefunden"
    End If
End Function

Private Function BereichFuer(ByVal karte As Object, ByVal ym1 As Long, ByVal ym2 As Long) As String
    If karte.Exists(ym1) And karte.Exists(ym2) Then
        BereichFuer = SpName(karte(ym1)) & ":" & SpName(karte(ym2))
    Else
        BereichFuer = "nicht gefunden"
    End If
End Function

Private Function HilfeMonate() As Long()
    Dim teile() As String, erg() As Long, i As Long, mj() As String
    teile = Split(HILFE_MONATE, ",")
    ReDim erg(0 To UBound(teile))
    For i = 0 To UBound(teile)
        mj = Split(Trim$(teile(i)), "/")
        erg(i) = CLng(mj(1)) * 100 + CLng(mj(0))
    Next i
    HilfeMonate = erg
End Function

Private Function KartenText(ByVal karte As Object) As String
    Dim m() As Long, i As Long, t As String
    m = HilfeMonate()
    t = "Cost-Spalten in '" & PRP_NAME & "':" & vbCrLf
    For i = 0 To UBound(m)
        t = t & "  " & MonatsText(m(i)) & " = " & SpalteFuer(karte, m(i)) & vbCrLf
    Next i
    KartenText = t
End Function

Private Function ProjektDatum(ByVal ws As Worksheet, ByVal muster As String) As Variant
    ' Sucht in Zeile 1-8 eine Zelle mit dem Text (z. B. "bis" oder "laufzeit von*")
    ' und liest das Datum darunter.
    Dim r As Long, c As Long, k As Long, v As Variant, ziel As Range
    Dim versatz As Variant
    versatz = Array(0, 1, 2, -1, 3)
    For r = 1 To 8
        For c = 1 To MAX_SPALTE
            If LCase$(TextVon(ws.Cells(r, c))) Like muster Then
                For k = 0 To UBound(versatz)
                    If c + versatz(k) >= 1 Then
                        Set ziel = ws.Cells(r + 1, c + versatz(k))
                        v = ziel.Value
                        If Not IsError(v) Then
                            If VarType(v) = vbDate Then
                                ProjektDatum = v
                                Exit Function
                            ElseIf VarType(v) = vbString Then
                                If IsDate(v) Then
                                    ProjektDatum = CDate(v)
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                Next k
            End If
        Next c
    Next r
    ProjektDatum = Empty
End Function

Private Function HilfeBlatt(ByVal ws As Worksheet, ByVal prp As Worksheet, ByVal karte As Object) As String
    Dim bis As Variant, von As Variant, ymEnde As Long, m() As Long
    Dim lbl() As String, wert() As String, n As Long, i As Long
    Dim s0 As Long, r As Long, c As Long, versuch As Long

    If ws.ProtectContents Then
        HilfeBlatt = "[" & ws.Name & "] uebersprungen: Blatt geschuetzt"
        Exit Function
    End If
    bis = ProjektDatum(ws, "bis")
    If IsEmpty(bis) Then
        HilfeBlatt = "[" & ws.Name & "] uebersprungen: kein Datum unter 'bis' gefunden"
        Exit Function
    End If
    von = ProjektDatum(ws, "laufzeit von*")
    ymEnde = Year(bis) * 100 + Month(bis)
    m = HilfeMonate()

    ReDim lbl(1 To HILFE_ZEILEN): ReDim wert(1 To HILFE_ZEILEN)
    n = 1: lbl(n) = HILFE_MARKE: wert(n) = "loeschen mit Makro Hilfe_Loeschen"
    n = n + 1: lbl(n) = "Kosten aus Blatt": wert(n) = prp.Name
    For i = 0 To UBound(m)
        n = n + 1: lbl(n) = MonatsText(m(i)) & " Cost": wert(n) = SpalteFuer(karte, m(i))
    Next i
    If Not IsEmpty(von) Then
        n = n + 1: lbl(n) = "Laufzeit von": wert(n) = Format(von, "dd.mm.yyyy")
    End If
    n = n + 1: lbl(n) = "Laufzeit bis": wert(n) = Format(bis, "dd.mm.yyyy")
    n = n + 1: lbl(n) = "Projektende " & MonatsText(ymEnde) & " Cost": wert(n) = SpalteFuer(karte, ymEnde)
    If UBound(m) >= 1 Then
        n = n + 1: lbl(n) = "Bereich " & MonatsText(m(0)) & " - " & MonatsText(m(1))
        wert(n) = BereichFuer(karte, m(0), m(1))
    End If
    If UBound(m) >= 3 Then
        n = n + 1: lbl(n) = "Bereich " & MonatsText(m(2)) & " - " & MonatsText(m(3))
        wert(n) = BereichFuer(karte, m(2), m(3))
    End If
    n = n + 1: lbl(n) = "Bereich " & MonatsText(m(0)) & " - Projektende"
    If ymEnde < m(0) Then
        wert(n) = "Projekt endet vor " & MonatsText(m(0))
    Else
        wert(n) = BereichFuer(karte, m(0), ymEnde)
    End If
    If UBound(m) >= 4 Then
        If ymEnde >= m(4) Then
            n = n + 1: lbl(n) = "Bereich " & MonatsText(m(4)) & " - Projektende"
            wert(n) = BereichFuer(karte, m(4), ymEnde)
        End If
    End If

    ' alten Block entfernen, freie Stelle rechts vom genutzten Bereich suchen
    HilfeEntfernen ws
    For r = 1 To 30
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > s0 Then s0 = c
    Next r
    s0 = s0 + 2
    Do While Application.WorksheetFunction.CountA(ws.Cells(3, s0).Resize(HILFE_ZEILEN, HILFE_SPALTEN)) > 0
        s0 = s0 + 1
        versuch = versuch + 1
        If versuch > 50 Then
            HilfeBlatt = "[" & ws.Name & "] kein freier Platz gefunden"
            Exit Function
        End If
    Loop

    For i = 1 To n
        ws.Cells(2 + i, s0).Value = "'" & lbl(i)
        ws.Cells(2 + i, s0 + 1).Value = "'" & wert(i)
    Next i
    HilfeBlatt = "[" & ws.Name & "] Block in " & SpName(s0) & "3, Projektende " & _
                 MonatsText(ymEnde) & " = " & SpalteFuer(karte, ymEnde)
End Function

Private Function HilfeEntfernen(ByVal ws As Worksheet) As Long
    Dim f As Range, n As Long
    Do
        Set f = ws.UsedRange.Find(What:=HILFE_MARKE, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)
        If f Is Nothing Then Exit Do
        f.Resize(HILFE_ZEILEN, HILFE_SPALTEN).ClearContents
        n = n + 1
        If n > 20 Then Exit Do
    Loop
    HilfeEntfernen = n
End Function

' =====================================================================
'  RUECKGAENGIG (mehrstufig)
'    Jedes Farb-Makro merkt sich vor dem Aendern Farbe, Schrift und Fett
'    jeder betroffenen Zelle (bei der Legende auch den Inhalt).
'    Rueckgaengig_LetzterLauf  -> stellt den letzten Lauf wieder her;
'                                 nochmal ausfuehren = vorletzter Lauf usw.
'    Rueckgaengig_Liste        -> zeigt, welche Laeufe gemerkt sind
'  Die Liste geht verloren, wenn Excel geschlossen wird oder der VBA-Code
'  zurueckgesetzt wird (z. B. Code bearbeitet, Fehlermeldung mit "Beenden").
' =====================================================================

Sub Rueckgaengig_LetzterLauf()
    Dim lauf As Variant, recs As Collection, i As Long, fehler As Long
    If mLaeufe Is Nothing Then GoTo Leer
    If mLaeufe.Count = 0 Then GoTo Leer
    lauf = mLaeufe(mLaeufe.Count)
    Set recs = lauf(2)
    If MsgBox("Rueckgaengig machen:" & vbCrLf & "  " & lauf(0) & vbCrLf & _
              "  (" & Format(lauf(1), "hh:nn:ss") & " Uhr, " & recs.Count & " Zellaenderungen)" & vbCrLf & vbCrLf & _
              "Danach noch " & (mLaeufe.Count - 1) & " weitere Lauf/Laeufe rueckgaengig machbar." & vbCrLf & _
              "Fortfahren?", vbYesNo + vbQuestion, "Rueckgaengig") = vbNo Then Exit Sub

    Application.ScreenUpdating = False
    On Error Resume Next
    For i = recs.Count To 1 Step -1
        Err.Clear
        Wiederherstellen recs(i)
        If Err.Number <> 0 Then fehler = fehler + 1
    Next i
    On Error GoTo 0
    Application.ScreenUpdating = True
    mLaeufe.Remove mLaeufe.Count
    Set mAktuell = Nothing

    MsgBox "Rueckgaengig gemacht: " & lauf(0) & vbCrLf & _
           IIf(fehler > 0, fehler & " Zelle(n) konnten nicht wiederhergestellt werden " & _
               "(z. B. Datei geschlossen oder Blatt umbenannt)." & vbCrLf, "") & _
           "Noch " & mLaeufe.Count & " Lauf/Laeufe in der Liste.", vbInformation, "Rueckgaengig"
    Exit Sub
Leer:
    MsgBox "Nichts zum Rueckgaengigmachen." & vbCrLf & _
           "(Die Liste ist leer, z. B. nach Neustart von Excel oder nach Aenderungen am VBA-Code.)", _
           vbInformation, "Rueckgaengig"
End Sub

Sub Rueckgaengig_Liste()
    Dim i As Long, t As String, lauf As Variant
    If mLaeufe Is Nothing Then
        MsgBox "Keine Laeufe gemerkt.", vbInformation, "Rueckgaengig"
        Exit Sub
    End If
    If mLaeufe.Count = 0 Then
        MsgBox "Keine Laeufe gemerkt.", vbInformation, "Rueckgaengig"
        Exit Sub
    End If
    For i = mLaeufe.Count To 1 Step -1
        lauf = mLaeufe(i)
        t = t & (mLaeufe.Count - i + 1) & ". " & Format(lauf(1), "hh:nn:ss") & "  " & lauf(0) & vbCrLf
        If Len(t) > 900 Then Exit For
    Next i
    MsgBox "Gemerkte Laeufe (1 = wird als naechstes rueckgaengig gemacht):" & vbCrLf & vbCrLf & t, _
           vbInformation, "Rueckgaengig"
End Sub

Private Sub LaufBeginnen(ByVal bezeichnung As String)
    Set mAktuell = New Collection
    mAktuellName = bezeichnung
    mAktuellGemerkt = False
End Sub

Private Sub Merken(ByVal rng As Range, Optional ByVal mitWert As Boolean = False)
    Dim z As Range
    If mAktuell Is Nothing Then LaufBeginnen "Aenderung"
    If Not mAktuellGemerkt Then
        If mLaeufe Is Nothing Then Set mLaeufe = New Collection
        mLaeufe.Add Array(mAktuellName, Now, mAktuell)
        mAktuellGemerkt = True
        Do While mLaeufe.Count > MAX_LAEUFE
            mLaeufe.Remove 1
        Loop
    End If
    For Each z In rng.Cells
        mAktuell.Add Datensatz(z, mitWert)
    Next z
End Sub

Private Function Datensatz(ByVal z As Range, ByVal mitWert As Boolean) As Variant
    Dim tc As Long, tint As Double, f As String
    tc = 0
    On Error Resume Next
    tc = z.Interior.ThemeColor
    If Err.Number <> 0 Then tc = 0
    Err.Clear
    tint = z.Interior.TintAndShade
    Err.Clear
    On Error GoTo 0
    If mitWert Then f = z.Formula
    Datensatz = Array(z.Worksheet.Parent.Name, z.Worksheet.Name, z.Address, _
                      z.Interior.Pattern, z.Interior.Color, tc, tint, _
                      z.Font.Name, z.Font.Bold, mitWert, f)
End Function

Private Sub Wiederherstellen(ByVal d As Variant)
    Dim z As Range
    Set z = Workbooks(d(0)).Worksheets(d(1)).Range(d(2))
    With z.Interior
        If d(3) = xlNone Then
            .Pattern = xlNone
        Else
            .Pattern = d(3)
            If d(5) > 0 Then
                .ThemeColor = d(5)
                .TintAndShade = d(6)
            Else
                .Color = d(4)
            End If
        End If
    End With
    If Not IsNull(d(7)) Then z.Font.Name = d(7)
    If Not IsNull(d(8)) Then z.Font.Bold = d(8)
    If d(9) Then z.Formula = d(10)
End Sub

' =====================================================================
'  SUMMENBEREICH in "Personal-Ressourcenplanung" + Formeln umstellen
'    Summenbereich_Einfuegen  -> fuegt ueber dem gelben Summenbereich eine Zeile
'                                "Summenbereich" ein (Format wie gelber Bereich,
'                                Trennlinie ueber der neuen Zeile)
'    PRP_Formeln_Umstellen    -> ersetzt in allen Blaettern
'                                =SUMME('Personal-Ressourcenplanung'!AW179:BA179)
'                                durch
'                                =SUMMENPRODUKT(('Personal-Ressourcenplanung'!$A$<Titel>:$A$<Ende>=$C$4)
'                                               *'Personal-Ressourcenplanung'!$AW$<Titel>:$BA$<Ende>)
'                                Spalten bleiben wie im alten Formel. Es wird nur ersetzt, wenn
'                                die alte Zeile eine Summenzeile mit dem PSP aus C4 ist und das
'                                Ergebnis gleich bleibt.
' =====================================================================

Sub Summenbereich_Einfuegen()
    Dim wb As Workbook, prp As Worksheet, r As Long, vorhanden As Long, sicherung As String
    Dim lastC As Long, ls As Variant, wt As Variant, farbe As Variant
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    Set prp = PRPBlatt(wb)
    If prp Is Nothing Then
        MsgBox "Blatt '" & PRP_NAME & "' nicht gefunden.", vbExclamation
        Exit Sub
    End If
    If prp.ProtectContents Then
        MsgBox "Blatt '" & prp.Name & "' ist geschuetzt.", vbExclamation
        Exit Sub
    End If
    vorhanden = SummenTitelZeile(prp)
    If vorhanden > 0 Then
        MsgBox "Die Zeile '" & SUMMEN_TITEL & "' gibt es schon (Zeile " & vorhanden & "). Nichts geaendert.", _
               vbInformation, "Summenbereich"
        Exit Sub
    End If
    r = ErsteSummenZeile(prp)
    If r = 0 Then
        MsgBox "In '" & prp.Name & "' wurde keine Zeile mit SUMMEWENN-Formeln gefunden." & vbCrLf & _
               "Nichts geaendert.", vbExclamation, "Summenbereich"
        Exit Sub
    End If
    If MsgBox("Erste Zeile des gelben Summenbereichs: Zeile " & r & "  (" & TextVon(prp.Cells(r, 1)) & ")" & _
              vbCrLf & vbCrLf & "Darueber wird die Zeile '" & SUMMEN_TITEL & "' eingefuegt." & vbCrLf & _
              "Vorher wird eine Sicherungskopie gespeichert. Fortfahren?", _
              vbYesNo + vbQuestion, "Summenbereich") = vbNo Then Exit Sub
    sicherung = SicherungAnlegen(wb)
    If Len(sicherung) = 0 Then Exit Sub

    lastC = prp.UsedRange.Column + prp.UsedRange.Columns.Count - 1
    prp.Rows(r).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromRightOrBelow

    ' Trennlinie: falls sie oben an der alten ersten Summenzeile lag, auf die neue Zeile verschieben
    With prp.Cells(r + 1, 1).Borders(xlEdgeTop)
        ls = .LineStyle
        wt = .Weight
        farbe = .Color
    End With
    If ls <> xlNone Then
        With prp.Range(prp.Cells(r, 1), prp.Cells(r, lastC)).Borders(xlEdgeTop)
            .LineStyle = ls
            .Weight = wt
            .Color = farbe
        End With
        prp.Range(prp.Cells(r + 1, 1), prp.Cells(r + 1, lastC)).Borders(xlEdgeTop).LineStyle = xlNone
    End If
    prp.Cells(r, 1).Value = SUMMEN_TITEL
    prp.Cells(r, 1).Font.Bold = True

    MsgBox "Zeile '" & SUMMEN_TITEL & "' eingefuegt: Zeile " & r & " in '" & prp.Name & "'." & vbCrLf & _
           "Sicherungskopie: " & sicherung, vbInformation, "Summenbereich"
End Sub

Sub PRP_Formeln_Umstellen()
    Dim wb As Workbook, prp As Worksheet, ws As Worksheet, titel As Long, ende As Long
    Dim zellen As Range, z As Range, re As Object, m As Object, f As String
    Dim sp1 As String, sp2 As String, r1 As Long, r2 As Long, psp As String, zpsp As String
    Dim neu As String, kand As Collection, eintrag As Variant, uebersprungen As String
    Dim nUeber As Long, sicherung As String, bericht As String, alt As Variant, nachher As Variant
    Dim nOk As Long, nZurueck As Long, i As Long, grund As String

    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    Set prp = PRPBlatt(wb)
    If prp Is Nothing Then
        MsgBox "Blatt '" & PRP_NAME & "' nicht gefunden.", vbExclamation
        Exit Sub
    End If
    titel = SummenTitelZeile(prp)
    If titel = 0 Then
        MsgBox "In '" & prp.Name & "' gibt es noch keine Zeile '" & SUMMEN_TITEL & "'." & vbCrLf & _
               "Bitte zuerst Summenbereich_Einfuegen ausfuehren.", vbExclamation, "Formeln umstellen"
        Exit Sub
    End If
    ende = SummenEnde(prp)
    If ende = 0 Then Exit Sub

    Set re = SummeMuster(prp)

    Set kand = New Collection
    For Each ws In wb.Worksheets
        If ws.Name <> prp.Name Then
            Set zellen = Nothing
            On Error Resume Next
            Set zellen = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not zellen Is Nothing Then
                For Each z In zellen.Cells
                    Select Case UmstellPruefung(z, prp, titel, ende, re, neu, grund)
                        Case 1
                            kand.Add Array(ws.Name, z.Address(False, False), z.Formula, neu)
                        Case 2, 3
                            uebersprungen = uebersprungen & ws.Name & "!" & z.Address(False, False) & ": " & _
                                            z.Formula & "  -> " & grund & vbCrLf
                            nUeber = nUeber + 1
                    End Select
                Next z
            End If
        End If
    Next ws

    If kand.Count = 0 Then
        BerichtAusgeben wb.Name, "Keine Formel zum Umstellen gefunden." & vbCrLf & vbCrLf & _
                        IIf(nUeber > 0, "Uebersprungen:" & vbCrLf & uebersprungen, "")
        Exit Sub
    End If
    If MsgBox("Gefunden: " & kand.Count & " Formel(n) zum Umstellen" & vbCrLf & _
              "Uebersprungen: " & nUeber & " (Details im Bericht)" & vbCrLf & vbCrLf & _
              "Summenbereich: Zeile " & titel & " bis " & ende & " in '" & prp.Name & "'" & vbCrLf & vbCrLf & _
              "Vorher wird eine Sicherungskopie gespeichert. Fortfahren?", _
              vbYesNo + vbQuestion, "Formeln umstellen") = vbNo Then Exit Sub
    sicherung = SicherungAnlegen(wb)
    If Len(sicherung) = 0 Then Exit Sub

    LaufBeginnen "Formeln umstellen in " & wb.Name
    For i = 1 To kand.Count
        eintrag = kand(i)
        Set z = wb.Worksheets(eintrag(0)).Range(eintrag(1))
        alt = z.Value
        Merken z, True
        z.Formula = eintrag(3)
        z.Calculate
        nachher = z.Value
        If Not IsError(alt) And Not IsError(nachher) And IsNumeric(alt) And IsNumeric(nachher) Then
            If Abs(CDbl(nachher) - CDbl(alt)) > 0.005 Then
                z.Formula = eintrag(2)
                nZurueck = nZurueck + 1
                bericht = bericht & "  ZURUECKGESETZT " & eintrag(0) & "!" & eintrag(1) & ": alter Wert " & _
                          Format(alt, "#,##0.00") & ", neuer Wert " & Format(nachher, "#,##0.00") & vbCrLf
            Else
                nOk = nOk + 1
                bericht = bericht & "  OK " & eintrag(0) & "!" & eintrag(1) & ": " & eintrag(2) & "  ->  " & _
                          z.FormulaLocal & vbCrLf
            End If
        Else
            nOk = nOk + 1
            bericht = bericht & "  OK (Wert nicht vergleichbar) " & eintrag(0) & "!" & eintrag(1) & ": " & _
                      eintrag(2) & "  ->  " & z.FormulaLocal & vbCrLf
        End If
    Next i

    BerichtAusgeben wb.Name, "Sicherungskopie: " & sicherung & vbCrLf & _
        "Umgestellt: " & nOk & ", zurueckgesetzt (Ergebnis haette sich geaendert): " & nZurueck & _
        ", uebersprungen: " & nUeber & vbCrLf & vbCrLf & bericht & vbCrLf & _
        IIf(nUeber > 0, "Uebersprungen:" & vbCrLf & uebersprungen, "")
End Sub

Private Function SummenTitelZeile(ByVal prp As Worksheet) As Long
    Dim r As Long, letzte As Long
    letzte = prp.Cells(prp.Rows.Count, 1).End(xlUp).Row
    For r = 6 To letzte
        If LCase$(TextVon(prp.Cells(r, 1))) = LCase$(SUMMEN_TITEL) Then
            SummenTitelZeile = r
            Exit Function
        End If
    Next r
End Function

Private Function ErsteSummenZeile(ByVal prp As Worksheet) As Long
    ' oberste Zeile (ab Zeile 6), in der eine SUMMEWENN-Formel steht
    Dim zellen As Range, z As Range, best As Long
    On Error Resume Next
    Set zellen = prp.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If zellen Is Nothing Then Exit Function
    For Each z In zellen.Cells
        If z.Row > 5 Then
            If UCase$(z.Formula) Like "=SUMIF(*" Then
                If best = 0 Or z.Row < best Then best = z.Row
            End If
        End If
    Next z
    ErsteSummenZeile = best
End Function

Private Function RegexText(ByVal t As String) As String
    Dim zeichen As Variant, i As Long
    zeichen = Array("\", ".", "(", ")", "[", "]", "{", "}", "+", "*", "?", "^", "$", "|")
    For i = 0 To UBound(zeichen)
        t = Replace(t, zeichen(i), "\" & zeichen(i))
    Next i
    RegexText = t
End Function

Sub PRP_Formeln_Umstellen_Auswahl()
    ' Wie PRP_Formeln_Umstellen, aber nur fuer die markierten Zellen (mehrere Bereiche mit Strg).
    ' Keine Sicherungskopie; rueckgaengig mit Rueckgaengig_LetzterLauf.
    Dim wb As Workbook, prp As Worksheet, ws As Worksheet, titel As Long, ende As Long
    Dim re As Object, z As Range, neu As String, grund As String, alt As Variant, nachher As Variant
    Dim altFormel As String, t As String, nOk As Long, nAnders As Long, nGeprueft As Long
    Dim auswahl As Range
    If Not AuswahlOK Then Exit Sub
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    Set ws = ActiveSheet
    Set prp = PRPBlatt(wb)
    If prp Is Nothing Then
        MsgBox "Blatt '" & PRP_NAME & "' nicht gefunden.", vbExclamation
        Exit Sub
    End If
    If ws.Name = prp.Name Then
        MsgBox "Bitte die Zellen auf einer Projektseite markieren, nicht in '" & prp.Name & "'.", vbExclamation
        Exit Sub
    End If
    titel = SummenTitelZeile(prp)
    If titel = 0 Then
        MsgBox "In '" & prp.Name & "' gibt es noch keine Zeile '" & SUMMEN_TITEL & "'." & vbCrLf & _
               "Bitte zuerst Summenbereich_Einfuegen ausfuehren.", vbExclamation
        Exit Sub
    End If
    ende = SummenEnde(prp)
    If ende = 0 Then Exit Sub
    Set re = SummeMuster(prp)

    LaufBeginnen "Formeln umstellen (Auswahl) in " & ws.Name
    Set auswahl = Selection
    For Each z In auswahl.Cells
        If z.HasFormula Then
            nGeprueft = nGeprueft + 1
            Select Case UmstellPruefung(z, prp, titel, ende, re, neu, grund)
                Case 1
                    altFormel = z.Formula
                    alt = z.Value
                    Merken z, True
                    z.Formula = neu
                    z.Calculate
                    nachher = z.Value
                    If WertGeaendert(alt, nachher) Then
                        z.Formula = altFormel
                        nAnders = nAnders + 1
                        t = t & z.Address(False, False) & ": NICHT geaendert, Ergebnis waere anders (" & _
                            Format(alt, "#,##0.00") & " -> " & Format(nachher, "#,##0.00") & ")" & vbCrLf
                    Else
                        nOk = nOk + 1
                        t = t & z.Address(False, False) & ": OK" & vbCrLf
                    End If
                Case 2
                    t = t & z.Address(False, False) & ": uebersprungen - " & grund & vbCrLf
                Case 3
                    altFormel = z.Formula
                    alt = z.Value
                    Merken z, True
                    z.Formula = neu
                    z.Calculate
                    nachher = z.Value
                    z.Select
                    If MsgBox(z.Address(False, False) & ": " & grund & vbCrLf & vbCrLf & _
                              "Alte Formel:  " & altFormel & vbCrLf & _
                              "Alter Wert:   " & WertText(alt) & vbCrLf & _
                              "Neuer Wert (PSP aus C4):   " & WertText(nachher) & vbCrLf & vbCrLf & _
                              "Trotzdem auf C4 umstellen?", vbYesNo + vbQuestion + vbDefaultButton2, _
                              "PSP passt nicht") = vbYes Then
                        nOk = nOk + 1
                        t = t & z.Address(False, False) & ": OK (auf C4 umgestellt, " & WertText(alt) & " -> " & _
                            WertText(nachher) & ")" & vbCrLf
                    Else
                        z.Formula = altFormel
                        t = t & z.Address(False, False) & ": nicht geaendert (" & grund & ")" & vbCrLf
                    End If
            End Select
        End If
    Next z

    auswahl.Select
    If nGeprueft = 0 Then
        MsgBox "In der Markierung ist keine Formel.", vbInformation, "Formeln umstellen"
    ElseIf Len(t) = 0 Then
        MsgBox "Keine passende Formel =SUMME('" & prp.Name & "'!...) in der Markierung.", vbInformation, "Formeln umstellen"
    Else
        MsgBox "Umgestellt: " & nOk & IIf(nAnders > 0, ", nicht geaendert (Ergebnis anders): " & nAnders, "") & _
               vbCrLf & vbCrLf & Left$(t, 850) & IIf(Len(t) > 850, "..." & vbCrLf, "") & vbCrLf & _
               "Rueckgaengig: Rueckgaengig_LetzterLauf", vbInformation, "Formeln umstellen"
    End If
End Sub

Private Function SummeMuster(ByVal prp As Worksheet) As Object
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^=SUM\('?" & RegexText(Replace(prp.Name, " ", "")) & _
                 "'?!\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)$"
    Set SummeMuster = re
End Function

Private Function UmstellPruefung(ByVal z As Range, ByVal prp As Worksheet, ByVal titel As Long, _
                                 ByVal ende As Long, ByVal re As Object, _
                                 ByRef neu As String, ByRef grund As String) As Long
    ' 0 = keine passende SUMME-Formel, 1 = umstellbar (neu gesetzt), 2 = passt, aber uebersprungen (grund gesetzt)
    ' 3 = PSP der Zeile <> C4: neu UND grund gesetzt (nur nach Rueckfrage umstellen)
    Dim f As String, m As Object, sp1 As String, sp2 As String, r1 As Long, r2 As Long
    Dim psp As String, zpsp As String
    neu = "": grund = ""
    f = Replace(z.Formula, " ", "")
    If Not re.Test(f) Then Exit Function
    Set m = re.Execute(f)(0)
    sp1 = UCase$(m.SubMatches(0)): r1 = CLng(m.SubMatches(1))
    sp2 = UCase$(m.SubMatches(2)): r2 = CLng(m.SubMatches(3))
    psp = TextVon(z.Worksheet.Range("C4"))
    zpsp = TextVon(prp.Cells(r1, 1))
    UmstellPruefung = 2
    If z.Worksheet.ProtectContents Then
        grund = "Blatt geschuetzt"
    ElseIf r1 <> r2 Then
        grund = "mehrere Zeilen"
    ElseIf r1 <= titel Then
        grund = "Zeile " & r1 & " liegt nicht im Summenbereich (" & zpsp & ")"
    ElseIf Len(psp) = 0 Then
        grund = "C4 ist leer"
    Else
        neu = "=SUMPRODUCT(('" & prp.Name & "'!$A$" & titel & ":$A$" & ende & "=$C$4)*'" & _
              prp.Name & "'!$" & sp1 & "$" & titel & ":$" & sp2 & "$" & ende & ")"
        If LCase$(zpsp) <> LCase$(psp) Then
            grund = "Zeile " & r1 & " ist " & zpsp & ", aber C4 = " & psp & vbCrLf & "      -> " & _
                    PSPZeileText(prp, psp, titel, ende)
            UmstellPruefung = 3
        Else
            UmstellPruefung = 1
        End If
    End If
End Function

Private Function WertGeaendert(ByVal alt As Variant, ByVal nachher As Variant) As Boolean
    If IsError(alt) Or IsError(nachher) Then Exit Function
    If Not (IsNumeric(alt) And IsNumeric(nachher)) Then Exit Function
    WertGeaendert = (Abs(CDbl(nachher) - CDbl(alt)) > 0.005)
End Function

Private Function WertText(ByVal v As Variant) As String
    If IsError(v) Then
        WertText = "(Fehler)"
    ElseIf IsNumeric(v) And Not IsEmpty(v) Then
        WertText = Format(v, "#,##0.00")
    Else
        WertText = CStr(v)
    End If
End Function

Private Function SummenEnde(ByVal prp As Worksheet) As Long
    ' Feste Endzeile (SUMMEN_ENDE). 0 = Summenbereich ist schon laenger -> abbrechen.
    Dim letzte As Long
    letzte = prp.Cells(prp.Rows.Count, 1).End(xlUp).Row
    If letzte >= SUMMEN_ENDE Then
        MsgBox "Der Summenbereich in '" & prp.Name & "' reicht bis Zeile " & letzte & "," & vbCrLf & _
               "die Formeln wuerden aber nur bis Zeile " & SUMMEN_ENDE & " reichen." & vbCrLf & vbCrLf & _
               "Bitte SUMMEN_ENDE oben im Code erhoehen. Es wurde nichts geaendert.", vbExclamation, "Summenbereich"
        Exit Function
    End If
    If letzte > SUMMEN_ENDE - 30 Then
        MsgBox "Hinweis: Der Summenbereich reicht schon bis Zeile " & letzte & _
               " (Grenze " & SUMMEN_ENDE & "). Bald SUMMEN_ENDE erhoehen.", vbInformation, "Summenbereich"
    End If
    SummenEnde = SUMMEN_ENDE
End Function

Private Function PSPZeileText(ByVal prp As Worksheet, ByVal psp As String, ByVal titel As Long, _
                              ByVal ende As Long) As String
    ' In welcher Zeile des Summenbereichs steht das PSP-Element aus C4?
    Dim r As Long, gefunden As String, n As Long
    For r = titel + 1 To ende
        If LCase$(TextVon(prp.Cells(r, 1))) = LCase$(psp) Then
            gefunden = gefunden & IIf(n > 0, ", ", "") & r & IIf(prp.Rows(r).Hidden, " (ausgeblendet)", "")
            n = n + 1
        End If
    Next r
    If n = 0 Then
        PSPZeileText = "C4 (" & psp & ") steht NICHT im Summenbereich von '" & prp.Name & _
                       "' (neuer Wert waere 0)"
    ElseIf n = 1 Then
        PSPZeileText = "C4 (" & psp & ") steht in '" & prp.Name & "' in Zeile " & gefunden
    Else
        PSPZeileText = "C4 (" & psp & ") steht in '" & prp.Name & "' MEHRFACH: Zeilen " & gefunden & _
                       " (werden addiert)"
    End If
End Function

' =====================================================================
'  PRP_Zeile_Korrigieren_Auswahl
'    Nur fuer markierte Zellen mit =SUMME('Personal-Ressourcenplanung'!AW179:BA179):
'    Wenn die Zeile 179 NICHT das PSP-Element aus C4 ist, wird nur die Zeilennummer
'    auf die Summenzeile des PSP aus C4 geaendert (Spalten bleiben, Formel bleibt SUMME).
'    Vor jeder Aenderung Rueckfrage mit altem und neuem Wert. Rueckgaengig moeglich.
' =====================================================================
Sub PRP_Zeile_Korrigieren_Auswahl()
    Dim wb As Workbook, prp As Worksheet, ws As Worksheet, re As Object, m As Object
    Dim start As Long, ende As Long, auswahl As Range, z As Range, f As String
    Dim sp1 As String, sp2 As String, r1 As Long, r2 As Long, psp As String, zpsp As String
    Dim zielZeile As Long, anzahl As Long, altFormel As String, neuFormel As String
    Dim alt As Variant, nachher As Variant, hinweis As String, t As String, nGeaendert As Long

    If Not AuswahlOK Then Exit Sub
    Set wb = ZielMappe()
    If wb Is Nothing Then Exit Sub
    Set ws = ActiveSheet
    Set prp = PRPBlatt(wb)
    If prp Is Nothing Then
        MsgBox "Blatt '" & PRP_NAME & "' nicht gefunden.", vbExclamation
        Exit Sub
    End If
    If ws.Name = prp.Name Then
        MsgBox "Bitte die Zellen auf einer Projektseite markieren.", vbExclamation
        Exit Sub
    End If
    start = SummenTitelZeile(prp)
    If start = 0 Then start = ErsteSummenZeile(prp) - 1
    If start < 1 Then
        MsgBox "Summenbereich in '" & prp.Name & "' nicht gefunden.", vbExclamation
        Exit Sub
    End If
    ende = prp.Cells(prp.Rows.Count, 1).End(xlUp).Row
    psp = TextVon(ws.Range("C4"))
    If Len(psp) = 0 Then
        MsgBox "C4 ist leer - kein PSP-Element auf dieser Seite.", vbExclamation
        Exit Sub
    End If
    zielZeile = PSPZeile(prp, psp, start, ende, anzahl)
    If anzahl = 0 Then
        MsgBox "C4 (" & psp & ") steht nicht im Summenbereich von '" & prp.Name & "'." & vbCrLf & _
               "Nichts geaendert.", vbExclamation
        Exit Sub
    End If
    If anzahl > 1 Then
        MsgBox PSPZeileText(prp, psp, start, ende) & vbCrLf & vbCrLf & _
               "Gesucht ab Zeile " & start + 1 & " bis " & ende & _
               IIf(SummenTitelZeile(prp) = 0, " (keine Zeile '" & SUMMEN_TITEL & "' vorhanden!)", "") & "." & vbCrLf & _
               "Bitte zuerst den Summenbereich pruefen. Nichts geaendert.", vbExclamation
        Exit Sub
    End If

    Set re = SummeMuster(prp)
    Set auswahl = Selection
    LaufBeginnen "Zeilen korrigieren (Auswahl) in " & ws.Name
    For Each z In auswahl.Cells
        If z.HasFormula Then
            f = Replace(z.Formula, " ", "")
            If re.Test(f) Then
                Set m = re.Execute(f)(0)
                sp1 = UCase$(m.SubMatches(0)): r1 = CLng(m.SubMatches(1))
                sp2 = UCase$(m.SubMatches(2)): r2 = CLng(m.SubMatches(3))
                zpsp = TextVon(prp.Cells(r1, 1))
                If r1 <> r2 Then
                    t = t & z.Address(False, False) & ": uebersprungen - mehrere Zeilen" & vbCrLf
                ElseIf r1 = zielZeile Then
                    t = t & z.Address(False, False) & ": schon richtig (Zeile " & r1 & ")" & vbCrLf
                Else
                    hinweis = ""
                    If r1 <= start Then hinweis = vbCrLf & "ACHTUNG: Zeile " & r1 & " liegt oberhalb des Summenbereichs " & _
                                                 "(Personenzeile, nicht Summe)."
                    altFormel = z.Formula
                    neuFormel = "=SUM('" & prp.Name & "'!" & sp1 & zielZeile & ":" & sp2 & zielZeile & ")"
                    alt = z.Value
                    Merken z, True
                    z.Formula = neuFormel
                    z.Calculate
                    nachher = z.Value
                    z.Select
                    If MsgBox(z.Address(False, False) & ": Zeile " & r1 & " ist " & zpsp & ", aber C4 = " & psp & _
                              hinweis & vbCrLf & _
                              "C4 steht in '" & prp.Name & "' in Zeile " & zielZeile & "." & vbCrLf & vbCrLf & _
                              "Alt:  " & altFormel & "  =  " & WertText(alt) & vbCrLf & _
                              "Neu:  " & neuFormel & "  =  " & WertText(nachher) & vbCrLf & vbCrLf & _
                              "Zeile auf " & zielZeile & " aendern?", vbYesNo + vbQuestion + vbDefaultButton2, _
                              "Zeile korrigieren") = vbYes Then
                        nGeaendert = nGeaendert + 1
                        t = t & z.Address(False, False) & ": Zeile " & r1 & " -> " & zielZeile & "  (" & _
                            WertText(alt) & " -> " & WertText(nachher) & ")" & vbCrLf
                    Else
                        z.Formula = altFormel
                        t = t & z.Address(False, False) & ": nicht geaendert" & vbCrLf
                    End If
                End If
            End If
        End If
    Next z
    auswahl.Select

    If Len(t) = 0 Then
        MsgBox "Keine Formel =SUMME('" & prp.Name & "'!...) in der Markierung.", vbInformation, "Zeile korrigieren"
    Else
        MsgBox "Geaendert: " & nGeaendert & vbCrLf & vbCrLf & Left$(t, 850) & IIf(Len(t) > 850, "..." & vbCrLf, "") & _
               vbCrLf & "Rueckgaengig: Rueckgaengig_LetzterLauf" & vbCrLf & _
               "Danach: PRP_Formeln_Umstellen_Auswahl", vbInformation, "Zeile korrigieren"
    End If
End Sub

Private Function PSPZeile(ByVal prp As Worksheet, ByVal psp As String, ByVal start As Long, _
                          ByVal ende As Long, ByRef anzahl As Long) As Long
    ' erste Zeile im Summenbereich mit diesem PSP; anzahl = wie oft es vorkommt
    Dim r As Long
    anzahl = 0
    For r = start + 1 To ende
        If LCase$(TextVon(prp.Cells(r, 1))) = LCase$(psp) Then
            If anzahl = 0 Then PSPZeile = r
            anzahl = anzahl + 1
        End If
    Next r
End Function
