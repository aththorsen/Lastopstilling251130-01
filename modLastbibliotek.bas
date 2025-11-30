Attribute VB_Name = "modLastbibliotek"
Option Explicit

'========================  modLastbibliotek  ========================
' Offentlige procedurer til opsætning, opret, edit, slet, kontrol

Public Type TKonstrRow
    Konstruktionsdel As String
    Lasttype As String
    ginf As Double
    gsup As Double
    Kilde As String
    Tags As String
End Type


'------------------------------------------------------------
' Initial opsætning / re-opsætning
'------------------------------------------------------------
Public Sub SetupLastbibliotek()
    On Error GoTo EH
    Application.ScreenUpdating = False

    ' REFACTORED: cSheetName -> SHEET_LASTBIBLIOTEK
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)

    ' REFACTORED: Lokal headers-array erstattet af LastbibliotekHeaders() fra modConstants
    Dim headers As Variant
    headers = LastbibliotekHeaders()   ' tidligere hardcoded array

    ' REFACTORED: cTableName -> TABLE_LASTBIBLIOTEK
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    On Error GoTo 0

    If lo Is Nothing Then
        ws.Range("A6").Resize(1, UBound(headers) + 1).Value = headers
        ' tidligere: CreateOrGetTable(ws, cTableName, ...)
        Set lo = CreateOrGetTable(ws, TABLE_LASTBIBLIOTEK, ws.Range("A6:N6"))
    Else
        ' REFACTORED: bruger stadig expectedHeaders (headers)
        EnsureTableColumnsAndHeaders lo, headers
    End If

    ' Kolonnebredder & alignment – ingen konstanter endnu (lav prioritet)
    With ws
        .Columns("A").ColumnWidth = 6     ' COL_KONTROL
        .Columns("B").ColumnWidth = 6     ' COL_SLET
        .Columns("C").ColumnWidth = 6     ' COL_REDIGER
        .Columns("D").ColumnWidth = 6     ' COL_HISTORIK
        .Columns("E").ColumnWidth = 35    ' COL_KONSTRUKTIONSDEL
        .Columns("F").ColumnWidth = 20    ' COL_LASTTYPE
        .Columns("G").ColumnWidth = 12    ' COL_VAEGT_GINF
        .Columns("H").ColumnWidth = 12    ' COL_VAEGT_GSUP
        .Columns("I").ColumnWidth = 45    ' COL_KILDE
        .Columns("J").ColumnWidth = 35    ' COL_TAGS
        .Columns("K").ColumnWidth = 20    ' COL_OPRETTET
        .Columns("L").ColumnWidth = 20    ' COL_KONTROLLERET
        .Columns("M").ColumnWidth = 22    ' COL_STATUS
        .Columns("N").ColumnWidth = 20    ' COL_SENEST_AENDRET
    End With

    ws.Columns("G:H").NumberFormatLocal = FMT_DECIMAL_DEFAULT   ' REFACTORED: "0,00" -> FMT_DECIMAL_DEFAULT

    ' Basisjustering
    ws.Columns("A").HorizontalAlignment = xlCenter
    ws.Columns("B").HorizontalAlignment = xlCenter
    ws.Columns("C").HorizontalAlignment = xlCenter
    ws.Columns("D").HorizontalAlignment = xlCenter
    ws.Columns("E").HorizontalAlignment = xlLeft
    ws.Columns("F").HorizontalAlignment = xlCenter
    ws.Columns("G").HorizontalAlignment = xlCenter
    ws.Columns("H").HorizontalAlignment = xlCenter
    ws.Columns("I").HorizontalAlignment = xlLeft
    ws.Columns("J").HorizontalAlignment = xlLeft
    ws.Columns("K").HorizontalAlignment = xlCenter
    ws.Columns("L").HorizontalAlignment = xlCenter
    ws.Columns("M").HorizontalAlignment = xlCenter
    ws.Columns("I:J").WrapText = True

    EnsureValidationLasttype lo

    With ws.Range("A1:N5")
        .ClearContents
        .Interior.Color = xlNone
        .ClearFormats
    End With
    
    AddOrUpdateSheetButton ws
    AddOrUpdateSearchButton ws

    ' REFACTORED: header-strenge -> kolonnekonstanter (array)
    modUIStyle.HideDropDownsByHeaders lo, Array( _
        COL_KONTROL, COL_SLET, COL_REDIGER, COL_HISTORIK, _
        COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS _
    )

    StyleLastbibliotekSheet ws, lo

    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "SetupLastbibliotek (ikke-destruktiv) fejlede:" & vbCrLf & Err.Description, vbCritical
End Sub

'------------------------------------------------------------
' Vis opret-formular
'------------------------------------------------------------
Public Sub ShowOpretKonstruktionsdel()
    On Error GoTo EH

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK) ' REFACTORED
    Dim lo As ListObject
    On Error Resume Next
    Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    On Error GoTo EH
    If lo Is Nothing Then SetupLastbibliotek

    frmKonstrDel.Show
    Exit Sub
EH:
    MsgBox "Kan ikke vise dialogen: " & Err.Description, vbCritical
End Sub

'------------------------------------------------------------
' Indsæt ny række
'------------------------------------------------------------
Public Sub InsertKonstruktionsdelRow(ByRef r As TKonstrRow)
    On Error GoTo EH

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)

    Dim newRow As ListRow
    Set newRow = GetWritableRow(lo)

    With newRow.Range
        ' REFACTORED: header-strenge -> kolonnekonstanter
        .Cells(1, GetColIndex(lo, COL_KONTROL)).Value = GetSymbol(SYM_UNCHECK_CODE)    ' TODO senere: SymbolUnchecked()
        .Cells(1, GetColIndex(lo, COL_SLET)).Value = GetSymbol(SYM_DELETE_CODE)        ' TODO: SymbolDelete()
        .Cells(1, GetColIndex(lo, COL_REDIGER)).Value = GetSymbol(SYM_EDIT_CODE)       ' TODO: SymbolEdit()
        .Cells(1, GetColIndex(lo, COL_HISTORIK)).Value = GetSymbol(SYM_HISTORY_CODE)   ' TODO: SymbolHistory()

        .Cells(1, GetColIndex(lo, COL_KONSTRUKTIONSDEL)).Value = r.Konstruktionsdel
        .Cells(1, GetColIndex(lo, COL_LASTTYPE)).Value = r.Lasttype
        .Cells(1, GetColIndex(lo, COL_VAEGT_GINF)).Value = r.ginf
        .Cells(1, GetColIndex(lo, COL_VAEGT_GSUP)).Value = r.gsup
        .Cells(1, GetColIndex(lo, COL_KILDE)).Value = r.Kilde
        .Cells(1, GetColIndex(lo, COL_TAGS)).Value = r.Tags

        .Cells(1, GetColIndex(lo, COL_OPRETTET)).Value = FormatStamp(Now)
        .Cells(1, GetColIndex(lo, COL_KONTROLLERET)).Value = ""
        .Cells(1, GetColIndex(lo, COL_STATUS)).Value = STATUS_MISSING ' REFACTORED: statuskonstant (samme navn, men fremover fra modConstants)
        .Cells(1, GetColIndex(lo, COL_SENEST_AENDRET)).Value = ""
    End With
    
    ApplyGHFormatForRow newRow

    LogHistoryEvent HIST_ACT_OPRETTET, r.Konstruktionsdel, "", _
                    "", "", "", "", "", _
                    r.Lasttype, r.ginf, r.gsup, r.Kilde, r.Tags   ' REFACTORED: "Oprettet" -> HIST_ACT_OPRETTET

    Exit Sub
EH:
    MsgBox "Kunne ikke indsætte række: " & Err.Description, vbCritical
End Sub

'------------------------------------------------------------
' Rediger række
'------------------------------------------------------------
Public Sub ApplyRowEdits(ByVal keyName As String, ByVal newLasttype As String, _
                         ByVal newGinf As Double, ByVal newGsup As Double, _
                         ByVal newKilde As String, ByVal newTags As String, _
                         ByVal comment As String)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName) ' REFACTORED
    If lr Is Nothing Then
        MsgBox "Rækken kunne ikke findes til redigering.", vbCritical
        Exit Sub
    End If

    Dim vLasttype$, vKilde$, vTags$
    Dim vGinf#, vGsup#
    vLasttype = NzCell(lr, COL_LASTTYPE)
    vGinf = ReadCellAsDouble(lr, COL_VAEGT_GINF)
    vGsup = ReadCellAsDouble(lr, COL_VAEGT_GSUP)
    vKilde = NzCell(lr, COL_KILDE)
    vTags = NzCell(lr, COL_TAGS)

    SetCell lr, COL_LASTTYPE, newLasttype
    SetCell lr, COL_VAEGT_GINF, newGinf
    SetCell lr, COL_VAEGT_GSUP, newGsup
    SetCell lr, COL_KILDE, newKilde
    SetCell lr, COL_TAGS, newTags

    LogHistoryEvent HIST_ACT_REDIGERET, keyName, comment, _
                    vLasttype, vGinf, vGsup, vKilde, vTags, _
                    newLasttype, newGinf, newGsup, newKilde, newTags

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_MISSING
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)
End Sub

'------------------------------------------------------------
' Soft delete
'------------------------------------------------------------
Public Sub SoftDeleteRow(ByVal keyName As String, ByVal comment As String)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName)
    If lr Is Nothing Then
        MsgBox "Rækken kunne ikke findes til sletning.", vbCritical
        Exit Sub
    End If
    
    If StrComp(NzCell(lr, COL_STATUS), STATUS_DELETE_REQUESTED, vbTextCompare) = 0 Then
        MsgBox "Rækken er allerede anmodet slettet.", vbInformation
        Exit Sub
    End If

    CacheRowForDeletion lr

    Dim oLasttype$, oKilde$, oTags$
    Dim oGinf As Variant, oGsup As Variant
    oLasttype = NzCell(lr, COL_LASTTYPE)
    oKilde = NzCell(lr, COL_KILDE)
    oTags = NzCell(lr, COL_TAGS)
    oGinf = NzCell(lr, COL_VAEGT_GINF)
    oGsup = NzCell(lr, COL_VAEGT_GSUP)
    
    SetCell lr, COL_LASTTYPE, ""
    SetCell lr, COL_VAEGT_GINF, ""
    SetCell lr, COL_VAEGT_GSUP, ""
    SetCell lr, COL_KILDE, ""
    SetCell lr, COL_TAGS, ""

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_DELETE_REQUESTED
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

    LogHistoryEvent HIST_ACT_SLETTET_ANMOD, keyName, Trim$(comment), _
                oLasttype, oGinf, oGsup, oKilde, oTags, _
                "", "", "", "", ""
End Sub

'------------------------------------------------------------
' Toggle kontrol
'------------------------------------------------------------
Public Sub ToggleControl(ByVal Target As Range)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Sub
    If Intersect(Target, lo.DataBodyRange) Is Nothing Then Exit Sub

    Dim lr As ListRow: Set lr = RowFromTarget(lo, Target)
    If lr Is Nothing Then Exit Sub

    Dim keyName As String: keyName = NzCell(lr, COL_KONSTRUKTIONSDEL)
    If Len(keyName) = 0 Then keyName = "(uden navn)"

    Dim cur As String: cur = NzCell(lr, COL_KONTROL)
    Dim status As String: status = NzCell(lr, COL_STATUS)

    Dim userInit As String
    userInit = GetInitials()

    If cur = GetSymbol(SYM_CHECK_CODE) Then
        Dim okRemove As Boolean
        okRemove = ConfirmControl( _
            "Du er ved at fjerne en kontrol." & vbCrLf & vbCrLf & _
            "Ønsker du at fortsætte?", _
            "Fjern kontrol", _
            "Nej, bevar kontrol", _
            "Ja, fjern kontrol" _
        )
        If Not okRemove Then Exit Sub

        Dim remComment As String
        If Not GetControlComment(remComment, _
            "Tilføj evt. en kommentar til fjernelse af kontrol:", _
            "Kommentar (valgfri)") Then
            Exit Sub
        End If

        SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
        SetCell lr, COL_KONTROLLERET, ""
        If status = STATUS_OK Then SetCell lr, COL_STATUS, STATUS_MISSING
        SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

        LogHistorySimple HIST_ACT_KONTROL_FJERNET, keyName, remComment
        Exit Sub
    End If

    If status = STATUS_DELETE_REQUESTED Then
        Dim deleterInitials As String
        deleterInitials = ParseInitialsFromStamp(NzCell(lr, COL_SENEST_AENDRET))

        If Len(deleterInitials) > 0 And StrComp(deleterInitials, userInit, vbTextCompare) = 0 Then
            MsgBox "Du kan ikke kontrollere en sletning, du selv har anmodet om.", vbCritical
            Exit Sub
        End If

        Dim w As frmDeleteWarn
        Set w = New frmDeleteWarn
        w.Configure _
            "Du er ved at godkende en sletning af rækken." & vbCrLf & vbCrLf & _
            "Hvis du fortsætter, slettes rækken fra tabellen." & vbCrLf & _
            "Vil du fortsætte?", _
            "Godkend sletning", _
            "Afbryd", _
            "Ja, slet rækken"
        w.Show
        If Not w.proceed Then Exit Sub

        LogHistorySimple HIST_ACT_SLETTET_GODK, keyName
        PurgeCacheFor keyName
        lr.Delete
        Exit Sub
    End If

    If status = STATUS_MISSING Then
        Dim creatorInitials As String
        creatorInitials = ParseInitialsFromStamp(NzCell(lr, COL_OPRETTET))

        Dim mustWarn As Boolean
        mustWarn = (Len(creatorInitials) > 0 And StrComp(creatorInitials, userInit, vbTextCompare) = 0)

        Dim okControl As Boolean
        If mustWarn Then
            okControl = ConfirmControl( _
                "Rækken bør ikke kontrolleres af samme bruger, som har oprettet den." & vbCrLf & _
                "Ønsker du at fortsætte?", _
                "Advarsel", _
                "Afbryd", _
                "Ja, fortsæt kontrol" _
            )
            If Not okControl Then Exit Sub
        Else
            okControl = ConfirmControl( _
                "Du er ved at kontrollere rækken." & vbCrLf & vbCrLf & _
                "Ønsker du at fortsætte?", _
                "Bekræft kontrol", _
                "Afbryd", _
                "Ja, fortsæt kontrol" _
            )
            If Not okControl Then Exit Sub
        End If

        Dim ctlComment As String
        If Not GetControlComment(ctlComment, _
            "Tilføj evt. en kommentar til kontrollen:", _
            "Kommentar (valgfri)") Then
            Exit Sub
        End If

        SetCell lr, COL_KONTROL, GetSymbol(SYM_CHECK_CODE)
        SetCell lr, COL_KONTROLLERET, FormatStamp(Now)
        SetCell lr, COL_STATUS, STATUS_OK

        LogHistorySimple HIST_ACT_KONTROLLERET, keyName, ctlComment
        Exit Sub
    End If
End Sub

'------------------------------------------------------------
' Hjælpere
'------------------------------------------------------------
Public Function NzCell(lr As ListRow, ByVal header As String) As String
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ix As Long: ix = GetColIndex(lo, header)
    If ix = 0 Then Exit Function
    NzCell = CStr(lr.Range.Cells(1, ix).Value)
End Function

Private Sub SetCell(lr As ListRow, ByVal header As String, ByVal v As Variant)
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ix As Long: ix = GetColIndex(lo, header)
    If ix = 0 Then Exit Sub
    lr.Range.Cells(1, ix).Value = v
End Sub

Public Function FindRowByKey(lo As ListObject, ByVal keyHeader As String, ByVal keyValue As String) As ListRow
    Dim lr As ListRow, ix As Long
    ix = GetColIndex(lo, keyHeader)
    If ix = 0 Then Exit Function

    For Each lr In lo.ListRows
        If StrComp(CStr(lr.Range.Cells(1, ix).Value), keyValue, vbBinaryCompare) = 0 Then
            Set FindRowByKey = lr
            Exit Function
        End If
    Next
End Function

'------------------------------------------------------------
' Ark-knap (opret)
'------------------------------------------------------------
Private Sub AddOrUpdateSheetButton(ByVal ws As Worksheet)
    ' REFACTORED: BTN_NAME lokal -> BTN_OPRET (konstant)
    Const BTN_NAME As String = BTN_OPRET

    On Error Resume Next
    ws.Shapes(BTN_NAME).Delete
    On Error GoTo 0

    Dim leftPos As Double, topPos As Double, w As Double, h As Double
    leftPos = ws.Cells(1, 15).Left
    topPos = ws.Cells(2, 1).Top
    w = 180: h = 28

    Dim shp As Shape
    Set shp = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=leftPos, Top:=topPos, width:=w, Height:=h)
    shp.name = BTN_NAME
    shp.TextFrame.Characters.Text = "Ny konstruktionsdel…"  ' UI-tekst (kan centraliseres senere)
    shp.OnAction = "'" & ThisWorkbook.name & "'!ShowOpretKonstruktionsdel"
End Sub

'------------------------------------------------------------
' Ark-knap #2 (fremsøg historik)
'------------------------------------------------------------
Private Sub AddOrUpdateSearchButton(ByVal ws As Worksheet)
    Const BTN_NAME As String = BTN_FREMSOG_HIST   ' REFACTORED

    On Error Resume Next
    ws.Shapes(BTN_NAME).Delete
    On Error GoTo 0

    Dim leftPos As Double, topPos As Double, w As Double, h As Double
    leftPos = ws.Cells(1, 15).Left
    topPos = ws.Cells(3, 1).Top
    w = 180: h = 28

    Dim shp As Shape
    Set shp = ws.Shapes.AddFormControl(Type:=xlButtonControl, _
                                       Left:=leftPos, Top:=topPos, width:=w, Height:=h)
    shp.name = BTN_NAME
    shp.TextFrame.Characters.Text = "Fremsøg rækkehistorik" ' UI-tekst
    shp.OnAction = "'" & ThisWorkbook.name & "'!ShowHistorySearchAdvanced"
End Sub

Public Function GetSymbol(ByVal code As Long) As String
    GetSymbol = ChrW(code)
End Function

'--- Slette-cache -----------------------------------------------------
Private Sub EnsureDeleteCache()
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE) ' REFACTORED: cDeleteCacheSheet -> SHEET_SLET_CACHE
    If ws.Cells(1, 1).Value = "" Then
        ws.Range("A1:H1").Value = Array( _
            COL_KONSTRUKTIONSDEL, COL_LASTTYPE, COL_VAEGT_GINF, COL_VAEGT_GSUP, COL_KILDE, COL_TAGS, _
            COL_CACHE_DELETED_AT, COL_CACHE_DELETED_BY _
        )
    End If
    On Error Resume Next
    ws.Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

Private Function CacheFindRow(ByVal keyName As String) As Range
    Dim ws As Worksheet, lastRow As Long, r As Long
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE)
    lastRow = ws.Cells(ws.rows.Count, "A").End(xlUp).Row
    For r = 2 To lastRow
        If StrComp(CStr(ws.Cells(r, "A").Value), keyName, vbBinaryCompare) = 0 Then
            Set CacheFindRow = ws.Cells(r, "A")
            Exit Function
        End If
    Next r
End Function

Private Sub CacheRowForDeletion(lr As ListRow)
    EnsureDeleteCache
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(SHEET_SLET_CACHE)

    Dim keyName As String: keyName = NzCell(lr, COL_KONSTRUKTIONSDEL)
    Dim anchor As Range: Set anchor = CacheFindRow(keyName)
    Dim rowIx As Long
    If anchor Is Nothing Then
        rowIx = ws.Cells(ws.rows.Count, "A").End(xlUp).Row + 1
    Else
        rowIx = anchor.Row
    End If

    ws.Cells(rowIx, "A").Value = keyName
    ws.Cells(rowIx, "B").Value = NzCell(lr, COL_LASTTYPE)
    ws.Cells(rowIx, "E").Value = NzCell(lr, COL_KILDE)
    ws.Cells(rowIx, "F").Value = NzCell(lr, COL_TAGS)
    ws.Cells(rowIx, "G").Value = Now
    ws.Cells(rowIx, "H").Value = GetInitials()
    
    Dim d As Double, s As String
    s = NzCell(lr, COL_VAEGT_GINF)
    If TryParseLocalDouble(s, d) Then
        ws.Cells(rowIx, "C").Value = d
    Else
        ws.Cells(rowIx, "C").Value = ""
    End If

    s = NzCell(lr, COL_VAEGT_GSUP)
    If TryParseLocalDouble(s, d) Then
        ws.Cells(rowIx, "D").Value = d
    Else
        ws.Cells(rowIx, "D").Value = ""
    End If
End Sub

Public Sub UndoSoftDeleteRow(ByVal keyName As String, Optional ByVal comment As String = "")
    EnsureDeleteCache
    Dim wsC As Worksheet: Set wsC = ThisWorkbook.Worksheets(SHEET_SLET_CACHE)
    Dim anchor As Range: Set anchor = CacheFindRow(keyName)
    If anchor Is Nothing Then
        MsgBox "Kan ikke fortryde sletning – ingen gemt tilstand fundet for: " & keyName, vbExclamation
        Exit Sub
    End If

    Dim newLasttype$, newKilde$, newTags$
    Dim newGinf As Variant, newGsup As Variant
    Dim d As Double, s As String

    newLasttype = CStr(wsC.Cells(anchor.Row, "B").Value)

    s = CStr(wsC.Cells(anchor.Row, "C").Value)
    If TryParseLocalDouble(s, d) Then
        newGinf = d
    Else
        newGinf = ""            ' bevar “tom”
    End If

    s = CStr(wsC.Cells(anchor.Row, "D").Value)
    If TryParseLocalDouble(s, d) Then
        newGsup = d
    Else
        newGsup = ""            ' bevar “tom”
    End If

    newKilde = CStr(wsC.Cells(anchor.Row, "E").Value)
    newTags = CStr(wsC.Cells(anchor.Row, "F").Value)

    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    Dim lr As ListRow: Set lr = FindRowByKey(lo, COL_KONSTRUKTIONSDEL, keyName)
    If lr Is Nothing Then
        MsgBox "Rækken findes ikke længere i tabellen.", vbCritical
        Exit Sub
    End If

    Dim oldLasttype$, oldKilde$, oldTags$
    Dim oldGinf As Variant, oldGsup As Variant
    oldLasttype = NzCell(lr, COL_LASTTYPE)
    oldGinf = NzCell(lr, COL_VAEGT_GINF)
    oldGsup = NzCell(lr, COL_VAEGT_GSUP)
    oldKilde = NzCell(lr, COL_KILDE)
    oldTags = NzCell(lr, COL_TAGS)

    SetCell lr, COL_LASTTYPE, newLasttype
    SetCell lr, COL_VAEGT_GINF, newGinf
    SetCell lr, COL_VAEGT_GSUP, newGsup
    SetCell lr, COL_KILDE, newKilde
    SetCell lr, COL_TAGS, newTags

    ApplyGHFormatForRow lr

    SetCell lr, COL_KONTROL, GetSymbol(SYM_UNCHECK_CODE)
    SetCell lr, COL_KONTROLLERET, ""
    SetCell lr, COL_STATUS, STATUS_MISSING
    SetCell lr, COL_SENEST_AENDRET, FormatStamp(Now)

    If Len(comment) = 0 Then comment = "Sletning afvist"
    LogHistoryEvent HIST_ACT_SLET_AFVIST, keyName, comment, _
                    oldLasttype, oldGinf, oldGsup, oldKilde, oldTags, _
                    newLasttype, newGinf, newGsup, newKilde, newTags

    wsC.rows(anchor.Row).Delete
End Sub

Private Sub PurgeCacheFor(ByVal keyName As String)
    Dim ws As Worksheet, anchor As Range
    Set ws = GetOrCreateSheet(SHEET_SLET_CACHE)
    Set anchor = CacheFindRow(keyName)
    If Not anchor Is Nothing Then
        ws.rows(anchor.Row).Delete
    End If
End Sub

'------------------------------------------------------------
' Rækkehistorik
'------------------------------------------------------------
Public Sub ShowRowHistoryForKey(ByVal keyName As String)
    On Error GoTo EH
    Application.ScreenUpdating = False

    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()

    Dim wsDest As Worksheet
    Set wsDest = GetOrCreateSheet(SHEET_RAEKKEHISTORIK) ' REFACTORED

    On Error Resume Next
    Do While wsDest.ListObjects.Count > 0
        wsDest.ListObjects(1).Unlist
    Loop
    On Error GoTo 0

    wsDest.Cells.Clear
    wsDest.Range("A2").Value = "Rækkehistorik – " & keyName

    If loHist Is Nothing Or loHist.DataBodyRange Is Nothing Then
        wsDest.Range("A6").Value = "Ingen historik fundet."
        wsDest.Activate: wsDest.Range("A7").Select
        With ActiveWindow
            .FreezePanes = False
            .SplitRow = 6
            .SplitColumn = 0
            .FreezePanes = True
        End With
        wsDest.Range("A1").Select
        GoTo CleanExit
    End If

    ' REFACTORED: historik headers via HistorikHeaders (kun hvis du vil – her forbliver manual)
    Dim ixTid As Long, ixInit As Long, ixHandling As Long, ixKommentar As Long
    Dim ixKey As Long, ixLT As Long, ixGinf As Long, ixGsup As Long, ixKilde As Long, ixTags As Long

    ixTid = loHist.ListColumns(COL_H_TID).Index
    ixInit = loHist.ListColumns(COL_H_INITIALER).Index
    ixHandling = loHist.ListColumns(COL_H_HANDLING).Index
    ixKommentar = loHist.ListColumns(COL_H_KOMMENTAR).Index
    ixKey = loHist.ListColumns(COL_KONSTRUKTIONSDEL).Index
    ixLT = loHist.ListColumns(COL_LASTTYPE).Index
    ixGinf = loHist.ListColumns(COL_VAEGT_GINF).Index
    ixGsup = loHist.ListColumns(COL_VAEGT_GSUP).Index
    ixKilde = loHist.ListColumns(COL_KILDE).Index
    ixTags = loHist.ListColumns(COL_TAGS).Index

    Dim histRows As Collection
    Set histRows = New Collection

    Dim lr As ListRow
    For Each lr In loHist.ListRows
        If StrComp(CStr(lr.Range.Cells(1, ixKey).Value), keyName, vbBinaryCompare) = 0 Then
            histRows.Add lr
        End If
    Next lr

    If histRows.Count = 0 Then
        wsDest.Range("A6").Value = "(Ingen hændelser for denne konstruktionsdel.)"
        wsDest.Activate: wsDest.Range("A7").Select
        With ActiveWindow
            .FreezePanes = False
            .SplitRow = 6
            .SplitColumn = 0
            .FreezePanes = True
        End With
        wsDest.Range("A1").Select
        GoTo CleanExit
    End If

    Dim headers As Variant
    headers = HistorikHeaders() ' REFACTORED

    wsDest.Range("A6").Resize(1, UBound(headers) + 1).Value = headers

    Dim data() As Variant
    ReDim data(1 To histRows.Count, 1 To 10)

    Dim rIx As Long
    For rIx = 1 To histRows.Count
        Set lr = histRows(rIx)
        data(rIx, 1) = lr.Range.Cells(1, ixTid).Value
        data(rIx, 2) = lr.Range.Cells(1, ixInit).Value
        data(rIx, 3) = lr.Range.Cells(1, ixHandling).Value
        data(rIx, 4) = lr.Range.Cells(1, ixKommentar).Value
        data(rIx, 5) = lr.Range.Cells(1, ixKey).Value
        data(rIx, 6) = lr.Range.Cells(1, ixLT).Value
        data(rIx, 7) = lr.Range.Cells(1, ixGinf).Value
        data(rIx, 8) = lr.Range.Cells(1, ixGsup).Value
        data(rIx, 9) = lr.Range.Cells(1, ixKilde).Value
        data(rIx, 10) = lr.Range.Cells(1, ixTags).Value
    Next rIx

    wsDest.Range("A7").Resize(histRows.Count, 10).Value = data

    Dim loDest As ListObject
    Dim lastRow As Long: lastRow = 6 + histRows.Count
    Dim rng As Range: Set rng = wsDest.Range("A6:J" & lastRow)

    On Error Resume Next
    Do While wsDest.ListObjects.Count > 0
        wsDest.ListObjects(1).Unlist
    Loop
    On Error GoTo 0

    Set loDest = wsDest.ListObjects.Add(xlSrcRange, rng, , xlYes)
    loDest.name = TABLE_RAEKKEHISTORIK ' REFACTORED

    On Error Resume Next
    loDest.TableStyle = "TableStyleLight1"
    On Error GoTo 0

    With loDest.Sort
        .SortFields.Clear
        .SortFields.Add Key:=loDest.ListColumns(1).Range, _
                        SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
        .header = xlYes
        .Apply
    End With

    wsDest.Columns("A").NumberFormat = FMT_DATOSTAMP ' REFACTORED

    StyleRaekkehistorikSheet wsDest, loDest, "Rækkehistorik – " & keyName

    wsDest.Activate
    wsDest.Range("A1").Select

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "ShowRowHistoryForKey mislykkedes: " & Err.Description, vbExclamation
End Sub

Private Function ConfirmControl(ByVal message As String, _
                                ByVal caption As String, _
                                ByVal cancelText As String, _
                                ByVal proceedText As String) As Boolean
    Dim d As frmControlWarn
    Set d = New frmControlWarn
    d.Configure message, caption, cancelText, proceedText
    d.Show
    ConfirmControl = d.proceed
    Unload d
End Function

Public Sub ShowHistorySearchAdvanced()
    On Error GoTo EH

    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()
    If loHist Is Nothing Or loHist.DataBodyRange Is Nothing Then
        MsgBox "Der er ingen historik at søge i.", vbInformation
        Exit Sub
    End If

    Dim items As Variant
    items = GetHistoryUniqueKeysArray()
    If IsEmpty(items) Then
        MsgBox "Ingen 'Konstruktionsdel' fundet i historikken.", vbInformation
        Exit Sub
    End If

    Dim term As String
    term = InputBox("Skriv søgetekst (fx dele af navnet, fejl-tolerance tilladt):", _
                    "Avanceret søgning i historik")
    If Len(term) = 0 Then Exit Sub

    modSearch.Search_InitOptionalSettings
    modSearch.Search_EnableInfix = True
    modSearch.Search_PrefixMinLen = 2
    modSearch.Search_MinTokenLenForFuzzy = 4
    modSearch.Search_MaxFuzzyPerToken = 2
    modSearch.Search_InfixMinLen = 3

    Dim results As Variant
    results = modSearch.SearchList(term, items)
    If IsEmpty(results) Then
        MsgBox "Ingen match fundet for: " & Chr(34) & term & Chr(34), vbInformation
        Exit Sub
    End If

    Dim cnt As Long
    cnt = UBound(results, 1)

    If cnt = 1 Then
        Dim ix As Long
        ix = CLng(results(1, 1))
        ShowRowHistoryForKey CStr(items(ix))
        Exit Sub
    End If

    Dim chosen As String
    chosen = PromptUserToChooseKeyScored(results, items, 30, term)
    If Len(chosen) = 0 Then Exit Sub

    ShowRowHistoryForKey chosen
    Exit Sub

EH:
    MsgBox "Avanceret søgning mislykkedes: " & Err.Description, vbCritical
End Sub

Private Function FindMatchingKeysInHistory(ByVal term As String) As Collection
    Dim loHist As ListObject
    Set loHist = EnsureHistoryTable()

    Dim ixKey As Long
    ixKey = loHist.ListColumns(COL_KONSTRUKTIONSDEL).Index ' REFACTORED

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    Dim lr As ListRow, keyVal As String
    Dim needle As String: needle = LCase$(Trim$(term))

    For Each lr In loHist.ListRows
        keyVal = CStr(lr.Range.Cells(1, ixKey).Value)
        If Len(Trim$(keyVal)) > 0 Then
            If InStr(1, LCase$(keyVal), needle, vbTextCompare) > 0 Then
                If Not dict.Exists(keyVal) Then dict.Add keyVal, True
            End If
        End If
    Next lr

    Dim c As New Collection
    Dim k As Variant
    For Each k In dict.keyS
        c.Add CStr(k)
    Next k

    Set FindMatchingKeysInHistory = c
End Function

Private Function PromptUserToChooseKey(ByVal matches As Collection, ByVal term As String) As String
    Dim i As Long, maxShow As Long, msg As String
    maxShow = 30
    msg = "Der blev fundet flere konstruktionsdele for søgningen: " & Chr(34) & term & Chr(34) & vbCrLf & vbCrLf & _
          "Vælg et nummer:" & vbCrLf & vbCrLf

    For i = 1 To matches.Count
        If i > maxShow Then
            msg = msg & "… (" & (matches.Count - maxShow) & " yderligere ikke vist)" & vbCrLf
            Exit For
        End If
        msg = msg & Format$(i, "00") & ": " & CStr(matches(i)) & vbCrLf
    Next i

    msg = msg & vbCrLf & "Indtast nummeret (fx 01)."

    Dim ans As String
    ans = InputBox(msg, "Vælg konstruktionsdel")
    If Len(ans) = 0 Then Exit Function
    If Not IsNumeric(ans) Then Exit Function
    i = CLng(ans)
    If i < 1 Or i > matches.Count Then Exit Function

    PromptUserToChooseKey = CStr(matches(i))
End Function

Private Function GetControlComment(ByRef outComment As String, _
                                   ByVal prompt As String, _
                                   ByVal caption As String) As Boolean
    Dim c As frmControlComment
    Set c = New frmControlComment
    c.Configure prompt, caption
    c.Show

    If c.proceed Then
        outComment = c.comment
        GetControlComment = True
    Else
        outComment = ""
        GetControlComment = False
    End If

    Unload c
End Function

Private Function NormalizeKey(ByVal s As String) As String
    Dim t As String
    t = Replace$(CStr(s), ChrW(160), " ")
    On Error Resume Next
    t = WorksheetFunction.Trim(t)
    On Error GoTo 0
    NormalizeKey = LCase$(t)
End Function

Public Function FindFirstRowForKonstruktionsdel(ByVal name As String) As Long
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(SHEET_LASTBIBLIOTEK)
    Dim lo As ListObject: Set lo = ws.ListObjects(TABLE_LASTBIBLIOTEK)
    If lo Is Nothing Then Exit Function

    Dim Target As String: Target = NormalizeKey(name)
    Dim lr As ListRow, cur As String

    For Each lr In lo.ListRows
        cur = NormalizeKey(NzCell(lr, COL_KONSTRUKTIONSDEL))
        If Len(cur) > 0 Then
            If cur = Target Then
                FindFirstRowForKonstruktionsdel = lr.Range.Row
                Exit Function
            End If
        End If
    Next lr
End Function

Private Sub ApplyGHFormatForRow(ByVal lr As ListRow)
    Dim lo As ListObject: Set lo = lr.Parent
    Dim ixF&, ixGinf&, ixGsup&
    ixF = GetColIndex(lo, COL_LASTTYPE)
    ixGinf = GetColIndex(lo, COL_VAEGT_GINF)
    ixGsup = GetColIndex(lo, COL_VAEGT_GSUP)
    If ixF = 0 Or ixGinf = 0 Or ixGsup = 0 Then Exit Sub

    Dim fVal As String
    fVal = CStr(lr.Range.Cells(1, ixF).Value)

    Select Case fVal
        Case LASTTYPE_RUMVAEGT
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GINF
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GINF
        Case LASTTYPE_FLADEVAEGT
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_GSUP
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_GSUP
        Case Else
            lr.Range.Cells(1, ixGinf).NumberFormatLocal = FMT_DECIMAL_DEFAULT
            lr.Range.Cells(1, ixGsup).NumberFormatLocal = FMT_DECIMAL_DEFAULT
    End Select
End Sub

Private Function GetWritableRow(ByVal lo As ListObject) As ListRow
    If Not lo.DataBodyRange Is Nothing Then
        If Application.WorksheetFunction.CountA(lo.DataBodyRange.rows(1)) = 0 Then
            Set GetWritableRow = lo.ListRows(1)
            Exit Function
        End If
    End If
    Set GetWritableRow = lo.ListRows.Add
End Function

Private Sub EnsureTableColumnsAndHeaders(ByVal lo As ListObject, ByVal expectedHeaders As Variant)
    Dim i As Long, nameExists As Boolean
    For i = LBound(expectedHeaders) To UBound(expectedHeaders)
        nameExists = False
        Dim lc As ListColumn
        For Each lc In lo.ListColumns
            If StrComp(Trim$(lc.name), Trim$(CStr(expectedHeaders(i))), vbTextCompare) = 0 Then
                nameExists = True
                Exit For
            End If
        Next lc
        If Not nameExists Then
            lo.ListColumns.Add
            lo.ListColumns(lo.ListColumns.Count).name = CStr(expectedHeaders(i))
        End If
    Next i

    For i = 1 To lo.ListColumns.Count
        Dim targetName As String
        targetName = CStr(lo.ListColumns(i).name)
        Dim j As Long
        For j = LBound(expectedHeaders) To UBound(expectedHeaders)
            If StrComp(Trim$(targetName), Trim$(CStr(expectedHeaders(j))), vbTextCompare) = 0 Then
                lo.HeaderRowRange.Cells(1, i).Value = CStr(expectedHeaders(j))
                Exit For
            End If
        Next j
    Next i

    Dim filt() As Variant, hadFilters As Boolean
    If Not lo.AutoFilter Is Nothing Then
        hadFilters = True
        Filters_Save lo, filt
        On Error Resume Next
        If lo.Parent.FilterMode Then lo.Parent.ShowAllData
        On Error GoTo 0
    End If
    
    Dim curPos As Long, wantPos As Long
    For wantPos = LBound(expectedHeaders) + 1 To UBound(expectedHeaders) + 1
        curPos = FindColumnIndexCaseInsensitive(lo, CStr(expectedHeaders(wantPos - 1)))
        If curPos > 0 And curPos <> wantPos Then
            lo.ListColumns(curPos).Range.Cut
            lo.ListColumns(wantPos).Range.Insert Shift:=xlToRight
        End If
    Next wantPos
    
    If hadFilters Then Filters_Restore lo, filt
End Sub

Private Function FindColumnIndexCaseInsensitive(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim k As Long
    For k = 1 To lo.ListColumns.Count
        If StrComp(Trim$(lo.ListColumns(k).name), Trim$(headerName), vbTextCompare) = 0 Then
            FindColumnIndexCaseInsensitive = k
            Exit Function
        End If
    Next k
End Function

Private Sub Filters_Save(ByVal lo As ListObject, ByRef filtArr() As Variant)
    Dim i As Long, f As Filter
    ReDim filtArr(1 To lo.ListColumns.Count, 1 To 4)
    If lo.AutoFilter Is Nothing Then Exit Sub
    For i = 1 To lo.ListColumns.Count
        Set f = lo.AutoFilter.Filters(i)
        If Not f Is Nothing Then
            filtArr(i, 1) = f.On
            If f.On Then
                filtArr(i, 2) = f.Criteria1
                filtArr(i, 3) = f.Operator
                On Error Resume Next
                filtArr(i, 4) = f.Criteria2
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

Private Sub Filters_Restore(ByVal lo As ListObject, ByRef filtArr() As Variant)
    Dim i As Long, op As Long, c1 As Variant, c2 As Variant
    If (Not lo.AutoFilter Is Nothing) And Not IsEmpty(filtArr) Then
        On Error Resume Next
        If lo.Parent.FilterMode Then lo.Parent.ShowAllData
        On Error GoTo 0

        For i = 1 To lo.ListColumns.Count
            If filtArr(i, 1) = True Then
                c1 = filtArr(i, 2)
                op = 0: If Not IsEmpty(filtArr(i, 3)) Then op = CLng(filtArr(i, 3))
                c2 = filtArr(i, 4)

                If op = 0 Or IsEmpty(c2) Then
                    lo.Range.AutoFilter Field:=i, Criteria1:=c1, Operator:=xlAnd
                Else
                    lo.Range.AutoFilter Field:=i, Criteria1:=c1, Operator:=op, Criteria2:=c2
                End If
            End If
        Next i
    End If
End Sub

Private Function PromptUserToChooseKeyScored(ByVal results As Variant, _
                                             ByVal items As Variant, _
                                             ByVal maxShow As Long, _
                                             ByVal term As String) As String
    Dim i As Long, n As Long
    n = UBound(results, 1)
    If maxShow <= 0 Then maxShow = n

    Dim msg As String
    msg = "Der blev fundet " & n & " match for: " & Chr(34) & term & Chr(34) & vbCrLf & vbCrLf & _
          "Vælg et nummer:" & vbCrLf & vbCrLf

    Dim shown As Long: shown = 0
    For i = 1 To n
        If shown >= maxShow Then Exit For
        Dim idx As Long, score As Long, txt As String
        idx = CLng(results(i, 1))
        score = CLng(results(i, 2))
        txt = CStr(results(i, 3))
        msg = msg & Format$(i, "00") & ": [" & score & "] " & txt & vbCrLf
        shown = shown + 1
    Next i

    If n > shown Then
        msg = msg & "… (" & (n - shown) & " yderligere ikke vist)" & vbCrLf
    End If

    msg = msg & vbCrLf & "Indtast nummeret (fx 01)."

    Dim ans As String
    ans = InputBox(msg, "Vælg konstruktionsdel")
    If Len(ans) = 0 Then Exit Function
    If Not IsNumeric(ans) Then Exit Function
    Dim k As Long: k = CLng(ans)
    If k < 1 Or k > n Then Exit Function

    Dim ix As Long
    ix = CLng(results(k, 1))
    PromptUserToChooseKeyScored = CStr(items(ix))
End Function

' END OF MODULE

