Attribute VB_Name = "ListingSync"
' ListingSync - daily update of the master listings workbook.
'
' Run SyncListings (Developer > Macros, or Alt+F8). It:
'   1. Reads <workbook folder>\<platform>\listing.csv for mercari, offerup, vinted, ebay, poshmark, depop
'      (the CSV the Inventory Hub extension downloads; rename it to listing.csv).
'   2. Adds rows for new listings to that platform's sheet and updates price and status of existing rows.
'   3. For every item that changed to sold, adds a row to a sheet named "Sold yyyy-mm-dd" with
'      links to the same item on the other platforms, so you can delete those listings.
'
' Matching across platforms is by title (word overlap plus your "(123)" stock codes), so check
' yellow cells before deleting. Green = strong match, yellow = possible match.
Option Explicit

' ---- Settings ----
Private Const CSV_NAME As String = "listing.csv"
Private Const STRONG_MATCH As Double = 0.75   ' green
Private Const WEAK_MATCH As Double = 0.55     ' yellow; below this no link is shown

' Folder name -> sheet name. Change the sheet names here if yours differ. ----
Private Function PlatformList() As Variant
    PlatformList = Array( _
        Array("mercari", "Mercari"), _
        Array("offerup", "OfferUp"), _
        Array("vinted", "Vinted"), _
        Array("ebay", "eBay"), _
        Array("poshmark", "Poshmark"), _
        Array("depop", "Depop"))
End Function

' Header names accepted for each field, in the CSV and in the sheets (lower case).
Private Function Aliases(ByVal field As String) As Variant
    Select Case field
        Case "id": Aliases = Array("item_id", "item id", "item number", "listing id")
        Case "title": Aliases = Array("title", "item title")
        Case "price": Aliases = Array("price", "current price", "listing price")
        Case "status": Aliases = Array("status")
        Case "url": Aliases = Array("url", "listing url", "link")
        Case "sold_date": Aliases = Array("sold_date", "sold date")
        Case "scanned": Aliases = Array("scraped_at", "date scanned")
        Case "platform": Aliases = Array("platform")
        Case "crosscheck": Aliases = Array("cross-check")
    End Select
End Function

Public Sub SyncListings()
    Dim base As String: base = ThisWorkbook.Path
    If base = "" Then MsgBox "Save the workbook first, so it has a folder.", vbExclamation: Exit Sub

    Dim plats As Variant: plats = PlatformList()
    Dim soldList As New Collection   ' each item: Array(platformSheetName, title, price, url, soldDate)
    Dim report As String, p As Variant
    Application.ScreenUpdating = False
    On Error GoTo Failed

    For Each p In plats
        Dim f As String: f = base & Application.PathSeparator & p(0) & Application.PathSeparator & CSV_NAME
        If Dir(f) = "" Then
            report = report & p(1) & ": no " & p(0) & "\" & CSV_NAME & " found, skipped" & vbLf
        Else
            report = report & p(1) & ": " & ImportPlatform(f, CStr(p(1)), CStr(p(0)), soldList) & vbLf
        End If
    Next p

    If soldList.Count > 0 Then
        Dim sheetName As String: sheetName = BuildSoldSheet(soldList, plats)
        report = report & vbLf & soldList.Count & " newly sold item(s) listed on sheet """ & sheetName & """."
    Else
        report = report & vbLf & "No newly sold items in this run."
    End If
    Application.ScreenUpdating = True
    MsgBox report, vbInformation, "Listing sync"
    Exit Sub
Failed:
    Application.ScreenUpdating = True
    MsgBox "Sync stopped: " & Err.Description, vbCritical, "Listing sync"
End Sub

' Imports one CSV into its sheet. Returns a short summary.
Private Function ImportPlatform(ByVal csvPath As String, ByVal sheetName As String, ByVal platKey As String, ByVal soldList As Collection) As String
    Dim csvRows As Collection: Set csvRows = ReadCsv(csvPath)
    If csvRows.Count < 2 Then ImportPlatform = "CSV is empty": Exit Function

    Dim hdr As Variant: hdr = csvRows(1)
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(sheetName, hdr)
    Dim cId As Long, cTitle As Long, cPrice As Long, cStatus As Long, cUrl As Long, cSold As Long, cScan As Long
    cId = SheetCol(ws, "id", "Item ID"): cTitle = SheetCol(ws, "title", "Title")
    cPrice = SheetCol(ws, "price", "Price"): cStatus = SheetCol(ws, "status", "Status")
    cUrl = SheetCol(ws, "url", "Listing URL"): cSold = SheetCol(ws, "sold_date", "Sold date")
    cScan = SheetCol(ws, "scanned", "Date scanned")

    ' Index existing rows by id, url and title.
    Dim byId As Object, byUrl As Object, byTitle As Object
    Set byId = CreateObject("Scripting.Dictionary"): Set byUrl = CreateObject("Scripting.Dictionary")
    Set byTitle = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long: lastRow = LastUsedRow(ws)
    Dim r As Long, k As String
    For r = 2 To lastRow
        k = Trim(CStr(ws.Cells(r, cId).Value)): If k <> "" Then byId(LCase(k)) = r
        k = UrlKey(CStr(ws.Cells(r, cUrl).Value)): If k <> "" Then byUrl(k) = r
        k = NormTitle(CStr(ws.Cells(r, cTitle).Value))
        If k <> "" Then
            If byTitle.Exists(k) Then byTitle(k) = -1 Else byTitle(k) = r   ' -1 = not unique
        End If
    Next r

    ' CSV column positions
    Dim xId As Long, xTitle As Long, xPrice As Long, xStatus As Long, xUrl As Long, xSold As Long, xScan As Long
    xId = CsvCol(hdr, "id"): xTitle = CsvCol(hdr, "title"): xPrice = CsvCol(hdr, "price")
    xStatus = CsvCol(hdr, "status"): xUrl = CsvCol(hdr, "url"): xSold = CsvCol(hdr, "sold_date")
    xScan = CsvCol(hdr, "scanned")
    Dim xPlat As Long: xPlat = CsvCol(hdr, "platform")   ' the extension's CSV can hold several platforms
    If xTitle = 0 Or xStatus = 0 Then ImportPlatform = "CSV has no title/status columns, skipped": Exit Function

    Dim added As Long, updated As Long, sold As Long, i As Long, rec As Variant
    For i = 2 To csvRows.Count
        rec = csvRows(i)
        Dim id As String, title As String, url As String, status As String, price As String
        id = Fld(rec, xId): title = Fld(rec, xTitle): url = Fld(rec, xUrl)
        status = LCase(Fld(rec, xStatus)): price = Fld(rec, xPrice)
        If title = "" And id = "" Then GoTo NextRec
        If xPlat > 0 Then
            If LCase(Fld(rec, xPlat)) <> LCase(platKey) And Fld(rec, xPlat) <> "" Then GoTo NextRec
        End If
        If status Like "*sold*" Then status = "sold"

        r = 0
        If id <> "" Then
            If byId.Exists(LCase(id)) Then r = byId(LCase(id))
        End If
        If r = 0 And UrlKey(url) <> "" Then
            If byUrl.Exists(UrlKey(url)) Then r = byUrl(UrlKey(url))
        End If
        If r = 0 Then
            k = NormTitle(title)
            If byTitle.Exists(k) Then
                If byTitle(k) > 0 Then r = byTitle(k)
            End If
        End If

        If r = 0 Then
            ' New listing: append a row, filling every sheet column whose header matches a CSV column.
            lastRow = lastRow + 1: r = lastRow
            WriteRow ws, r, hdr, rec
            If id <> "" Then byId(LCase(id)) = r
            If UrlKey(url) <> "" Then byUrl(UrlKey(url)) = r
            added = added + 1
            ' A listing that is already sold the first time we see it is history, not news: it is not reported.
        Else
            Dim oldStatus As String: oldStatus = LCase(Trim(CStr(ws.Cells(r, cStatus).Value)))
            If status <> "" And status <> oldStatus Then
                ws.Cells(r, cStatus).Value = status
                If status = "sold" And oldStatus <> "sold" Then
                    sold = sold + 1
                    Dim sd As String: sd = Fld(rec, xSold): If sd = "" Then sd = Format(Date, "yyyy-mm-dd")
                    If cSold > 0 Then ws.Cells(r, cSold).Value = sd
                    Dim link As String: link = url: If link = "" Then link = CStr(ws.Cells(r, cUrl).Value)
                    soldList.Add Array(sheetName, IIf(title <> "", title, CStr(ws.Cells(r, cTitle).Value)), price, link, sd)
                    ws.Rows(r).Interior.Color = RGB(252, 228, 214)
                End If
                updated = updated + 1
            End If
            If price <> "" And cPrice > 0 Then
                If CStr(ws.Cells(r, cPrice).Value) <> price Then ws.Cells(r, cPrice).Value = ToNum(price)
            End If
            If cId > 0 And id <> "" Then
                ' Replace placeholder or rounded ids (e.g. 2.25203E+11 from an Excel export) with the real one.
                If CStr(ws.Cells(r, cId).Value) <> id Then ws.Cells(r, cId).NumberFormat = "@": ws.Cells(r, cId).Value = id
            End If
            If cUrl > 0 And url <> "" Then
                If CStr(ws.Cells(r, cUrl).Value) = "" Then ws.Cells(r, cUrl).Value = url
            End If
            If cScan > 0 Then ws.Cells(r, cScan).Value = Format(Date, "yyyy-mm-dd")
        End If
NextRec:
    Next i
    ImportPlatform = added & " new, " & updated & " status changes, " & sold & " newly sold"
End Function

' Builds (or adds to) today's "Sold yyyy-mm-dd" sheet. Returns its name.
Private Function BuildSoldSheet(ByVal soldList As Collection, ByVal plats As Variant) As String
    Dim nm As String: nm = "Sold " & Format(Date, "yyyy-mm-dd")
    Dim ws As Worksheet, isNew As Boolean
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets(nm): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm: isNew = True
    End If
    Dim c As Long, p As Variant
    If isNew Then
        ws.Range("A1:E1").Value = Array("Sold on", "Title", "Price", "Sold listing", "Sold date")
        c = 6
        For Each p In plats: ws.Cells(1, c).Value = "Delete on " & p(1): c = c + 1: Next p
        ws.Cells(1, c).Value = "Notes"
        ws.Rows(1).Font.Bold = True
    End If
    Dim notesCol As Long: notesCol = 6 + UBound(plats) + 1

    Dim r As Long: r = LastUsedRow(ws)
    Dim it As Variant
    For Each it In soldList
        r = r + 1
        ws.Cells(r, 1).Value = it(0): ws.Cells(r, 2).Value = it(1): ws.Cells(r, 3).Value = ToNum(CStr(it(2)))
        If it(3) <> "" Then ws.Hyperlinks.Add ws.Cells(r, 4), CStr(it(3)), , , "Open"
        ws.Cells(r, 5).Value = it(4)
        Dim notes As String: notes = ""
        c = 6
        For Each p In plats
            If LCase(p(1)) <> LCase(it(0)) Then
                Dim mRow As Long, score As Double, mWs As Worksheet, runner As Double
                mRow = BestMatch(CStr(p(1)), CStr(it(1)), score, mWs, runner)
                If mRow > 0 Then
                    Dim mUrl As String, mTitle As String, cU As Long
                    cU = SheetCol(mWs, "url", ""): mUrl = ""
                    If cU > 0 Then mUrl = CStr(mWs.Cells(mRow, cU).Value)
                    mTitle = CStr(mWs.Cells(mRow, SheetCol(mWs, "title", "")).Value)
                    If mUrl <> "" Then
                        ws.Hyperlinks.Add ws.Cells(r, c), mUrl, , Left(mTitle, 250), "Delete (" & Format(score, "0%") & ")"
                    Else
                        ws.Cells(r, c).Value = "No link, search: " & mTitle
                    End If
                    ws.Cells(r, c).Interior.Color = IIf(score >= STRONG_MATCH, RGB(198, 239, 206), RGB(255, 235, 156))
                    If score < STRONG_MATCH Then notes = notes & p(1) & ": check, possible match """ & Left(mTitle, 60) & """. "
                    If runner >= WEAK_MATCH And score - runner < 0.1 Then notes = notes & p(1) & ": more than one similar listing. "
                End If
            End If
            c = c + 1
        Next p
        ws.Cells(r, notesCol).Value = notes
    Next it
    ws.Columns("A:A").ColumnWidth = 10: ws.Columns("B:B").ColumnWidth = 55
    ws.Range(ws.Columns(4), ws.Columns(notesCol - 1)).ColumnWidth = 16
    ws.Columns(notesCol).ColumnWidth = 60
    BuildSoldSheet = nm
End Function

' Best unsold listing on a sheet for a title. Returns row (0 = none), score, and the runner-up score.
Private Function BestMatch(ByVal sheetName As String, ByVal title As String, ByRef score As Double, ByRef ws As Worksheet, ByRef runner As Double) As Long
    score = 0: runner = 0: BestMatch = 0: Set ws = Nothing
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets(sheetName): On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Dim cT As Long, cS As Long: cT = SheetCol(ws, "title", ""): cS = SheetCol(ws, "status", "")
    If cT = 0 Then Exit Function
    Dim r As Long, s As Double, st As String
    For r = 2 To LastUsedRow(ws)
        If cS > 0 Then st = LCase(CStr(ws.Cells(r, cS).Value)) Else st = ""
        If Not st Like "*sold*" Then
            s = TitleScore(title, CStr(ws.Cells(r, cT).Value))
            If s > score Then
                runner = score: score = s: BestMatch = r
            ElseIf s > runner Then
                runner = s
            End If
        End If
    Next r
    If score < WEAK_MATCH Then BestMatch = 0
End Function

' Similarity of two titles, 0..1: share of words in common (Dice), plus a boost when both
' carry the same stock code such as "(363)", and a penalty when both have codes that differ.
Public Function TitleScore(ByVal a As String, ByVal b As String) As Double
    TitleScore = PartsScore(WordSet(a), StockCode(a), SizeOf(a), ModelOf(a), _
                            WordSet(b), StockCode(b), SizeOf(b), ModelOf(b))
End Function

' Same score from pre-computed parts (word set, stock code, size, style number), so big comparisons stay fast.
Private Function PartsScore(ByVal wa As Object, ByVal ca As String, ByVal za As String, ByVal ma As String, _
                            ByVal wb As Object, ByVal cb As String, ByVal zb As String, ByVal mb As String) As Double
    If wa.Count = 0 Or wb.Count = 0 Then Exit Function
    Dim k As Variant, common As Long
    For Each k In wa.Keys
        If wb.Exists(k) Then common = common + 1
    Next k
    Dim s As Double: s = 2 * common / (wa.Count + wb.Count)
    ' Your stock codes such as (363): same code is a strong sign, different codes rule it out.
    If ca <> "" And cb <> "" Then
        If ca = cb Then s = s + 0.3 Else s = s - 0.4
    End If
    ' Same size helps a little; different sizes means a different item.
    If za <> "" And zb <> "" Then
        If za = zb Then s = s + 0.1 Else s = s - 0.4
    End If
    ' Style numbers such as 10801 or 27924: same number is a strong sign, different numbers rule it out.
    If ma <> "" And mb <> "" Then
        If ma = mb Then s = s + 0.3 Else s = s - 0.3
    End If
    If s > 1 Then s = 1
    If s < 0 Then s = 0
    PartsScore = s
End Function

Private Function FirstMatch(ByVal t As String, ByVal pattern As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = pattern: re.IgnoreCase = True: re.Global = False
    Dim m As Object: Set m = re.Execute(t)
    If m.Count > 0 Then FirstMatch = LCase(m(0).SubMatches(0))
End Function

Private Function SizeOf(ByVal t As String) As String
    Dim v As String
    v = FirstMatch(t, "\b(?:size|sz)\s*[-:]?\s*\$?(\d{1,2}(?:\.5)?|xxs|xs|s|m|l|xl|xxl|small|medium|large)\b")
    Select Case v
        Case "small": v = "s"
        Case "medium": v = "m"
        Case "large": v = "l"
    End Select
    SizeOf = v
End Function

Private Function ModelOf(ByVal t As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\$\s?[\d,.]+": re.Global = True
    ModelOf = FirstMatch(re.Replace(t, " "), "\b(\d{4,6})\b")   ' prices like $398 are removed first
End Function

Private Function StockCode(ByVal t As String) As String
    Dim i As Long, j As Long
    i = InStr(t, "("): If i = 0 Then i = InStr(t, "[")
    If i = 0 Then Exit Function
    j = InStr(i, t, ")"): If j = 0 Then j = InStr(i, t, "]")
    If j = 0 Then Exit Function
    Dim inner As String: inner = Trim(Mid(t, i + 1, j - i - 1))
    If inner <> "" And Len(inner) <= 6 And IsNumeric(inner) Then
        If CLng(inner) > 0 Then StockCode = CStr(CLng(inner))   ' (000) means "no code"
    End If
End Function

Private Function WordSet(ByVal t As String) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim s As String: s = " " & NormTitle(t) & " "
    Dim stops As Variant, w As Variant
    stops = Array("size", "sz", "new", "nwt", "nwot", "with", "and", "the", "for", "of", "a", "in", "women", "womens", "s", "dress")
    For Each w In Split(Trim(s), " ")
        If Len(w) > 0 Then
            Dim isStop As Boolean, x As Variant: isStop = False
            For Each x In stops
                If w = x Then isStop = True
            Next x
            If Not isStop Then d(w) = 1
        End If
    Next w
    Set WordSet = d
End Function

' Lower case, letters and digits only, single spaces. Drops "$398"-style original prices.
Private Function NormTitle(ByVal t As String) As String
    Dim s As String, i As Long, ch As String, out As String, skip As Boolean
    s = LCase(t)
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch = "$" Then
            skip = True
        ElseIf ch Like "[a-z0-9]" Or AscW(ch) > 127 Then
            If Not skip Then out = out & ch
        Else
            skip = False: out = out & " "
        End If
    Next i
    Do While InStr(out, "  ") > 0: out = Replace(out, "  ", " "): Loop
    NormTitle = Trim(out)
End Function

Private Function UrlKey(ByVal u As String) As String
    Dim s As String: s = LCase(Trim(u))
    If InStr(s, "?") > 0 Then s = Left(s, InStr(s, "?") - 1)
    Do While Right(s, 1) = "/": s = Left(s, Len(s) - 1): Loop
    s = Replace(Replace(s, "https://", ""), "www.", "")
    UrlKey = s
End Function

Private Function ToNum(ByVal v As String) As Variant
    Dim s As String: s = Replace(Replace(Trim(v), "$", ""), ",", "")
    If s <> "" And IsNumeric(s) Then ToNum = Val(s) Else ToNum = v
End Function

' ====================================================================================================
' CompareSheets - checks every unsold listing on every platform sheet against the other platform sheets.
'   * Adds a "Cross-check" column to each platform sheet: "Missing on: eBay, Depop" (red),
'     "Check: Poshmark" (yellow, only a possible match) or "On all" (green).
'   * Builds a "Cross-check" sheet: one row per listing, one column per platform with a link to the
'     matching listing (green = strong, yellow = possible) or "missing" (red). Filter it to find gaps.
' Sold rows are skipped. Platforms whose sheet is missing or empty are left out.
' ====================================================================================================
Public Sub CompareSheets()
    Dim plats As Variant: plats = PlatformList()
    Dim data As Object: Set data = CreateObject("Scripting.Dictionary")   ' sheet name -> cached rows
    Dim p As Variant, plNames As New Collection
    Application.ScreenUpdating = False
    On Error GoTo Failed
    For Each p In plats
        Dim cache As Variant: cache = LoadSheetCache(CStr(p(1)))
        If Not IsEmpty(cache) Then data(CStr(p(1))) = cache: plNames.Add CStr(p(1))
    Next p
    If plNames.Count < 2 Then
        Application.ScreenUpdating = True
        MsgBox "Need at least two platform sheets with listings to compare.", vbExclamation: Exit Sub
    End If

    ' Output sheet (replaced on every run)
    Dim out As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next: ThisWorkbook.Worksheets("Cross-check").Delete: On Error GoTo Failed
    Application.DisplayAlerts = True
    Set out = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    out.Name = "Cross-check"
    out.Range("A1:E1").Value = Array("Platform", "Title", "Price", "Listing", "Missing on")
    Dim j As Long, nm As Variant
    j = 6
    For Each nm In plNames: out.Cells(1, j).Value = nm: j = j + 1: Next nm
    out.Rows(1).Font.Bold = True

    Dim r As Long: r = 1
    Dim total As Long, missingCount As Long, done As Long
    Dim tmp As Variant
    For Each nm In plNames: tmp = data(nm): total = total + UBound(tmp(0)): Next nm

    For Each nm In plNames
        Dim src As Variant: src = data(nm)
        Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets(CStr(nm))
        Dim flagCol As Long: flagCol = SheetCol(ws, "crosscheck", "Cross-check")
        Dim i As Long
        For i = 1 To UBound(src(0))
            done = done + 1
            If done Mod 25 = 0 Then Application.StatusBar = "Comparing listings: " & done & " of " & total & "..."
            r = r + 1
            out.Cells(r, 1).Value = nm: out.Cells(r, 2).Value = src(1)(i): out.Cells(r, 3).Value = src(6)(i)
            If src(5)(i) <> "" Then out.Hyperlinks.Add out.Cells(r, 4), CStr(src(5)(i)), , , "Open"
            Dim missing As String, unsure As String: missing = "": unsure = ""
            j = 6
            Dim other As Variant
            For Each other In plNames
                If other <> nm Then
                    Dim tgt As Variant: tgt = data(other)
                    Dim best As Double, bestI As Long, t As Long, sc As Double
                    best = 0: bestI = 0
                    For t = 1 To UBound(tgt(0))
                        sc = PartsScore(src(2)(i), CStr(src(3)(i)), CStr(src(4)(i)), CStr(src(7)(i)), _
                                        tgt(2)(t), CStr(tgt(3)(t)), CStr(tgt(4)(t)), CStr(tgt(7)(t)))
                        If sc > best Then best = sc: bestI = t
                    Next t
                    With out.Cells(r, j)
                        If best >= WEAK_MATCH Then
                            If tgt(5)(bestI) <> "" Then
                                out.Hyperlinks.Add out.Cells(r, j), CStr(tgt(5)(bestI)), , Left(CStr(tgt(1)(bestI)), 250), Format(best, "0%")
                            Else
                                .Value = Format(best, "0%") & " " & Left(CStr(tgt(1)(bestI)), 60)
                            End If
                            .Interior.Color = IIf(best >= STRONG_MATCH, RGB(198, 239, 206), RGB(255, 235, 156))
                            If best < STRONG_MATCH Then unsure = unsure & IIf(unsure = "", "", ", ") & other
                        Else
                            .Value = "missing": .Interior.Color = RGB(255, 199, 206)
                            missing = missing & IIf(missing = "", "", ", ") & other
                        End If
                    End With
                Else
                    out.Cells(r, j).Value = "-"
                End If
                j = j + 1
            Next other
            out.Cells(r, 5).Value = missing
            If missing <> "" Then missingCount = missingCount + 1

            ' Mark the row on its own sheet
            With ws.Cells(src(0)(i), flagCol)
                If missing <> "" Then
                    .Value = "Missing on: " & missing: .Interior.Color = RGB(255, 199, 206)
                ElseIf unsure <> "" Then
                    .Value = "Check: " & unsure: .Interior.Color = RGB(255, 235, 156)
                Else
                    .Value = "On all": .Interior.Color = RGB(198, 239, 206)
                End If
            End With
        Next i
    Next nm

    out.Columns("A:A").ColumnWidth = 10: out.Columns("B:B").ColumnWidth = 55
    out.Columns("C:D").ColumnWidth = 9: out.Columns("E:E").ColumnWidth = 30
    out.Range(out.Columns(6), out.Columns(5 + plNames.Count)).ColumnWidth = 12
    out.Range("A1").CurrentRegion.AutoFilter
    Application.StatusBar = False
    Application.ScreenUpdating = True
    out.Activate
    MsgBox total & " unsold listings compared across " & plNames.Count & " sheets." & vbLf & _
           missingCount & " are missing on at least one other platform (red)." & vbLf & _
           "Yellow = possible match, check before acting.", vbInformation, "Cross-check"
    Exit Sub
Failed:
    Application.StatusBar = False: Application.DisplayAlerts = True: Application.ScreenUpdating = True
    MsgBox "Cross-check stopped: " & Err.Description, vbCritical, "Cross-check"
End Sub

' Reads a platform sheet's unsold rows once and pre-computes the matching parts.
' Returns Array(rowNumbers, titles, wordSets, codes, sizes, urls, prices, models), each 1-based; Empty if none.
Private Function LoadSheetCache(ByVal sheetName As String) As Variant
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets(sheetName): On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Dim cT As Long, cS As Long, cU As Long, cP As Long
    cT = SheetCol(ws, "title", ""): cS = SheetCol(ws, "status", ""): cU = SheetCol(ws, "url", ""): cP = SheetCol(ws, "price", "")
    If cT = 0 Then Exit Function
    Dim last As Long: last = LastUsedRow(ws)
    If last < 2 Then Exit Function
    Dim n As Long: n = last - 1
    Dim rowsA() As Long, titles() As String, sets() As Object, codes() As String, sizes() As String
    Dim urls() As String, prices() As Variant, models() As String
    ReDim rowsA(1 To n): ReDim titles(1 To n): ReDim sets(1 To n): ReDim codes(1 To n): ReDim sizes(1 To n)
    ReDim urls(1 To n): ReDim prices(1 To n): ReDim models(1 To n)
    Dim r As Long, k As Long, t As String, st As String
    For r = 2 To last
        t = Trim(CStr(ws.Cells(r, cT).Value))
        st = "": If cS > 0 Then st = LCase(CStr(ws.Cells(r, cS).Value))
        If t <> "" And Not st Like "*sold*" Then
            k = k + 1
            rowsA(k) = r: titles(k) = t: Set sets(k) = WordSet(t)
            codes(k) = StockCode(t): sizes(k) = SizeOf(t): models(k) = ModelOf(t)
            If cU > 0 Then urls(k) = CStr(ws.Cells(r, cU).Value)
            If cP > 0 Then prices(k) = ws.Cells(r, cP).Value
        End If
    Next r
    If k = 0 Then Exit Function
    ReDim Preserve rowsA(1 To k): ReDim Preserve titles(1 To k): ReDim Preserve sets(1 To k)
    ReDim Preserve codes(1 To k): ReDim Preserve sizes(1 To k): ReDim Preserve urls(1 To k)
    ReDim Preserve prices(1 To k): ReDim Preserve models(1 To k)
    LoadSheetCache = Array(rowsA, titles, sets, codes, sizes, urls, prices, models)
End Function

' ---- Sheet helpers ----
Private Function GetOrCreateSheet(ByVal nm As String, ByVal hdr As Variant) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets(nm): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
        Dim i As Long
        For i = LBound(hdr) To UBound(hdr): ws.Cells(1, i - LBound(hdr) + 1).Value = hdr(i): Next i
        ws.Rows(1).Font.Bold = True
    End If
    Set GetOrCreateSheet = ws
End Function

' Column of a field on a sheet by its header; adds the column (named newHeader) if missing and newHeader <> "".
Private Function SheetCol(ByVal ws As Worksheet, ByVal field As String, ByVal newHeader As String) As Long
    Dim lastC As Long: lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long, a As Variant
    For c = 1 To lastC
        For Each a In Aliases(field)
            If LCase(Trim(CStr(ws.Cells(1, c).Value))) = a Then SheetCol = c: Exit Function
        Next a
    Next c
    If newHeader <> "" Then
        If Trim(CStr(ws.Cells(1, 1).Value)) = "" Then lastC = 0
        ws.Cells(1, lastC + 1).Value = newHeader: ws.Cells(1, lastC + 1).Font.Bold = True
        SheetCol = lastC + 1
    End If
End Function

Private Function CsvCol(ByVal hdr As Variant, ByVal field As String) As Long
    Dim i As Long, a As Variant
    For i = LBound(hdr) To UBound(hdr)
        For Each a In Aliases(field)
            If LCase(Trim(hdr(i))) = a Then CsvCol = i - LBound(hdr) + 1: Exit Function
        Next a
    Next i
End Function

Private Function Fld(ByVal rec As Variant, ByVal col As Long) As String
    If col = 0 Then Exit Function
    If col - 1 + LBound(rec) > UBound(rec) Then Exit Function
    Fld = Trim(rec(col - 1 + LBound(rec)))
End Function

' Writes a CSV record into a new sheet row, matching columns by header (exact name or field alias).
Private Sub WriteRow(ByVal ws As Worksheet, ByVal r As Long, ByVal hdr As Variant, ByVal rec As Variant)
    Dim lastC As Long: lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long, i As Long, h As String, fields As Variant, f As Variant, done As Boolean
    fields = Array("id", "title", "price", "status", "url", "sold_date", "scanned")
    For c = 1 To lastC
        h = LCase(Trim(CStr(ws.Cells(1, c).Value))): done = False
        For i = LBound(hdr) To UBound(hdr)
            If LCase(Trim(hdr(i))) = h Then PutCell ws.Cells(r, c), Fld(rec, i - LBound(hdr) + 1), h: done = True: Exit For
        Next i
        If Not done Then
            For Each f In fields
                Dim a As Variant
                For Each a In Aliases(CStr(f))
                    If a = h Then
                        If f = "scanned" Then
                            ws.Cells(r, c).Value = Format(Date, "yyyy-mm-dd")
                        Else
                            PutCell ws.Cells(r, c), Fld(rec, CsvCol(hdr, CStr(f))), h
                        End If
                        done = True: Exit For
                    End If
                Next a
                If done Then Exit For
            Next f
        End If
    Next c
End Sub

Private Sub PutCell(ByVal cell As Range, ByVal v As String, ByVal header As String)
    If v = "" Then Exit Sub
    ' Ids stay text so long eBay numbers are not rounded; prices and counts become numbers.
    If header Like "*id*" Or header Like "*number*" Or header = "sku" Then
        cell.NumberFormat = "@": cell.Value = v
    ElseIf IsNumeric(Replace(Replace(v, "$", ""), ",", "")) And Len(v) < 12 Then
        cell.Value = ToNum(v)
    Else
        cell.Value = v
    End If
End Sub

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then LastUsedRow = 1 Else LastUsedRow = f.Row
End Function

' ---- CSV reader (UTF-8, quoted fields, commas and line breaks inside quotes) ----
Private Function ReadCsv(ByVal path As String) As Collection
    Dim st As Object: Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open: st.LoadFromFile path
    Dim txt As String: txt = st.ReadText: st.Close
    If Left(txt, 1) = ChrW(&HFEFF) Then txt = Mid(txt, 2)

    Dim out As New Collection, fields() As String, n As Long
    Dim i As Long, ch As String, cur As String, inQ As Boolean, L As Long
    L = Len(txt): ReDim fields(0 To 63): n = 0
    For i = 1 To L
        ch = Mid(txt, i, 1)
        If inQ Then
            If ch = """" Then
                If i < L And Mid(txt, i + 1, 1) = """" Then cur = cur & """": i = i + 1 Else inQ = False
            Else
                cur = cur & ch
            End If
        Else
            Select Case ch
                Case """": inQ = True
                Case ",": AddField fields, n, cur
                Case vbCr
                Case vbLf: AddField fields, n, cur: AddRecord out, fields, n
                Case Else: cur = cur & ch
            End Select
        End If
    Next i
    If cur <> "" Or n > 0 Then AddField fields, n, cur: AddRecord out, fields, n
    Set ReadCsv = out
End Function

Private Sub AddField(fields() As String, n As Long, cur As String)
    If n > UBound(fields) Then ReDim Preserve fields(0 To n * 2)
    fields(n) = cur: n = n + 1: cur = ""
End Sub

Private Sub AddRecord(out As Collection, fields() As String, n As Long)
    If n = 1 And fields(0) = "" Then n = 0: Exit Sub
    Dim rec() As String, i As Long: ReDim rec(0 To n - 1)
    For i = 0 To n - 1: rec(i) = fields(i): Next i
    out.Add rec: n = 0
End Sub
