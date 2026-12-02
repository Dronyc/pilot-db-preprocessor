Attribute VB_Name = "Mod_Patterns"
Option Explicit

' ============================================================================
' Ìîäóëü: Mod_Patterns
' Íàçíà÷åíèå: ëèñò "Ïàòòåðíû" (PRE-04c) - êàðêàñ ëèñòà äëÿ Ïðîìòà ¹0.2
'             ("Ïàòòåðíû è ñïðàâî÷íèêè"):
'   Ñòðîêà 1 - íàçâàíèÿ ñåêöèé: A1 "ÑÏÈÑÎÊ ÏÀÒÒÅÐÍÎÂ" (îáúåäèíåíî A1:D1),
'               H1 "ÈÑÊËÞ×ÅÍÈß ÏÀÒÒÅÐÍÎÂ" (îáúåäèíåíî H1:O1); æèðíûì.
'   Ñåêöèÿ A-D  ("Ñïèñîê ïàòòåðíîâ", append-only): çàãîëîâêè â ñòðîêå 2
'               "Ïàòòåðí", "Òèïû", "Êîëè÷åñòâî", "Èòåðàöèÿ"; ñòðîêè 3+
'               ïóñòûå - çàïîëíÿþòñÿ êîäîì ïîçæå (ðàçáîð îòâåòà ÈÈ, W7).
'   Ñåêöèÿ H-O  ("ÈÑÊËÞ×ÅÍÈß ÏÀÒÒÅÐÍÎÂ"): çàãîëîâêè â ñòðîêå 2 "Îáëàñòü",
'               "Ïîëå", "Òèï ìàò÷èíãà", "Çíà÷åíèå", "Äåéñòâèå", "Ïðèìåðû",
'               "Ïðè÷èíà", "Ñòàòóñ"; ïðåäçàïîëíåíû ñòàðòîâûå ïðàâèëà
'               (ïàïêè ÖÈÌ/Ãîä - ÂÊËÞ×ÀÒÜ; áàçîâûå ñèñòåìíûå òèïû -
'               ÈÑÊËÞ×ÀÒÜ) - òîëüêî ïðè ñîçäàíèè íîâîãî ëèñòà, ñî ñòðîêè 3.
' Âûïàäàþùèå ñïèñêè (Validation) íàâåøàíû íà êîëîíêè H, I, J, L, O
' (ñòðîêè 3..PATTERNS_LAST_INPUT_ROW - PRE-04c-fix2: çàãîëîâêè ñòðîêè 2
' ñïèñêàìè íå ïåðåêðûâàþòñÿ); çàùèòà ëèñòà ïàðîëåì "pilot",
' ðåäàêòèðóåìûìè îñòàþòñÿ òîëüêî äèàïàçîíû ââîäà äàííûõ A2:D1000 è H3:O1000.
' PRE-04c-fix: çàùèòà îò ïîòåðè äàííûõ - Cells.Clear óáðàí; åñëè ëèñò
' "Ïàòòåðíû" óæå ñóùåñòâóåò, äàííûå â A2:D1000 è H2:O1000 ÍÅ ÒÐÎÃÀÞÒÑß -
' ïðîöåäóðà ëèøü äîïèñûâàåò íåäîñòàþùèå çàãîëîâêè, ïåðåñîçäà¸ò Validation
' è ïåðåóñòàíàâëèâàåò çàùèòó. Ïîëíàÿ î÷èñòêà íå âûïîëíÿåòñÿ íè â îäíîì
' èç ñöåíàðèåâ (íîâûé ëèñò ñîçäà¸òñÿ ïóñòûì ïî îïðåäåëåíèþ).
' PRE-04c-fix2: óäàëåíà äóáëèðóþùàÿ ñòàðàÿ ñòðîêà ïðàâèëà "Ãîä"
' (Êàòåãîðèÿ/Îòîáðàæàåìîå/Òî÷íîå/Ãîä) èç ïðåäçàïîëíåíèÿ - îñòàëîñü îäíî
' ïðàâèëî "Ãîä" (Òèï/Îòîáðàæàåìîå/Ìàñêà/Ãîä*); Validation ïðèìåí¸í ñî
' ñòðîêè 3; îáëàñòü ââîäà ñåêöèè H-O - H3:O1000.
' Çàâèñèìîñòè: Mod_Util (WriteLog / WriteError / WriteWarning).
' Ðååñòð êîäîâ îøèáîê/ïðåäóïðåæäåíèé ìîäóëÿ (åäèíûé ðååñòð ïðîåêòà):
'   PT001 - îøèáêà ïîäãîòîâêè ëèñòà "Ïàòòåðíû" (EnsurePatternsSheet);
'   PT002 - ïðåäóïðåæäåíèå: íå óäàëîñü ïðèìåíèòü Validation ê ÿ÷åéêàì
'          ñåêöèè H-O (ëèñò ïîäãîòîâëåí, ñïèñêè íóæíî íàñòðîèòü âðó÷íóþ);
'   PT003 - ïðåäóïðåæäåíèå: ëèñò "Ïàòòåðíû" îòñóòñòâóåò èëè ñåêöèÿ ïóñòà
'          (÷òåíèå W7.1-A: GetPatternExceptions / GetKnownPatterns -
'          ôóíêöèÿ âîçâðàùàåò "").
' Ïðèìå÷àíèå: ïðîöåäóðà EnsurePatternsSheet âûçûâàåòñÿ èç
' Mod_Util.EnsureSettingsSheet (ãëàâíàÿ òî÷êà ïîäãîòîâêè ñëóæåáíûõ ëèñòîâ
' êíèãè), ïîýòîìó âûçîâ çàùèù¸í On Error Resume Next: ñáîé ïîäãîòîâêè
' ëèñòà "Ïàòòåðíû" íå äîëæåí áëîêèðîâàòü ðàáîòó ñ ëèñòîì "Íàñòðîéêè".
' ============================================================================

' ---------------------------------------------------------------------------
' ÊÎÍÑÒÀÍÒÛ
' ---------------------------------------------------------------------------

Private Const SHEET_NAME As String = "Ïàòòåðíû"
Private Const PATTERNS_PASSWORD As String = "pilot" ' ïàðîëü åäèíûé äëÿ êíèãè
Private Const PATTERNS_LAST_INPUT_ROW As Long = 1000 ' íèæíÿÿ ãðàíèöà äèàïàçîíîâ ââîäà
' Èìåíà óìíûõ òàáëèö (ListObject). ÂÀÆÍÎ: ñâîéñòâî .Name ó ListObject
' íå ïîääåðæèâàåò ïðîáåëû — èìåíà çàäàþòñÿ áåç ïðîáåëîâ.
Public Const TBL_PATTERNS_LIST As String = "tblPatternsList"  ' Ñïèñîê ïàòòåðíîâ (A2:D...)
Public Const TBL_PATTERNS_EXC As String = "tblPatternsExc"    ' Èñêëþ÷åíèÿ ïàòòåðíîâ (H2:O...)

' Íàçâàíèÿ ñåêöèé (ñòðîêà 1)
Private Const TITLE_LIST As String = "ÑÏÈÑÎÊ ÏÀÒÒÅÐÍÎÂ"
Private Const TITLE_EXC As String = "ÈÑÊËÞ×ÅÍÈß ÏÀÒÒÅÐÍÎÂ"

' Çàãîëîâêè ñåêöèè A-D (ñïèñîê ïàòòåðíîâ)
Private Const HDR_A As String = "Ïàòòåðí"
Private Const HDR_B As String = "Òèïû"
Private Const HDR_C As String = "Êîëè÷åñòâî"
Private Const HDR_D As String = "Èòåðàöèÿ"

' Çàãîëîâêè ñåêöèè H-O (ÈÑÊËÞ×ÅÍÈß ïàòòåðíîâ)
Private Const HDR_H As String = "Îáëàñòü"
Private Const HDR_I As String = "Ïîëå"
Private Const HDR_J As String = "Òèï ìàò÷èíãà"
Private Const HDR_K As String = "Çíà÷åíèå"
Private Const HDR_L As String = "Äåéñòâèå"
Private Const HDR_M As String = "Ïðèìåðû"
Private Const HDR_N As String = "Ïðè÷èíà"
Private Const HDR_O As String = "Ñòàòóñ"

' ---------------------------------------------------------------------------
' Ïîäãîòîâêà ëèñòà "Ïàòòåðíû": ñîçäàíèå êàðêàñà, ïðåäçàïîëíåíèå èñêëþ÷åíèé,
' âûïàäàþùèå ñïèñêè, ôîðìàòèðîâàíèå è çàùèòà.
' Èäåìïîòåíòíà è áåçîïàñíà äëÿ äàííûõ (PRE-04c-fix): áåçóñëîâíûé Cells.Clear
' óáðàí.
'   * Ëèñò íå ñóùåñòâóåò -> ñîçäà¸òñÿ, ðèñóþòñÿ íàçâàíèÿ ñåêöèé (ñòðîêà 1) è
'     çàãîëîâêè (ñòðîêà 2), íàâåøèâàåòñÿ Validation, ïðåäçàïîëíÿþòñÿ
'     èñêëþ÷åíèÿ (ñî ñòðîêè 3), ëèñò çàùèùàåòñÿ.
'   * Ëèñò óæå ñóùåñòâóåò -> äàííûå ÍÅ Î×ÈÙÀÞÒÑß: ïðîâåðÿþòñÿ çàãîëîâêè
'     (åñëè îòñóòñòâóþò èëè ñìåùåíû â ñòðîêó 1 ñòàðîãî êàðêàñà PRE-04c -
'     äîïèñûâàþòñÿ/ïåðåíîñÿòñÿ â ñòðîêó 2), ïåðåñîçäà¸òñÿ Validation,
'     ïåðåóñòàíàâëèâàåòñÿ çàùèòà. Çíà÷åíèÿ â äèàïàçîíàõ A2:D1000 è H2:O1000
'     (êðîìå ÿ÷ååê çàãîëîâêîâ ñòðîêè 2 è íàçâàíèé ñåêöèé ñòðîêè 1) íå
'     çàòðàãèâàþòñÿ.
' ---------------------------------------------------------------------------
Public Sub EnsurePatternsSheet()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsAny As Worksheet
    Dim created As Boolean
    Dim excData As Variant
    Dim r As Long
    Dim c As Long

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook

    ' 1. Ïîèñê ëèñòà «Ïàòòåðíû»; åñëè íåò - ñîçäàòü â êîíöå êíèãè
    For Each wsAny In wb.Worksheets
        If StrComp(wsAny.name, SHEET_NAME, vbTextCompare) = 0 Then
            Set ws = wsAny
            Exit For
        End If
    Next wsAny

    created = (ws Is Nothing)

    If created Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.name = SHEET_NAME
    Else
        'ws.Unprotect Password:=PATTERNS_PASSWORD    ñíÿòü çàùèòó ïåðåä ïðàâêîé
        ' ÊÐÈÒÈ×ÍÎ (PRE-04c-fix): ïîëíàÿ î÷èñòêà ëèñòà (Cells.Clear) ÍÅ
        ' âûïîëíÿåòñÿ - ïîëüçîâàòåëüñêèå äàííûå A2:D1000 è H2:O1000
        ' ñîõðàíÿþòñÿ.
    End If

    ' 2. Ëèñò ñî ñòàðûì êàðêàñîì PRE-04c (çàãîëîâêè â ñòðîêå 1, äàííûå ñ
    '    ñòðîêè 2): ïåðåíîñ ðàñêëàäêè - ñòðîêè äàííûõ 2..lastRow ñìåùàþòñÿ
    '    âíèç íà îäíó ñòðîêó (çíà÷åíèÿ ñîõðàíÿþòñÿ), çàãîëîâêè ïåðåíîñÿòñÿ
    '    â ñòðîêó 2, îáúåäèíåíèÿ ñòðîêè 1 ñíèìàþòñÿ. Îïåðàöèÿ âûïîëíÿåòñÿ
    '    îäèí ðàç: ïîñëå ïåðåíîñà HasHeaderAt(ws,2) = True.
    If Not created Then
        If HasHeaderAt(ws, 1) And Not HasHeaderAt(ws, 2) Then
            On Error Resume Next
            ws.Range("A1:D1").MergeCells = False
            ws.Range("H1:O1").MergeCells = False
            On Error GoTo ErrHandler
            MigrateLegacyLayout ws
        End If
    End If

    ' 3. Ñòðîêà 1: íàçâàíèÿ ñåêöèé (æèðíûì, îáúåäèí¸ííûå ÿ÷åéêè A1:D1 è
    '    H1:O1). Ñóùåñòâóþùèå ÷óæèå çíà÷åíèÿ íå ïåðåçàïèñûâàþòñÿ.
    EnsureSectionTitle ws, "A1", TITLE_LIST, "A1:D1"
    EnsureSectionTitle ws, "H1", TITLE_EXC, "H1:O1"

    ' 4. Ñåêöèÿ A-D: ñïèñîê ïàòòåðíîâ (çàãîëîâêè "Ïàòòåðí", "Òèïû",
    '    "Êîëè÷åñòâî", "Èòåðàöèÿ" â ñòðîêå 2; íèæå - ïóñòûå ñòðîêè ââîäà,
    '    çàïîëíÿþòñÿ êîäîì ïîçæå, íàïð. ðàçáîðîì îòâåòà ÈÈ - W7).
    '    Åñëè çàãîëîâêîâ íåò - îíè äîïèñûâàþòñÿ â ñòðîêó 2; ñóùåñòâóþùèå
    '    çíà÷åíèÿ ÿ÷ååê íå òðîãàþòñÿ.
    EnsureHeaderCell ws, 2, 1, HDR_A
    EnsureHeaderCell ws, 2, 2, HDR_B
    EnsureHeaderCell ws, 2, 3, HDR_C
    EnsureHeaderCell ws, 2, 4, HDR_D

    ' 5. Ñåêöèÿ H-O: ÈÑÊËÞ×ÅÍÈß ïàòòåðíîâ (çàãîëîâêè "Îáëàñòü", "Ïîëå",
    '    "Òèï ìàò÷èíãà", "Çíà÷åíèå", "Äåéñòâèå", "Ïðèìåðû", "Ïðè÷èíà",
    '    "Ñòàòóñ" â ñòðîêå 2; äîïèñûâàþòñÿ, åñëè îòñóòñòâóþò)
    EnsureHeaderCell ws, 2, 8, HDR_H
    EnsureHeaderCell ws, 2, 9, HDR_I
    EnsureHeaderCell ws, 2, 10, HDR_J
    EnsureHeaderCell ws, 2, 11, HDR_K
    EnsureHeaderCell ws, 2, 12, HDR_L
    EnsureHeaderCell ws, 2, 13, HDR_M
    EnsureHeaderCell ws, 2, 14, HDR_N
    EnsureHeaderCell ws, 2, 15, HDR_O

    ' 6. Ïðåäçàïîëíåíèå ñòàðòîâûõ ïðàâèë èñêëþ÷åíèé (ìàòðèöà 8 ñòðîê x
    '    8 êîëîíîê H..O; PRE-04c-fix2: ñòàðàÿ ñòðîêà ïðàâèëà "Ãîä"
    '    óäàëåíà) - ÒÎËÜÊÎ ïðè ñîçäàíèè íîâîãî ëèñòà, ñî ñòðîêè 3
    '    (ñòðîêà 2 - çàãîëîâêè). Äëÿ ñóùåñòâóþùåãî ëèñòà ïðàâèëà ÍÅ
    '    ïåðåçàïèñûâàþòñÿ: ïîëüçîâàòåëüñêèå äàííûå ñîõðàíÿþòñÿ; ïðè ýòîì
    '    âûïîëíÿåòñÿ òî÷å÷íàÿ ñâåðêà çíà÷åíèé ïðåäçàïîëíåíèÿ ñ ýòàëîíîì
    '    ôèêñà (ñì. øàã 6.1).
    If created Then
        ' PRE-04c-fix2: ñòàðàÿ ñòðîêà ïðàâèëà "Ãîä" (Êàòåãîðèÿ, Îòîáðàæàåìîå,
        ' Òî÷íîå, Ãîä) óäàëåíà - îñòàëàñü òîëüêî îäíà ñòðîêà äëÿ ïðàâèëà
        ' "Ãîä": Òèï / Îòîáðàæàåìîå / Ìàñêà / Ãîä* / ÂÊËÞ×ÀÒÜ.
        excData = Array( _
            Array("Êàòåãîðèÿ", "Îòîáðàæàåìîå", "Òî÷íîå", "Ïàïêè ÖÈÌ", "ÂÊËÞ×ÀÒÜ", _
                  "ÊÖÈÌ; ÏÏÖÈÌ", "ïîçèöèîííûé ïàòòåðí", "àêòèâíî"), _
            Array("Òèï", "Îòîáðàæàåìîå", "Ìàñêà", "Ãîä*", "ÂÊËÞ×ÀÒÜ", _
                  "Ãîä 2024; Ãîä 2025", "ïîçèöèîííûé ïàòòåðí", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Ìàñêà", "bim_*", "ÈÑÊËÞ×ÀÒÜ", _
                  "bim_coordinationModel; bim_modelPartFolder", "áàçîâûå òèïû", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Òî÷íîå", "document", "ÈÑÊËÞ×ÀÒÜ", _
                  ChrW(9472), "áàçîâûé òèï", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Òî÷íîå", "ecmDocument", "ÈÑÊËÞ×ÀÒÜ", _
                  ChrW(9472), "áàçîâûé òèï", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Òî÷íîå", "folder", "ÈÑÊËÞ×ÀÒÜ", _
                  ChrW(9472), "áàçîâûé òèï", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Òî÷íîå", "project", "ÈÑÊËÞ×ÀÒÜ", _
                  ChrW(9472), "áàçîâûé òèï", "àêòèâíî"), _
            Array("Òèï", "Ñèñòåìíîå", "Òî÷íîå", "projectfolder", "ÈÑÊËÞ×ÀÒÜ", _
                  ChrW(9472), "áàçîâûé òèï", "àêòèâíî"))

        For r = LBound(excData) To UBound(excData)
            For c = LBound(excData(r)) To UBound(excData(r))
                ws.Cells(r + 3, c + 8).value = CStr(excData(r)(c))
            Next c
        Next r
    Else
        ' 6.1. Òî÷å÷íàÿ ñâåðêà ïðåäçàïîëíåíèÿ íà ñóùåñòâóþùåì ëèñòå
        '      (PRE-04c-fix2): ñòàðàÿ ñòðîêà ïðàâèëà "Ãîä" (Êàòåãîðèÿ,
        '      Îòîáðàæàåìîå, Òî÷íîå, Ãîä) óäàëÿåòñÿ - âñå ïðàâèëà, ëåæàùèå
        '      íèæå íå¸, ïîäíèìàþòñÿ íà îäíó ñòðîêó ââåðõ; åñëè íèæíÿÿ
        '      ñòðîêà ñîäåðæèò êîïèþ ñòàðîãî ýòàëîíà ïðåäçàïîëíåíèÿ
        '      (íå ðåäàêòèðîâàëàñü ïîëüçîâàòåëåì), îíà î÷èùàåòñÿ. Ïîñëå
        '      ñäâèãà çíà÷åíèÿ ïðèâîäÿòñÿ ê ýòàëîíó òîëüêî â òåõ ÿ÷åéêàõ
        '      ñòàðòîâûõ ïðàâèë (ñòðîêè 3..10 ñåêöèè H-O ïîñëå ïåðåíîñà
        '      ðàñêëàäêè), êîòîðûå åù¸ ñîäåðæàò ñòàðûå ýòàëîííûå çíà÷åíèÿ
        '      (äî ôèêñà); ÿ÷åéêè, èçìåí¸ííûå ïîëüçîâàòåëåì èëè äîáàâëåííûå
        '      ïîçæå, íå çàòðàãèâàþòñÿ. Êîëîíêè H..O = 8..15.
        ShiftLegacyYearRule ws
        SyncPrefillCell ws, 3, 8, "Êàòåãîðèÿ", "Ïàïêè ÖÈÌ"     ' ïðàâèëî "Ïàïêè ÖÈÌ"
        SyncPrefillCell ws, 4, 10, "ìàñêà", "Ìàñêà"            ' ïðàâèëî bim_*
        ' Ïðàâèëî "Ãîä" (âòîðàÿ ñòðîêà ïðåäçàïîëíåíèÿ, PRE-04c-fix2):
        ' Îáëàñòü Òèï, Ïîëå Îòîáðàæàåìîå, Òèï ìàò÷èíãà Ìàñêà, Çíà÷åíèå Ãîä*,
        ' Äåéñòâèå ÂÊËÞ×ÀÒÜ, Ïðèìåðû "Ãîä 2024; Ãîä 2025", Ïðè÷èíà
        ' "ïîçèöèîííûé ïàòòåðí", Ñòàòóñ àêòèâíî.
        SyncPrefillCell ws, 4, 8, "Òèï", "Òèï"
        SyncPrefillCell ws, 4, 9, "Îòîáðàæàåìîå", "Îòîáðàæàåìîå"
        SyncPrefillCell ws, 4, 10, "Ìàñêà", "Ìàñêà"
        SyncPrefillCell ws, 4, 11, "Ãîä*", "Ãîä*"
        SyncPrefillCell ws, 4, 12, "ÂÊËÞ×ÀÒÜ", "ÂÊËÞ×ÀÒÜ"
        SyncPrefillCell ws, 4, 13, "Ãîä 2024; Ãîä 2025", "Ãîä 2024; Ãîä 2025"
        SyncPrefillCell ws, 4, 14, "ïîçèöèîííûé ïàòòåðí", "ïîçèöèîííûé ïàòòåðí"
        SyncPrefillCell ws, 4, 15, "àêòèâíî", "àêòèâíî"
    End If

    ' 7. Âûïàäàþùèå ñïèñêè (Validation) äëÿ êîëîíîê H, I, J, L, O
    '    (íàâåøèâàþòñÿ âñåãäà: åñëè ñïèñêè ñáèëèñü - âîññòàíàâëèâàþòñÿ;
    '     ñàìè çíà÷åíèÿ ÿ÷ååê íå èçìåíÿþòñÿ).
    '    PRE-04c-fix2: ñïèñêè ïðèìåíÿþòñÿ íà÷èíàÿ ñî ñòðîêè 3 (ñòðîêà 2 -
    '    çàãîëîâêè ñåêöèè H-O, âûïàäàþùèå ñïèñêè íà íèõ íå íàâåøèâàþòñÿ).
    ApplyListValidation ws.Range("H3:H" & CStr(PATTERNS_LAST_INPUT_ROW)), "Òèï,Êàòåãîðèÿ"
    ApplyListValidation ws.Range("I3:I" & CStr(PATTERNS_LAST_INPUT_ROW)), "Îòîáðàæàåìîå,Ñèñòåìíîå"
    ApplyListValidation ws.Range("J3:J" & CStr(PATTERNS_LAST_INPUT_ROW)), "Òî÷íîå,Ìàñêà"
    ApplyListValidation ws.Range("L3:L" & CStr(PATTERNS_LAST_INPUT_ROW)), "ÂÊËÞ×ÀÒÜ,ÈÑÊËÞ×ÀÒÜ"
    ApplyListValidation ws.Range("O3:O" & CStr(PATTERNS_LAST_INPUT_ROW)), "àêòèâíî,îòìåíåíî"

    ' 8. Ôîðìàòèðîâàíèå: íàçâàíèÿ ñåêöèé (ñòðîêà 1) è çàãîëîâêè (ñòðîêà 2)
    '    æèðíûì, öåíòðèðîâàíèå íàçâàíèé ñåêöèé, àâòîøèðèíà êîëîíîê
    '    (çíà÷åíèÿ ÿ÷ååê íå ìåíÿþòñÿ)
    With ws.Range("A1:D1").Font
        .Bold = True
    End With
    With ws.Range("H1:O1").Font
        .Bold = True
    End With
    ws.Range(ws.Cells(2, 1), ws.Cells(2, 15)).Font.Bold = True
    ws.Range("A1").HorizontalAlignment = xlCenter
    ws.Range("H1").HorizontalAlignment = xlCenter
    On Error Resume Next
    ws.Rows("1:2").AutoFit
    ws.Columns("A:O").AutoFit
    On Error GoTo ErrHandler

    ' 9. Óìíàÿ òàáëèöà (ListObject): ñîçäàíèå èëè îáíîâëåíèå äèàïàçîíà
    '    (W7.1a: èäåìïîòåíòíî, áåç äóáëèêàòîâ, ñòèëü TableStyleMedium6)
    Call EnsurePatternsListObject(ws)

    ' 10. Çàùèòà ëèñòà ÎÒÊËÞ×ÅÍÀ (W-ANALYTIC-08-PARSE-DIAG-B):
    ' ListObject íå ìîãóò àâòîìàòè÷åñêè ðàñøèðÿòüñÿ íà çàùèù¸ííîì ëèñòå
    ' ïðè ðó÷íîì ââîäå äàííûõ ïîä òàáëèöåé. Çàùèòà ñíÿòà äëÿ îáåñïå÷åíèÿ
    ' êîððåêòíîé ðàáîòû "Óìíûõ òàáëèö" ñ àâòîìàòè÷åñêèì ðàñøèðåíèåì.
    On Error Resume Next
    ws.Unprotect Password:=PATTERNS_PASSWORD
    On Error GoTo 0

    If created Then
        Mod_Util.WriteLog "EnsurePatternsSheet: ëèñò '" & SHEET_NAME & "' ñîçäàí " & _
                 "(íàçâàíèÿ ñåêöèé A1/H1, çàãîëîâêè ñòðîêè 2, ïðåäçàïîëíåíèå " & _
                 "èñêëþ÷åíèé ñî ñòðîêè 3, Validation, ListObject: " & _
                 TBL_PATTERNS_LIST & " (A2:D3), " & TBL_PATTERNS_EXC & " (H2:O10), " & _
                 "çàùèòà îòêëþ÷åíà äëÿ àâòî-ðàñøèðåíèÿ)"
    Else
        Mod_Util.WriteLog "EnsurePatternsSheet: ëèñò '" & SHEET_NAME & "' îáíîâë¸í áåç " & _
                 "î÷èñòêè (ïðîâåðåíû çàãîëîâêè, âîññòàíîâëåíû Validation è " & _
                 "ListObject; äàííûå ñîõðàíåíû; çàùèòà îòêëþ÷åíà)"
    End If
    Exit Sub

ErrHandler:
    WriteError "PT001", "EnsurePatternsSheet: îøèáêà ïîäãîòîâêè ëèñòà '" & _
               SHEET_NAME & "'. Îøèáêà: " & Err.Description
    MsgBox "Îøèáêà PT001: íå óäàëîñü ïîäãîòîâèòü ëèñò '" & SHEET_NAME & "'." & _
           vbCrLf & Err.Description, vbCritical, SHEET_NAME
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Íàâåøèâàåò âûïàäàþùèé ñïèñîê (xlValidateList) íà äèàïàçîí ÿ÷ååê.
' Ïðè îøèáêå ïðèìåíåíèÿ ïèøåòñÿ ïðåäóïðåæäåíèå P002 (ïîäãîòîâêà ëèñòà
' ïðîäîëæàåòñÿ: ñïèñêè ìîæíî íàñòðîèòü âðó÷íóþ).
' ---------------------------------------------------------------------------
Private Sub ApplyListValidation(ByVal rng As Range, ByVal listItems As String)
    On Error GoTo FailHandler
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:=listItems
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü ïðèìåíèòü ñïèñîê """ & _
               listItems & """ ê äèàïàçîíó " & rng.Address(False, False) & _
               ". Îøèáêà: " & Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Ïèøåò íàçâàíèå ñåêöèè â ñòðîêó 1 è îáúåäèíÿåò ÿ÷åéêè (PRE-04c-fix).
' Åñëè â öåëåâîé ÿ÷åéêå óæå ëåæèò çàãîëîâîê ñòàðîãî êàðêàñà PRE-04c èëè
' äðóãîå ÷óæîå çíà÷åíèå - òåêñò ÍÅ ïåðåçàïèñûâàåòñÿ (ïåðåíîñîì çàãîëîâêîâ
' çàíèìàåòñÿ MigrateLegacyLayout); îáúåäèíåíèå âûïîëíÿåòñÿ òîëüêî åñëè
' ïðî÷èå ÿ÷åéêè äèàïàçîíà ïóñòû.
' ---------------------------------------------------------------------------
Private Sub EnsureSectionTitle(ByVal ws As Worksheet, ByVal targetCell As String, _
                               ByVal titleText As String, ByVal mergeRange As String)
    Dim cur As String
    On Error GoTo FailHandler
    cur = Trim(CStr(ws.Range(targetCell).value))
    If cur = "" Then
        ws.Range(targetCell).value = titleText
    ElseIf StrComp(cur, titleText, vbTextCompare) <> 0 Then
        ' â ÿ÷åéêå íàçâàíèÿ ñåêöèè óæå åñòü çíà÷åíèå (ñòàðûé êàðêàñ èëè
        ' ïðàâêà ïîëüçîâàòåëÿ) - íå òðîãàåì äàííûå
        Exit Sub
    End If
    With ws.Range(mergeRange)
        If Not .MergeCells Then
            If Application.WorksheetFunction.CountA(.Cells) <= 1 Then .Merge
        End If
    End With
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü îôîðìèòü íàçâàíèå " & _
               "ñåêöèè '" & titleText & "' (" & targetCell & "). Îøèáêà: " & _
               Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Ïðîâåðÿåò, ñòîÿò ëè çàãîëîâêè êàðêàñà â óêàçàííîé ñòðîêå: äîñòàòî÷íî
' ñîâïàäåíèÿ A<row> = "Ïàòòåðí" èëè H<row> = "Îáëàñòü".
' ---------------------------------------------------------------------------
Private Function HasHeaderAt(ByVal ws As Worksheet, ByVal rowNum As Long) As Boolean
    On Error Resume Next
    If Trim(CStr(ws.Cells(rowNum, 1).value)) = HDR_A Then
        HasHeaderAt = True
    ElseIf Trim(CStr(ws.Cells(rowNum, 8).value)) = HDR_H Then
        HasHeaderAt = True
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------------
' Äîïèñûâàåò çàãîëîâîê êàðêàñà â ÿ÷åéêó (ñòðîêà rowNum, êîëîíêà colNum),
' åñëè îíà ïóñòà. Ñóùåñòâóþùèå çíà÷åíèÿ (â ò.÷. ïîëüçîâàòåëüñêèå) íå
' ïåðåçàïèñûâàþòñÿ.
' ---------------------------------------------------------------------------
Private Sub EnsureHeaderCell(ByVal ws As Worksheet, ByVal rowNum As Long, _
                             ByVal colNum As Long, ByVal hdrText As String)
    Dim cur As String
    On Error GoTo FailHandler
    cur = Trim(CStr(ws.Cells(rowNum, colNum).value))
    If cur = "" Then
        ws.Cells(rowNum, colNum).value = hdrText
    End If
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü äîïèñàòü çàãîëîâîê " & _
               "'" & hdrText & "' â " & ws.Cells(rowNum, colNum).Address(False, False) & _
               ". Îøèáêà: " & Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Ïåðåíîñ êàðêàñà ñî ñòàðîé ðàñêëàäêè PRE-04c (çàãîëîâêè â ñòðîêå 1,
' ïðåäçàïîëíåíèå ñ ñòðîêè 2) íà íîâóþ (íàçâàíèÿ ñåêöèé â ñòðîêå 1,
' çàãîëîâêè â ñòðîêå 2, äàííûå ñ ñòðîêè 3). Ñòðîêè 2..lastRow ñìåùàþòñÿ
' âíèç íà îäíó ñòðîêó âìåñòå ñî çíà÷åíèÿìè - äàííûå ñîõðàíÿþòñÿ, íè÷åãî
' íå óäàëÿåòñÿ. Îáúåäèíåíèÿ ñòðîê 1 ñíèìàþòñÿ âûçûâàþùåé ïðîöåäóðîé äî
' ïåðåíîñà; íàçâàíèÿ ñåêöèé äîïèñûâàþòñÿ â ñòðîêó 1 ïîñëå ïåðåíîñà.
' ---------------------------------------------------------------------------
Private Sub MigrateLegacyLayout(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim aLast As Long
    Dim hoLast As Long
    On Error GoTo FailHandler
    aLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    hoLast = ws.Cells(ws.Rows.Count, 8).End(xlUp).row
    lastRow = aLast
    If hoLast > lastRow Then lastRow = hoLast
    If lastRow < 2 Then lastRow = 2   ' çàãîëîâêè âñ¸ ðàâíî ïåðåíîñÿòñÿ â ñòðîêó 2
    If lastRow > PATTERNS_LAST_INPUT_ROW Then lastRow = PATTERNS_LAST_INPUT_ROW
    ' ñìåùåíèå çàïîëíåííûõ ñòðîê êàðêàñà (2..lastRow) íà îäíó ñòðîêó âíèç
    ws.Range(ws.Rows(2), ws.Rows(lastRow)).Cut Destination:=ws.Rows(3)
    ' î÷èñòêà ÿ÷ååê ñòðîêè 1 îò ñòàðûõ çàãîëîâêîâ (íàçâàíèÿ ñåêöèé áóäóò
    ' äîïèñàíû âûçûâàþùåé ïðîöåäóðîé)
    ws.Range("A1:O1").ClearContents
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü ïåðåíåñòè ñòàðûé " & _
               "êàðêàñ ëèñòà '" & SHEET_NAME & "' (çàãîëîâêè èç ñòðîêè 1 â " & _
               "ñòðîêó 2). Îøèáêà: " & Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Óäàëåíèå ñòàðîé ñòðîêè ïðàâèëà "Ãîä" (Êàòåãîðèÿ / Îòîáðàæàåìîå / Òî÷íîå /
' Ãîä) íà ñóùåñòâóþùåì ëèñòå (PRE-04c-fix2). Ïðîöåäóðà ñðàáàòûâàåò òîëüêî
' åñëè â ñòðîêå 4 ñåêöèè H-O ëåæèò èìåííî ñòàðîå ýòàëîííîå ïðàâèëî "Ãîä"
' (ò.å. ïîëüçîâàòåëü åãî íå ðåäàêòèðîâàë): âñå çàïîëíåííûå ñòðîêè íèæå
' (5..lastRow) ïîäíèìàþòñÿ íà îäíó ñòðîêó ââåðõ, ïîñëåäíÿÿ çàïîëíåííàÿ
' ñòðîêà î÷èùàåòñÿ. Åñëè ïðàâèëî èçìåíåíî ïîëüçîâàòåëåì èëè îòñóòñòâóåò -
' ëèñò íå çàòðàãèâàåòñÿ. Äàííûå ïîëüçîâàòåëÿ ïðè ýòîì ñîõðàíÿþòñÿ:
' óäàëÿåòñÿ òîëüêî êîïèÿ óñòàðåâøåãî ýòàëîíà ïðåäçàïîëíåíèÿ.
' ---------------------------------------------------------------------------
Private Sub ShiftLegacyYearRule(ByVal ws As Worksheet)
    Dim lastRow As Long
    Dim hoLast As Long
    Dim aLast As Long
    Dim srcRow As Long
    On Error GoTo FailHandler
    ' ïðîâåðêà ñòàðîãî ýòàëîíà ïðàâèëà "Ãîä" â ñòðîêå 4 (êîëîíêè H..O = 8..15)
    If Trim(CStr(ws.Cells(4, 8).value)) <> "Êàòåãîðèÿ" Then Exit Sub
    If Trim(CStr(ws.Cells(4, 9).value)) <> "Îòîáðàæàåìîå" Then Exit Sub
    If StrComp(Trim(CStr(ws.Cells(4, 10).value)), "Òî÷íîå", vbBinaryCompare) <> 0 Then Exit Sub
    If Trim(CStr(ws.Cells(4, 11).value)) <> "Ãîä" Then Exit Sub
    If StrComp(Trim(CStr(ws.Cells(4, 12).value)), "ÂÊËÞ×ÀÒÜ", vbBinaryCompare) <> 0 Then Exit Sub
    ' ãðàíèöû äèàïàçîíà ñåêöèè H-O (ñòðîêè 3..PATTERNS_LAST_INPUT_ROW)
    hoLast = ws.Cells(ws.Rows.Count, 8).End(xlUp).row
    aLast = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    lastRow = hoLast
    If aLast > lastRow Then lastRow = aLast
    If lastRow > PATTERNS_LAST_INPUT_ROW Then lastRow = PATTERNS_LAST_INPUT_ROW
    ' ïîäíÿòü ñòðîêè 5..lastRow íà îäíó ñòðîêó ââåðõ (çíà÷åíèÿ ñîõðàíÿþòñÿ)
    For srcRow = 5 To lastRow
        ws.Range(ws.Cells(srcRow - 1, 8), ws.Cells(srcRow - 1, 15)).value = _
            ws.Range(ws.Cells(srcRow, 8), ws.Cells(srcRow, 15)).value
    Next srcRow
    ' î÷èñòèòü íèæíþþ ñòðîêó (êîïèÿ ïðåäûäóùåé ïîñëåäíåé ñòðîêè)
    ws.Range(ws.Cells(lastRow, 8), ws.Cells(lastRow, 15)).ClearContents
    WriteLog "EnsurePatternsSheet: óäàëåíà ñòàðàÿ ñòðîêà ïðàâèëà 'Ãîä' " & _
             "(Êàòåãîðèÿ/Òî÷íîå/Ãîä) èç ïðåäçàïîëíåíèÿ ëèñòà '" & SHEET_NAME & "'"
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü óäàëèòü ñòàðóþ " & _
               "ñòðîêó ïðàâèëà 'Ãîä' íà ëèñòå '" & SHEET_NAME & "'. Îøèáêà: " & _
               Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Òî÷å÷íàÿ ñâåðêà îäíîãî çíà÷åíèÿ ïðåäçàïîëíåíèÿ íà ñóùåñòâóþùåì ëèñòå
' (PRE-04c-fix, áåç î÷èñòêè è áåç ïåðåñîçäàíèÿ äàííûõ): åñëè â ÿ÷åéêå
' (rowNum, colNum) ñåêöèè H-O âñ¸ åù¸ ëåæèò ñòàðîå ýòàëîííîå çíà÷åíèå
' oldValue (ò.å. ïðàâèëî íå ðåäàêòèðîâàëîñü ïîëüçîâàòåëåì), îíî çàìåíÿåòñÿ
' íà ýòàëîí ôèêñà newValue. Ïóñòûå è èçìåí¸ííûå ÿ÷åéêè íå çàòðàãèâàþòñÿ.
' ---------------------------------------------------------------------------
Private Sub SyncPrefillCell(ByVal ws As Worksheet, ByVal rowNum As Long, _
                            ByVal colNum As Long, ByVal oldValue As String, _
                            ByVal newValue As String)
    Dim cur As String
    On Error GoTo FailHandler
    If rowNum < 3 Or rowNum > PATTERNS_LAST_INPUT_ROW Then Exit Sub
    cur = Trim(CStr(ws.Cells(rowNum, colNum).value))
    If cur <> "" And StrComp(cur, oldValue, vbBinaryCompare) = 0 Then
        If StrComp(cur, newValue, vbBinaryCompare) <> 0 Then
            ws.Cells(rowNum, colNum).value = newValue
        End If
    End If
    Exit Sub
FailHandler:
    WriteWarning "PT002", "EnsurePatternsSheet: íå óäàëîñü ñâåðèòü çíà÷åíèå " & _
               "ïðåäçàïîëíåíèÿ â " & ws.Cells(rowNum, colNum).Address(False, False) & _
               ". Îøèáêà: " & Err.Description
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' Âîçâðàùàåò Worksheet ëèñòà "Ïàòòåðíû", åñëè ëèñò ñóùåñòâóåò â êíèãå;
' åñëè ëèñòà íåò - Nothing. Òîëüêî ïîèñê, áåç ñîçäàíèÿ è áåç èçìåíåíèÿ
' ÷åãî-ëèáî (W7.1-A).
' ---------------------------------------------------------------------------
Private Function GetPatternsSheetOrNull() As Worksheet
    Dim wsAny As Worksheet
    For Each wsAny In ThisWorkbook.Worksheets
        If StrComp(wsAny.name, SHEET_NAME, vbTextCompare) = 0 Then
            Set GetPatternsSheetOrNull = wsAny
            Exit Function
        End If
    Next wsAny
    Set GetPatternsSheetOrNull = Nothing
End Function

' ---------------------------------------------------------------------------
' ×òåíèå îäíîé ÿ÷åéêè ñåêöèè H-O ëèñòà "Ïàòòåðíû" (ñòðîêà rowNum,
' êîëîíêà colNum) ñ ïðîâåðêîé ãðàíèö äèàïàçîíà ââîäà
' (ñòðîêè 3..PATTERNS_LAST_INPUT_ROW).
' Çíà÷åíèå ÿ÷åéêè ïðèâîäèòñÿ ê òåêñòó ÷åðåç CStr + Trim (òîëüêî ÷òåíèå).
' ---------------------------------------------------------------------------
Private Function ExcCell(ByVal ws As Worksheet, ByVal rowNum As Long, _
                         ByVal colNum As Long) As String
    If rowNum < 3 Or rowNum > PATTERNS_LAST_INPUT_ROW Then
        ExcCell = ""
    Else
        ExcCell = Trim(CStr(ws.Cells(rowNum, colNum).value))
    End If
End Function

' ---------------------------------------------------------------------------
' W7.1-A: GetPatternExceptions - ÷òåíèå ñåêöèè H-O ("ÈÑÊËÞ×ÅÍÈß
' ÏÀÒÒÅÐÍÎÂ") ëèñòà "Ïàòòåðíû" (òîëüêî ÷òåíèå: ëèñò íå èçìåíÿåòñÿ,
' çàùèòà íå ñíèìàåòñÿ).
'   Èñòî÷íèê: çàãîëîâêè â ñòðîêå 2, äàííûå ñî ñòðîêè 3; êîëîíêè
'   H=Îáëàñòü, I=Ïîëå, J=Òèï ìàò÷èíãà (Òî÷íîå/Ìàñêà), K=Çíà÷åíèå,
'   L=Äåéñòâèå (ÂÊËÞ×ÀÒÜ/ÈÑÊËÞ×ÀÒÜ), M=Ïðèìåðû, N=Ïðè÷èíà,
'   O=Ñòàòóñ (àêòèâíî/îòìåíåíî).
'   Ôèëüòð: ïðîïóñêàþòñÿ ïóñòûå ñòðîêè è ñòðîêè, ãäå O <> "àêòèâíî".
'   Ôîðìàò ñòðîê âûâîäà (J = "Ìàñêà" - ñ ñóôôèêñîì " (ìàñêà)" è
'   îïåðàòîðîì "~"; èíà÷å - "Òî÷íîå" è îïåðàòîð "="):
'     "- <H>: <I> = '<K>' -> <L>"          (I íåïóñòî, Òî÷íîå)
'     "- <H>: <I> ~ '<K>' -> <L> (ìàñêà)"  (I íåïóñòî, Ìàñêà)
'     "- <H> = '<K>' -> <L>"               (I ïóñòî, Òî÷íîå)
'     "- <H> ~ '<K>' -> <L> (ìàñêà)"       (I ïóñòî, Ìàñêà)
'   Ïåðâàÿ ñòðîêà ðåçóëüòàòà (ïðè íàëè÷èè õîòÿ áû îäíîé ñòðîêè):
'   "Ïðàâèëà îáðàáîòêè ïàòòåðíîâ:".
'   Ëèñò îòñóòñòâóåò èëè ñåêöèÿ H-O ïóñòà (íåò íè îäíîé àêòèâíîé ñòðîêè)
'   - âåðíóòü "" è WriteWarning PT003.
' ---------------------------------------------------------------------------
Public Function GetPatternExceptions() As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim resLines() As String
    Dim nRes As Long
    Dim sArea As String
    Dim sField As String
    Dim sMatch As String
    Dim sValue As String
    Dim sAction As String
    Dim sStatus As String
    Dim sLine As String
    Dim sOp As String
    Dim sSuffix As String

    GetPatternExceptions = ""

    On Error GoTo ErrHandler

    ' 1. Ëèñò "Ïàòòåðíû" (òîëüêî ÷òåíèå, áåç ñîçäàíèÿ/ïîäãîòîâêè)
    Set ws = GetPatternsSheetOrNull()
    If ws Is Nothing Then
        WriteWarning "PT003", "GetPatternExceptions: ëèñò '" & SHEET_NAME & _
                   "' îòñóòñòâóåò â êíèãå - èñêëþ÷åíèÿ ïàòòåðíîâ íå ÷èòàíû."
        Exit Function
    End If

    ' 2. Íèæíÿÿ ãðàíèöà äàííûõ ñåêöèè H-O (êîëîíêà H = 8)
    lastRow = ws.Cells(ws.Rows.Count, 8).End(xlUp).row
    If lastRow > PATTERNS_LAST_INPUT_ROW Then lastRow = PATTERNS_LAST_INPUT_ROW

    ' 3. Îáõîä äàííûõ (ñî ñòðîêè 3): ôèëüòð ïóñòûõ ñòðîê è O <> "àêòèâíî"
    ReDim resLines(1 To 1)
    nRes = 0
    For r = 3 To lastRow
        sArea = ExcCell(ws, r, 8)    ' H - Îáëàñòü
        sField = ExcCell(ws, r, 9)   ' I - Ïîëå
        sMatch = ExcCell(ws, r, 10)  ' J - Òèï ìàò÷èíãà
        sValue = ExcCell(ws, r, 11)  ' K - Çíà÷åíèå
        sAction = ExcCell(ws, r, 12) ' L - Äåéñòâèå
        sStatus = ExcCell(ws, r, 15) ' O - Ñòàòóñ
        ' ïóñòàÿ ñòðîêà (íåò êëþ÷åâûõ çíà÷åíèé) - ïðîïóñòèòü
        If sArea <> "" Or sValue <> "" Then
            ' íåàêòèâíûå ïðàâèëà (îòìåíåíî / ïóñòîé ñòàòóñ) - ïðîïóñòèòü
            If StrComp(sStatus, "àêòèâíî", vbTextCompare) = 0 Then
                If StrComp(sMatch, "Ìàñêà", vbTextCompare) = 0 Then
                    sOp = "~"
                    sSuffix = " (ìàñêà)"
                Else
                    ' "Òî÷íîå" è ëþáûå ïðî÷èå çíà÷åíèÿ J - ôîðìàò "Òî÷íîå"
                    sOp = "="
                    sSuffix = ""
                End If
                If sField <> "" Then
                    sLine = "- " & sArea & ": " & sField & " " & sOp & _
                            "'" & sValue & "' -> " & sAction & sSuffix
                Else
                    sLine = "- " & sArea & " " & sOp & _
                            "'" & sValue & "' -> " & sAction & sSuffix
                End If
                nRes = nRes + 1
                If nRes > UBound(resLines) Then
                    ReDim Preserve resLines(1 To nRes)
                End If
                resLines(nRes) = sLine
            End If
        End If
    Next r

    ' 4. Ïóñòàÿ ñåêöèÿ H-O (íè îäíîé àêòèâíîé ñòðîêè) - "" + PT003
    If nRes = 0 Then
        WriteWarning "PT003", "GetPatternExceptions: ñåêöèÿ H-O ëèñòà '" & _
                   SHEET_NAME & "' ïóñòà (íåò àêòèâíûõ ïðàâèë) - " & _
                   "èñêëþ÷åíèÿ ïàòòåðíîâ íå ñôîðìèðîâàíû."
        Exit Function
    End If

    ' 5. Ñáîðêà ðåçóëüòàòà: çàãîëîâîê + ñòðîêè ïðàâèë
    Dim sOut As String
    sOut = "Ïðàâèëà îáðàáîòêè ïàòòåðíîâ:"
    Dim i As Long
    For i = 1 To nRes
        sOut = sOut & vbCrLf & resLines(i)
    Next i
    GetPatternExceptions = sOut
    Exit Function

ErrHandler:
    WriteWarning "PT003", "GetPatternExceptions: îøèáêà ÷òåíèÿ ëèñòà '" & _
               SHEET_NAME & "'. Îøèáêà: " & Err.Description
    GetPatternExceptions = ""
    Err.Clear
End Function

' ---------------------------------------------------------------------------
' W7.1-A: GetKnownPatterns - ÷òåíèå ñåêöèè A-D ("ÑÏÈÑÎÊ ÏÀÒÒÅÐÍÎÂ") ëèñòà
' "Ïàòòåðíû" (òîëüêî ÷òåíèå: ëèñò íå èçìåíÿåòñÿ, çàùèòà íå ñíèìàåòñÿ).
'   Èñòî÷íèê: çàãîëîâêè â ñòðîêå 2, äàííûå ñî ñòðîêè 3; èñïîëüçóåòñÿ
'   òîëüêî êîëîíêà A ("Ïàòòåðí").
'   Ôîðìàò: çàãîëîâîê "Èçâåñòíûå ïàòòåðíû:" (ïåðâîé ñòðîêîé, òîëüêî åñëè
'   åñòü õîòÿ áû îäíà ñòðîêà äàííûõ), äàëåå êàæäàÿ íåïóñòàÿ ñòðîêà
'   êîëîíêè A ñ ïðåôèêñîì "- ".
'   Ïóñòàÿ ñåêöèÿ A-D - âåðíóòü "" (áåç çàãîëîâêà, áåç ïðåäóïðåæäåíèÿ);
'   ëèñò îòñóòñòâóåò - âåðíóòü "" è WriteWarning PT003.
' ---------------------------------------------------------------------------
Public Function GetKnownPatterns() As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim pat As String
    Dim sOut As String
    Dim hasData As Boolean

    GetKnownPatterns = ""

    On Error GoTo ErrHandler

    ' 1. Ëèñò "Ïàòòåðíû" (òîëüêî ÷òåíèå, áåç ñîçäàíèÿ/ïîäãîòîâêè)
    Set ws = GetPatternsSheetOrNull()
    If ws Is Nothing Then
        WriteWarning "PT003", "GetKnownPatterns: ëèñò '" & SHEET_NAME & _
                   "' îòñóòñòâóåò â êíèãå - ñïèñîê èçâåñòíûõ ïàòòåðíîâ íå ÷èòàí."
        Exit Function
    End If

    ' 2. Íèæíÿÿ ãðàíèöà äàííûõ ñåêöèè A-D (êîëîíêà A = 1)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    If lastRow > PATTERNS_LAST_INPUT_ROW Then lastRow = PATTERNS_LAST_INPUT_ROW

    ' 3. Îáõîä äàííûõ (ñî ñòðîêè 3): íåïóñòûå çíà÷åíèÿ êîëîíêè A
    hasData = False
    sOut = ""
    For r = 3 To lastRow
        If r >= 3 And r <= PATTERNS_LAST_INPUT_ROW Then
            pat = Trim(CStr(ws.Cells(r, 1).value))
            If pat <> "" Then
                If Not hasData Then
                    sOut = "Èçâåñòíûå ïàòòåðíû:"
                    hasData = True
                End If
                sOut = sOut & vbCrLf & "- " & pat
            End If
        End If
    Next r

    ' 4. Ïóñòàÿ ñåêöèÿ A-D - âåðíóòü "" (áåç çàãîëîâêà)
    If Not hasData Then
        GetKnownPatterns = ""
        Exit Function
    End If

    GetKnownPatterns = sOut
    Exit Function

ErrHandler:
    WriteWarning "PT003", "GetKnownPatterns: îøèáêà ÷òåíèÿ ëèñòà '" & _
               SHEET_NAME & "'. Îøèáêà: " & Err.Description
    GetKnownPatterns = ""
    Err.Clear
End Function

' ---------------------------------------------------------------------------
' Ñîçäàíèå/îáíîâëåíèå ÄÂÓÕ íåçàâèñèìûõ óìíûõ òàáëèö (ListObject) íà ëèñòå
' «Ïàòòåðíû» ñ àâòîìàòè÷åñêèì ðàñøèðåíèåì íà âñå äàííûå.
' ---------------------------------------------------------------------------
Private Sub EnsurePatternsListObject(ByVal ws As Worksheet)
    Dim loList As ListObject
    Dim loExc As ListObject
    Dim rangeList As Range
    Dim rangeExc As Range
    Dim loAny As ListObject
    Dim dataSaved As Boolean
    Dim listData As Variant
    Dim excData As Variant
    Dim lastRowList As Long
    Dim lastRowExc As Long
    Dim lastCell As Range
    
    On Error GoTo ErrHandler
    
    ' 1. Îïðåäåëÿåì ôàêòè÷åñêóþ ïîñëåäíþþ ñòðîêó ñ äàííûìè â êàæäîé ñåêöèè
    '    ÷åðåç End(xlUp) — íàä¸æíåå, ÷åì Find
    
    ' Ñåêöèÿ A-D (ñïèñîê ïàòòåðíîâ): èùåì ïîñëåäíþþ çàïîëíåííóþ ÿ÷åéêó â êîëîíêàõ A-D
    lastRowList = 3  ' ìèíèìóì: çàãîëîâêè + 1 ñòðîêà
    Dim col As Long
    For col = 1 To 4  ' êîëîíêè A, B, C, D
        Dim r As Long
        r = ws.Cells(ws.Rows.Count, col).End(xlUp).row
        If r > lastRowList Then lastRowList = r
    Next col
    
    ' Ñåêöèÿ H-O (èñêëþ÷åíèÿ): èùåì ïîñëåäíþþ çàïîëíåííóþ ÿ÷åéêó â êîëîíêàõ H-O
    lastRowExc = 10  ' ìèíèìóì: çàãîëîâêè + 8 ñòðîê ïðåäçàïîëíåíèÿ
    For col = 8 To 15  ' êîëîíêè H, I, J, K, L, M, N, O
        r = ws.Cells(ws.Rows.Count, col).End(xlUp).row
        If r > lastRowExc Then lastRowExc = r
    Next col
    
    Set rangeList = ws.Range("A2:D" & lastRowList)
    Set rangeExc = ws.Range("H2:O" & lastRowExc)
    
    ' 2. Ïðîâåðêà íà ñëèÿíèå òàáëèö: óäàëÿåì âñå ListObject, äèàïàçîíû
    '    êîòîðûõ ïåðåñåêàþòñÿ ñ öåëåâûìè, ñîõðàíÿÿ äàííûå.
    If ws.ListObjects.Count > 0 Then
        dataSaved = False
        For Each loAny In ws.ListObjects
            If Not Application.Intersect(loAny.Range, rangeList) Is Nothing Or _
               Not Application.Intersect(loAny.Range, rangeExc) Is Nothing Then
                If Not dataSaved Then
                    If lastRowList >= 3 Then
                        listData = ws.Range("A3:D" & lastRowList).value
                    End If
                    If lastRowExc >= 3 Then
                        excData = ws.Range("H3:O" & lastRowExc).value
                    End If
                    dataSaved = True
                End If
                loAny.Delete
            End If
        Next loAny
        
        If dataSaved Then
            If Not IsEmpty(listData) Then
                ws.Range("A3:D" & lastRowList).value = listData
            End If
            If Not IsEmpty(excData) Then
                ws.Range("H3:O" & lastRowExc).value = excData
            End If
            Mod_Util.WriteWarning "PT003", "EnsurePatternsListObject: óäàëåíû " & _
                "ïåðåêðûâàþùèåñÿ ListObject, äàííûå âîññòàíîâëåíû"
        End If
    End If
    
    ' 3. Ñîçäàíèå èëè ðàñøèðåíèå ListObject äëÿ ñïèñêà ïàòòåðíîâ (A2:D...)
    Set loList = Nothing
    On Error Resume Next
    Set loList = ws.ListObjects(Mod_Patterns.TBL_PATTERNS_LIST)
    On Error GoTo ErrHandler
    
    If loList Is Nothing Then
        ' Òàáëèöà íå ñóùåñòâóåò — ñîçäà¸ì
        Set loList = ws.ListObjects.Add(xlSrcRange, rangeList, , xlYes)
        loList.name = Mod_Patterns.TBL_PATTERNS_LIST
        loList.TableStyle = "TableStyleMedium6"
        Mod_Util.WriteLog "EnsurePatternsListObject: ñîçäàíà òàáëèöà '" & _
            Mod_Patterns.TBL_PATTERNS_LIST & "' (äèàïàçîí A2:D" & lastRowList & ")"
    Else
        ' Òàáëèöà ñóùåñòâóåò — ðàñøèðÿåì äèàïàçîí, åñëè íóæíî
        If loList.Range.Rows.Count < rangeList.Rows.Count Then
            loList.Resize rangeList
            Mod_Util.WriteLog "EnsurePatternsListObject: ðàñøèðåíà òàáëèöà '" & _
                Mod_Patterns.TBL_PATTERNS_LIST & "' äî A2:D" & lastRowList
        End If
    End If
    
    ' 4. Ñîçäàíèå èëè ðàñøèðåíèå ListObject äëÿ èñêëþ÷åíèé (H2:O...)
    Set loExc = Nothing
    On Error Resume Next
    Set loExc = ws.ListObjects(Mod_Patterns.TBL_PATTERNS_EXC)
    On Error GoTo ErrHandler
    
    If loExc Is Nothing Then
        Set loExc = ws.ListObjects.Add(xlSrcRange, rangeExc, , xlYes)
        loExc.name = Mod_Patterns.TBL_PATTERNS_EXC
        loExc.TableStyle = "TableStyleMedium6"
        Mod_Util.WriteLog "EnsurePatternsListObject: ñîçäàíà òàáëèöà '" & _
            Mod_Patterns.TBL_PATTERNS_EXC & "' (äèàïàçîí H2:O" & lastRowExc & ")"
    Else
        If loExc.Range.Rows.Count < rangeExc.Rows.Count Then
            loExc.Resize rangeExc
            Mod_Util.WriteLog "EnsurePatternsListObject: ðàñøèðåíà òàáëèöà '" & _
                Mod_Patterns.TBL_PATTERNS_EXC & "' äî H2:O" & lastRowExc
        End If
    End If
    
    Exit Sub
    
ErrHandler:
    Mod_Util.WriteWarning "PT002", "EnsurePatternsListObject: íå óäàëîñü ñîçäàòü " & _
        "ListObject, ïåðåõîä ê ïðîñòûì òàáëèöàì. Îøèáêà: " & Err.Description
    Err.Clear
    On Error Resume Next
    If Not loList Is Nothing Then loList.Delete
    If Not loExc Is Nothing Then loExc.Delete
    On Error GoTo 0
End Sub

