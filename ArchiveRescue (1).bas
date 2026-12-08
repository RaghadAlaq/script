Attribute VB_Name = "ArchiveRescue"
Option Explicit

'===============================================================================
' Archive rescue - one empty draft per thread, addressed to the team only
'===============================================================================
'
' WHY
'   Enterprise Vault eventually swallows a conversation: every copy left in the
'   mailbox becomes a shortcut with no body. Outlook will not build a reply on
'   one, so a round that tries comes back empty. Replying is not the way out -
'   the shortcut IS the problem.
'
'   This writes a brand new message instead, carrying the thread's own subject
'   and addressed to nobody but your own team. Once sent, every member of the
'   team holds a real, recent message on that subject, and the thread is findable
'   again. One send revives a dead thread for everyone at once.
'
' SETTING IT UP - twice, then never again
'   1. Fill in TEAM below.
'   2. Go to your main sheet, click the cell where you want the button to sit,
'      then Alt+F8 -> Rescue_AddButton -> Run.
'
' USING IT
'   Press the button. It finds the subjects by itself, shows you what it found,
'   and writes the drafts. Then open Drafts and send them.
'
'   That last step is not optional. A draft in the Drafts folder changes nothing:
'   a real message has to arrive in each mailbox. This code never sends and never
'   opens a window - there is no .Send and no .Display anywhere in it.
'===============================================================================

' --- the only line you have to edit -------------------------------------------
Private Const TEAM As String = _
    "basotaibi@zatca.gov.sa; nhamed@zatca.gov.sa; tharthi@zatca.gov.sa; " & _
    "rammutairi@zatca.gov.sa; msufayan@zatca.gov.sa"

' Leave empty to send from your own mailbox; put the shared mailbox here instead
' if you would rather the messages came from it.
Private Const SEND_AS As String = ""

Private Const TITLE_ As String = "Archive rescue"
Private Const BTN_NAME As String = "btnArchiveRescue"


'-------------------------------------------------------------- the button

Public Sub Rescue_AddButton()
    ' Draws the button on the sheet you are looking at, anchored to the cell you
    ' have selected, so it lands where you want it instead of on top of something.
    Dim ws As Object, b As Object, c As Range, old As Object
    On Error GoTo Failed
    Set ws = ActiveSheet
    If TypeName(Selection) = "Range" Then
        Set c = Selection.Cells(1, 1)
    Else
        Set c = ws.Range("A1")
    End If

    ' replace the old one rather than stacking a second button on top of it
    On Error Resume Next
    Set old = ws.Buttons(BTN_NAME)
    If Not old Is Nothing Then old.Delete
    Err.Clear
    On Error GoTo Failed

    Set b = ws.Buttons.Add(c.Left, c.Top, 190, 30)
    b.Name = BTN_NAME
    b.OnAction = "Rescue_Run"
    b.Characters.Text = ChrW(&H627) & ChrW(&H633) & ChrW(&H62A) & ChrW(&H62E) & _
        ChrW(&H631) & ChrW(&H627) & ChrW(&H62C) & " " & _
        ChrW(&H627) & ChrW(&H644) & ChrW(&H633) & ChrW(&H644) & ChrW(&H627) & _
        ChrW(&H633) & ChrW(&H644) & ChrW(&H629) & " " & _
        ChrW(&H645) & ChrW(&H646) & " " & _
        ChrW(&H627) & ChrW(&H644) & ChrW(&H623) & ChrW(&H631) & ChrW(&H634) & _
        ChrW(&H64A) & ChrW(&H641)
    MsgBox "Button added. Drag it anywhere you like, then save the file.", _
           vbInformation, TITLE_
    Exit Sub
Failed:
    MsgBox "Could not add the button: " & Err.Number & " - " & Err.Description, _
           vbExclamation, TITLE_
End Sub


'-------------------------------------------------------------- what it runs

Public Sub Rescue_Run()
    ' Finds the subject column anywhere in this workbook, then writes the drafts.
    Dim subs() As String, n As Long, where_ As String
    n = FindSubjects(subs, where_)
    If n = 0 Then
        MsgBox "I could not find a column of subjects in this workbook." & _
               vbCrLf & vbCrLf & _
               "Select the subject cells by hand and run Rescue_FromSelection " & _
               "instead.", vbExclamation, TITLE_
        Exit Sub
    End If
    WriteDrafts subs, n, where_
End Sub


Public Sub Rescue_FromSelection()
    ' The fallback: you select the subject cells, this uses exactly those.
    Dim subs() As String, n As Long, c As Range
    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the cells holding the thread subjects first.", _
               vbExclamation, TITLE_
        Exit Sub
    End If
    ReDim subs(1 To 400)
    For Each c In Selection.Cells
        If Trim$(CStr(c.Text)) <> "" Then
            n = n + 1
            If n > 400 Then Exit For
            subs(n) = Trim$(CStr(c.Text))
        End If
    Next c
    If n = 0 Then
        MsgBox "Nothing in the cells you selected.", vbExclamation, TITLE_
        Exit Sub
    End If
    WriteDrafts subs, n, "your selection"
End Sub


'-------------------------------------------------------------- finding them

Private Function FindSubjects(subs() As String, where_ As String) As Long
    ' Looks through every sheet for a header that means "subject", then reads the
    ' column under it. Nothing is assumed about your layout - not the sheet name,
    ' not the column, not the row the table starts on.
    Dim ws As Object, r As Long, c As Long, best As Long
    Dim bWs As Object, bRow As Long, bCol As Long, sc As Long
    Dim v As String, n As Long, gap As Long

    For Each ws In ActiveWorkbook.Worksheets
        For r = 1 To 20
            For c = 1 To 40
                sc = HeaderScore(Norm(CStr(ws.Cells(r, c).Text)))
                If sc > best Then
                    best = sc
                    Set bWs = ws
                    bRow = r
                    bCol = c
                End If
            Next c
        Next r
    Next ws
    If best = 0 Then Exit Function

    ReDim subs(1 To 400)
    gap = 0
    For r = bRow + 1 To bRow + 500
        v = Trim$(CStr(bWs.Cells(r, bCol).Text))
        If v = "" Then
            gap = gap + 1
            If gap >= 30 Then Exit For        ' past the end of the table
        Else
            gap = 0
            n = n + 1
            If n > 400 Then Exit For
            subs(n) = v
        End If
    Next r

    where_ = "sheet " & bWs.Index & ", column " & ColLetter(bCol) & _
             ", header on row " & bRow
    FindSubjects = n
End Function


Private Function HeaderScore(k As String) As Long
    ' How much this header looks like "subject of the message". The Arabic is
    ' built from character codes, not typed in: this file has to stay pure ASCII
    ' or the VBA editor mangles every Arabic letter into a question mark on a
    ' machine whose non-Unicode language is not Arabic.
    Dim subj As String, titl As String, msg As String, topic As String
    titl = AW(&H639, &H646, &H648, &H627, &H646)
    msg = AW(&H627, &H644, &H631, &H633, &H627, &H644, &H647)
    subj = titl & msg
    topic = AW(&H645, &H648, &H636, &H648, &H639)
    If InStr(k, subj) > 0 Then
        HeaderScore = 4
    ElseIf InStr(k, titl) > 0 And InStr(k, msg) > 0 Then
        HeaderScore = 3
    ElseIf InStr(k, topic) > 0 Then
        HeaderScore = 2
    ElseIf InStr(k, titl) > 0 Then
        HeaderScore = 1
    End If
End Function

Private Function AW(ParamArray codes() As Variant) As String
    ' a string from character codes, so no Arabic ever appears in this source
    Dim i As Long, out As String
    For i = LBound(codes) To UBound(codes)
        out = out & ChrW(CLng(codes(i)))
    Next i
    AW = out
End Function


'-------------------------------------------------------------- writing them

Private Sub WriteDrafts(subs() As String, n As Long, where_ As String)
    Dim app As Object, m As Object, i As Long
    Dim made As Long, skipped As Long, seen As String, bad As String
    Dim en As Long, ed As String

    On Error GoTo Failed
    If Trim$(TEAM) = "" Then
        MsgBox "TEAM is empty. Open this module and put your team's addresses " & _
               "in it, separated by semicolons.", vbExclamation, TITLE_
        Exit Sub
    End If

    If MsgBox(n & " subject(s) found in " & where_ & "." & vbCrLf & vbCrLf & _
              "First one: " & Left$(subs(1), 60) & vbCrLf & vbCrLf & _
              "A draft will be written for each, addressed only to:" & vbCrLf & _
              "  " & TEAM & vbCrLf & vbCrLf & _
              "Nothing is sent now. Open Drafts and send them yourself - " & _
              "until they are sent nothing changes.", _
              vbQuestion + vbYesNo, TITLE_) <> vbYes Then Exit Sub

    Set app = OutlookApp()
    If app Is Nothing Then
        MsgBox "Outlook is not available.", vbExclamation, TITLE_
        Exit Sub
    End If

    seen = "|"
    For i = 1 To n
        If InStr(seen, "|" & LCase$(subs(i)) & "|") > 0 Then
            skipped = skipped + 1              ' the same subject twice
        Else
            seen = seen & LCase$(subs(i)) & "|"
            Set m = Nothing
            On Error Resume Next
            Set m = app.CreateItem(0)
            If m Is Nothing Then
                skipped = skipped + 1
                Err.Clear
            Else
                If SEND_AS <> "" Then m.SentOnBehalfOfName = SEND_AS
                m.Subject = subs(i)
                m.To = TEAM
                ' one blank line: a wholly empty body makes some builds of Outlook
                ' rewrite the message as plain text
                m.HTMLBody = "<html><body><div>&nbsp;</div></body></html>"
                Err.Clear
                m.Recipients.ResolveAll
                Err.Clear
                m.Save
                If Err.Number = 0 Then
                    made = made + 1
                Else
                    skipped = skipped + 1
                    bad = bad & vbCrLf & "  row " & i & " - error " & Err.Number
                    Err.Clear
                End If
            End If
            On Error GoTo Failed
        End If
    Next i

    MsgBox made & " draft(s) written, " & skipped & " skipped." & bad & _
           vbCrLf & vbCrLf & _
           "Open the Drafts folder and send them.", vbInformation, TITLE_
    Exit Sub

Failed:
    en = Err.Number: ed = Err.Description
    MsgBox "Stopped: " & en & " - " & ed, vbExclamation, TITLE_
End Sub


'-------------------------------------------------------------- small helpers

Private Function Norm(s As String) As String
    ' strips spaces and levels the alef and taa marbuta, so a header still
    ' matches however it happens to be spelled
    Dim i As Long, c As Long, out As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        Select Case c
            Case 32, 160, &H640
            Case &H622, &H623, &H625
                out = out & ChrW(&H627)
            Case &H629
                out = out & ChrW(&H647)
            Case &H649
                out = out & ChrW(&H64A)
            Case &H64B To &H652
            Case Else
                out = out & Mid$(s, i, 1)
        End Select
    Next i
    Norm = out
End Function


Private Function ColLetter(c As Long) As String
    Dim n As Long, s As String
    n = c
    Do While n > 0
        s = Chr$(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    ColLetter = s
End Function


Private Function OutlookApp() As Object
    Dim o As Object
    On Error Resume Next
    Set o = GetObject(, "Outlook.Application")
    If o Is Nothing Then
        Err.Clear
        Set o = CreateObject("Outlook.Application")
    End If
    Err.Clear
    On Error GoTo 0
    Set OutlookApp = o
End Function
