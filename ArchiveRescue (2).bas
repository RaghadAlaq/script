Attribute VB_Name = "ArchiveRescue"
Option Explicit

'===============================================================================
' Archive rescue - revives a thread the archive has swallowed
'===============================================================================
'
' WHAT IT DOES, IN ORDER
'   For every thread subject it finds in the sheet:
'
'   1. It searches your mailbox for a real, living message on that thread - the
'      Inbox and all its subfolders, then Sent Items and all of theirs - and
'      takes the newest one. Enterprise Vault shortcuts are stepped over: they
'      carry the same subject and the same conversation but hold no body, and a
'      reply built on one comes out blank. That is the whole problem.
'
'   2. If it finds one, it builds a REPLY ALL on it. The reply carries the
'      quoted thread with it, so the conversation comes back whole. It then
'      clears every recipient and puts your team there instead, so no department
'      is written to.
'
'   3. Only if nothing living exists anywhere does it fall back to a new message
'      with the same subject - better than nothing, but it carries no history.
'
'   The summary tells you which threads came back as replies and which had to be
'   started fresh.
'
' SETTING IT UP - twice, then never again
'   1. Fill in TEAM below.
'   2. On your main sheet, click the cell where the button should sit, then
'      Alt+F8 -> Rescue_AddButton -> Run. Save the file.
'
' USING IT
'   Press the button, then open Drafts and send them.
'
'   That last step is not optional. A draft changes nothing: a real message has
'   to arrive in each mailbox. This code never sends and never opens a window -
'   there is no .Send and no .Display anywhere in it.
'===============================================================================

' --- the only line you have to edit -------------------------------------------
Private Const TEAM As String = _
    "basotaibi@zatca.gov.sa; nhamed@zatca.gov.sa; tharthi@zatca.gov.sa; " & _
    "rammutairi@zatca.gov.sa; msufayan@zatca.gov.sa"

' Leave empty to send from your own mailbox.
Private Const SEND_AS As String = ""

' How far back to look. Older than this and the search gives up on that thread.
Private Const DAYS_BACK As Long = 500

Private Const TITLE_ As String = "Archive rescue"
Private Const BTN_NAME As String = "btnArchiveRescue"


'-------------------------------------------------------------- the button

Public Sub Rescue_AddButton()
    ' Draws the button anchored to the cell you have selected, so it lands where
    ' you want it. Run it again any time to move it - the old one is removed.
    Dim ws As Object, b As Object, c As Range, old As Object
    On Error GoTo Failed
    Set ws = ActiveSheet
    If TypeName(Selection) = "Range" Then
        Set c = Selection.Cells(1, 1)
    Else
        Set c = ws.Range("A1")
    End If

    On Error Resume Next
    Set old = ws.Buttons(BTN_NAME)
    If Not old Is Nothing Then old.Delete
    Err.Clear
    On Error GoTo Failed

    Set b = ws.Buttons.Add(c.Left, c.Top, 190, 30)
    b.Name = BTN_NAME
    b.OnAction = "Rescue_Run"
    b.Characters.Text = AW(&H627, &H633, &H62A, &H62E, &H631, &H627, &H62C) & " " & _
        AW(&H627, &H644, &H633, &H644, &H633, &H644, &H629) & " " & _
        AW(&H645, &H646) & " " & _
        AW(&H627, &H644, &H623, &H631, &H634, &H64A, &H641)
    MsgBox "Button added. Drag it with Ctrl+click, then save the file.", _
           vbInformation, TITLE_
    Exit Sub
Failed:
    MsgBox "Could not add the button: " & Err.Number & " - " & Err.Description, _
           vbExclamation, TITLE_
End Sub


'-------------------------------------------------------------- entry points

Public Sub Rescue_Run()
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


'-------------------------------------------------------------- the work

Private Sub WriteDrafts(subs() As String, n As Long, where_ As String)
    Dim app As Object, ns As Object, m As Object, src As Object, i As Long
    Dim revived As Long, fresh As Long, skipped As Long, k As Long
    Dim seen As String, bad As String, en As Long, ed As String
    Dim keys_() As String, found() As Object

    On Error GoTo Failed
    If Trim$(TEAM) = "" Then
        MsgBox "TEAM is empty. Open this module and put your team's addresses " & _
               "in it, separated by semicolons.", vbExclamation, TITLE_
        Exit Sub
    End If

    If MsgBox(n & " subject(s) found in " & where_ & "." & vbCrLf & vbCrLf & _
              "First one: " & Left$(subs(1), 60) & vbCrLf & vbCrLf & _
              "Each thread will be looked up in your mailbox and replied to, " & _
              "so the conversation comes back with its history. The only " & _
              "recipients will be:" & vbCrLf & "  " & TEAM & vbCrLf & vbCrLf & _
              "Nothing is sent now. This can take a minute.", _
              vbQuestion + vbYesNo, TITLE_) <> vbYes Then Exit Sub

    Set app = OutlookApp()
    If app Is Nothing Then
        MsgBox "Outlook is not available.", vbExclamation, TITLE_
        Exit Sub
    End If
    Set ns = app.GetNamespace("MAPI")

    Application.Cursor = 2                      ' xlWait
    Application.StatusBar = "Archive rescue: reading the mailbox..."
    ReDim keys_(1 To n)
    ReDim found(1 To n)
    For i = 1 To n
        keys_(i) = Norm(CleanSubject(subs(i)))
    Next i
    FindLiveItems ns, keys_, n, found

    seen = "|"
    For i = 1 To n
        If InStr(seen, "|" & LCase$(subs(i)) & "|") > 0 Then
            skipped = skipped + 1
        Else
            seen = seen & LCase$(subs(i)) & "|"
            Application.StatusBar = "Archive rescue: " & i & " of " & n

            Set src = found(i)

            Set m = Nothing
            On Error Resume Next
            If Not src Is Nothing Then
                Set m = src.ReplyAll
                If m Is Nothing Then Set m = src.Reply
                Err.Clear
            End If
            If m Is Nothing Then
                Set m = app.CreateItem(0)       ' nothing living: start one
                If Not m Is Nothing Then
                    m.Subject = subs(i)
                    m.HTMLBody = "<html><body><div>&nbsp;</div></body></html>"
                End If
                fresh = fresh + 1
            Else
                revived = revived + 1
            End If
            Err.Clear

            If m Is Nothing Then
                skipped = skipped + 1
                bad = bad & vbCrLf & "  row " & i & " - Outlook refused"
                Err.Clear
            Else
                ' strip whoever the reply inherited, then address the team alone
                For k = m.Recipients.Count To 1 Step -1
                    m.Recipients.Remove k
                Next k
                Err.Clear
                If SEND_AS <> "" Then m.SentOnBehalfOfName = SEND_AS
                m.To = TEAM
                m.CC = ""
                m.BCC = ""
                Err.Clear
                m.Recipients.ResolveAll
                Err.Clear
                m.Save
                If Err.Number <> 0 Then
                    skipped = skipped + 1
                    bad = bad & vbCrLf & "  row " & i & " - error " & Err.Number
                    Err.Clear
                End If
            End If
            On Error GoTo Failed
        End If
    Next i

    Application.StatusBar = False
    Application.Cursor = -4143                  ' xlDefault

    MsgBox revived & " thread(s) revived as replies, with their history." & vbCrLf & _
           fresh & " had nothing living left - started fresh, no history." & vbCrLf & _
           skipped & " skipped." & bad & vbCrLf & vbCrLf & _
           "Open the Drafts folder and send them.", vbInformation, TITLE_
    Exit Sub

Failed:
    en = Err.Number: ed = Err.Description
    Application.StatusBar = False
    Application.Cursor = -4143
    MsgBox "Stopped: " & en & " - " & ed, vbExclamation, TITLE_
End Sub


'-------------------------------------------------------------- finding mail

Private Sub FindLiveItems(ns As Object, keys_() As String, n As Long, _
                          found() As Object)
    ' ONE sweep of the mailbox for all the threads at once.
    '
    ' The obvious way - search the mailbox again for every subject in the list -
    ' walks the whole folder tree seven times over and takes minutes. This walks
    ' it once and keeps the newest living message it sees for each subject.
    '
    ' Sent Items is searched as well as the Inbox, and that is not an
    ' afterthought: your own last round is usually the youngest thing on the
    ' thread, so it is the likeliest to have survived the archive.
    Dim floorD As Date, budget As Long
    floorD = Date - DAYS_BACK
    On Error Resume Next
    budget = 60
    SweepTree ns.GetDefaultFolder(6), False, keys_, n, found, floorD, budget
    budget = 20
    SweepTree ns.GetDefaultFolder(5), True, keys_, n, found, floorD, budget
    Err.Clear
    On Error GoTo 0
End Sub


Private Sub SweepTree(f As Object, isSent As Boolean, keys_() As String, _
                      n As Long, found() As Object, floorD As Date, _
                      ByRef budget As Long)
    ' this folder, then everything under it: mail filed away by a rule is
    ' invisible to a scan of the Inbox alone
    Dim sub_ As Object
    If f Is Nothing Then Exit Sub
    If budget <= 0 Then Exit Sub
    budget = budget - 1
    SweepItems f, isSent, keys_, n, found, floorD
    On Error Resume Next
    For Each sub_ In f.Folders
        If budget <= 0 Then Exit For
        SweepTree sub_, isSent, keys_, n, found, floorD, budget
    Next sub_
    Err.Clear
    On Error GoTo 0
End Sub


Private Sub SweepItems(f As Object, isSent As Boolean, keys_() As String, _
                       n As Long, found() As Object, floorD As Date)
    ' newest first, stopping once the mail is older than the floor
    Dim items As Object, it As Object, c As Long, dt As Date, sorted_ As Boolean
    Dim k As String, i As Long, hits As Long
    On Error Resume Next
    If f Is Nothing Then
        Err.Clear
        Exit Sub
    End If
    Set items = f.Items
    If items Is Nothing Then
        Err.Clear
        Exit Sub
    End If
    If isSent Then
        items.Sort "[SentOn]", True
    Else
        items.Sort "[ReceivedTime]", True
    End If
    Err.Clear
    Set it = items.GetFirst
    Do While Not it Is Nothing
        c = c + 1
        If c > 3000 Then Exit Do
        If it.Class = 43 And Not Archived(it) Then
            dt = Now
            If isSent Then dt = it.SentOn Else dt = it.ReceivedTime
            If Err.Number <> 0 Then
                Err.Clear
                dt = Now
            End If
            ' the floor is a shortcut, and only safe once a recent item has been
            ' seen: some stores refuse to sort, and there the oldest comes first
            If dt >= floorD Then
                sorted_ = True
            ElseIf sorted_ Then
                Exit Do
            End If
            k = Norm(CleanSubject(CStr(it.Subject)))
            Err.Clear
            If k <> "" Then
                For i = 1 To n
                    If k = keys_(i) Then
                        Set found(i) = Newer(found(i), it)
                        Exit For
                    End If
                Next i
            End If
        End If
        ' every thread already has a living message: nothing left to look for
        hits = 0
        For i = 1 To n
            If Not found(i) Is Nothing Then hits = hits + 1
        Next i
        If hits = n Then Exit Do
        Err.Clear
        Set it = items.GetNext
    Loop
    Err.Clear
    On Error GoTo 0
End Sub


Private Function Archived(it As Object) As Boolean
    ' Is this an archive shortcut rather than the message itself? Enterprise
    ' Vault leaves a stub with the same subject and no body; replying to one
    ' produces the blank draft that started all of this.
    Dim mc As String
    On Error Resume Next
    mc = LCase$(CStr(it.MessageClass))
    Err.Clear
    On Error GoTo 0
    If mc = "" Then Exit Function
    If InStr(mc, "enterprisevault") > 0 Then Archived = True
    If InStr(mc, "shortcut") > 0 Then Archived = True
    If InStr(mc, "evault") > 0 Then Archived = True
    If InStr(mc, "stub") > 0 Then Archived = True
End Function


Private Function Newer(a As Object, b As Object) As Object
    If a Is Nothing Then
        Set Newer = b
        Exit Function
    End If
    If b Is Nothing Then
        Set Newer = a
        Exit Function
    End If
    If ItemWhen(b) > ItemWhen(a) Then Set Newer = b Else Set Newer = a
End Function


Private Function ItemWhen(it As Object) As Date
    Dim d1 As Date, d2 As Date
    On Error Resume Next
    d1 = CDate(it.SentOn)
    Err.Clear
    d2 = CDate(it.ReceivedTime)
    Err.Clear
    On Error GoTo 0
    If d2 > d1 Then ItemWhen = d2 Else ItemWhen = d1
End Function


'-------------------------------------------------------------- the sheet

Private Function FindSubjects(subs() As String, where_ As String) As Long
    ' Looks through every sheet for a header that means "subject of the message",
    ' then reads the column under it. Nothing is assumed about your layout.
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
            If gap >= 30 Then Exit For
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
    ' built from character codes, never typed: this file has to stay pure ASCII
    ' or the VBA editor turns every Arabic letter into a question mark on a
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


'-------------------------------------------------------------- small helpers

Private Function CleanSubject(s As String) As String
    Dim out As String, before As String
    out = Trim$(s)
    Do
        before = out
        out = StripPrefix(out, "re:")
        out = StripPrefix(out, "fw:")
        out = StripPrefix(out, "fwd:")
        out = StripPrefix(out, AW(&H631, &H62F) & ":")
        out = StripPrefix(out, AW(&H62C, &H648, &H627, &H628) & ":")
    Loop While out <> before And out <> ""
    CleanSubject = out
End Function


Private Function StripPrefix(s As String, p As String) As String
    StripPrefix = s
    If Len(s) > Len(p) Then
        If LCase$(Left$(s, Len(p))) = LCase$(p) Then StripPrefix = Trim$(Mid$(s, Len(p) + 1))
    End If
End Function


Private Function Norm(s As String) As String
    ' strips spaces and levels the alef and taa marbuta, so a subject still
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
    Norm = LCase$(out)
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


Private Function AW(ParamArray codes() As Variant) As String
    ' a string from character codes, so no Arabic ever appears in this source
    Dim i As Long, out As String
    For i = LBound(codes) To UBound(codes)
        out = out & ChrW(CLng(codes(i)))
    Next i
    AW = out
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
