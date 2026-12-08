Attribute VB_Name = "ArchiveRescue"
Option Explicit

'===============================================================================
' Archive rescue - one empty draft per thread, addressed to the team only
'===============================================================================
'
' WHAT IT IS FOR
'   Enterprise Vault eventually swallows a conversation: every copy left in the
'   mailbox is a shortcut with no body. Outlook will not build a reply on one, so
'   a round that tries comes back with an empty draft or no draft at all.
'
'   Replying is therefore not the way out - the shortcut IS the problem. This
'   writes a brand new message instead, carrying the thread's own subject and
'   addressed to nobody but your own team. Once it is sent, every member of the
'   team holds a real, recent message on that subject, and anything that looks
'   threads up by subject finds it again. One send revives a dead thread for
'   everyone at once.
'
' HOW TO USE IT
'   1. Fill in TEAM below, once.
'   2. On any sheet, select the cells holding the thread subjects - one subject
'      per cell, any column, gaps are skipped.
'   3. Alt+F8  ->  Rescue_FromSelection  ->  Run.
'   4. Open the Drafts folder and send them.
'
'   Step 4 is not optional. A draft sitting in Drafts changes nothing: the whole
'   point is that a real message has to arrive in each mailbox. This code will
'   not send it for you - it has no Send and no Display in it anywhere.
'
' WHAT IT DOES NOT DO
'   It does not touch your sheet, your other macros, or the real departments.
'   The only recipients are the addresses you put in TEAM.
'===============================================================================

' --- the only line you have to edit -------------------------------------------
' Separate addresses with a semicolon. These are the people who will receive the
' rescue messages, and nobody else.
Private Const TEAM As String = _
    "basotaibi@zatca.gov.sa; nhamed@zatca.gov.sa; tharthi@zatca.gov.sa; " & _
    "rammutairi@zatca.gov.sa; msufayan@zatca.gov.sa"

' Leave empty to send from your own mailbox. Put the shared mailbox here if you
' would rather the messages came from it.
Private Const SEND_AS As String = ""

Private Const TITLE_ As String = "Archive rescue"


Public Sub Rescue_FromSelection()
    Dim app As Object, m As Object, c As Range
    Dim subj As String, made As Long, skipped As Long, seen As String
    Dim bad As String, n As Long, en As Long, ed As String

    On Error GoTo Failed

    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the cells that hold the thread subjects first, " & _
               "then run this again.", vbExclamation, TITLE_
        Exit Sub
    End If

    If Trim$(TEAM) = "" Then
        MsgBox "TEAM is empty. Open this module and put your team's addresses " & _
               "in it, separated by semicolons.", vbExclamation, TITLE_
        Exit Sub
    End If

    ' count first, so the question can say how many
    For Each c In Selection.Cells
        If Trim$(CStr(c.Text)) <> "" Then n = n + 1
        If n > 200 Then Exit For
    Next c
    If n = 0 Then
        MsgBox "Nothing in the cells you selected.", vbExclamation, TITLE_
        Exit Sub
    End If
    If n > 200 Then
        MsgBox "That selection holds more than 200 subjects. Select just the " & _
               "subject cells.", vbExclamation, TITLE_
        Exit Sub
    End If

    If MsgBox(n & " draft(s) will be written, one per subject, addressed to:" & _
              vbCrLf & vbCrLf & "  " & TEAM & vbCrLf & vbCrLf & _
              "Nothing is sent now. Open Drafts and send them yourself - " & _
              "until they are sent nothing changes.", _
              vbQuestion + vbYesNo, TITLE_) <> vbYes Then Exit Sub

    Set app = OutlookApp()
    If app Is Nothing Then
        MsgBox "Outlook is not available.", vbExclamation, TITLE_
        Exit Sub
    End If

    seen = "|"
    For Each c In Selection.Cells
        subj = Trim$(CStr(c.Text))
        If subj = "" Then
            ' empty cell, nothing to do
        ElseIf InStr(seen, "|" & LCase$(subj) & "|") > 0 Then
            skipped = skipped + 1          ' the same subject twice in the selection
        Else
            seen = seen & LCase$(subj) & "|"
            Set m = Nothing
            On Error Resume Next
            Set m = app.CreateItem(0)
            If m Is Nothing Then
                skipped = skipped + 1
                bad = bad & vbCrLf & "  " & Left$(subj, 48) & " - Outlook refused"
                Err.Clear
            Else
                If SEND_AS <> "" Then m.SentOnBehalfOfName = SEND_AS
                m.Subject = subj
                m.To = TEAM
                ' a single blank line: an entirely empty body makes some versions
                ' of Outlook rewrite the message as plain text
                m.HTMLBody = "<html><body><div>&nbsp;</div></body></html>"
                Err.Clear
                m.Recipients.ResolveAll
                Err.Clear
                m.Save
                If Err.Number = 0 Then
                    made = made + 1
                Else
                    skipped = skipped + 1
                    bad = bad & vbCrLf & "  " & Left$(subj, 48) & _
                          " - error " & Err.Number
                    Err.Clear
                End If
            End If
            On Error GoTo Failed
        End If
    Next c

    MsgBox made & " draft(s) written, " & skipped & " skipped." & bad & _
           vbCrLf & vbCrLf & _
           "Open the Drafts folder and send them. Until they are sent " & _
           "nothing changes.", vbInformation, TITLE_
    Exit Sub

Failed:
    en = Err.Number: ed = Err.Description
    MsgBox "Stopped: " & en & " - " & ed, vbExclamation, TITLE_
End Sub


Private Function OutlookApp() As Object
    ' Attach to a running Outlook, and start one only if it is closed.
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
