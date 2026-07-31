VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ColorSpaceVBAterminal 
   Caption         =   "ColourSpace Terminal v1.0"
   ClientHeight    =   4755
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4890
   OleObjectBlob   =   "ColorSpaceVBAterminal.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ColorSpaceVBAterminal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'                _...:::::::::::..._         __________________________________________________________________________         _...:::::::::::..._
'           _.::¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦:::;-..[                          ColorSpace VBA Teminal                          ]..-;:::¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦::._
'         :¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦|==========================================================================|¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦:
'       /:¦:::'''':::¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦\¦¦¦¦¦¦¦|  Copyright (c) 2026 ChronicRhyno                                         |¦¦¦¦¦¦/¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦:::'''':::¦:\
'    .~:¦'            ':¦¦¦¦¦¦¦¦\¦¦¦¦\\¦¦¦¦¦|                                                                          |¦¦¦¦//¦¦¦¦/¦¦¦¦¦¦¦¦¦:'            '¦:~.
' *~` /                 \¦¦¦¦¦¦¦||¦¦¦¦||¦¦¦¦|  This program is free software: you can redistribute it and/or modify    |¦¦¦||¦¦¦¦||¦¦¦¦¦¦¦¦/                 \ `~*
'     |                  \¦¦¦¦¦¦||¦¦¦¦||¦¦¦¦|  it under the terms of the GNU Affero General Public License version 3   |¦¦¦||¦¦¦¦||¦¦¦¦¦¦¦/                  |
'     |                   |¦¦¦¦¦||¦¦¦¦||¦¦¦¦|  as published by the Free Software Foundation.                           |¦¦¦||¦¦¦¦||¦¦¦¦¦¦|                   |
'     |                   |¦¦¦¦¦||¦¦¦¦||¦¦¦¦|                                                                          |¦¦¦||¦¦¦¦||¦¦¦¦¦¦|                   |
'      \                  |¦¦¦¦¦/¦¦¦¦¦||¦¦¦¦|  This program is distributed in the hope that it will be useful, but     |¦¦¦||¦¦¦¦¦\¦¦¦¦¦¦|                  /
'       |                /¦¦¦¦¦¦¦¦¦¦¦//¦¦¦¦¦|  WITHOUT ANY WARRANTY; without even the implied warranty of              |¦¦¦¦\\¦¦¦¦¦¦¦¦¦¦¦¦\                |
'        \            `_/;¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦|  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.                    |¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦;\_`            /
'         |_         ;_/ ;¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦|  See the GNU Affero General Public License for more details.             |¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦;  \_;         _|
'          \       #;_|   `'''''''''''''''''|==========================================================================|''''''''''''''''`    |_;#       /
'          |       ._/                                                                                                                        \_.       |
'          |_       |                                   Dedicated to those living in the margins and spaces.                                   |       _|
'           \_____)_))                             May they see possibilities where others see only empty space.                              ((_(_____/
'_____________________________________________________________________________________________________________________
Option Explicit '                                                       Built using ColorSpace v1.0 by ChronicRhyno  /
Const LINE_SPEED As Double = 0.03   '_______________________________________________________________________________/
Const CHAR_SPEED As Double = 0.005
Const TAIL_SIZE As Long = 6
Const GREEN_TAIL_SIZE As Long = 2
Private Sub UserForm_Initialize()
    Label6.BackColor = RGB(14, 32, 15) 'RIDDLE: Why is this the color of space? What is the other color of space?
    Label7.Caption = "by C" & ChrW(668) & ChrW(640) & ChrW(7439) & ChrW(628) & ChrW(618) & ChrW(7428) & "R" & ChrW(668) & ChrW(655) & ChrW(628) & ChrW(7439)
    ListBox1.Clear
    ListBox1.AddItem "Calico Model"
    ListBox1.AddItem "Coalescence Model"
    ListBox1.ListIndex = 0
End Sub
Private Sub ToggleButton1_Click()
    Dim userSavedText As String
    Dim messageText As String
    Dim i As Integer
    If ToggleButton1.Value = True Then
        If TextBox2.text <> "Type or paste a message to encode here." Then
            userSavedText = TextBox2.text
        Else
            userSavedText = ""
        End If
        messageText = "Matrix Scanner Loaded"
        TextBox2.text = ""
        For i = 1 To Len(messageText)
            TextBox2.text = TextBox2.text & Mid(messageText, i, 1)
            DoEvents
            Dim pauseTime As Single
            pauseTime = Timer + 0.04
            Do While Timer < pauseTime
                DoEvents
            Loop
        Next i
        Dim holdTime As Single
        holdTime = Timer + 0.3
        Do While Timer < holdTime
            DoEvents
        Loop
        If userSavedText <> "" Then
            TextBox2.text = userSavedText
        Else
            TextBox2.text = "Type or paste a message to encode here."
        End If
        CommandButton1.ForeColor = RGB(0, 255, 0)
    Else
        CommandButton1.ForeColor = RGB(0, 0, 255)
    End If
End Sub
Private Sub TextBox2_Enter()
    If TextBox2.text = "Type or paste a message to encode here." Then
        TextBox2.text = ""
    End If
End Sub
Private Sub TextBox2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Trim(TextBox2.text) = "" Then
        TextBox2.text = "Type or paste a message to encode here."
    End If
End Sub
Private Sub TextBox2_Change()
    Static isUpdating As Boolean
    If isUpdating Then Exit Sub
    Dim quoteText As String
    Dim currentText As String
    Dim rawText As String
    Dim i As Long
    Dim newText As String
    Dim charCode As Long
    Dim c As String
    Dim cursorpos As Long
    isUpdating = True
    rawText = TextBox2.text
    newText = ""
    For i = 1 To Len(rawText)
        c = Mid(rawText, i, 1)
        charCode = AscW(c)
        If IsRestrictedSlot(i) Then
            If charCode >= 32 And charCode <= 126 Then
                newText = newText & c
            Else
                newText = newText & "?"
            End If
        Else
            newText = newText & c
        End If
    Next i
    rawText = newText
    If TextBox2.text <> rawText Then
        cursorpos = TextBox2.SelStart
        TextBox2.text = rawText
        If cursorpos <= Len(rawText) Then TextBox2.SelStart = cursorpos
    End If
    currentText = LCase(Trim(TextBox2.text))
    If currentText = "colorspace" Then
        quoteText = "W.Blake" & ChrW(34) & "ToseeaworldinagrainofsandAndheaveninawild" & ChrW(&H240E) & " " & ChrW(&H240F) & "flower,HoldinfinityinthepalmofyourhandAndeternityinanhour." & ChrW(34) & "--1803"
        If TextBox2.text <> quoteText Then
            TextBox2.text = quoteText
            TextBox2.ForeColor = RGB(255, 255, 0)
        End If
    ElseIf currentText = "chronicrhyno" Then
        quoteText = "     " & ChrW(&HD83E) & ChrW(&HDD8F)
        If TextBox2.text <> quoteText Then
            TextBox2.text = quoteText
            TextBox2.ForeColor = RGB(211, 211, 211)
            TextBox2.Font.Size = 50
            WaitLine 3
            TextBox2.text = "Type or paste a message to encode here."
            TextBox2.ForeColor = RGB(0, 255, 0)
            TextBox2.Font.Size = 8
        End If
    ElseIf currentText = "calico" Then
        quoteText = "|\__/,|    (`)" & vbLf & "|_ _  |.--.) )" & vbLf & "( T    )     /" & vbLf & "((_((_/-((_/"
        If TextBox2.text <> quoteText Then
            TextBox2.text = quoteText
            TextBox2.ForeColor = RGB(255, 165, 0)
            WaitLine 3
            TextBox2.text = "Type or paste a message to encode here."
            TextBox2.ForeColor = RGB(0, 255, 0)
        End If
    ElseIf currentText = "coalescence" Then
        TextBox2.ForeColor = RGB(255, 0, 0)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(255, 165, 0)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(255, 255, 0)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(0, 255, 0)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(0, 0, 255)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(75, 0, 130)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(238, 130, 238)
        WaitLine 0.3
        TextBox2.ForeColor = RGB(255, 255, 255)
        WaitLine 2.5
        TextBox2.text = "Type or paste a message to encode here."
        TextBox2.ForeColor = RGB(0, 255, 0)
    End If
    isUpdating = False
End Sub
Private Function IsRestrictedSlot(slot As Long) As Boolean
    Select Case slot
        Case 4, 8, 12, 16, 20, 24, 28, 32, 36, 40, 44, 45, 49, 53, 57, 61, _
             65, 69, 73, 77, 81, 85, 87, 91, 92, 93, 96, 97, 98, 99, 103, _
             104, 113, 114, 115, 116, 117
            IsRestrictedSlot = True
        Case Else
            IsRestrictedSlot = False
    End Select
End Function
Private Sub CommandButton1_Click()  '                                                                  DECODE BUTTON /
    Dim OrigDoc As Document '_______________________________________________________________________________________/
    Set OrigDoc = ActiveDocument
    If Documents.count = 0 Then Exit Sub
    If OrigDoc.ProtectionType <> wdNoProtection Then Exit Sub
    Dim tempDoc As Document
    If ToggleButton1.Value = True Then  '                                                            VISUAL DECODER  /
        If OrigDoc.words.count > 250 Then '_________________________________________________________________________/
            MsgBox "Document is too large for the visual decoder (> 250 words).", vbExclamation, "Word Count Limit Exceeded"
            GoTo NormalExit
        End If
        Me.Hide
        Application.ScreenUpdating = True
        Application.ScreenRefresh
        Set tempDoc = Documents.Add(Visible:=True)
        tempDoc.content.FormattedText = OrigDoc.content.FormattedText
        On Error GoTo CleanupTemp
        With tempDoc.content
            .Font.Name = "Courier New"
            .Font.Size = 10
            .Font.Color = RGB(50, 50, 50)
            .Font.Bold = False
        End With
        Dim lineRanges As New Collection
        tempDoc.Activate
        Selection.HomeKey Unit:=wdStory
        Do
            Selection.Expand Unit:=wdLine
            lineRanges.Add Selection.range.Duplicate
            Selection.Collapse direction:=wdCollapseStart
            If Selection.MoveDown(Unit:=wdLine, count:=1) = 0 Then Exit Do
        Loop
        Dim totalLines As Long: totalLines = lineRanges.count
        If totalLines = 0 Then GoTo CleanupTemp
        Dim i As Long, j As Long, r As Long, c As Long, charCount As Long
        Dim target As Long, maxChars As Long
        For i = 1 To totalLines + TAIL_SIZE ' Red
            WaitLine LINE_SPEED
            If i <= totalLines Then
                lineRanges(i).Font.Color = RGB(255, 0, 0)
                lineRanges(i).Font.Bold = True
            End If
            For j = 1 To TAIL_SIZE
                target = i - j
                If target >= 1 And target <= totalLines Then
                    lineRanges(target).Font.Color = RGB(100, 0, 0)
                    lineRanges(target).Font.Bold = False
                End If
            Next j
        Next i
        For i = totalLines To 1 - TAIL_SIZE Step -1
            WaitLine LINE_SPEED
            If i >= 1 And i <= totalLines Then
                lineRanges(i).Font.Color = RGB(255, 0, 0)
                lineRanges(i).Font.Bold = True
            End If
            For j = 1 To TAIL_SIZE
                target = i + j
                If target >= 1 And target <= totalLines Then
                    lineRanges(target).Font.Color = RGB(100, 0, 0)
                    lineRanges(target).Font.Bold = False
                End If
            Next j
        Next i
        ApplySparks lineRanges, totalLines, 10, RGB(255, 180, 0)
        WaitLine 0.5
        For r = 1 To totalLines ' Green
            If lineRanges(r).Characters.count > maxChars Then maxChars = lineRanges(r).Characters.count
        Next r
        For c = 1 To maxChars + GREEN_TAIL_SIZE
            WaitLine CHAR_SPEED
            For r = 1 To totalLines
                charCount = lineRanges(r).Characters.count
                If c <= charCount Then lineRanges(r).Characters(c).Font.Color = RGB(0, 255, 0)
                If (c - GREEN_TAIL_SIZE) >= 1 And (c - GREEN_TAIL_SIZE) <= charCount Then
                    lineRanges(r).Characters(c - GREEN_TAIL_SIZE).Font.Color = RGB(0, 100, 0)
                End If
            Next r
        Next c
        For c = maxChars To 1 - GREEN_TAIL_SIZE Step -1
            WaitLine CHAR_SPEED
            For r = 1 To totalLines
                charCount = lineRanges(r).Characters.count
                If c >= 1 And c <= charCount Then lineRanges(r).Characters(c).Font.Color = RGB(0, 255, 0)
                If (c + GREEN_TAIL_SIZE) >= 1 And (c + GREEN_TAIL_SIZE) <= charCount Then
                    lineRanges(r).Characters(c + GREEN_TAIL_SIZE).Font.Color = RGB(0, 100, 0)
                End If
            Next r
        Next c
        ApplySparks lineRanges, totalLines, 30, RGB(128, 0, 128)
        WaitLine 0.5
        For i = 1 To totalLines + TAIL_SIZE ' Blue
            WaitLine LINE_SPEED
            If i <= totalLines Then
                lineRanges(i).Font.Color = RGB(0, 100, 255)
                lineRanges(i).Font.Bold = True
            End If
            For j = 1 To TAIL_SIZE
                target = i - j
                If target >= 1 And target <= totalLines Then
                    lineRanges(target).Font.Color = RGB(0, 0, 100)
                    lineRanges(target).Font.Bold = False
                End If
            Next j
        Next i
        For i = totalLines To 1 - TAIL_SIZE Step -1
            WaitLine LINE_SPEED
            If i >= 1 And i <= totalLines Then
                lineRanges(i).Font.Color = RGB(0, 100, 255)
                lineRanges(i).Font.Bold = True
            End If
            For j = 1 To TAIL_SIZE
                target = i + j
                If target >= 1 And target <= totalLines Then
                    lineRanges(target).Font.Color = RGB(0, 0, 100)
                    lineRanges(target).Font.Bold = False
                End If
            Next j
        Next i
        WaitLine 3#
        If Not tempDoc Is Nothing Then
            tempDoc.Close wdDoNotSaveChanges
            Set tempDoc = Nothing
        End If
        OrigDoc.Activate
    End If
    Dim searchRange As range    '                                                               REAL DECODER ROUTER  /
    Set searchRange = OrigDoc.content   '___________________________________________________________________________/
    Dim hasPayload As Boolean: hasPayload = False
    Dim spaceColor As Long, prevColor As Long, nextColor As Long
    Application.ScreenUpdating = False
    With searchRange.Find
        .ClearFormatting
        .text = " "
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            Dim charStart As Long: charStart = searchRange.start
            Dim charEnd As Long: charEnd = searchRange.End
            spaceColor = searchRange.Font.Color
            Dim isDivergent As Boolean: isDivergent = False
            If charStart > OrigDoc.content.start Then
                prevColor = OrigDoc.range(charStart - 1, charStart).Font.Color
                If spaceColor <> prevColor Then isDivergent = True
            End If
            If Not isDivergent And charEnd < (OrigDoc.content.End - 1) Then
                nextColor = OrigDoc.range(charEnd, charEnd + 1).Font.Color
                If spaceColor <> nextColor Then isDivergent = True
            End If
            If isDivergent Then
                hasPayload = True
                Exit Do
            End If
        Loop
    End With
    Application.ScreenUpdating = True
    If hasPayload Then
        If InStr(1, OrigDoc.Name, "ColorSpace_Coalescence", vbTextCompare) > 0 Then
            Call CoalescenceDECODER(OrigDoc, searchRange)
        Else
            CalicoDECODER
        End If
    Else
        MsgBox "No ColorSpace payload was detected in this document.", vbExclamation, "No Payload Found"
    End If
    Unload Me
CleanupTemp:
    On Error Resume Next
    Set lineRanges = Nothing
    Application.ScreenUpdating = True
    If Not tempDoc Is Nothing Then
        tempDoc.Close wdDoNotSaveChanges
        Set tempDoc = Nothing
    End If
    On Error GoTo 0
    Exit Sub
NormalExit:
    On Error Resume Next
    If Not tempDoc Is Nothing Then
        tempDoc.Close wdDoNotSaveChanges
        Set tempDoc = Nothing
    End If
    On Error GoTo 0
    OrigDoc.Activate
    Me.Show
    Exit Sub
End Sub
Sub WaitLine(seconds As Single)
    Dim startTime As Single
    startTime = Timer
    Application.ScreenUpdating = True
    Application.ScreenRefresh
    Do While Timer < startTime + seconds
        DoEvents
    Loop
End Sub
Public Sub CalicoDECODER()  '                                                                        CALICO DECODER  /
    Dim OrigDoc As Document '_______________________________________________________________________________________/
    Dim origName As String
    Dim origPath As String
    Dim docRange As range
    Dim decodedText As String
    Dim fontColor As Long
    Dim rVal As Long, gVal As Long, bVal As Long
    Dim newDoc As Document
    Dim colorList As New Collection
    If Documents.count = 0 Then Exit Sub
    Set OrigDoc = ActiveDocument
    origName = OrigDoc.Name
    origPath = OrigDoc.Path
    Set docRange = OrigDoc.content
    decodedText = ""
    Application.ScreenUpdating = True
    With docRange.Find
        .ClearFormatting
        .text = " "
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        Do While .Execute
            If docRange.Font.Color <> wdColorAutomatic Then
                fontColor = docRange.Font.Color
                colorList.Add fontColor
                rVal = fontColor Mod 256
                gVal = (fontColor \ 256) Mod 256
                bVal = (fontColor \ 65536) Mod 256
                If rVal >= 0 And rVal <= 31 Then rVal = rVal + 9216
                If gVal >= 0 And gVal <= 31 Then gVal = gVal + 9216
                If bVal >= 0 And bVal <= 31 Then bVal = bVal + 9216
                decodedText = decodedText & ChrW(rVal) & ChrW(gVal) & ChrW(bVal)
            End If
            docRange.Collapse wdCollapseEnd
        Loop
    End With
    decodedText = Replace(decodedText, ChrW(&H81), "")  ' Remove color padding
    decodedText = Replace(decodedText, ChrW(&H8D), "")
    If Len(decodedText) > 0 Then    '                                                               Generate Report  /
        Set newDoc = Documents.Add  '_______________________________________________________________________________/
        With newDoc.PageSetup
            .PageWidth = InchesToPoints(4)
            .PageHeight = InchesToPoints(6)
            .TopMargin = 0
            .BottomMargin = 0
            .LeftMargin = 0
            .RightMargin = 0
        End With
        newDoc.Background.Fill.Visible = msoTrue
        newDoc.Background.Fill.ForeColor.RGB = RGB(0, 0, 0)
        newDoc.content.Shading.BackgroundPatternColor = RGB(0, 0, 0)
        ActiveWindow.View.Type = wdPrintView
        ActiveWindow.View.DisplayBackgrounds = True
        Dim headerText As String
        Dim symbolString As String
        Dim k As Long
        Dim timeStamp As String
        timeStamp = Format(Now, "yyyy-mm-dd hh:nn:ss AM/PM")
        headerText = "COLORSPACE CALICO PAYLOAD DETECTED" & vbCr & _
                     "SOURCE FILE: " & origName & vbCr & _
                     "TIMESTAMP: " & timeStamp & vbCr & vbCr & _
                     "TEXT: " & decodedText & vbCr & vbCr & _
                     "Color Sequence: "
        symbolString = ""
        For k = 1 To colorList.count
            symbolString = symbolString & ChrW(9632)
        Next k
        With newDoc.content
            .text = headerText & symbolString
            .Font.Name = "Courier New"
            .Font.Size = 10
            .Font.Color = RGB(0, 255, 0)
            .Font.Bold = False
            .ParagraphFormat.SpaceBefore = 6
            .ParagraphFormat.LeftIndent = 6
            .ParagraphFormat.RightIndent = 6
        End With
        With newDoc.Paragraphs(1).range.Font    ' Post-creation formatting
            .Color = RGB(255, 0, 0)
            .Bold = True
        End With
        Dim rngSearch As range
        Dim headings As Variant, h As Variant
        headings = Array("SOURCE FILE:", "TIMESTAMP:", "TEXT:", "Color Sequence:")
        For Each h In headings
            Set rngSearch = newDoc.content
            With rngSearch.Find
                .text = h
                .MatchCase = True
                Do While .Execute
                    rngSearch.Font.Bold = True
                    rngSearch.Collapse wdCollapseEnd
                Loop
            End With
        Next h
        Dim startPos As Long    ' Paint strip
        startPos = Len(headerText) + 1
        For k = 1 To colorList.count
            newDoc.content.Characters(startPos + k - 1).Font.Color = colorList(k)
        Next k
        Dim reportPath As String
        Dim baseName As String
        If origPath = "" Then
            reportPath = Options.DefaultFilePath(wdDocumentsPath) & "\ColorSpace_Calico_REPORT.docx"
        Else
            If InStrRev(origName, ".") > 0 Then
                baseName = Left(origName, InStrRev(origName, ".") - 1)
            Else
                baseName = origName
            End If
            reportPath = origPath & "\" & baseName & "_Calico_REPORT.docx"
        End If
        newDoc.SaveAs2 fileName:=reportPath
        newDoc.Activate
        OrigDoc.Close SaveChanges:=wdSaveChanges
    End If
    Unload Me
End Sub
Private Sub CommandButton2_Click() '                                                                  ENCODE BUTTON  /
    Dim cleanText As String        '________________________________________________________________________________/
    cleanText = Me.TextBox2.text
    If Trim(cleanText) = "" Or cleanText = "Type or paste a message to encode here." Then
        MsgBox "Please enter a message to encode.", vbExclamation, "Missing Text"
        Exit Sub
    End If
    If Len(cleanText) > 117 Then
        MsgBox "There is a hard limit of 117 characters.", vbExclamation, "Limit Exceeded"
        Exit Sub
    End If
    If Me.ListBox1.ListIndex = 0 Then
        CalicoENCODER cleanText
    ElseIf Me.ListBox1.ListIndex = 1 Then
        CoalescenceENCODER cleanText
    End If
End Sub
Private Sub CalicoENCODER(ByVal secretText As String)   '                                            CALICO ENCODER  /
    Dim totalTriplets As Long, currentTriplet As Long   '___________________________________________________________/
    Dim charIdx As Long
    Dim r As Long, g As Long, b As Long
    Dim docRange As range
    Dim originalDoc As Document
    Dim newName As String, fileDir As String, fileName As String, ext As String
    Dim colorList As New Collection
    If Documents.count = 0 Then
        MsgBox "No open document found. Please open a document first.", vbCritical, "Error"
        Unload Me
        Exit Sub
    End If
    Set originalDoc = ActiveDocument
    Dim remainder As Long   ' Color padding
    remainder = Len(secretText) Mod 3
    If remainder = 2 Then
        secretText = secretText & ChrW(&H81)
    ElseIf remainder = 1 Then
        secretText = secretText & ChrW(&H81) & ChrW(&H8D)
    End If
    totalTriplets = Len(secretText) / 3
    currentTriplet = 1
    Application.ScreenUpdating = False
    originalDoc.Save    ' Commits unsaved changes to original file
    If originalDoc.Path = "" Then
        newName = Options.DefaultFilePath(wdDocumentsPath) & "\ColorSpace_CsC_Message.docx"
    Else
        fileDir = originalDoc.Path & "\"
        If InStrRev(originalDoc.Name, ".") > 0 Then
            fileName = Left(originalDoc.Name, InStrRev(originalDoc.Name, ".") - 1)
            ext = Mid(originalDoc.Name, InStrRev(originalDoc.Name, "."))
        Else
            fileName = originalDoc.Name
            ext = ".docx"
        End If
        newName = fileDir & fileName & "_ColorSpace_Calico" & ext
    End If
    originalDoc.SaveAs2 fileName:=newName
    originalDoc.content.NoProofing = True
    Set docRange = ActiveDocument.content
    Dim prevChar As String
    Dim nextChar As String
    Dim rVal As Long, gVal As Long, bVal As Long
    With docRange.Find
        .ClearFormatting
        .text = " "
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        Do While .Execute And currentTriplet <= totalTriplets
            prevChar = ""
            nextChar = ""
            If docRange.start > 0 Then
                prevChar = docRange.Document.range(docRange.start - 1, docRange.start).text
            End If
            If docRange.End < docRange.Document.range.End Then
                nextChar = docRange.Document.range(docRange.End, docRange.End + 1).text
            End If
            If docRange.Underline = wdUnderlineNone _
               And docRange.Shading.BackgroundPatternColor = wdColorAutomatic And docRange.Font.Color = wdColorAutomatic And docRange.Hyperlinks.count = 0 And docRange.text <> ChrW(160) And prevChar <> " " And nextChar <> " " And nextChar <> vbCr And nextChar <> Chr(11) And nextChar <> vbTab Then
                 charIdx = ((currentTriplet - 1) * 3) + 1
                 rVal = AscW(Mid(secretText, charIdx, 1))
                 gVal = AscW(Mid(secretText, charIdx + 1, 1))
                 bVal = AscW(Mid(secretText, charIdx + 2, 1))
                 If rVal < 0 Then rVal = rVal + 65536
                 If gVal < 0 Then gVal = gVal + 65536
                 If bVal < 0 Then bVal = bVal + 65536
                 If rVal >= 9216 And rVal <= 9247 Then rVal = rVal - 9216
                 If gVal >= 9216 And gVal <= 9247 Then gVal = gVal - 9216
                 If bVal >= 9216 And bVal <= 9247 Then bVal = bVal - 9216
                 r = rVal
                 g = gVal
                 b = bVal
                 docRange.Font.Color = RGB(r, g, b)
                 colorList.Add Array(r, g, b)
                 currentTriplet = currentTriplet + 1
            End If
            docRange.Collapse wdCollapseEnd
        Loop
    End With
    ActiveDocument.Save
CleanExit:
    Application.ScreenUpdating = True
    If currentTriplet <= totalTriplets Then
        MsgBox "Warning: Copy created, but there weren't enough clean spaces for the entire message!" & vbCrLf & "Successfully encoded " & (currentTriplet - 1) & " of " & totalTriplets & " sets.", vbExclamation, "ColorGram Incomplete!"
        Unload Me
        Exit Sub
    Else
        Dim headerText As String
        Dim cleanSecretText As String
        cleanSecretText = Trim(secretText)
        headerText = "CONSIDER SAVING THIS DATA BEFORE DELETING THIS TEXTBOX" & vbCr & vbCr & "ColorSpace Calico Payload Encoded" & vbCr & "TEXT: " & cleanSecretText & vbCr & "Color Sequence: "
        Dim symbolString As String  ' Build color strip with square symbols (¦)
        symbolString = ""
        Dim k As Long
        For k = 1 To colorList.count
            symbolString = symbolString & ChrW(9632)
        Next k
        Dim encodedMessageInfo As String
        encodedMessageInfo = headerText & symbolString
        Dim txtBox As Shape
        Set txtBox = ActiveDocument.Shapes.AddTextbox(msoTextOrientationHorizontal, 72, 72, 400, 100)
        With txtBox ' Format box
            .WrapFormat.Type = wdWrapNone
            .ZOrder msoBringToFront
            .Fill.Visible = msoTrue
            .Width = 250
            .Height = 125
            .Fill.ForeColor.RGB = RGB(0, 0, 0)
            .Line.Visible = msoTrue
            .Line.ForeColor.RGB = RGB(255, 0, 0)
            .Line.Weight = 1.5
            .TextFrame.TextRange.NoProofing = True
        End With
        With txtBox.TextFrame.TextRange ' Format text
            .text = encodedMessageInfo
            .Font.Name = "Courier New"
            .Font.Size = 8
            .Font.Color = RGB(0, 255, 0)
            .Font.Bold = False
            .Font.Italic = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
        End With
        Dim startPos As Long    ' Apply color strip
        startPos = Len(headerText) + 1
        Dim rgbVals As Variant
        For k = 1 To colorList.count
            rgbVals = colorList(k)
            txtBox.TextFrame.TextRange.Characters(startPos + k - 1).Font.Color = RGB(rgbVals(0), rgbVals(1), rgbVals(2))
        Next k
        Unload Me
    End If
    Exit Sub
End Sub
Public Sub CoalescenceENCODER(ByVal targetText As String)                                    '  COALESCENCE ENCODER  /
    On Error GoTo CleanExit '_______________________________________________________________________________________/
    Do While (Right(targetText, 1) = vbCr Or Right(targetText, 1) = vbLf) And Len(targetText) > 0
        targetText = Left(targetText, Len(targetText) - 1)
    Loop
    If Len(targetText) = 0 Then Exit Sub
    Dim paramString As String
    paramString = BuildParameterString(targetText)
    If Len(paramString) = 0 Then Exit Sub
    Dim inputValues As Variant
    inputValues = Split(paramString, ",")
    ApplyXMLFormatting targetText, inputValues
CleanExit:
    Exit Sub
End Sub
Private Function BuildParameterString(ByVal txt As String) As String
    On Error GoTo CleanExit
    Dim docRange As range
    Dim newName As String, fileDir As String, fileName As String, ext As String
    Dim txtLen As Long: txtLen = Len(txt)
    Dim maxSlots As Long: maxSlots = txtLen
    If maxSlots > 117 Then maxSlots = 117
    Dim vals() As String
    ReDim vals(1 To maxSlots) As String
    Dim i As Long
    Dim buffer As Collection
    Dim output As String
    Dim originalDoc As Document
    If Documents.count = 0 Then
        MsgBox "No open document found. Please open a document first.", vbCritical, "Error"
        Unload Me
    End If
    Set originalDoc = ActiveDocument
    Application.ScreenUpdating = False
    originalDoc.Save    ' Commits unsaved changes to original file
    If originalDoc.Path = "" Then
        newName = Options.DefaultFilePath(wdDocumentsPath) & "\ColorSpace_CsC_Message.docx"
    Else
        fileDir = originalDoc.Path & "\"
        If InStrRev(originalDoc.Name, ".") > 0 Then
            fileName = Left(originalDoc.Name, InStrRev(originalDoc.Name, ".") - 1)
            ext = Mid(originalDoc.Name, InStrRev(originalDoc.Name, "."))
        Else
            fileName = originalDoc.Name
            ext = ".docx"
        End If
        newName = fileDir & fileName & "_ColorSpace_Coalescence" & ext
    End If
    originalDoc.SaveAs2 fileName:=newName
    originalDoc.content.NoProofing = True
    Application.ScreenUpdating = True
    For i = 1 To maxSlots   ' Convert text to raw ACII or 'Printable' values
        vals(i) = GetConvertedValue(Mid(txt, i, 1), i)
    Next i
    Call ApplyFinalCrunch(vals, maxSlots)
    Set buffer = New Collection
    For i = 1 To maxSlots   ' Condense and map to 63 formatting values
        If IsTripletSlot(i) Then
            buffer.Add vals(i)
            If buffer.count = 3 Then
                output = output & ConvertTripletToHex(buffer(1), buffer(2), buffer(3)) & ","
                Set buffer = New Collection
            End If
        Else
            If buffer.count > 0 Then    ' Color padding (81 and 8D via ConvertTripletToHex)
                Do While buffer.count < 3
                    buffer.Add "000"    ' Revert to "000" to trigger Hex Markers 81 & 8D
                Loop
                output = output & ConvertTripletToHex(buffer(1), buffer(2), buffer(3)) & ","
                Set buffer = New Collection
            End If
            If vals(i) <> "" Then output = output & vals(i) & ","
        End If
    Next i
    If buffer.count > 0 Then
        Do While buffer.count < 3
            buffer.Add "000"
        Loop
        output = output & ConvertTripletToHex(buffer(1), buffer(2), buffer(3))
    Else
        If Right(output, 1) = "," Then output = Left(output, Len(output) - 1)
    End If
    BuildParameterString = output
    Exit Function
CleanExit:
    Application.ScreenUpdating = True
    BuildParameterString = ""
End Function
Private Sub ApplyXMLFormatting(ByVal targetText As String, ByVal inputValues As Variant)
    On Error GoTo CleanExit
    Dim escapedText As String
    escapedText = EscapeXML(targetText)
    Dim u As Long
    u = UBound(inputValues)
    Dim fontColorHex As String  ' Font Color (Index 0)
    If u >= 0 Then fontColorHex = CleanHexRGB(inputValues(0)) Else fontColorHex = "000000"
    Dim fillXML As String   ' Text Fill Gradient (Indices 1..21)
    Dim fillAngle As Long
    If u >= 1 Then
        fillAngle = CLng(Abs(CDbl(inputValues(1))) * 60000) ' FIXED MATH
    Else
        fillAngle = 0
    End If
    Dim fillPinsXML As String
    fillPinsXML = BuildGradientStops(inputValues, 2, 21)
    If Len(fillPinsXML) > 0 Then
        fillXML = "<w14:textFill><w14:gradFill>" & fillPinsXML & "<w14:lin w14:ang=""" & fillAngle & """ w14:scaled=""0""/></w14:gradFill></w14:textFill>"
    End If
    Dim outlineXML As String    ' Text Outline Gradient & Width (Indices 22..43)
    Dim outlineAngle As Long
    If u >= 22 Then
        outlineAngle = CLng(Abs(CDbl(inputValues(22))) * 60000) ' FIXED MATH
    Else
        outlineAngle = 0
    End If
    Dim outlinePinsXML As String
    outlinePinsXML = BuildGradientStops(inputValues, 23, 42)
    Dim outlineWidthEMU As Long
    If u >= 43 Then
        outlineWidthEMU = CLng(Abs(CDbl(inputValues(43))) * 12700) ' FIXED MATH
    Else
        outlineWidthEMU = CLng(129) * 12700 ' Padding
    End If
    If Len(outlinePinsXML) > 0 Then
        outlineXML = "<w14:textOutline w14:w=""" & outlineWidthEMU & """><w14:gradFill>" & outlinePinsXML & "<w14:lin w14:ang=""" & outlineAngle & """ w14:scaled=""0""/></w14:gradFill></w14:textOutline>"
    End If
    Dim shadowXML As String ' Shadow Properties (Indices 44..49)
    If u >= 44 Then
        Dim shadowClr As String: shadowClr = CleanHexRGB(inputValues(44))
        Dim shadowAlpha As Long: If u >= 45 Then shadowAlpha = ConvertToAlpha(inputValues(45)) Else shadowAlpha = 100000
        Dim shadowSx As Long: If u >= 46 Then shadowSx = CLng(Abs(CDbl(inputValues(46))) * 1000) Else shadowSx = 0
        Dim shadowBlurEMU As Long: If u >= 47 Then shadowBlurEMU = CLng(Abs(CDbl(inputValues(47))) * 12700) Else shadowBlurEMU = 0
        Dim shadowDirEMU As Long: If u >= 48 Then shadowDirEMU = CLng(Abs(CDbl(inputValues(48))) * 60000) Else shadowDirEMU = 0
        Dim shadowDistEMU As Long: If u >= 49 Then shadowDistEMU = CLng(Abs(CDbl(inputValues(49))) * 12700) Else shadowDistEMU = 0
        shadowXML = "<w14:shadow w14:blurRad=""" & shadowBlurEMU & """ w14:dist=""" & shadowDistEMU & """ w14:dir=""" & shadowDirEMU & """ w14:sx=""" & shadowSx & """ w14:sy=""" & shadowSx & """ w14:algn=""ctr""><w14:srgbClr w14:val=""" & shadowClr & """><w14:alpha w14:val=""" & shadowAlpha & """/></w14:srgbClr></w14:shadow>"
    End If
    Dim reflXML As String   ' Reflection Properties (Indices 50..53)
    If u >= 50 Then
        Dim reflStA As Long: reflStA = ConvertToAlpha(inputValues(50))
        Dim reflSx As Long: If u >= 51 Then reflSx = CLng(Abs(CDbl(inputValues(51))) * 1000) Else reflSx = 0
        Dim reflBlurEMU As Long: If u >= 52 Then reflBlurEMU = CLng(Abs(CDbl(inputValues(52))) * 12700) Else reflBlurEMU = 0
        Dim reflDistEMU As Long: If u >= 53 Then reflDistEMU = CLng(Abs(CDbl(inputValues(53))) * 12700) Else reflDistEMU = 0
        reflXML = "<w14:reflection w14:blurRad=""" & reflBlurEMU & """ w14:stA=""" & reflStA & """ w14:stPos=""0"" w14:endA=""0"" w14:endPos=""100000"" w14:dist=""" & reflDistEMU & """ w14:dir=""5400000"" w14:fadeDir=""5400000"" w14:sx=""" & reflSx & """ w14:sy=""" & reflSx & """ w14:kx=""0"" w14:ky=""0"" w14:algn=""b""/>"
    End If
    Dim glowXML As String   ' Glow Properties (Indices 54..56)
    If u >= 54 Then
        Dim glowClr As String: glowClr = CleanHexRGB(inputValues(54))
        Dim glowRadEMU As Long: If u >= 55 Then glowRadEMU = CLng(Abs(CDbl(inputValues(55))) * 12700) Else glowRadEMU = 0
        Dim glowAlpha As Long: If u >= 56 Then glowAlpha = ConvertToAlpha(inputValues(56)) Else glowAlpha = 100000
        glowXML = "<w14:glow w14:rad=""" & glowRadEMU & """><w14:srgbClr w14:val=""" & glowClr & """><w14:alpha w14:val=""" & glowAlpha & """/></w14:srgbClr></w14:glow>"
    End If
    Dim props3dXML As String ' 3D Format Properties (Indices 57..62)
    If u >= 57 Then
        Dim depthClr As String: depthClr = CleanHexRGB(inputValues(57))
        Dim contourClr As String: If u >= 58 Then contourClr = CleanHexRGB(inputValues(58)) Else contourClr = "000000"
        Dim bevelTWEMU As Long: If u >= 59 Then bevelTWEMU = CLng(Abs(CDbl(inputValues(59))) * 12700) Else bevelTWEMU = 0
        Dim bevelBWEMU As Long: If u >= 60 Then bevelBWEMU = CLng(Abs(CDbl(inputValues(60))) * 12700) Else bevelBWEMU = 0
        Dim extrusionHEMU As Long: If u >= 61 Then extrusionHEMU = CLng(Abs(CDbl(inputValues(61))) * 12700) Else extrusionHEMU = 0
        Dim contourWEMU As Long: If u >= 62 Then contourWEMU = CLng(Abs(CDbl(inputValues(62))) * 12700) Else contourWEMU = 0
        props3dXML = "<w14:props3d w14:extrusionH=""" & extrusionHEMU & """ w14:contourW=""" & contourWEMU & """ w14:prstMaterial=""warmMatte""><w14:bevelT w14:w=""" & bevelTWEMU & """ w14:h=""0"" w14:prst=""circle""/><w14:bevelB w14:w=""" & bevelBWEMU & """ w14:h=""0"" w14:prst=""circle""/><w14:extrusionClr><w14:srgbClr w14:val=""" & depthClr & """/></w14:extrusionClr><w14:contourClr><w14:srgbClr w14:val=""" & contourClr & """/></w14:contourClr></w14:props3d>"
    End If
    Dim xml As String   ' Build XML Package
    xml = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>"
    xml = xml & "<?mso-application progid=""Word.Document""?>"
    xml = xml & "<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">"
    xml = xml & "<pkg:part pkg:name=""/_rels/.rels"" pkg:contentType=""application/vnd.openxmlformats-package.relationships+xml"">"
    xml = xml & "<pkg:xmlData><Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">"
    xml = xml & "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>"
    xml = xml & "</Relationships></pkg:xmlData></pkg:part>"
    xml = xml & "<pkg:part pkg:name=""/word/document.xml"" pkg:contentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"">"
    xml = xml & "<pkg:xmlData>"
    xml = xml & "<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"" "
    xml = xml & "xmlns:w14=""http://schemas.microsoft.com/office/word/2010/wordml"" "
    xml = xml & "xmlns:mc=""http://schemas.openxmlformats.org/markup-compatibility/2006"" mc:Ignorable=""w14"">"
    xml = xml & "<w:body><w:p><w:r><w:rPr>"
    xml = xml & "<w:color w:val=""" & fontColorHex & """/>"
    xml = xml & glowXML
    xml = xml & shadowXML
    xml = xml & reflXML
    xml = xml & outlineXML
    xml = xml & fillXML
    xml = xml & props3dXML
    xml = xml & "</w:rPr>"
    xml = xml & "<w:t xml:space=""preserve""> </w:t>" ' Injects a single carrier space with all metadata
    xml = xml & "</w:r></w:p></w:body></w:document>"
    xml = xml & "</pkg:xmlData></pkg:part></pkg:package>"
    Dim searchRange As range    ' Find first clean space
    Set searchRange = ActiveDocument.content
    Dim targetRange As range
    Set targetRange = Nothing
    Dim prevChar As String, nextChar As String
    With searchRange.Find
        .ClearFormatting
        .text = " "
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        Do While .Execute
            prevChar = ""
            nextChar = ""
            If searchRange.start > 0 Then
                prevChar = searchRange.Document.range(searchRange.start - 1, searchRange.start).text
            End If
            If searchRange.End < searchRange.Document.range.End Then
                nextChar = searchRange.Document.range(searchRange.End, searchRange.End + 1).text
            End If
            If searchRange.Underline = wdUnderlineNone _
               And searchRange.Shading.BackgroundPatternColor = wdColorAutomatic _
               And searchRange.Font.Color = wdColorAutomatic _
               And searchRange.Hyperlinks.count = 0 _
               And searchRange.text <> ChrW(160) _
               And prevChar <> " " And nextChar <> " " _
               And nextChar <> vbCr And nextChar <> Chr(11) And nextChar <> vbTab Then
                 Set targetRange = searchRange.Duplicate
                 Exit Do
            End If
        Loop
    End With
    If targetRange Is Nothing Then ' Fallback if no clean space
        Set targetRange = Selection.range
    End If
    targetRange.InsertXML xml ' Replace sapce with XML string
    targetRange.Font.Color = HexToRGB(fontColorHex)
    Dim encodedMessageInfo As String ' Generate report
    encodedMessageInfo = "CONSIDER SAVING THIS DATA BEFORE DELETING THIS TEXTBOX" & vbCr & vbCr & "ColorSpace Coalescence Payload Encoded" & vbCr & "TEXT: " & targetText
    Dim txtBox As Shape
    Set txtBox = ActiveDocument.Shapes.AddTextbox(msoTextOrientationHorizontal, 72, 72, 400, 100)
    With txtBox
        .WrapFormat.Type = wdWrapNone
        .ZOrder msoBringToFront
        .Fill.Visible = msoTrue
        .Width = 250
        .Height = 110
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(255, 0, 0)
        .Line.Weight = 1.5
        .TextFrame.TextRange.NoProofing = True
    End With
    With txtBox.TextFrame.TextRange
        .text = encodedMessageInfo
        .Font.Name = "Courier New"
        .Font.Size = 8
        .Font.Color = RGB(0, 255, 0)
        .Font.Bold = False
        .Font.Italic = False
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    ActiveDocument.Save
    Unload Me
CleanExit:
    Exit Sub
End Sub
Private Function BuildGradientStops(ByVal arr As Variant, ByVal startIndex As Long, ByVal maxIndex As Long) As String
    On Error GoTo CleanExit
    Dim availableMax As Long: availableMax = UBound(arr)
    Dim numPins As Long
    numPins = ((maxIndex - startIndex) \ 2) + 1
    If numPins <= 1 Then Exit Function
    Dim xml As String
    xml = "<w14:gsLst>"
    Dim i As Long, hexClr As String, alphaVal As Long, posVal As Long
    Dim clrIdx As Long, transIdx As Long
    For i = 0 To numPins - 1
        clrIdx = startIndex + (i * 2)
        transIdx = clrIdx + 1
        If clrIdx <= availableMax Then  ' Safely extract color
            hexClr = CleanHexRGB(arr(clrIdx))
        Else
            hexClr = "8D818D" ' Padding
        End If
        If transIdx <= availableMax Then    ' Safely extract alpha or default to solid opacity for placeholders
            alphaVal = ConvertToAlpha(arr(transIdx))
        Else
            alphaVal = 100000
        End If
        posVal = CLng(i * 11111)    ' Exact mathematical grid logic for 0 11 22 33 44 55 66 77 88 99
        xml = xml & "<w14:gs w14:pos=""" & posVal & """>" & _
                    "<w14:srgbClr w14:val=""" & hexClr & """><w14:alpha w14:val=""" & alphaVal & """/></w14:srgbClr>" & _
                    "</w14:gs>"
    Next i
    xml = xml & "</w14:gsLst>"
    BuildGradientStops = xml
    Exit Function
CleanExit:
    BuildGradientStops = ""
End Function
Private Sub ApplyFinalCrunch(ByRef vals() As String, ByVal maxSlots As Long)
    On Error GoTo CleanExit
    If maxSlots >= 86 Then
        If maxSlots >= 87 Then
            vals(86) = vals(86) & "." & vals(87)
            vals(87) = ""
        Else
            vals(86) = vals(86) & ".00" ' Safely pad missing 87
        End If
    End If
    If maxSlots >= 111 Then
        Dim val113 As String: val113 = "00"
        If maxSlots >= 113 Then
            val113 = vals(113)
            vals(113) = ""
        End If
        vals(111) = vals(111) & Left(val113, 1)
        If maxSlots >= 112 Then
            vals(112) = vals(112) & Right(val113, 1)
        End If
    End If
    If maxSlots >= 114 Then
        If maxSlots >= 115 Then
            vals(114) = vals(114) & Left(vals(115), 1) & "." & Right(vals(115), 1)
            vals(115) = ""
        Else
            vals(114) = vals(114) & "0.0" ' Safely pad missing 115
        End If
    End If
    If maxSlots >= 116 Then
        If maxSlots >= 117 Then
            vals(116) = vals(116) & Left(vals(117), 1) & "." & Right(vals(117), 1)
            vals(117) = ""
        Else
            vals(116) = vals(116) & "0.0" ' Safely pad missing 117
        End If
    End If
CleanExit:
    Exit Sub
End Sub
Private Function GetConvertedValue(char As String, slot As Long) As String
    On Error GoTo CleanExit
    Dim iVal As Long: iVal = AscW(char)
    If iVal >= 9216 And iVal <= 9247 Then
        iVal = iVal - 9216
    End If
    Select Case slot
        Case 92
            GetConvertedValue = Format(iVal - 31, "00")
        Case 114, 116
            GetConvertedValue = Format(iVal - 32, "000")
        Case 4, 8, 12, 16, 20, 24, 28, 32, 36, 40, 44, 45, 49, 53, 57, 61, 65, 69, 73, 77, 81, 85, 87, 91, 93, 96, 97, 98, 99, 103, 104, 113, 115, 117
            GetConvertedValue = Format(iVal - 32, "00")
        Case Else
            GetConvertedValue = Format(iVal, "000")
    End Select
    Exit Function
CleanExit:
    GetConvertedValue = "000"
End Function
Private Function IsTripletSlot(slot As Long) As Boolean
    Select Case slot
        Case 1, 2, 3
            IsTripletSlot = True
        Case 5, 6, 7, 9, 10, 11, 13, 14, 15, 17, 18, 19, 21, 22, 23, 25, 26, 27, 29, 30, 31, 33, 34, 35, 37, 38, 39, 41, 42, 43
            IsTripletSlot = True
        Case 46, 47, 48, 50, 51, 52, 54, 55, 56, 58, 59, 60, 62, 63, 64, 66, 67, 68, 70, 71, 72, 74, 75, 76, 78, 79, 80, 82, 83, 84
            IsTripletSlot = True
        Case 88, 89, 90, 100, 101, 102, 105, 106, 107, 108, 109, 110
            IsTripletSlot = True
        Case Else
            IsTripletSlot = False
    End Select
End Function
Private Function ConvertTripletToHex(v1 As String, v2 As String, v3 As String) As String
    On Error GoTo CleanExit
    Const MARKER_2ND = "81": Const MARKER_3RD = "8D"
    Dim r As String, g As String, b As String
    r = Right("0" & Hex(val(v1)), 2)
    If v2 = "000" Then g = MARKER_2ND Else g = Right("0" & Hex(val(v2)), 2)
    If v3 = "000" Then b = MARKER_3RD Else b = Right("0" & Hex(val(v3)), 2)
    ConvertTripletToHex = r & g & b
    Exit Function
CleanExit:
    ConvertTripletToHex = "000000"
End Function
Private Function CleanHexRGB(ByVal rawVal As Variant) As String
    On Error GoTo CleanExit
    Dim s As String, clean As String, c As String, i As Long
    s = UCase(Trim(CStr(rawVal)))
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        If c Like "[0-9A-F]" Then clean = clean & c
    Next i
    If Len(clean) = 0 Then
        CleanHexRGB = "000000"
    ElseIf Len(clean) < 6 Then
        CleanHexRGB = Right("000000" & clean, 6)
    Else
        CleanHexRGB = Left(clean, 6)
    End If
    Exit Function
CleanExit:
    CleanHexRGB = "000000"
End Function
Private Function ConvertToAlpha(ByVal transVal As Variant) As Long
    On Error GoTo DefaultSolid
    Dim t As Double
    t = CDbl(transVal)
    If t <= 0 Or t >= 100 Then
        ConvertToAlpha = 100000
    Else
        ConvertToAlpha = CLng((100 - t) * 1000)
    End If
    Exit Function
DefaultSolid:
    ConvertToAlpha = 100000
End Function
Private Function HexToRGB(ByVal hexStr As Variant) As Long
    On Error GoTo CleanExit
    Dim clean As String: clean = CleanHexRGB(hexStr)
    Dim r As Long, g As Long, b As Long
    r = val("&H" & Mid(clean, 1, 2))
    g = val("&H" & Mid(clean, 3, 2))
    b = val("&H" & Mid(clean, 5, 2))
    HexToRGB = RGB(r, g, b)
    Exit Function
CleanExit:
    HexToRGB = RGB(0, 0, 0)
End Function
Private Function EscapeXML(ByVal strInput As String) As String
    On Error GoTo CleanExit
    strInput = Replace(strInput, "&", "&amp;")
    strInput = Replace(strInput, "<", "&lt;")
    strInput = Replace(strInput, ">", "&gt;")
    strInput = Replace(strInput, """", "&quot;")
    strInput = Replace(strInput, "'", "&apos;")
    EscapeXML = strInput
    Exit Function
CleanExit:
    EscapeXML = strInput
End Function
Public Function CoalescenceDECODER(OrigDoc As Document, payloadRange As range) As Boolean   '  COALESCENCE DECODER  /
    On Error GoTo CleanExit '______________________________________________________________________________________/
    CoalescenceDECODER = False
    OrigDoc.Activate
    Dim xml As String: xml = ""
    If Not payloadRange Is Nothing Then
        xml = payloadRange.Paragraphs(1).range.WordOpenXML
    End If
    If InStr(1, xml, "textFill", vbTextCompare) = 0 Then
        MsgBox "Coalescence payload ('textFill') could not be located in the target space.", vbExclamation, "Decoder Error"
        GoTo CleanExit
    End If
    Dim inVals(0 To 62) As String    ' Extract XML values to 63 slot array
    Dim i As Long, p As Long
    Dim fontColorHex As String: fontColorHex = GetXMLAttr(xml, "w:color", "w:val")  ' Font Color
    If fontColorHex <> "" Then
        inVals(0) = fontColorHex
    Else
        Dim colLong As Long: colLong = payloadRange.Font.Color
        If colLong >= 0 Then
            Dim rVal As Long: rVal = colLong Mod 256
            Dim gVal As Long: gVal = (colLong \ 256) Mod 256
            Dim bVal As Long: bVal = (colLong \ 65536) Mod 256
            inVals(0) = Right("0" & Hex(rVal), 2) & Right("0" & Hex(gVal), 2) & Right("0" & Hex(bVal), 2)
        Else
            inVals(0) = "000000"
        End If
    End If
    Dim fillXML As String: fillXML = GetXMLBlock(xml, "w14:textFill")   ' Other formatting values
    If fillXML <> "" Then
        inVals(1) = Trim(Str(val(GetXMLAttr(fillXML, "w14:lin", "w14:ang")) / 60000))
        For p = 0 To 9
            Dim gsXML As String: gsXML = GetXMLBlock(fillXML, "w14:gs", p + 1)
            If gsXML <> "" Then
                inVals(2 + p * 2) = GetXMLAttr(gsXML, "w14:srgbClr", "w14:val")
                inVals(3 + p * 2) = Trim(Str(ConvertFromAlpha(val(GetXMLAttr(gsXML, "w14:alpha", "w14:val")))))
            Else
                Exit For
            End If
        Next p
    End If
    Dim outXML As String: outXML = GetXMLBlock(xml, "w14:textOutline")
    If outXML <> "" Then
        inVals(22) = Trim(Str(val(GetXMLAttr(outXML, "w14:lin", "w14:ang")) / 60000))
        inVals(43) = Trim(Str(val(GetXMLAttr(outXML, "w14:textOutline", "w14:w")) / 12700))
        For p = 0 To 9
            Dim ogsXML As String: ogsXML = GetXMLBlock(outXML, "w14:gs", p + 1)
            If ogsXML <> "" Then
                inVals(23 + p * 2) = GetXMLAttr(ogsXML, "w14:srgbClr", "w14:val")
                inVals(24 + p * 2) = Trim(Str(ConvertFromAlpha(val(GetXMLAttr(ogsXML, "w14:alpha", "w14:val")))))
            Else
                Exit For
            End If
        Next p
    End If
    Dim shadXML As String: shadXML = GetXMLBlock(xml, "w14:shadow")
    If shadXML <> "" Then
        inVals(44) = GetXMLAttr(shadXML, "w14:srgbClr", "w14:val")
        inVals(45) = Trim(Str(ConvertFromAlpha(val(GetXMLAttr(shadXML, "w14:alpha", "w14:val")))))
        inVals(46) = Trim(Str(val(GetXMLAttr(shadXML, "w14:shadow", "w14:sx")) / 1000))
        inVals(47) = Trim(Str(val(GetXMLAttr(shadXML, "w14:shadow", "w14:blurRad")) / 12700))
        inVals(48) = Trim(Str(val(GetXMLAttr(shadXML, "w14:shadow", "w14:dir")) / 60000))
        inVals(49) = Trim(Str(val(GetXMLAttr(shadXML, "w14:shadow", "w14:dist")) / 12700))
    End If
    Dim reflXML As String: reflXML = GetXMLBlock(xml, "w14:reflection")
    If reflXML <> "" Then
        inVals(50) = Trim(Str(ConvertFromAlpha(val(GetXMLAttr(reflXML, "w14:reflection", "w14:stA")))))
        inVals(51) = Trim(Str(val(GetXMLAttr(reflXML, "w14:reflection", "w14:sx")) / 1000))
        inVals(52) = Trim(Str(val(GetXMLAttr(reflXML, "w14:reflection", "w14:blurRad")) / 12700))
        inVals(53) = Trim(Str(val(GetXMLAttr(reflXML, "w14:reflection", "w14:dist")) / 12700))
    End If
    Dim glowXML As String: glowXML = GetXMLBlock(xml, "w14:glow")
    If glowXML <> "" Then
        inVals(54) = GetXMLAttr(glowXML, "w14:srgbClr", "w14:val")
        inVals(55) = Trim(Str(val(GetXMLAttr(glowXML, "w14:glow", "w14:rad")) / 12700))
        inVals(56) = Trim(Str(ConvertFromAlpha(val(GetXMLAttr(glowXML, "w14:alpha", "w14:val")))))
    End If
    Dim p3dXML As String: p3dXML = GetXMLBlock(xml, "w14:props3d")
    If p3dXML <> "" Then
        inVals(57) = GetXMLAttr(GetXMLBlock(p3dXML, "w14:extrusionClr"), "w14:srgbClr", "w14:val")
        inVals(58) = GetXMLAttr(GetXMLBlock(p3dXML, "w14:contourClr"), "w14:srgbClr", "w14:val")
        inVals(59) = Trim(Str(val(GetXMLAttr(p3dXML, "w14:bevelT", "w14:w")) / 12700))
        inVals(60) = Trim(Str(val(GetXMLAttr(p3dXML, "w14:bevelB", "w14:w")) / 12700))
        inVals(61) = Trim(Str(val(GetXMLAttr(p3dXML, "w14:props3d", "w14:extrusionH")) / 12700))
        inVals(62) = Trim(Str(val(GetXMLAttr(p3dXML, "w14:props3d", "w14:contourW")) / 12700))
    End If
    Dim outVals(1 To 117) As String ' Expand 63 values to 117
    Dim inIdx As Long: inIdx = 0
    i = 1
    Do While inIdx <= 62 And i <= 117
        If i = 87 Or i = 113 Or i = 115 Or i = 117 Then
            i = i + 1
        End If
        If i <= 117 Then
            If IsTripletSlot(i) Then
                Dim hexStr As String: hexStr = inVals(inIdx)
                If hexStr = "" Then hexStr = "000000"
                outVals(i) = CStr(val("&H" & Mid(hexStr, 1, 2)))
                If Mid(hexStr, 3, 2) = "81" Then outVals(i + 1) = "0" Else outVals(i + 1) = CStr(val("&H" & Mid(hexStr, 3, 2)))
                If Mid(hexStr, 5, 2) = "8D" Then outVals(i + 2) = "0" Else outVals(i + 2) = CStr(val("&H" & Mid(hexStr, 5, 2)))
                i = i + 3
                inIdx = inIdx + 1
            Else
                outVals(i) = inVals(inIdx)
                i = i + 1
                inIdx = inIdx + 1
            End If
        End If
    Loop
    Dim v86 As String: v86 = outVals(86)    ' Uncrunch and restore leading zeros
    Dim p86_0 As String, p86_1 As String
    If InStr(v86, ".") > 0 Then
        Dim sp86() As String: sp86 = Split(v86, ".")
        p86_0 = sp86(0): p86_1 = sp86(1)
    Else
        p86_0 = v86: p86_1 = "00"
    End If
    outVals(86) = Right("000" & p86_0, 3)
    outVals(87) = Left(p86_1 & "00", 2)
    Dim v111 As String: v111 = Right("0000" & outVals(111), 4)
    Dim v112 As String: v112 = Right("0000" & outVals(112), 4)
    outVals(113) = Right(v111, 1) & Right(v112, 1)
    outVals(111) = Left(v111, 3)
    outVals(112) = Left(v112, 3)
    Dim v114 As String: v114 = outVals(114)
    Dim p114_0 As String, p114_1 As String
    If InStr(v114, ".") > 0 Then
        Dim sp114() As String: sp114 = Split(v114, ".")
        p114_0 = Right("0000" & sp114(0), 4): p114_1 = sp114(1)
    Else
        p114_0 = Right("0000" & v114, 4): p114_1 = "0"
    End If
    outVals(115) = Right(p114_0, 1) & Left(p114_1 & "0", 1)
    outVals(114) = Left(p114_0, 3)
    Dim v116 As String: v116 = outVals(116)
    Dim p116_0 As String, p116_1 As String
    If InStr(v116, ".") > 0 Then
        Dim sp116() As String: sp116 = Split(v116, ".")
        p116_0 = Right("0000" & sp116(0), 4): p116_1 = sp116(1)
    Else
        p116_0 = Right("0000" & v116, 4): p116_1 = "0"
    End If
    outVals(117) = Right(p116_0, 1) & Left(p116_1 & "0", 1)
    outVals(116) = Left(p116_0, 3)
    Dim decodedText As String: decodedText = "" ' Decode ASCII text
    Dim strVal As String, asciiVal As Long
    For i = 1 To 117
        strVal = outVals(i)
        asciiVal = val(strVal)
        Select Case i
            Case 92
                asciiVal = asciiVal + 31
            Case 114, 116
                asciiVal = asciiVal + 32
            Case 4, 8, 12, 16, 20, 24, 28, 32, 36, 40, 44, 45, 49, 53, 57, 61, 65, 69, 73, 77, 81, 85, 87, 91, 93, 96, 97, 98, 99, 103, 104, 113, 115, 117
                asciiVal = asciiVal + 32
        End Select
        If asciiVal = 0 Then
            Exit For
        End If
        If asciiVal >= 0 And asciiVal <= 31 Then    ' Convert ASCII 0-31 back to Unicode control pictures (U+2400 to U+241F)
            asciiVal = asciiVal + 9216
        End If
        decodedText = decodedText & ChrW(asciiVal)
    Next i
    If Len(decodedText) = 0 Then
        MsgBox "Failed to decode ASCII payload from target formatting values.", vbExclamation, "Decoder Error"
        GoTo CleanExit
    End If
    Dim newDoc As Document  ' Generate report
    Set newDoc = Documents.Add
    With newDoc.PageSetup
        .PageWidth = InchesToPoints(4)
        .PageHeight = InchesToPoints(6)
        .TopMargin = 0
        .BottomMargin = 0
        .LeftMargin = 0
        .RightMargin = 0
    End With
    newDoc.Background.Fill.Visible = msoTrue
    newDoc.Background.Fill.ForeColor.RGB = RGB(0, 0, 0)
    newDoc.content.Shading.BackgroundPatternColor = RGB(0, 0, 0)
    newDoc.ActiveWindow.View.Type = wdPrintView
    newDoc.ActiveWindow.View.DisplayBackgrounds = True
    Dim timeStamp As String: timeStamp = Format(Now, "yyyy-mm-dd hh:nn:ss AM/PM")
    Dim headerText As String
    headerText = "COLORSPACE COALESCENCE PAYLOAD DETECTED" & vbCr & "SOURCE FILE: " & OrigDoc.Name & vbCr & "TIMESTAMP: " & timeStamp & vbCr & vbCr & "TEXT: " & decodedText
    With newDoc.content
        .text = headerText
        .Font.Name = "Courier New"
        .Font.Size = 10
        .Font.Color = RGB(0, 255, 0)
        .Font.Bold = False
        .ParagraphFormat.SpaceBefore = 6
        .ParagraphFormat.LeftIndent = 6
        .ParagraphFormat.RightIndent = 6
    End With
    With newDoc.Paragraphs(1).range.Font
        .Color = RGB(255, 0, 0)
        .Bold = True
    End With
    Dim rngHeadings As range
    Dim headings As Variant, h As Variant
    headings = Array("SOURCE FILE:", "TIMESTAMP:", "TEXT:")
    For Each h In headings
        Set rngHeadings = newDoc.content
        With rngHeadings.Find
            .ClearFormatting
            .text = h
            .MatchCase = True
            .Forward = True
            .Wrap = wdFindStop
            Do While .Execute
                rngHeadings.Font.Bold = True
                rngHeadings.Collapse wdCollapseEnd
            Loop
        End With
    Next h
    Dim savePath As String
    savePath = OrigDoc.Path & "\ColorSpace_Coalescence_REPORT.docx"
    newDoc.SaveAs2 fileName:=savePath
    CoalescenceDECODER = True
    Exit Function
CleanExit:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Coalescence Decoder Runtime Error " & Err.Number & ": " & Err.Description, vbCritical, "Decoder Error"
    End If
End Function
Private Function GetXMLAttr(xml As String, tag As String, attr As String) As String
    Dim tagStart As Long: tagStart = InStr(1, xml, "<" & tag)
    If tagStart = 0 Then Exit Function
    Dim tagEnd As Long: tagEnd = InStr(tagStart, xml, ">")
    If tagEnd = 0 Then Exit Function
    Dim tagContent As String: tagContent = Mid(xml, tagStart, tagEnd - tagStart + 1)
    Dim attrSearch As String: attrSearch = attr & "="""
    Dim attrStart As Long: attrStart = InStr(1, tagContent, attrSearch)
    If attrStart > 0 Then
        attrStart = attrStart + Len(attrSearch)
        Dim attrEnd As Long: attrEnd = InStr(attrStart, tagContent, """")
        If attrEnd > 0 Then GetXMLAttr = Mid(tagContent, attrStart, attrEnd - attrStart)
    End If
End Function
Private Function GetXMLBlock(xml As String, tag As String, Optional occurrence As Long = 1) As String
    Dim startIdx As Long: startIdx = 1
    Dim i As Long, tagStart As Long
    Dim found As Boolean
    For i = 1 To occurrence
        found = False
        Do While Not found
            tagStart = InStr(startIdx, xml, "<" & tag)
            If tagStart = 0 Then Exit Function
            Dim nextChar As String
            nextChar = Mid(xml, tagStart + Len(tag) + 1, 1)
            If nextChar = " " Or nextChar = ">" Or nextChar = "/" Then
                found = True
                startIdx = tagStart + Len(tag) + 1
            Else
                startIdx = tagStart + 1
            End If
        Loop
    Next i
    Dim tagEndBracket As Long: tagEndBracket = InStr(tagStart, xml, ">")
    If tagEndBracket = 0 Then Exit Function
    If Mid(xml, tagEndBracket - 1, 1) = "/" Then
        GetXMLBlock = Mid(xml, tagStart, tagEndBracket - tagStart + 1)
    Else
        Dim closeTag As String: closeTag = "</" & tag & ">"
        Dim closePos As Long: closePos = InStr(tagEndBracket, xml, closeTag)
        If closePos > 0 Then GetXMLBlock = Mid(xml, tagStart, closePos + Len(closeTag) - tagStart)
    End If
End Function
Private Function ConvertFromAlpha(ByVal val As Long) As Double
    If val = 0 Then val = 100000    ' Solid fallback if empty
    ConvertFromAlpha = 100 - (val / 1000)
End Function
