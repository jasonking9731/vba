Option Explicit

' Prerequisite: From the browser's 'Network' tab, look for and extract the JSON response from the [timedtext] API call.

Function DecodeUnicode(Text As String) As String

    Dim RE As Object
    Dim Matches As Object
    Dim M As Object
    Dim HexCode As String

    Set RE = CreateObject("VBScript.RegExp")

    With RE
        .Global = True
        .Pattern = "\\u([0-9A-Fa-f]{4})"
    End With

    Do While RE.Test(Text)

        Set Matches = RE.Execute(Text)

        For Each M In Matches

            HexCode = M.SubMatches(0)

            Text = Replace( _
                    Text, _
                    M.Value, _
                    ChrW(CLng("&H" & HexCode)), _
                    1, 1)

        Next M

    Loop

    DecodeUnicode = Text

End Function

Function MillisecondsToTime(ms As Double) As String

    Dim TotalSeconds As Long

    TotalSeconds = CLng(ms / 1000)

    MillisecondsToTime = _
        Format(Int(TotalSeconds / 3600), "00") & ":" & _
        Format(Int((TotalSeconds Mod 3600) / 60), "00") & ":" & _
        Format(TotalSeconds Mod 60, "00")

End Function

Function CleanTranscriptText(Text As String) As String

    Do While InStr(Text, "  ") > 0
        Text = Replace(Text, "  ", " ")
    Loop

    Text = Replace(Text, " ,", ",")
    Text = Replace(Text, " .", ".")
    Text = Replace(Text, " ?", "?")
    Text = Replace(Text, " !", "!")
    Text = Replace(Text, " :", ":")
    Text = Replace(Text, " ;", ";")

    Text = Replace(Text, "( ", "(")
    Text = Replace(Text, " )", ")")

    Text = Replace(Text, "[ ", "[")
    Text = Replace(Text, " ]", "]")

    Text = Replace(Text, " n't", "n't")
    Text = Replace(Text, " 's", "'s")
    Text = Replace(Text, " 're", "'re")
    Text = Replace(Text, " 've", "'ve")
    Text = Replace(Text, " 'll", "'ll")

    CleanTranscriptText = Trim(Text)

End Function

Sub ExtractYouTubeTranscriptSpeakerBlocks()

    Dim FileName As String
    Dim JsonText As String

    Dim fso As Object
    Dim ts As Object

    Dim REEvent As Object
    Dim RETimestamp As Object
    Dim REText As Object

    Dim Events As Object
    Dim EventMatch As Object

    Dim StartMatches As Object
    Dim TextMatches As Object

    Dim Match As Object

    Dim StartMs As Double
    Dim PreviousStartMs As Double

    Dim CaptionText As String
    Dim SegmentText As String

    Dim CurrentBlock As String
    Dim BlockStartTime As String

    Dim RowNum As Long
    Dim StartNewBlock As Boolean

    FileName = Application.GetOpenFilename( _
        "JSON Files (*.json),*.json")

    If FileName = "False" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(FileName, 1)

    JsonText = ts.ReadAll

    ts.Close

    Set REEvent = CreateObject("VBScript.RegExp")

    With REEvent
        .Global = True
        .IgnoreCase = True
        .Multiline = True
        .Pattern = "\{[\s\S]*?""tStartMs""[\s\S]*?""segs""[\s\S]*?\]"
    End With

    Set RETimestamp = CreateObject("VBScript.RegExp")

    RETimestamp.Pattern = """tStartMs""\s*:\s*([0-9]+)"

    Set REText = CreateObject("VBScript.RegExp")

    With REText
        .Global = True
        .IgnoreCase = True
        .Pattern = """utf8""\s*:\s*""([^""]*)"""
    End With

    Set Events = REEvent.Execute(JsonText)

    Cells.Clear

    Cells(1, 1).Value = "Start Time"
    Cells(1, 2).Value = "Transcript"

    RowNum = 2

    CurrentBlock = ""
    BlockStartTime = ""

    PreviousStartMs = -1

    For Each EventMatch In Events

        If RETimestamp.Test(EventMatch.Value) Then

            Set StartMatches = RETimestamp.Execute(EventMatch.Value)

            StartMs = CDbl(StartMatches(0).SubMatches(0))

            CaptionText = ""

            Set TextMatches = REText.Execute(EventMatch.Value)

            For Each Match In TextMatches

                SegmentText = DecodeUnicode(Match.SubMatches(0))

                SegmentText = Replace(SegmentText, "\n", " ")
                SegmentText = Replace(SegmentText, "\r", "")
                SegmentText = Replace(SegmentText, "\t", " ")
                SegmentText = Replace(SegmentText, "\/", "/")

                CaptionText = CaptionText & SegmentText

            Next Match

            CaptionText = CleanTranscriptText(CaptionText)

            If Len(CaptionText) = 0 Then GoTo NextEvent

            StartNewBlock = False

            ' Speaker marker
            If Left$(Trim$(CaptionText), 1) = ">" Then
                StartNewBlock = True
            End If

            ' Large pause
            If PreviousStartMs <> -1 Then

                If (StartMs - PreviousStartMs) > 15000 Then
                    StartNewBlock = True
                End If

            End If

            ' Write previous block
            If StartNewBlock And Len(CurrentBlock) > 0 Then

                Cells(RowNum, 1).Value = BlockStartTime
                Cells(RowNum, 2).Value = _
                    CleanTranscriptText(CurrentBlock)

                RowNum = RowNum + 1

                CurrentBlock = ""

            End If

            ' Start new block
            If Len(CurrentBlock) = 0 Then

                BlockStartTime = _
                    MillisecondsToTime(StartMs)

                If Left$(Trim$(CaptionText), 1) = ">" Then

                    CaptionText = Trim$(CaptionText)

                    If Left$(CaptionText, 1) = ">" Then
                        CaptionText = Trim$(Mid$(CaptionText, 2))
                    End If

                End If

            End If

            ' Append text
            If Len(CurrentBlock) > 0 Then
                CurrentBlock = CurrentBlock & " "
            End If

            CurrentBlock = CurrentBlock & CaptionText

            PreviousStartMs = StartMs

        End If

NextEvent:

    Next EventMatch

    ' Flush final block
    If Len(Trim$(CurrentBlock)) > 0 Then

        Cells(RowNum, 1).Value = BlockStartTime
        Cells(RowNum, 2).Value = _
            CleanTranscriptText(CurrentBlock)

    End If

    Columns("A:B").EntireColumn.AutoFit

    MsgBox "Transcript extraction complete."

End Sub
