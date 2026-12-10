' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  MultiAttrib.vb — attributes for several files at once.
'
'  With more than one file selected, Properties shows what the files have in
'  common and changes it on all of them. This module is the part of that with
'  no window in it: what the selected files share, and the "disk attrib"
'  commands that bring every file to what was chosen. A file that already has
'  what was chosen is left out of the command, so nothing is asked of
'  trs80-tool that is not a change.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Text.RegularExpressions

Public Module MultiAttrib

    ''' <summary>Protection level names by level number 0..7, in the two vocabularies trs80-tool prints.</summary>
    Public ReadOnly LdosNames As String() = {"FULL", "KILL", "RENAME", "UNUSED", "WRITE", "READ", "EXEC", "NO_ACCESS"}
    Public ReadOnly Trsdos6Names As String() = {"FULL", "REMOVE", "RENAME", "WRITE", "UPDATE", "READ", "EXEC", "NO_ACCESS"}

    ''' <summary>The most file names one "attrib" command is given; a longer selection is split into several commands of one run.</summary>
    Public Const NamesPerCommand As Integer = 40

    ''' <summary>What a flag is on every one of the files: True, False, or Nothing when the files differ (or there are none).</summary>
    Public Function Common(files As IEnumerable(Of DiskFile), flag As Func(Of DiskFile, Boolean)) As Boolean?
        Dim anyOn As Boolean = False
        Dim anyOff As Boolean = False
        For Each f In files
            If flag(f) Then anyOn = True Else anyOff = True
        Next
        If anyOn = anyOff Then Return Nothing
        Return anyOn
    End Function

    ''' <summary>
    ''' The level names of the disk's DOS: REMOVE / WRITE / UPDATE for levels 1 / 3 / 4 (TRSDOS 6 and the
    ''' Model III TRSDOS line) or KILL / unused / WRITE (the Model I TRSDOS and LDOS 5 line). A name
    ''' trs80-tool printed for one of the files decides when only one vocabulary has it.
    ''' </summary>
    Public Function ProtectNames(dosName As String, files As IEnumerable(Of DiskFile)) As String()
        Return ProtectNames(dosName, files, Nothing)
    End Function

    ''' <summary>
    ''' The same, for an open disk: the eight names trs80-tool gives for the disk's DOS when it gives them
    ''' (5.7.0 and later), and the rule above on an older tool.
    ''' </summary>
    Public Function ProtectNames(disk As DiskImage, files As IEnumerable(Of DiskFile)) As String()
        Return ProtectNames(disk.DosName, files, disk.ProtectionNames)
    End Function

    Private Function ProtectNames(dosName As String, files As IEnumerable(Of DiskFile), fromTool As String()) As String()
        If fromTool IsNot Nothing AndAlso fromTool.Length = 8 Then Return fromTool
        For Each f In files
            Dim p As String = f.Protection.Trim().ToUpperInvariant()
            If p = "KILL" OrElse p = "UNUSED" Then Return LdosNames
            If p = "REMOVE" OrElse p = "UPDATE" Then Return Trsdos6Names
        Next
        Dim d As String = If(dosName, "")
        If Regex.IsMatch(d, "^(TRSDOS|LS-DOS) 6\.") Then Return Trsdos6Names
        If Regex.IsMatch(d, "^TRSDOS (1\.|2\.7|2\.8)") Then Return Trsdos6Names
        If Regex.IsMatch(d, "^(SuperDOS|DOS500|RAPIDOS)\b", RegexOptions.IgnoreCase) Then Return Trsdos6Names
        Return LdosNames
    End Function

    ''' <summary>A file's level 0..7 from trs80-tool's protection string, or -1 when it can't be read.</summary>
    Public Function LevelOf(f As DiskFile, names As String()) As Integer
        Dim p As String = f.Protection.Trim().ToUpperInvariant()
        For i As Integer = 0 To names.Length - 1
            If names(i) = p Then Return i
        Next
        ' A name from another vocabulary (not expected) or a plain number.
        For Each other In New String()() {LdosNames, Trsdos6Names}
            For i As Integer = 0 To other.Length - 1
                If other(i) = p Then Return i
            Next
        Next
        Dim n As Integer
        If Integer.TryParse(p, NumberStyles.Integer, CultureInfo.InvariantCulture, n) AndAlso n >= 0 AndAlso n <= 7 Then Return n
        Return -1
    End Function

    ''' <summary>The level every one of the files has, or -1 when they differ or one can't be read.</summary>
    Public Function CommonLevel(files As IEnumerable(Of DiskFile), names As String()) As Integer
        Dim level As Integer = -2
        For Each f In files
            Dim l As Integer = LevelOf(f, names)
            If l < 0 Then Return -1
            If level = -2 Then level = l
            If l <> level Then Return -1
        Next
        Return If(level = -2, -1, level)
    End Function

    ''' <summary>
    ''' The "attrib" option words that bring one file of a TRSDOS-family disk to what was chosen. Nothing for
    ''' invisible or systemFile, or a level of -1, leaves that attribute as the file has it.
    ''' </summary>
    Public Function TrsdosWords(f As DiskFile, invisible As Boolean?, systemFile As Boolean?, level As Integer, names As String()) As List(Of String)
        Dim w As New List(Of String)
        If invisible.HasValue AndAlso invisible.Value <> f.Hidden Then w.Add(If(invisible.Value, "--invisible", "--visible"))
        If systemFile.HasValue AndAlso systemFile.Value <> f.IsSystem Then w.Add(If(systemFile.Value, "--system", "--no-system"))
        If level >= 0 AndAlso level <= 7 AndAlso level <> LevelOf(f, names) Then
            w.Add("--protect") : w.Add(level.ToString(CultureInfo.InvariantCulture))
        End If
        Return w
    End Function

    ''' <summary>The same for a CP/M file's two attributes, R/O and SYS.</summary>
    Public Function CpmWords(f As DiskFile, readOnlyWanted As Boolean?, sysWanted As Boolean?) As List(Of String)
        Return f.CpmAttribWords(If(readOnlyWanted.HasValue, readOnlyWanted.Value, f.CpmReadOnly), If(sysWanted.HasValue, sysWanted.Value, f.CpmSys))
    End Function

    ''' <summary>
    ''' The commands of one "disk" run that change every file: files that need the same option words share an
    ''' "attrib NAME NAME ... words" command, and a file that needs none is in no command. Empty when nothing changes.
    ''' </summary>
    Public Function Commands(files As IEnumerable(Of DiskFile), wordsFor As Func(Of DiskFile, List(Of String))) As List(Of IEnumerable(Of String))
        Dim order As New List(Of String)
        Dim groups As New Dictionary(Of String, List(Of String))(StringComparer.Ordinal)
        Dim wordsOf As New Dictionary(Of String, List(Of String))(StringComparer.Ordinal)
        For Each f In files
            Dim w As List(Of String) = wordsFor(f)
            If w Is Nothing OrElse w.Count = 0 Then Continue For
            Dim key As String = String.Join(" ", w)
            If Not groups.ContainsKey(key) Then
                groups(key) = New List(Of String)
                wordsOf(key) = w
                order.Add(key)
            End If
            groups(key).Add(f.TrsName)
        Next
        Dim result As New List(Of IEnumerable(Of String))
        For Each key In order
            Dim names As List(Of String) = groups(key)
            For start As Integer = 0 To names.Count - 1 Step NamesPerCommand
                Dim cmd As New List(Of String) From {"attrib"}
                cmd.AddRange(names.GetRange(start, Math.Min(NamesPerCommand, names.Count - start)))
                cmd.AddRange(wordsOf(key))
                result.Add(cmd)
            Next
        Next
        Return result
    End Function

End Module
