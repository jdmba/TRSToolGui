' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  PasswordDisplay.vb — the text TRSToolGui shows for a file's password
'  fields and for a disk's master password.
'
'  A TRSDOS-family disk does not keep the password itself. It keeps a 16-bit
'  value worked out from the password, and the DOS lets you at the file when
'  what you type works out to the same value. The value is only 16 bits, so a
'  great many 8-character passwords land on each one and the real password
'  can't be told from the value alone. What this module gives back instead is
'  a short string in the form every TRS-80 password takes (a letter, then
'  letters or digits: the DOS's filespec parser rejects a password that does
'  not start with a letter, so a worked-out key must start with one too) that
'  works out to the
'  same value — a key the DOS opens the file with, shown in place of the bare
'  value. Values the community already knows by name are shown as those names:
'  the blank value means no password, the Tandy default works out from
'  "PASSWORD", and a table of other known passwords (SYSTEM, BACKUP, the LDOS
'  master and the like) is checked first, so a value one of them reaches shows
'  that real password instead of a worked-out key; only a value none reach
'  goes to the search.
'
'  Three DOS families work the value out three ways (see "Password hashes" in
'  the Disk Format Reference): Model III TRSDOS 1.3 one way, TRSDOS 2.7DD,
'  2.7SD, 2.8DD and 2.8 another, and every other TRSDOS-family DOS (LDOS,
'  TRSDOS 6, LS-DOS, NEWDOS/80, NEWDOS/86 and /90, DOSPLUS, MultiDOS, VTOS,
'  UltraDOS, Model I TRSDOS 2.x) the first and oldest way. The family is
'  taken from the DOS's name. Each way is checked against Tandy's own values:
'  no password and "PASSWORD" come out to the pair the real disks hold.
'
'  The strings that work out to each value are found once per family, the
'  first time one is needed, and kept for the rest of the run, so later files
'  are instant. Nothing is read or written on disk; this works only from the
'  value the directory already holds.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Text

''' <summary>What TRSToolGui shows for one password value.</summary>
Public Class PasswordInfo
    ''' <summary>False when the value means "no password" (the blank value), so nothing need be shown.</summary>
    Public ReadOnly Property HasPassword As Boolean
    ''' <summary>The letters and digits that open the file, or "PASSWORD", or "" when there is none or none was found.</summary>
    Public ReadOnly Property Password As String
    ''' <summary>True when Password is the real one the community knows (the Tandy default); False when it is a worked-out key.</summary>
    Public ReadOnly Property IsKnown As Boolean
    ''' <summary>The 16-bit value as stored.</summary>
    Public ReadOnly Property Value As Integer
    ''' <summary>A short note for the verbose views, or "". Says a worked-out key opens the file, or that nothing does.</summary>
    Public ReadOnly Property Note As String

    Friend Sub New(hasPassword As Boolean, password As String, isKnown As Boolean, value As Integer, note As String)
        _HasPassword = hasPassword
        _Password = If(password, "")
        _IsKnown = isKnown
        _Value = value
        _Note = If(note, "")
    End Sub

    ''' <summary>Just the string, for a column or a tight space: "Q7", "PASSWORD", or "".</summary>
    Public ReadOnly Property ShortText As String
        Get
            Return _Password
        End Get
    End Property

    ''' <summary>The string with its note in brackets, for a roomy view: 'Q7 (opens the file; the real one worked out the same)'.</summary>
    Public ReadOnly Property LongText As String
        Get
            If _Password.Length = 0 Then Return If(_Note.Length > 0, _Note, "")
            Return If(_Note.Length > 0, _Password & " (" & _Note & ")", _Password)
        End Get
    End Property
End Class

Public Module PasswordDisplay

    ''' <summary>How a DOS family works a password out to its 16-bit value.</summary>
    Private Enum Scheme
        ''' <summary>LDOS, TRSDOS 6, LS-DOS, NEWDOS, DOSPLUS, MultiDOS, VTOS, Model I TRSDOS 2.x — the oldest way.</summary>
        Xor23
        ''' <summary>Model III TRSDOS 1.3.</summary>
        Sub13
        ''' <summary>TRSDOS 2.7DD, 2.7SD, 2.8DD and 2.8.</summary>
        Var27
    End Enum

    Private Const Alphabet As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    ''' <summary>Letters A-Z stand first in Alphabet; a password's first character must be one, so the key search
    ''' draws its first character from these and the rest from the whole of Alphabet.</summary>
    Private Const FirstChars As Integer = 26
    ''' <summary>Every value a password can reach is reached with four such characters (a letter, then letters or
    ''' digits); only the lock value 0000 is not. Checked in the container for all three families.</summary>
    Private Const MaxKeyLength As Integer = 4

    ' The value Tandy's FORMAT and ATTRIB leave when there is no password, and the value "PASSWORD" works out to,
    ' for each family. These come out of the three routines below for an empty password and for "PASSWORD", and
    ' they are the pairs the real disks hold (Disk Format Reference, "Password hashes").
    Private ReadOnly BlankValue As Dictionary(Of Scheme, Integer) = New Dictionary(Of Scheme, Integer) From {
        {Scheme.Xor23, &H4296}, {Scheme.Sub13, &H5CEF}, {Scheme.Var27, &H40CD}}
    Private ReadOnly PasswordValue As Dictionary(Of Scheme, Integer) = New Dictionary(Of Scheme, Integer) From {
        {Scheme.Xor23, &H42E0}, {Scheme.Sub13, &H8FD3}, {Scheme.Var27, &HCC13}}

    ' Worked out once per family and kept: value -> the shortest string of allowed characters that reaches it.
    Private ReadOnly _keys As New Dictionary(Of Scheme, Dictionary(Of Integer, String))
    Private ReadOnly _lock As New Object()

    ' Passwords the community already knows. When a stored value works out from one of these, that real
    ' password is shown in place of a found key. Checked first; the search runs only for a value none reach.
    ' Listed first wins where two reach the same value (LDOSOKVS and RS0LT0FF both reach 4413H on LDOS-family
    ' disks, so LDOSOKVS, listed first, is the one shown). The tail from "RRW3" on was found by a review of the
    ' publication corpus (Dec 2026): real/official passwords first so they win a shared value (RRW3 = LDOS /CMD
    ' system files, PDS = Misosys, MMS = Maxi Manager II, F3GUM = TRSDOS 3.0 master), then real login words,
    ' then the example passwords manuals use to show the feature.
    Private ReadOnly KnownPasswords As String() = New String() {
        "BACKUP", "BASIC", "CCC", "DLSD", "DRIVER", "FILTER", "FORMAT", "GSLTD", "HELP",
        "LDOSOKVS", "LSIDOS", "PASSWORD", "RS0LT0FF", "RVCOOK", "SYSTEM", "SYSTEM6",
        "UTILITY", "WOLVES", "XNTR",
        "SECRET", "RADIO", "SHACK", "DOS", "ACCESS", "UPDATE", "PRIVATE",
        "RRW3", "PDS", "PDSOFT", "MMS", "XANTH", "F3GUM",
        "GUEST", "SYSOP", "MUSTER", "CIVIL", "ATOM", "KNIGHT", "BILLY", "AHUBBS", "HAYES", "TELPAC",
        "VALLEY", "PALOOKA", "MYFIL", "NOWAY", "JOHNQDOE", "JERRY", "NEWPSWD", "PAPA", "DRAGON",
        "APEMAN", "BOSSMAN", "EAGLE", "BLUEJAY", "ABCDE", "FARKLE", "HARRY", "MIKE", "ASHER",
        "BEGONIAS", "SPORES", "DEADBEAT", "MYPW", "DOGGY", "CHEKSPEL", "XYZ", "FOO", "ABAB"}
    ' Built once per family and kept: value -> the known password that reaches it.
    Private ReadOnly _known As New Dictionary(Of Scheme, Dictionary(Of Integer, String))

    ' ------------------------------------------------------------------ the three routines

    ''' <summary>The 16-bit value a password works out to, by the family's rule. The password is padded to 8 spaces.</summary>
    Private Function ValueOf(scheme As Scheme, pw As Byte()) As Integer
        Dim hi As Integer = &HFF
        Dim lo As Integer = &HFF
        For i As Integer = pw.Length - 1 To 0 Step -1
            Dim c As Integer = pw(i)
            Dim t As Integer = lo Xor ((lo And 7) << 5)
            Select Case scheme
                Case Scheme.Xor23
                    Dim nhi As Integer = (t Xor (t >> 4) Xor c) And &HFF
                    Dim nlo As Integer = (((t << 4) And &HFF) Xor (t >> 3) Xor hi) And &HFF
                    hi = nhi : lo = nlo
                Case Scheme.Sub13
                    Dim x As Integer = ((t - ((c << 8) Or hi)) * 4) And &HFFFF
                    Dim nhi As Integer = (t Xor (x >> 8) Xor c) And &HFF
                    Dim nlo As Integer = ((x And &HFF) Xor (((x * 2) And &HFFFF) >> 8) Xor hi) And &HFF
                    hi = nhi : lo = nlo
                Case Else   ' Var27
                    Dim x As Integer = ((t - ((c << 8) Or hi)) * 4) And &HFFFF
                    Dim nhi As Integer = (t Xor (x >> 8) Xor c) And &HFF
                    Dim y As Integer = (x * 2 + ((nhi << 8) Or hi)) And &HFFFF
                    Dim nlo As Integer = ((x And &HFF) Xor (y >> 8) Xor hi) And &HFF
                    hi = nhi : lo = nlo
            End Select
        Next
        Dim v As Integer = (hi << 8) Or lo
        If scheme = Scheme.Var27 AndAlso v = 0 Then v = 1
        Return v
    End Function

    ''' <summary>
    ''' Fill the family's value -> shortest key table, shortest keys first so the simplest key for each value wins.
    ''' Each key starts with a letter, as a real TRS-80 password must; four such characters reach every value but
    ''' the lock value 0000, which no password reaches. Built once.
    ''' </summary>
    Private Function KeyTable(scheme As Scheme) As Dictionary(Of Integer, String)
        SyncLock _lock
            Dim table As Dictionary(Of Integer, String) = Nothing
            If _keys.TryGetValue(scheme, table) Then Return table
            table = New Dictionary(Of Integer, String)(65536)
            Dim alpha As Byte() = Encoding.ASCII.GetBytes(Alphabet)
            Dim n As Integer = alpha.Length
            Dim pw(7) As Byte
            For i As Integer = 0 To 7 : pw(i) = CByte(AscW(" "c)) : Next
            For length As Integer = 1 To MaxKeyLength
                Dim digits(length - 1) As Integer
                Do
                    For i As Integer = 0 To length - 1 : pw(i) = alpha(digits(i)) : Next
                    Dim v As Integer = ValueOf(scheme, pw)
                    If Not table.ContainsKey(v) Then table(v) = Encoding.ASCII.GetString(pw, 0, length)
                    ' Odometer over the allowed characters. The first character is a letter (FirstChars of
                    ' them), the rest any of the n; Alphabet lists the letters first, so index 0..FirstChars-1
                    ' in the first place is A-Z.
                    Dim pos As Integer = length - 1
                    Do While pos >= 0
                        Dim radix As Integer = If(pos = 0, FirstChars, n)
                        digits(pos) += 1
                        If digits(pos) < radix Then Exit Do
                        digits(pos) = 0
                        pos -= 1
                    Loop
                    If pos < 0 Then Exit Do
                Loop
                If table.Count = 65536 Then Exit For
            Next
            _keys(scheme) = table
            Return table
        End SyncLock
    End Function

    ''' <summary>Build the family's value -> known-password table once: each known password worked out to its
    ''' value by this family's rule, first one listed kept where two share a value.</summary>
    Private Function KnownTable(scheme As Scheme) As Dictionary(Of Integer, String)
        SyncLock _lock
            Dim table As Dictionary(Of Integer, String) = Nothing
            If _known.TryGetValue(scheme, table) Then Return table
            table = New Dictionary(Of Integer, String)()
            Dim pw(7) As Byte
            For Each word As String In KnownPasswords
                For i As Integer = 0 To 7 : pw(i) = CByte(AscW(" "c)) : Next
                For i As Integer = 0 To word.Length - 1 : pw(i) = CByte(AscW(word(i))) : Next
                Dim v As Integer = ValueOf(scheme, pw)
                If Not table.ContainsKey(v) Then table(v) = word
            Next
            _known(scheme) = table
            Return table
        End SyncLock
    End Function

    ' ------------------------------------------------------------------ what each family is called

    ''' <summary>The family of the named DOS, or Nothing when it isn't one whose passwords this module reads.</summary>
    Private Function SchemeFor(dosName As String) As Scheme?
        If String.IsNullOrEmpty(dosName) Then Return Scheme.Xor23
        Dim d As String = dosName.Trim().ToUpperInvariant()
        If d.StartsWith("TRSDOS 1.", StringComparison.Ordinal) Then Return Scheme.Sub13
        If d.StartsWith("TRSDOS 2.7", StringComparison.Ordinal) OrElse d.StartsWith("TRSDOS 2.8", StringComparison.Ordinal) Then Return Scheme.Var27
        ' CP/M, UCSD Pascal and the rest don't keep these passwords; everything TRSDOS-family uses the oldest rule.
        If d.Contains("CP/M") OrElse d.Contains("PASCAL") OrElse d.Contains("XENIX") OrElse d.Contains("MICRODOS") OrElse d.Contains("MNFS") Then Return Nothing
        Return Scheme.Xor23
    End Function

    ' ------------------------------------------------------------------ the public calls

    ''' <summary>
    ''' What to show for one stored password value on a disk whose DOS is named. The value comes straight from the
    ''' directory (update or access password, or the GAT's master password). A value this module can't place
    ''' (an unknown DOS, or the lock value 0000) comes back with HasPassword True and no key, with a note.
    ''' </summary>
    Public Function Describe(value As Integer, dosName As String) As PasswordInfo
        value = value And &HFFFF
        Dim scheme As Scheme? = SchemeFor(dosName)
        If Not scheme.HasValue Then
            ' Not a TRSDOS-family disk: it has none of these passwords.
            Return New PasswordInfo(False, "", False, value, "")
        End If
        Dim s As Scheme = scheme.Value
        If value = BlankValue(s) Then
            Return New PasswordInfo(False, "", False, value, "")
        End If
        If value = PasswordValue(s) Then
            Return New PasswordInfo(True, "PASSWORD", True, value, "")
        End If
        Dim knownWord As String = Nothing
        If KnownTable(s).TryGetValue(value, knownWord) Then
            ' A password the community knows works out to this value; show the real password.
            Return New PasswordInfo(True, knownWord, True, value, "")
        End If
        If value = 0 Then
            ' Tandy's lock: no password works out to 0000, so nothing opens the file this way.
            Return New PasswordInfo(True, "", False, value, "no password opens it (0000)")
        End If
        Dim table As Dictionary(Of Integer, String) = KeyTable(s)
        Dim key As String = Nothing
        If table.TryGetValue(value, key) Then
            Return New PasswordInfo(True, key, False, value, "opens the file; the real one worked out the same")
        End If
        Return New PasswordInfo(True, "", False, value, "set (no short key found)")
    End Function

    ''' <summary>
    ''' The text for a file's password column in the main list. On a TRSDOS-family disk: "(none)" when the
    ''' file has no password; the two passwords labelled A (access) and U (update) otherwise, as "A/U=KEY"
    ''' when both are set to the same value, "A=KEY/U=KEY" when they differ, and "A=KEY" or "U=KEY" when only
    ''' one is set. A disk that keeps a time stamp where the access password goes has only the update
    ''' password, shown as "U=KEY". A disk that keeps none of these passwords (CP/M, MNFS) gives "".
    ''' </summary>
    Public Function ColumnText(file As DiskFile, disk As DiskImage) As String
        If file Is Nothing OrElse disk Is Nothing OrElse Not file.IsTrsdosEntry Then Return ""
        Dim dosName As String = disk.DosName

        Dim upd As PasswordInfo = Nothing
        If file.UpdatePasswordHash.HasValue Then upd = Describe(file.UpdatePasswordHash.Value, dosName)

        Dim acc As PasswordInfo = Nothing
        If file.AccessPasswordHash.HasValue AndAlso Not file.TimeStampsReplaceAccessPassword Then
            acc = Describe(file.AccessPasswordHash.Value, dosName)
        End If

        Dim accApplies As Boolean = file.AccessPasswordHash.HasValue AndAlso Not file.TimeStampsReplaceAccessPassword
        Dim updSet As Boolean = upd IsNot Nothing AndAlso upd.HasPassword
        Dim accSet As Boolean = acc IsNot Nothing AndAlso acc.HasPassword

        ' A disk that keeps a time stamp where the access password goes has only the update password.
        If Not accApplies Then
            If updSet Then Return "U=" & ShownKey(upd)
            Return "(none)"
        End If

        If updSet AndAlso accSet Then
            If String.Equals(upd.ShortText, acc.ShortText, StringComparison.Ordinal) Then
                Return "A/U=" & ShownKey(upd)
            End If
            Return "A=" & ShownKey(acc) & "/U=" & ShownKey(upd)
        End If
        If accSet Then Return "A=" & ShownKey(acc)
        If updSet Then Return "U=" & ShownKey(upd)
        Return "(none)"
    End Function

    Private Function ShownKey(info As PasswordInfo) As String
        If info.ShortText.Length > 0 Then Return info.ShortText
        Return "(locked)"       ' a value no password opens (0000)
    End Function

End Module
