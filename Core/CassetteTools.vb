' TRSToolGui — what a cassette program's own bytes say that trs80-tool's "dir" does not.
' Copyright (c) 2026 Ira Goldklang and Claude AI. MIT license (see Help\License.txt).
'
' trs80-tool lists the programs of a CAS or WAV file with their size, kind and speed. Two things it leaves
' out are on the tape itself: a BASIC program's one-character name (the byte after D3 D3 D3, what CSAVE "A"
' wrote and CLOAD "A" looks for), and whether each load block of a SYSTEM program fits its checksum.
' trs80-tool 5.15.0 reports both in "dir --json" (lkesteloot/trs80#247 and #251) and ApplyReported takes them
' from there; with an older trs80-tool they are read here from the program's bytes (Examine). trs80-tool
' 5.16.0 also says how far a BASIC program's lines link up (#265); before it BasicStructure follows them here.
'
' A WAV can hold several copies of one program (trs80-tool's track and copy). CompareCopies sets them side by
' side by the SHA-256 "dir" gives: a short dropout can shift every byte after it and leave no bad bit, so a
' copy that differs from the others is the only sign of it.

Option Strict On
Option Explicit On

Imports System.Text

Public Module CassetteTools

    Private Const BasicHeader As Byte = &HD3
    Private Const SystemHeader As Byte = &H55
    Private Const BlockMarker As Byte = &H3C
    Private Const EntryMarker As Byte = &H78

    ''' <summary>The tape name in the program's bytes: six characters for SYSTEM, one for BASIC, "" for anything else.</summary>
    Public Function TapeNameOf(bytes As Byte()) As String
        If bytes Is Nothing Then Return ""
        If bytes.Length >= 4 AndAlso bytes(0) = BasicHeader AndAlso bytes(1) = BasicHeader AndAlso bytes(2) = BasicHeader Then
            Dim c As Byte = bytes(3)
            If c > &H20 AndAlso c < &H7F Then Return ChrW(c).ToString()
            Return ""
        End If
        If bytes.Length >= 7 AndAlso bytes(0) = SystemHeader Then
            Dim sb As New StringBuilder()
            For i As Integer = 1 To 6
                Dim c As Byte = bytes(i)
                If c < &H20 OrElse c >= &H7F Then Return ""
                sb.Append(ChrW(c))
            Next
            Return sb.ToString().Trim()
        End If
        Return ""
    End Function

    ''' <summary>
    ''' Walk a SYSTEM program's load blocks (3Ch, length, address, data, checksum) up to its entry record (78h).
    ''' The checksum is the low byte of the two address bytes plus the data. Returns False when the bytes are not
    ''' a SYSTEM program.
    ''' </summary>
    Public Function SystemChecksums(bytes As Byte(), ByRef blocks As Integer, ByRef bad As Integer) As Boolean
        blocks = 0 : bad = 0
        If bytes Is Nothing OrElse bytes.Length < 8 OrElse bytes(0) <> SystemHeader Then Return False
        Dim pos As Integer = 7
        While pos < bytes.Length AndAlso bytes(pos) = BlockMarker
            If pos + 3 >= bytes.Length Then Exit While
            Dim length As Integer = bytes(pos + 1)
            If length = 0 Then length = 256
            Dim sum As Integer = CInt(bytes(pos + 2)) + CInt(bytes(pos + 3))
            Dim dataStart As Integer = pos + 4
            If dataStart + length >= bytes.Length Then Exit While      ' cut short: no checksum byte to compare
            For i As Integer = 0 To length - 1
                sum += bytes(dataStart + i)
            Next
            blocks += 1
            If CByte(sum And &HFF) <> bytes(dataStart + length) Then bad += 1
            pos = dataStart + length + 1
        End While
        Return True
    End Function

    ''' <summary>
    ''' Take a tape program's name and checksum counts as trs80-tool 5.15.0 reports them. The tool then also puts
    ''' its own wording of a bad checksum in the file's "warning", which the caller shows; a BASIC program's
    ''' name goes on the description the way the tool writes a SYSTEM program's.
    ''' </summary>
    Public Sub ApplyReported(f As DiskFile, name As String, blocks As Integer?, badChecksums As Integer?)
        If Not String.IsNullOrEmpty(name) Then
            f.TapeName = name
            If String.Equals(f.ContentType, "basicProgram", StringComparison.Ordinal) AndAlso Not f.Description.EndsWith(")", StringComparison.Ordinal) Then
                f.Description &= " (" & name & ")"
            End If
        End If
        If blocks.HasValue Then f.ChecksumBlocks = blocks.Value
        If badChecksums.HasValue Then f.BadChecksums = badChecksums.Value
    End Sub

    ''' <summary>Fill a tape program's name and checksum counts from its bytes, and say both where the list shows them (trs80-tool before 5.15.0).</summary>
    Public Sub Examine(f As DiskFile, bytes As Byte())
        f.TapeName = TapeNameOf(bytes)
        ' trs80-tool already puts a SYSTEM or EDTASM name in the description ("System program (NAME)"); a BASIC
        ' program's is added the same way.
        If f.TapeName.Length > 0 AndAlso String.Equals(f.ContentType, "basicProgram", StringComparison.Ordinal) AndAlso Not f.Description.EndsWith(")", StringComparison.Ordinal) Then
            f.Description &= " (" & f.TapeName & ")"
        End If
        Dim blocks As Integer, bad As Integer
        If SystemChecksums(bytes, blocks, bad) Then
            f.ChecksumBlocks = blocks
            f.BadChecksums = bad
            If bad > 0 AndAlso f.DecodeError.Length = 0 Then
                f.DecodeError = UiText.T("cassette.badchecksums", bad.ToString(Globalization.CultureInfo.InvariantCulture), blocks.ToString(Globalization.CultureInfo.InvariantCulture))
            End If
        End If
    End Sub

    ''' <summary>
    ''' A BASIC tape has no checksum, so the only test of how it was read is the program's own structure. CSAVE
    ''' writes each line with the address the next line had in memory. A line ends at
    ''' its first zero byte, which is how BASIC itself finds the lines when it rebuilds the addresses after CLOAD.
    ''' The address the first line had is not on the tape, so the first line's own pointer sets it and every
    ''' later line must agree. Returns False when the bytes can't be tested (not a tokenized BASIC program, no
    ''' lines, or the FFFF placeholder pointers a converter writes); otherwise lines is how many lines link to
    ''' the next from the start, and good whether they reach the 00 00 that ends the program.
    ''' </summary>
    Public Function BasicStructure(bytes As Byte(), ByRef lines As Integer, ByRef good As Boolean) As Boolean
        lines = 0 : good = False
        If bytes Is Nothing OrElse bytes.Length < 6 Then Return False
        Dim pos As Integer
        If bytes(0) = BasicHeader AndAlso bytes(1) = BasicHeader AndAlso bytes(2) = BasicHeader Then
            pos = 4
        ElseIf bytes(0) = &HFF Then
            pos = 1
        Else
            Return False
        End If
        If pos + 1 >= bytes.Length Then Return False
        Dim first As Integer = bytes(pos) Or (CInt(bytes(pos + 1)) << 8)
        If first = 0 OrElse first = &HFFFF Then Return False

        Dim haveBase As Boolean = False
        Dim base As Integer = 0
        While pos + 1 < bytes.Length
            Dim ptr As Integer = bytes(pos) Or (CInt(bytes(pos + 1)) << 8)
            If ptr = 0 Then
                good = True
                Return True
            End If
            If pos + 4 >= bytes.Length Then Exit While
            Dim lineEnd As Integer = Array.IndexOf(bytes, CByte(0), pos + 4)
            ' The line, or what follows it, is missing. Line numbers are not tested: of Ira's 904 BASIC tape
            ' programs, several were sold with numbers out of order or repeated (CLOAD 49 and 43).
            If lineEnd < 0 OrElse lineEnd + 2 >= bytes.Length Then Exit While
            Dim nextPos As Integer = lineEnd + 1
            If Not haveBase Then
                base = ptr - nextPos
                haveBase = True
            ElseIf ptr - base <> nextPos Then
                Exit While
            End If
            lines += 1
            pos = nextPos
        End While
        Return True
    End Function

    ''' <summary>Put the result of BasicStructure on a BASIC tape program: the counts for the Attributes column and, when it is bad and nothing else is said, the note in Kind.</summary>
    Public Sub ExamineBasic(f As DiskFile, bytes As Byte())
        If Not String.Equals(f.ContentType, "basicProgram", StringComparison.Ordinal) Then Return
        Dim lines As Integer, good As Boolean
        If Not BasicStructure(bytes, lines, good) Then Return
        f.BasicChecked = True
        f.BasicLines = lines
        f.BasicGood = good
        If Not good AndAlso f.DecodeError.Length = 0 Then
            f.DecodeError = UiText.T("cassette.basic.fault", lines.ToString(Globalization.CultureInfo.InvariantCulture))
        End If
    End Sub

    ''' <summary>True when nothing is known against the way this tape program was read: no error or warning, no bad bit, no failed checksum.</summary>
    Private Function ReadClean(f As DiskFile) As Boolean
        Return f.DecodeError.Length = 0 AndAlso f.BadChecksums = 0 AndAlso f.CassetteBadBitsInProgram = 0 AndAlso Not (f.BasicChecked AndAlso Not f.BasicGood)
    End Function

    ''' <summary>
    ''' Compare the copies of each track of a WAV by their SHA-256 and say on each what was found
    ''' (DiskFile.CassetteCopyNote, and DecodeError for a copy that is wrong or in doubt and says nothing yet).
    ''' The good reading of a track is the one two or more copies agree on; failing that, the one copy that
    ''' read clean when every other has a fault. Tracks with one copy, and files without a hash, are left alone.
    ''' </summary>
    Public Sub CompareCopies(files As IEnumerable(Of DiskFile))
        If files Is Nothing Then Return
        Dim tracks As New SortedDictionary(Of Integer, List(Of DiskFile))
        For Each f In files
            f.CassetteCopyNote = ""
            If Not f.CassetteTrack.HasValue OrElse Not f.CassetteCopy.HasValue OrElse f.Sha256.Length = 0 Then Continue For
            Dim list As List(Of DiskFile) = Nothing
            If Not tracks.TryGetValue(f.CassetteTrack.Value, list) Then
                list = New List(Of DiskFile)
                tracks(f.CassetteTrack.Value) = list
            End If
            list.Add(f)
        Next

        For Each copies In tracks.Values
            If copies.Count < 2 Then Continue For
            copies.Sort(Function(a, b) a.CassetteCopy.Value.CompareTo(b.CassetteCopy.Value))

            ' Copies by reading, in tape order.
            Dim readings As New List(Of List(Of DiskFile))
            For Each f In copies
                Dim group As List(Of DiskFile) = readings.Find(Function(g) String.Equals(g(0).Sha256, f.Sha256, StringComparison.OrdinalIgnoreCase))
                If group Is Nothing Then
                    group = New List(Of DiskFile)
                    readings.Add(group)
                End If
                group.Add(f)
            Next

            If readings.Count = 1 Then
                For i As Integer = 1 To copies.Count - 1
                    copies(i).CassetteCopyNote = UiText.T("cassette.copy.same", CopyNumber(copies(0)))
                Next
                Continue For
            End If

            ' The good reading: the largest group of two or more, if no other group is as large; else the only
            ' reading that came off the tape clean.
            Dim good As List(Of DiskFile) = Nothing
            Dim largest As Integer = readings.Max(Function(g) g.Count)
            If largest >= 2 AndAlso readings.FindAll(Function(g) g.Count = largest).Count = 1 Then
                good = readings.Find(Function(g) g.Count = largest)
            ElseIf largest < 2 Then
                Dim clean As List(Of List(Of DiskFile)) = readings.FindAll(Function(g) ReadClean(g(0)))
                If clean.Count = 1 Then good = clean(0)
            End If

            For Each group In readings
                For i As Integer = 0 To group.Count - 1
                    Dim f As DiskFile = group(i)
                    If group Is good Then
                        f.CassetteCopyNote = If(i = 0, UiText.T("cassette.copy.good"), UiText.T("cassette.copy.same", CopyNumber(group(0))))
                    ElseIf good IsNot Nothing Then
                        f.CassetteCopyNote = UiText.T("cassette.copy.differs", CopyNumber(good(0)))
                        If f.DecodeError.Length = 0 Then f.DecodeError = UiText.T("cassette.copy.misread", CopyNumber(good(0)))
                    Else
                        Dim other As DiskFile = copies.Find(Function(x) x IsNot f AndAlso Not String.Equals(x.Sha256, f.Sha256, StringComparison.OrdinalIgnoreCase))
                        f.CassetteCopyNote = UiText.T("cassette.copy.differs", CopyNumber(other))
                    End If
                Next
            Next

            ' No good reading: say so on each copy that says nothing yet. Done after the notes, so that a
            ' copy's own silence still counted as a clean read above.
            If good Is Nothing Then
                For Each f In copies
                    If f.DecodeError.Length = 0 Then f.DecodeError = UiText.T("cassette.copy.unsure")
                Next
            End If
        Next
    End Sub

    Private Function CopyNumber(f As DiskFile) As String
        Return f.CassetteCopy.Value.ToString(Globalization.CultureInfo.InvariantCulture)
    End Function

    ' .arc, .ark, .lbr and .lqr are archives, which trs80-tool 6.2.0 opens like an image. A squeezed file has no
    ' extension of its own (its middle letter is a Q), so one of those is opened through File > Open.
    Private ReadOnly ImageExtensions As String() = {".dmk", ".dsk", ".jv1", ".jv3", ".hfe", ".mfm", ".imd", ".scp", ".hdv", ".hdv1", ".hdv2", ".emu", ".cas", ".wav", ".arc", ".ark", ".lbr", ".lqr"}

    ''' <summary>True for a CAS or WAV file, gzipped or not, going by its name.</summary>
    Public Function IsTapeFile(filePath As String) As Boolean
        Dim ext As String = HostFiles.ImageExtension(filePath)
        Return ext = ".cas" OrElse ext = ".wav"
    End Function

    ''' <summary>True for a file whose name is that of an image this program opens: a floppy, a hard disk or a cassette.</summary>
    Public Function IsImageFile(filePath As String) As Boolean
        Return Array.IndexOf(ImageExtensions, HostFiles.ImageExtension(filePath)) >= 0
    End Function

    ''' <summary>
    ''' The words for "trs80-tool run" with a cassette. A CAS file holding one program is run as the program;
    ''' anything else (several programs, or a WAV, which "run" refuses as a program) goes in the cassette player
    ''' with --mount, for CLOAD or SYSTEM to read. With no tape: the bare machine.
    ''' </summary>
    Public Function RunWords(model As Integer, tapePath As String, runAsProgram As Boolean) As List(Of String)
        Dim m As String = model.ToString(Globalization.CultureInfo.InvariantCulture)
        If String.IsNullOrEmpty(tapePath) Then Return New List(Of String) From {"run", "--model", m}
        If runAsProgram Then Return New List(Of String) From {"run", tapePath, "--model", m}
        Return New List(Of String) From {"run", "--model", m, "--mount", tapePath}
    End Function

    ''' <summary>True when the open cassette can be handed to "run" as a program: a CAS file with exactly one program.</summary>
    Public Function RunsAsProgram(tape As DiskImage) As Boolean
        Return tape IsNot Nothing AndAlso tape.IsCassette AndAlso tape.ImageFormat = "CAS" AndAlso tape.AllFiles.Count = 1
    End Function

End Module
