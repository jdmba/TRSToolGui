' TRSToolGui — what a cassette program's own bytes say that trs80-tool's "dir" does not.
' Copyright (c) 2026 Ira Goldklang and Claude AI. MIT license (see Help\License.txt).
'
' trs80-tool lists the programs of a CAS or WAV file with their size, kind and speed. Two things it leaves
' out are on the tape itself: a BASIC program's one-character name (the byte after D3 D3 D3, what CSAVE "A"
' wrote and CLOAD "A" looks for), and whether each load block of a SYSTEM program fits its checksum.
' trs80-tool 5.15.0 reports both in "dir --json" (lkesteloot/trs80#247 and #251) and ApplyReported takes them
' from there; with an older trs80-tool they are read here from the program's bytes (Examine).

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

    Private ReadOnly ImageExtensions As String() = {".dmk", ".dsk", ".jv1", ".jv3", ".hfe", ".mfm", ".imd", ".scp", ".hdv", ".hdv1", ".hdv2", ".emu", ".cas", ".wav"}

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
