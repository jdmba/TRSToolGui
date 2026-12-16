' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  DirectoryDecoder.vb — the "Directory" view of the file viewer: the bytes
'  of DIR/SYS (the GAT sector, the HIT sector and the 32-byte entries) as a
'  hex dump in which every field has its own colour, with a line under it,
'  in the same colour, saying what the field holds. It reads the bytes the
'  viewer already has and asks trs80-tool for nothing. The result is a list
'  of lines made of styled runs, so the Windows Forms viewer and the
'  Eto.Forms viewer draw the same thing; ToText and ToRtf turn it into plain
'  text and into RTF.
'
'  The layout is the TRSDOS 2.3 family's, which LDOS, TRSDOS 6, LS-DOS,
'  NEWDOS/80, DOSPLUS, MultiDOS and VTOS all keep, with differences in bytes
'  1, 2 and 16 to 19 of an entry that depend on the DOS. Which reading
'  applies is chosen from the rule set trs80-tool names for the disk and,
'  failing that, from the DOS's name. Sources: TRSDOS 2.3 Decoded, the LDOS
'  5.1 manual, The Programmer's Guide to TRSDOS Version 6, the Model 4
'  Technical Reference, the NEWDOS/80 2.0 manual, and trs80-tool's own
'  decoder for the MultiDOS, NEWDOS/86 and time stamp forms.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Text

''' <summary>How a run of the directory view is drawn. C1 to C11 are the field colours.</summary>
Public Enum DirStyle
    Plain = 0
    Heading
    Faint
    Note
    Warn
    C1
    C2
    C3
    C4
    C5
    C6
    C7
    C8
    C9
    C10
    C11
End Enum

''' <summary>One run of text in one style.</summary>
Public Structure DirSpan
    Public Text As String
    Public Style As DirStyle
    Public Sub New(text As String, style As DirStyle)
        Me.Text = text
        Me.Style = style
    End Sub
End Structure

''' <summary>What the viewer knows about the disk, which decides how the DOS-dependent bytes are read.</summary>
Public Class DirectoryHints
    Public Property DosName As String = ""
    ''' <summary>trs80-tool's rule set for the disk ("ldos-5", "newdos-80"...), or "".</summary>
    Public Property Rules As String = ""
    ''' <summary>The DOS's names for protection levels 0 to 7, or Nothing for LDOS 5's.</summary>
    Public Property ProtectionNames As String() = Nothing
    Public Property CreatedAndModifiedBits As Boolean? = Nothing
    ''' <summary>Granules in one lump; 0 when not known.</summary>
    Public Property GranulesPerLump As Integer
    ''' <summary>Sectors in one granule; 0 when not known.</summary>
    Public Property SectorsPerGranule As Integer
    ''' <summary>"cylinder" or "lump", as trs80-tool calls the unit of the allocation table; "" when not known.</summary>
    Public Property LumpTerm As String = ""
    Public Property IsHardDisk As Boolean
    ''' <summary>The disk's live files by NAME.EXT, so a size or date read here can be set beside trs80-tool's.</summary>
    Public ReadOnly Property Files As New Dictionary(Of String, DiskFile)(StringComparer.OrdinalIgnoreCase)

    ''' <summary>The hints for a DIR/SYS file of this disk (the files of its own partition, on a hard disk).</summary>
    Public Shared Function FromDisk(disk As DiskImage, dirFile As DiskFile) As DirectoryHints
        Dim h As New DirectoryHints()
        If disk Is Nothing Then Return h
        h.DosName = If(disk.DosName, "")
        h.Rules = If(disk.Rules, "")
        h.ProtectionNames = disk.ProtectionNames
        h.CreatedAndModifiedBits = disk.CreatedAndModifiedBits
        h.GranulesPerLump = disk.GranulesPerLump
        h.SectorsPerGranule = disk.SectorsPerGranule
        h.LumpTerm = If(disk.LumpTerm, "")
        h.IsHardDisk = disk.IsHardDisk
        Dim part As String = If(dirFile Is Nothing, "", dirFile.PartitionDir)
        For Each f In disk.AllFiles
            If Not String.Equals(f.PartitionDir, part, StringComparison.OrdinalIgnoreCase) Then Continue For
            If f.TrsName.Length > 0 AndAlso Not h.Files.ContainsKey(f.TrsName) Then h.Files.Add(f.TrsName, f)
        Next
        Return h
    End Function
End Class

''' <summary>The decoded directory: lines of styled runs.</summary>
Public Class DirectoryListing
    Public ReadOnly Property Lines As New List(Of List(Of DirSpan))

    ''' <summary>The listing as plain text, one line per line, joined with the given line end.</summary>
    Public Function ToText(newLine As String) As String
        Dim sb As New StringBuilder(Lines.Count * 60)
        For Each line In Lines
            For Each s In line
                sb.Append(s.Text)
            Next
            sb.Append(newLine)
        Next
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' The listing as RTF in one monospaced font: a colour table with one entry per style, bold for the
    ''' headings and warnings. The text is ASCII but for whatever a disk name holds, which goes out as \u.
    ''' </summary>
    Public Function ToRtf(fontName As String, pointSize As Single) As String
        Dim sb As New StringBuilder(Lines.Count * 120)
        sb.Append("{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fmodern ").Append(RtfEscape(fontName)).Append(";}}")
        sb.Append("{\colortbl ;")
        Dim styles As DirStyle() = CType([Enum].GetValues(GetType(DirStyle)), DirStyle())
        For Each st In styles
            Dim rgb As Integer = DirectoryDecoder.StyleRgb(st)
            If rgb < 0 Then rgb = 0
            sb.Append("\red").Append(((rgb >> 16) And 255).ToString(CultureInfo.InvariantCulture))
            sb.Append("\green").Append(((rgb >> 8) And 255).ToString(CultureInfo.InvariantCulture))
            sb.Append("\blue").Append((rgb And 255).ToString(CultureInfo.InvariantCulture)).Append(";"c)
        Next
        sb.Append("}\f0\fs").Append(CInt(Math.Round(pointSize * 2)).ToString(CultureInfo.InvariantCulture)).Append(" "c)
        For Each line In Lines
            For Each s In line
                If s.Text.Length = 0 Then Continue For
                Dim useColor As Boolean = DirectoryDecoder.StyleRgb(s.Style) >= 0
                Dim bold As Boolean = DirectoryDecoder.StyleBold(s.Style)
                ' Colour 0 is the control's own text colour; the table's entries are numbered from 1 in the enum's order.
                sb.Append("\cf").Append(If(useColor, CInt(s.Style) + 1, 0).ToString(CultureInfo.InvariantCulture))
                sb.Append(If(bold, "\b ", "\b0 "))
                sb.Append(RtfEscape(s.Text))
            Next
            sb.Append("\cf0\b0\par").Append(vbCrLf)
        Next
        sb.Append("}"c)
        Return sb.ToString()
    End Function

    Private Shared Function RtfEscape(text As String) As String
        Dim sb As New StringBuilder(text.Length + 8)
        For Each ch As Char In text
            Dim code As Integer = AscW(ch)
            If ch = "\"c OrElse ch = "{"c OrElse ch = "}"c Then
                sb.Append("\"c).Append(ch)
            ElseIf code < 32 Then
                sb.Append(" "c)
            ElseIf code < 128 Then
                sb.Append(ch)
            Else
                sb.Append("\u").Append(If(code > 32767, code - 65536, code).ToString(CultureInfo.InvariantCulture)).Append("?"c)
            End If
        Next
        Return sb.ToString()
    End Function
End Class

Public Module DirectoryDecoder

    ''' <summary>How bytes 1, 2 and 16 to 19 of an entry are read.</summary>
    Private Enum Dialect
        ''' <summary>The plain TRSDOS 2.3 layout, for a DOS this view has no rules of its own for.</summary>
        Generic
        ''' <summary>LDOS 5, TRSDOS 6, LS-DOS 6 and DOSPLUS IV: flags and date in bytes 1 and 2, time stamps on 5.3 and 6.3.</summary>
        Ldos
        ''' <summary>Model I TRSDOS 2.x, which keeps no date.</summary>
        Trsdos2
        ''' <summary>NEWDOS/80: flags in byte 1, no date.</summary>
        Newdos80
        ''' <summary>NEWDOS/86 and NEWDOS/90: NEWDOS/80 with a date of their own in bytes 1 and 2.</summary>
        Newdos86
        Dosplus
        ''' <summary>MultiDOS 1.x and 2.00: a date in bytes 1 and 2.</summary>
        Multidos
        ''' <summary>MultiDOS 2.10: a time stamp in bytes 18 and 19 of every entry.</summary>
        Multidos210
        ''' <summary>MultiDOS 4.01 and later, and Esoteric: the password in bytes 1 and 2, date and time in 16 to 19.</summary>
        Multidos4
        ''' <summary>A layout this view does not decode (TRSDOS 1.3, TRSDOS 2.7 and 2.8).</summary>
        Unsupported
    End Enum

    Private Const SectorSize As Integer = 256
    Private Const EntrySize As Integer = 32
    Private Const EntriesPerSector As Integer = 8
    ''' <summary>The HIT has five bits for the directory sector, so only this many entry sectors have slots.</summary>
    Private Const MaxHitSectors As Integer = 32
    Private Const BlankHash As Integer = &H4296
    Private Const PasswordHash As Integer = &H42E0

    ''' <summary>The colour of a style as RRGGBB, or -1 for the window's own text colour. Chosen to read on white.</summary>
    Public Function StyleRgb(style As DirStyle) As Integer
        Select Case style
            Case DirStyle.Faint : Return &H9A9A9A
            Case DirStyle.Note : Return &H5F6368
            Case DirStyle.Warn : Return &HC62828
            Case DirStyle.C1 : Return &HC0392B     ' red
            Case DirStyle.C2 : Return &HB9770E     ' amber
            Case DirStyle.C3 : Return &H7D6608     ' olive
            Case DirStyle.C4 : Return &H7D3C98     ' purple
            Case DirStyle.C5 : Return &HAD1457     ' magenta
            Case DirStyle.C6 : Return &H1F5FBF     ' blue
            Case DirStyle.C7 : Return &H00838F     ' teal
            Case DirStyle.C8 : Return &H1E8449     ' green
            Case DirStyle.C9 : Return &H3949AB     ' indigo
            Case DirStyle.C10 : Return &H795548    ' brown
            Case DirStyle.C11 : Return &HD35400    ' orange
            Case Else : Return -1
        End Select
    End Function

    Public Function StyleBold(style As DirStyle) As Boolean
        Return style = DirStyle.Heading OrElse style = DirStyle.Warn
    End Function

    ''' <summary>True for the file that is the directory itself, by its name.</summary>
    Public Function IsDirectoryFileName(trsName As String) As Boolean
        Return String.Equals(trsName, "DIR.SYS", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(trsName, "DIR/SYS", StringComparison.OrdinalIgnoreCase)
    End Function

    ''' <summary>
    ''' Whether this view can show the bytes: a GAT sector, a HIT sector and at least one sector of entries,
    ''' on a disk whose directory has the TRSDOS 2.3 layout.
    ''' </summary>
    Public Function CanDecode(bytes As Byte(), hints As DirectoryHints) As Boolean
        If bytes Is Nothing OrElse bytes.Length < 3 * SectorSize Then Return False
        Return ResolveDialect(If(hints, New DirectoryHints())) <> Dialect.Unsupported
    End Function

    Private Function ResolveDialect(h As DirectoryHints) As Dialect
        Dim dos As String = If(h.DosName, "").Trim().ToUpperInvariant()
        If dos.Contains("NEWDOS/86") OrElse dos.Contains("NEWDOS/90") OrElse dos.Contains("NEWDOS-86") Then Return Dialect.Newdos86
        Select Case If(h.Rules, "").Trim().ToLowerInvariant()
            Case "ldos-5", "trsdos-6", "dosplus-iv" : Return Dialect.Ldos
            Case "trsdos-2", "trsdos-2.3b" : Return Dialect.Trsdos2
            Case "newdos-80" : Return Dialect.Newdos80
            Case "dosplus" : Return Dialect.Dosplus
            Case "multidos" : Return Dialect.Multidos
            Case "multidos-2.10" : Return Dialect.Multidos210
            Case "multidos-4" : Return Dialect.Multidos4
            Case "trsdos-2.7", "trsdos-1.3" : Return Dialect.Unsupported
        End Select
        If dos.StartsWith("LDOS", StringComparison.Ordinal) OrElse dos.StartsWith("LS-DOS", StringComparison.Ordinal) OrElse dos.StartsWith("TRSDOS 6", StringComparison.Ordinal) OrElse dos.StartsWith("DOSPLUS IV", StringComparison.Ordinal) Then Return Dialect.Ldos
        If dos.StartsWith("TRSDOS 1.", StringComparison.Ordinal) OrElse dos.StartsWith("TRSDOS 2.7", StringComparison.Ordinal) OrElse dos.StartsWith("TRSDOS 2.8", StringComparison.Ordinal) Then Return Dialect.Unsupported
        If dos.StartsWith("TRSDOS 2", StringComparison.Ordinal) Then Return Dialect.Trsdos2
        If dos.StartsWith("NEWDOS", StringComparison.Ordinal) Then Return Dialect.Newdos80
        If dos.StartsWith("DOSPLUS", StringComparison.Ordinal) Then Return Dialect.Dosplus
        Return Dialect.Generic
    End Function

    Private Function DialectText(d As Dialect, h As DirectoryHints) As String
        Select Case d
            Case Dialect.Ldos : Return "the LDOS and TRSDOS 6 rules: flags and the date in bytes 01 and 02, and on LDOS 5.3 and LS-DOS 6.3 a time stamp in bytes 12 and 13"
            Case Dialect.Trsdos2 : Return "Model I TRSDOS 2.x's rules: no date, and bytes 01 and 02 unused"
            Case Dialect.Newdos80 : Return "NEWDOS/80's rules: flags in byte 01 and no date"
            Case Dialect.Newdos86 : Return "NEWDOS/86 and NEWDOS/90's rules: NEWDOS/80's flags, with a date in bytes 01 and 02"
            Case Dialect.Dosplus : Return "DOSPLUS's rules: the date in bytes 01 and 02"
            Case Dialect.Multidos : Return "MultiDOS 1.x and 2.00's rules: the date in bytes 01 and 02"
            Case Dialect.Multidos210 : Return "MultiDOS 2.10's rules: the date in bytes 01 and 02 and a time stamp in bytes 12 and 13"
            Case Dialect.Multidos4 : Return "MultiDOS 4.01 and later's rules: the password in bytes 01 and 02, the date and time in bytes 10 to 13"
            Case Else
                Dim dos As String = If(h.DosName, "").Trim()
                Return "the plain TRSDOS 2.3 layout" & If(dos.Length = 0, "", ", because this view has no rules of its own for " & dos) &
                       ": what it says of bytes 01, 02 and 10 to 13 may not be how this DOS uses them"
        End Select
    End Function

    ' ------------------------------------------------------------------ building lines

    Private Class Lb
        Public ReadOnly Listing As New DirectoryListing()
        Private _line As New List(Of DirSpan)

        Public Sub Add(text As String, Optional style As DirStyle = DirStyle.Plain)
            If String.IsNullOrEmpty(text) Then Return
            If _line.Count > 0 AndAlso _line(_line.Count - 1).Style = style Then
                _line(_line.Count - 1) = New DirSpan(_line(_line.Count - 1).Text & text, style)
            Else
                _line.Add(New DirSpan(text, style))
            End If
        End Sub

        Public Sub EndLine()
            Listing.Lines.Add(_line)
            _line = New List(Of DirSpan)
        End Sub

        Public Sub Line(text As String, Optional style As DirStyle = DirStyle.Plain)
            Add(text, style)
            EndLine()
        End Sub

        Public Sub Blank()
            EndLine()
        End Sub
    End Class

    Private Function Hx(value As Integer) As String
        Return value.ToString("X2", CultureInfo.InvariantCulture)
    End Function

    Private Function Hx4(value As Integer) As String
        Return value.ToString("X4", CultureInfo.InvariantCulture)
    End Function

    Private Function Num(value As Integer) As String
        Return value.ToString(CultureInfo.InvariantCulture)
    End Function

    Private Function Printable(b As Byte) As Char
        Return If(b >= 32 AndAlso b < 127, ChrW(b), "."c)
    End Function

    Private Function AsciiOf(data As Byte(), start As Integer, count As Integer) As String
        Dim sb As New StringBuilder(count)
        For i As Integer = 0 To count - 1
            sb.Append(Printable(data(start + i)))
        Next
        Return sb.ToString()
    End Function

    Private Function HexOf(data As Byte(), start As Integer, count As Integer) As String
        Dim sb As New StringBuilder(count * 3)
        For i As Integer = 0 To count - 1
            If i > 0 Then sb.Append(" "c)
            sb.Append(Hx(data(start + i)))
        Next
        Return sb.ToString()
    End Function

    ''' <summary>Hex rows of 16 bytes, each byte and its character in the style of its field.</summary>
    Private Sub HexRows(lb As Lb, data As Byte(), start As Integer, count As Integer, styles As DirStyle())
        For row As Integer = 0 To count - 1 Step 16
            lb.Add("  " & Hx(row) & ": ", DirStyle.Faint)
            For i As Integer = 0 To 15
                If row + i < count Then
                    lb.Add(Hx(data(start + row + i)), styles(row + i))
                    lb.Add(If(i = 7, "  ", " "))
                Else
                    lb.Add(If(i = 7, "    ", "   "))
                End If
            Next
            lb.Add(" |", DirStyle.Faint)
            For i As Integer = 0 To 15
                If row + i < count Then lb.Add(Printable(data(start + row + i)).ToString(), styles(row + i))
            Next
            lb.Add("|", DirStyle.Faint)
            lb.EndLine()
        Next
    End Sub

    ''' <summary>One explanation line: the offsets, the bytes, what the field is and what it holds, all in the field's colour.</summary>
    Private Sub Field(lb As Lb, style As DirStyle, offsets As String, hexBytes As String, label As String, text As String)
        lb.Add(("    " & offsets.PadRight(6) & hexBytes.PadRight(13) & label.PadRight(18) & text).TrimEnd(" "c), style)
        lb.EndLine()
    End Sub

    Private Sub SubNote(lb As Lb, text As String, Optional style As DirStyle = DirStyle.Note)
        lb.Add(New String(" "c, 41) & text, style)
        lb.EndLine()
    End Sub

    ' ------------------------------------------------------------------ the three parts

    ''' <summary>Decode the bytes of DIR/SYS. Call CanDecode first.</summary>
    Public Function Decode(bytes As Byte(), hints As DirectoryHints) As DirectoryListing
        Dim h As DirectoryHints = If(hints, New DirectoryHints())
        Dim lb As New Lb()
        If bytes Is Nothing OrElse bytes.Length < 3 * SectorSize Then
            lb.Line("These bytes are too short to be a directory: it takes a GAT sector, a HIT sector and at least one sector of entries.", DirStyle.Warn)
            Return lb.Listing
        End If
        Dim d As Dialect = ResolveDialect(h)
        Dim sectors As Integer = bytes.Length \ SectorSize
        Dim entrySectors As Integer = sectors - 2
        Dim dos As String = If(h.DosName, "").Trim()

        lb.Line("DIR/SYS" & If(dos.Length = 0, "", " of a " & dos & " disk") & ": " & Num(sectors) & " sectors", DirStyle.Heading)
        lb.Line("  Sector 0 is the GAT (granule allocation table), sector 1 the HIT (hash index table), and sectors 2 to " &
                Num(sectors - 1) & " hold " & Num(entrySectors * EntriesPerSector) & " entries of 32 bytes, 8 to a sector.")
        lb.Line("  The entries are read by " & DialectText(d, h) & ".")
        lb.Line("  Each field has its own colour in the hex dump, and the line that explains it is in the same colour. Offsets are in hexadecimal.")
        If bytes.Length Mod SectorSize <> 0 Then
            lb.Line("  The last " & Num(bytes.Length Mod SectorSize) & " bytes are not a whole sector and are not shown.", DirStyle.Note)
        End If
        lb.Blank()

        DecodeGat(lb, bytes, h, d)
        lb.Blank()
        DecodeHit(lb, bytes, sectors)
        For s As Integer = 2 To sectors - 1
            lb.Blank()
            DecodeEntrySector(lb, bytes, s, sectors, h, d)
        Next
        Return lb.Listing
    End Function

    Private Function LumpWord(h As DirectoryHints) As String
        Return If(String.Equals(h.LumpTerm, "cylinder", StringComparison.OrdinalIgnoreCase), "cylinder", "lump")
    End Function

    ''' <summary>
    ''' What to say about a password value: no password, the known default by name, or the short key of
    ''' letters and digits that opens the file, worked out by PasswordDisplay from the value and the DOS.
    ''' A value no password reaches (0000) is reported as such.
    ''' </summary>
    Private Function PwText(value As Integer, dosName As String) As String
        Dim info As PasswordInfo = PasswordDisplay.Describe(value, dosName)
        If Not info.HasPassword Then Return "no password (the hash of eight spaces)"
        If info.IsKnown Then Return "the password " & info.Password
        If info.Password.Length > 0 Then Return "opens with """ & info.Password & """ (the real password worked out the same, so this one does too)"
        If info.Note.Length > 0 Then Return info.Note
        Return "a password is set"
    End Function

    Private Sub DecodeGat(lb As Lb, bytes As Byte(), h As DirectoryHints, d As Dialect)
        Dim g(SectorSize - 1) As Byte
        Array.Copy(bytes, 0, g, 0, SectorSize)
        Dim allocEnd As Integer = If(h.IsHardDisk, &HCA, &H5F)
        Dim hasMedia As Boolean = g(&HF5) = 3 AndAlso g(&HF6) >= 32 AndAlso g(&HF6) < 127 AndAlso g(&HF7) >= 32 AndAlso g(&HF7) < 127 AndAlso g(&HF8) >= 32 AndAlso g(&HF8) < 127
        Dim styles(SectorSize - 1) As DirStyle
        For i As Integer = 0 To SectorSize - 1
            If i <= allocEnd Then
                styles(i) = DirStyle.C8
            ElseIf i <= &HBF Then
                styles(i) = DirStyle.C2
            ElseIf i <= &HCA Then
                styles(i) = DirStyle.Faint
            ElseIf i = &HCB Then
                styles(i) = DirStyle.C4
            ElseIf i = &HCC Then
                styles(i) = DirStyle.C5
            ElseIf i = &HCD Then
                styles(i) = DirStyle.C1
            ElseIf i <= &HCF Then
                styles(i) = DirStyle.C7
            ElseIf i <= &HD7 Then
                styles(i) = DirStyle.C6
            ElseIf i <= &HDF Then
                styles(i) = DirStyle.C9
            ElseIf hasMedia AndAlso i >= &HF5 Then
                styles(i) = DirStyle.C11
            Else
                styles(i) = DirStyle.C10
            End If
        Next

        lb.Line("Sector 0: GAT, the granule allocation table", DirStyle.Heading)
        HexRows(lb, g, 0, SectorSize, styles)
        lb.Blank()

        Dim lump As String = LumpWord(h)
        Dim gpl As Integer = If(h.GranulesPerLump >= 1 AndAlso h.GranulesPerLump <= 8, h.GranulesPerLump, 0)
        Field(lb, DirStyle.C8, "00-" & Hx(allocEnd), "", "Allocation", "one byte for each " & lump & ", one bit for each granule from bit 0: a set bit is a granule in use")
        If gpl > 0 Then
            SubNote(lb, "This disk has " & Num(gpl) & " granules to a " & lump & If(h.SectorsPerGranule > 0, ", of " & Num(h.SectorsPerGranule) & " sectors each", "") &
                    If(gpl < 8, "; the bits above them are kept set.", "."), DirStyle.C8)
        End If
        If d = Dialect.Newdos80 OrElse d = Dialect.Newdos86 Then
            SubNote(lb, "On a NEWDOS/80 disk of more than 96 lumps the table runs on through 60-BF.", DirStyle.C8)
        End If
        Dim last As Integer = -1
        For i As Integer = 0 To allocEnd
            If g(i) <> &HFF Then last = i
        Next
        If last < 0 Then
            SubNote(lb, "Every byte is FF: no free granule anywhere.", DirStyle.C8)
        Else
            SubNote(lb, "Below, X is a granule in use and . a free one; the leftmost is granule 0.", DirStyle.C8)
            Dim i As Integer = 0
            While i <= last
                ' A run of bytes that are all the same gets one line.
                Dim runEnd As Integer = i
                While runEnd < last AndAlso g(runEnd + 1) = g(i)
                    runEnd += 1
                End While
                Dim b As Integer = g(i)
                Dim bits As Integer = If(gpl > 0, gpl, 8)
                Dim map As New StringBuilder(8)
                Dim used As Integer = 0
                For bit As Integer = 0 To bits - 1
                    Dim isSet As Boolean = (b And (1 << bit)) <> 0
                    If isSet Then used += 1
                    map.Append(If(isSet, "X"c, "."c))
                Next
                Dim which As String = If(runEnd = i, lump & " " & Num(i), lump & "s " & Num(i) & "-" & Num(runEnd))
                Dim text As String = which.PadRight(18) & Hx(b) & "  " & map.ToString().PadRight(10) &
                                     If(used = bits, "full", If(used = 0, "all free", Num(bits - used) & " free"))
                Dim oddHigh As Boolean = False
                If gpl > 0 AndAlso gpl < 8 Then
                    Dim highMask As Integer = (&HFF << gpl) And &HFF
                    oddHigh = (b And highMask) <> highMask
                End If
                lb.Add("      " & text, DirStyle.C8)
                If oddHigh Then lb.Add("   bits above granule " & Num(gpl - 1) & " are not all set", DirStyle.Warn)
                lb.EndLine()
                i = runEnd + 1
            End While
            If last < allocEnd Then SubNote(lb, "The bytes after " & lump & " " & Num(last) & " are FF: full, or past the end of the disk.", DirStyle.C8)
        End If

        If Not h.IsHardDisk Then
            Field(lb, DirStyle.C2, "60-BF", "", "Lockout table", "the same layout: a set bit is a granule that is locked out, or one the " & lump & " does not have")
            Field(lb, DirStyle.Faint, "C0-CA", "", "Not used", "on a floppy (a hard disk's allocation table runs through here)")
        End If

        Dim ver As Integer = g(&HCB)
        Dim verText As String = "the version of the DOS that formatted the disk"
        If (ver >> 4) <= 9 AndAlso (ver And 15) <= 9 AndAlso ver <> 0 Then verText &= ", usually in BCD: " & Num(ver >> 4) & "." & Num(ver And 15)
        Field(lb, DirStyle.C4, "CB", Hx(ver), "DOS version", verText)

        Dim ldosFields As Boolean = d = Dialect.Ldos
        Dim notKept As String = If(ldosFields, "", " (an LDOS field; this DOS may not keep it)")
        Field(lb, DirStyle.C5, "CC", Hx(g(&HCC)), "Cylinders", "the number of cylinders less 35: " & Num(g(&HCC) + 35) & " cylinders" & notKept)
        Dim cd As Integer = g(&HCD)
        Dim cdParts As New List(Of String)
        If h.IsHardDisk Then
            cdParts.Add(Num((cd And 7) + 1) & " granules to a cylinder (bits 2-0)")
        Else
            cdParts.Add(Num((cd And 7) + 1) & " granules to a track (bits 2-0)")
            cdParts.Add(If((cd And &H20) <> 0, "two sides (bit 5)", "one side (bit 5 clear)"))
            cdParts.Add(If((cd And &H40) <> 0, "double density (bit 6)", "single density (bit 6 clear)"))
        End If
        If (cd And 8) <> 0 Then cdParts.Add("bit 3 set, as LDOS 5.3 and LS-DOS 6.3 disks have it")
        If (cd And &H10) <> 0 Then cdParts.Add("bit 4 set")
        If (cd And &H80) <> 0 Then cdParts.Add("bit 7 set (TRSDOS 6 and LS-DOS: a data disk)")
        Field(lb, DirStyle.C1, "CD", Hx(cd), "Disk layout", String.Join(", ", cdParts) & notKept)

        Dim master As Integer = g(&HCE) Or (CInt(g(&HCF)) << 8)
        Field(lb, DirStyle.C7, "CE-CF", HexOf(g, &HCE, 2), "Master password", "hash " & Hx4(master) & " (low byte first): " & PwText(master, h.DosName))
        Field(lb, DirStyle.C6, "D0-D7", "", "Disk name", """" & AsciiOf(g, &HD0, 8) & """")
        Field(lb, DirStyle.C9, "D8-DF", "", "Disk date", """" & AsciiOf(g, &HD8, 8) & """")

        Dim autoEnd As Integer = If(hasMedia, &HF4, &HFF)
        Dim autoLen As Integer = 0
        While &HE0 + autoLen <= autoEnd AndAlso g(&HE0 + autoLen) <> &HD AndAlso g(&HE0 + autoLen) <> 0 AndAlso g(&HE0 + autoLen) <> 3 AndAlso g(&HE0 + autoLen) <> &HFF
            autoLen += 1
        End While
        Field(lb, DirStyle.C10, "E0-" & Hx(autoEnd), "", "AUTO command", If(autoLen = 0, "none", """" & AsciiOf(g, &HE0, autoLen) & """") & " (the command the DOS runs at boot, ended by 0D)")
        If hasMedia Then
            Field(lb, DirStyle.C11, "F5-FF", "", "Media data block", "03, the letters """ & AsciiOf(g, &HF6, 3) & """, then seven bytes of the drive's control table as the DOS left them")
            If Not h.IsHardDisk Then
                SubNote(lb, "F9 " & Hx(g(&HF9)) & ": " & If((g(&HF9) And &H40) <> 0, "double density", "single density") & If((g(&HF9) And &H20) <> 0, ", 8-inch", ", 5.25-inch"), DirStyle.C11)
                SubNote(lb, "FA " & Hx(g(&HFA)) & ": " & If((g(&HFA) And &H20) <> 0, "two sides", "one side"), DirStyle.C11)
                SubNote(lb, "FC " & Hx(g(&HFC)) & ": highest cylinder " & Num(g(&HFC)) & ";  FD " & Hx(g(&HFD)) & ": " & Num(g(&HFD) + 1) & " sectors to a track", DirStyle.C11)
                SubNote(lb, "FE " & Hx(g(&HFE)) & ": " & Num((g(&HFE) >> 5) + 1) & " granules to a track of " & Num((g(&HFE) And 31) + 1) & " sectors;  FF " & Hx(g(&HFF)) & ": directory on cylinder " & Num(g(&HFF)), DirStyle.C11)
            End If
        End If
    End Sub

    ''' <summary>The HIT byte of the entry at a directory sector and entry number, or -1 when the HIT has no slot for it.</summary>
    Private Function HitByte(bytes As Byte(), sector As Integer, entry As Integer) As Integer
        If sector - 2 >= MaxHitSectors Then Return -1
        Return bytes(SectorSize + ((entry << 5) Or (sector - 2)))
    End Function

    Private Function NameHash(bytes As Byte(), entryOffset As Integer) As Integer
        Dim hash As Integer = 0
        For i As Integer = 5 To 15
            hash = hash Xor bytes(entryOffset + i)
            hash = ((hash << 1) Or (hash >> 7)) And &HFF
        Next
        Return If(hash = 0, 1, hash)
    End Function

    ''' <summary>
    ''' The DOSes keep fixed slots for their system files: BOOT/SYS at DEC 00, DIR/SYS at 01, SYS0 to SYS5 at
    ''' 02 to 07, SYS6 to SYS13 at 20 to 27, and NEWDOS/80 SYS14 to SYS21 at 40 to 47 (NEWDOS/90 goes on at
    ''' 60 to 67). A disk without one of them can still have its hash in the HIT. Returns that file's name
    ''' when the HIT byte at a reserved slot is that file's hash, else "".
    ''' </summary>
    Private Function ReservedSystemFile(dec As Integer, hit As Integer) As String
        Dim name As String
        If dec = 0 Then
            name = "BOOT"
        ElseIf dec = 1 Then
            name = "DIR"
        ElseIf dec >= 2 AndAlso dec <= 7 Then
            name = "SYS" & Num(dec - 2)
        ElseIf dec >= &H20 AndAlso dec <= &H27 Then
            name = "SYS" & Num(dec - &H20 + 6)
        ElseIf dec >= &H40 AndAlso dec <= &H47 Then
            name = "SYS" & Num(dec - &H40 + 14)
        ElseIf dec >= &H60 AndAlso dec <= &H67 Then
            name = "SYS" & Num(dec - &H60 + 22)
        Else
            Return ""
        End If
        Dim raw As String = name.PadRight(8) & "SYS"
        Dim hash As Integer = 0
        For Each ch As Char In raw
            hash = hash Xor AscW(ch)
            hash = ((hash << 1) Or (hash >> 7)) And &HFF
        Next
        If hash = 0 Then hash = 1
        Return If(hash = hit, name & "/SYS", "")
    End Function

    ''' <summary>"NAME/EXT" from the 11 name bytes, with a dot for anything that is not a printable character.</summary>
    Private Function EntryName(bytes As Byte(), entryOffset As Integer) As String
        Dim name As String = AsciiOf(bytes, entryOffset + 5, 8).TrimEnd(" "c)
        Dim ext As String = AsciiOf(bytes, entryOffset + 13, 3).TrimEnd(" "c)
        Return If(ext.Length = 0, name, name & "/" & ext)
    End Function

    Private Function NameIsBlank(bytes As Byte(), entryOffset As Integer) As Boolean
        For i As Integer = 5 To 15
            Dim b As Byte = bytes(entryOffset + i)
            If b <> 0 AndAlso b <> 32 Then Return False
        Next
        Return True
    End Function

    Private Function NameIsText(bytes As Byte(), entryOffset As Integer) As Boolean
        For i As Integer = 5 To 15
            Dim b As Byte = bytes(entryOffset + i)
            If b < 32 OrElse b >= 127 Then Return False
        Next
        Return Not NameIsBlank(bytes, entryOffset)
    End Function

    ''' <summary>An extended entry: bits 7 and 4 set, and not a primary entry that merely has bit 7 set.</summary>
    Private Function IsExtended(bytes As Byte(), sector As Integer, entry As Integer) As Boolean
        Dim off As Integer = sector * SectorSize + entry * EntrySize
        Dim b0 As Integer = bytes(off)
        If (b0 And &H90) <> &H90 Then Return False
        Return Not IsPrimaryWithBit7(bytes, sector, entry)
    End Function

    ''' <summary>
    ''' Some MultiDOS disks set bit 7 on ordinary entries. Such an entry has a name of its own that hashes
    ''' to its HIT byte, which an extended entry (no name; its HIT byte is its primary's) does not.
    ''' </summary>
    Private Function IsPrimaryWithBit7(bytes As Byte(), sector As Integer, entry As Integer) As Boolean
        Dim off As Integer = sector * SectorSize + entry * EntrySize
        If (bytes(off) And &H90) <> &H90 Then Return False
        If Not NameIsText(bytes, off) Then Return False
        Dim hit As Integer = HitByte(bytes, sector, entry)
        Return hit > 0 AndAlso hit = NameHash(bytes, off)
    End Function

    Private Function DecText(dec As Integer) As String
        Return "DEC " & Hx(dec) & " (sector " & Num((dec And 31) + 2) & ", entry " & Num(dec >> 5) & ")"
    End Function

    Private Sub DecodeHit(lb As Lb, bytes As Byte(), sectors As Integer)
        Dim hit(SectorSize - 1) As Byte
        Array.Copy(bytes, SectorSize, hit, 0, SectorSize)
        Dim styles(SectorSize - 1) As DirStyle
        For i As Integer = 0 To SectorSize - 1
            styles(i) = If(hit(i) = 0, DirStyle.Faint, DirStyle.C6)
        Next
        lb.Line("Sector 1: HIT, the hash index table", DirStyle.Heading)
        HexRows(lb, hit, 0, SectorSize, styles)
        lb.Blank()
        lb.Line("    One byte for each directory entry: 00 for a free slot, else a hash of the file's name and extension.", DirStyle.C6)
        lb.Line("    A slot's position is the entry's DEC (directory entry code): the low five bits are the directory", DirStyle.C6)
        lb.Line("    sector less 2, the high three bits the entry within that sector. The DOS finds a file by its hash.", DirStyle.C6)
        Dim any As Boolean = False
        For dec As Integer = 0 To SectorSize - 1
            If hit(dec) = 0 Then Continue For
            any = True
            Dim sector As Integer = (dec And 31) + 2
            Dim entry As Integer = dec >> 5
            Dim text As String = "      " & Hx(dec) & "  " & Hx(hit(dec)) & "  sector " & Num(sector).PadLeft(2) & " entry " & Num(entry) & "  "
            If sector >= sectors Then
                lb.Add(text, DirStyle.C6)
                lb.Add("this directory has no sector " & Num(sector), DirStyle.Warn)
            Else
                Dim off As Integer = sector * SectorSize + entry * EntrySize
                Dim b0 As Integer = bytes(off)
                If (b0 And &H10) = 0 Then
                    lb.Add(text, DirStyle.C6)
                    Dim reserved As String = ReservedSystemFile(dec, hit(dec))
                    If reserved.Length > 0 Then
                        lb.Add("the slot the DOS keeps for " & reserved & ", which is not on this disk", DirStyle.Note)
                    Else
                        lb.Add("the entry there is not in use", DirStyle.Warn)
                    End If
                ElseIf IsExtended(bytes, sector, entry) Then
                    lb.Add(text & "an extended entry (it carries the hash of the file it continues)", DirStyle.C6)
                Else
                    Dim want As Integer = NameHash(bytes, off)
                    lb.Add(text & EntryName(bytes, off), DirStyle.C6)
                    If want <> hit(dec) Then
                        If hit(dec) = &H2C AndAlso want = &HC4 Then
                            lb.Add("   2C is what TRSDOS 2.x and NEWDOS 2.1 write for DIR/SYS; its name hashes to C4", DirStyle.Note)
                        Else
                            lb.Add("   the name hashes to " & Hx(want), DirStyle.Warn)
                        End If
                    End If
                End If
            End If
            lb.EndLine()
        Next
        If Not any Then lb.Line("    Every slot is 00: the directory holds no file.", DirStyle.C6)
    End Sub

    Private Function ProtectionName(level As Integer, h As DirectoryHints) As String
        If h.ProtectionNames IsNot Nothing AndAlso h.ProtectionNames.Length = 8 AndAlso Not String.IsNullOrEmpty(h.ProtectionNames(level)) Then Return h.ProtectionNames(level)
        Return {"FULL", "KILL", "RENAME", "UNUSED", "WRITE", "READ", "EXEC", "NO_ACCESS"}(level)
    End Function

    Private Function IsoDate(year As Integer, month As Integer, day As Integer) As String
        Dim s As String = year.ToString("D4", CultureInfo.InvariantCulture) & "-" & month.ToString("D2", CultureInfo.InvariantCulture)
        If day > 0 Then s &= "-" & day.ToString("D2", CultureInfo.InvariantCulture)
        Return s
    End Function

    Private Function ClockText(hour As Integer, minute As Integer) As String
        Return hour.ToString("D2", CultureInfo.InvariantCulture) & ":" & minute.ToString("D2", CultureInfo.InvariantCulture)
    End Function

    Private Sub DecodeEntrySector(lb As Lb, bytes As Byte(), sector As Integer, sectors As Integer, h As DirectoryHints, d As Dialect)
        lb.Line("Sector " & Num(sector) & ": directory entries" & If(sector - 2 >= MaxHitSectors, " (past the 32 sectors the HIT has slots for, so the DOS does not use it)", ""), DirStyle.Heading)
        For entry As Integer = 0 To EntriesPerSector - 1
            DecodeEntry(lb, bytes, sector, entry, sectors, h, d)
        Next
    End Sub

    Private Sub DecodeEntry(lb As Lb, bytes As Byte(), sector As Integer, entry As Integer, sectors As Integer, h As DirectoryHints, d As Dialect)
        Dim off As Integer = sector * SectorSize + entry * EntrySize
        Dim hasSlot As Boolean = sector - 2 < MaxHitSectors
        Dim dec As Integer = (entry << 5) Or ((sector - 2) And 31)
        Dim where As String = "Sector " & Num(sector) & ", entry " & Num(entry) & If(hasSlot, "  (DEC " & Hx(dec) & ")", "") & "  "
        Dim b0 As Integer = bytes(off)
        Dim hit As Integer = HitByte(bytes, sector, entry)

        Dim allZero As Boolean = True
        For i As Integer = 0 To EntrySize - 1
            If bytes(off + i) <> 0 Then allZero = False : Exit For
        Next
        If allZero Then
            lb.Add(where & "free: all 32 bytes are 00", DirStyle.Faint)
            If hit > 0 Then
                Dim reserved As String = ReservedSystemFile(dec, hit)
                If reserved.Length > 0 Then
                    lb.Add("   its HIT byte " & Hx(hit) & " keeps the slot for " & reserved, DirStyle.Note)
                Else
                    lb.Add("   but its HIT byte is " & Hx(hit), DirStyle.Warn)
                End If
            End If
            lb.EndLine()
            Return
        End If

        Dim inUse As Boolean = (b0 And &H10) <> 0
        Dim extended As Boolean = inUse AndAlso IsExtended(bytes, sector, entry)
        Dim primaryBit7 As Boolean = inUse AndAlso IsPrimaryWithBit7(bytes, sector, entry)
        Dim name As String = EntryName(bytes, off)

        lb.Blank()
        If extended Then
            lb.Add(where & "extended entry (FXDE): more extents of " & PrimaryNameOf(bytes, sector, entry, sectors), DirStyle.Heading)
        ElseIf inUse Then
            lb.Add(where & name, DirStyle.Heading)
        Else
            lb.Add(where & "not in use", DirStyle.Heading)
            lb.Add(If(NameIsText(bytes, off), "   it still holds " & name & ", a deleted file or one left from an earlier directory", "   its bytes are left over"), DirStyle.Note)
        End If
        lb.EndLine()

        ' The colour of each of the 32 bytes.
        Dim styles(EntrySize - 1) As DirStyle
        styles(0) = DirStyle.C1
        styles(1) = DirStyle.C2
        styles(2) = If(extended, DirStyle.Faint, If(d = Dialect.Multidos4, DirStyle.C2, DirStyle.C3))
        styles(3) = DirStyle.C4
        styles(4) = DirStyle.C5
        For i As Integer = 5 To 15 : styles(i) = DirStyle.C6 : Next
        styles(16) = DirStyle.C7 : styles(17) = DirStyle.C7
        styles(18) = DirStyle.C8 : styles(19) = DirStyle.C8
        If d = Dialect.Multidos4 Then styles(18) = DirStyle.C7 : styles(19) = DirStyle.C7
        styles(20) = DirStyle.C9 : styles(21) = DirStyle.C9
        If extended Then
            For i As Integer = 3 To 21 : styles(i) = DirStyle.Faint : Next
        End If
        Dim ended As Boolean = False
        For pair As Integer = 0 To 4
            Dim p As Integer = 22 + pair * 2
            Dim st As DirStyle = If(ended, DirStyle.Faint, If(pair Mod 2 = 0, DirStyle.C10, DirStyle.C11))
            styles(p) = st : styles(p + 1) = st
            If bytes(off + p) = &HFF OrElse bytes(off + p) = &HFE Then ended = True
        Next
        If Not inUse AndAlso Not NameIsText(bytes, off) Then
            ' Nothing to read here: no file's name, so the fields mean nothing.
            For i As Integer = 0 To EntrySize - 1 : styles(i) = DirStyle.Faint : Next
            HexRows(lb, bytes, off, EntrySize, styles)
            If hit > 0 Then SubNote(lb, "HIT byte " & Hx(hit) & " at " & Hx(dec) & ": not 00, though the entry is not in use", DirStyle.Warn)
            Return
        End If
        HexRows(lb, bytes, off, EntrySize, styles)

        ' --- byte 0
        Dim attr As New List(Of String)
        attr.Add(If(inUse, "in use (bit 4)", "not in use (bit 4 clear)"))
        If extended Then attr.Add("an extended entry (bit 7)")
        If primaryBit7 Then attr.Add("bit 7 set on an ordinary entry, which this disk's DOS allows: its own name matches its HIT byte")
        If Not inUse AndAlso (b0 And &H80) <> 0 Then attr.Add("bit 7 set")
        If (b0 And &H40) <> 0 Then attr.Add("system file (bit 6)")
        If (b0 And &H20) <> 0 Then attr.Add(If(d = Dialect.Ldos, "partitioned data set, a file that holds members (bit 5)", "bit 5 set, which this DOS reserves"))
        If (b0 And 8) <> 0 Then attr.Add("invisible (bit 3)")
        If inUse OrElse (b0 And 7) <> 0 Then attr.Add("protection level " & Num(b0 And 7) & " " & ProtectionName(b0 And 7, h) & " (bits 2-0)")
        If Not inUse Then attr.Add("KILL clears bit 4 and the HIT byte, and may leave the rest of the entry as it was")
        Field(lb, DirStyle.C1, "00", Hx(b0), "Attributes", String.Join(", ", attr))

        If extended Then
            Field(lb, DirStyle.C2, "01", Hx(bytes(off + 1)), "Previous entry", "the entry this one continues, " & DecText(bytes(off + 1)))
            Field(lb, DirStyle.Faint, "02-15", "", "Not used", "an extended entry has no name, date, passwords or sector count of its own")
            ExtentFields(lb, bytes, off, h)
            HitLine(lb, bytes, sector, entry, sectors, hit, True)
            Return
        End If

        ' --- bytes 1 and 2, and what 16 to 19 are
        Dim b1 As Integer = bytes(off + 1)
        Dim b2 As Integer = bytes(off + 2)
        Dim upd As Integer = bytes(off + 16) Or (CInt(bytes(off + 17)) << 8)
        Dim acc As Integer = bytes(off + 18) Or (CInt(bytes(off + 19)) << 8)
        Dim stampWord As Integer = (CInt(bytes(off + 18)) << 8) Or bytes(off + 19)      ' time stamps are high byte first
        Dim dateText As String = ""          ' the date this view reads, for the comparison with trs80-tool
        Dim ldosStamp As Boolean = False     ' bytes 12 and 13 check out as an LDOS 5.3 or LS-DOS 6.3 time stamp
        Dim gatVersion As Integer = bytes(&HCB)

        Select Case d
            Case Dialect.Multidos4
                Dim pw As Integer = b1 Or (b2 << 8)
                Field(lb, DirStyle.C2, "01-02", HexOf(bytes, off + 1, 2), "Password", "hash " & Hx4(pw) & " (low byte first): " & PwText(pw, h.DosName) & ". MultiDOS 4 keeps its one password here.")
            Case Dialect.Newdos80, Dialect.Newdos86
                Dim fl As New List(Of String)
                If (b1 And &H80) <> 0 Then fl.Add("no more space may be allocated (bit 7)")
                If (b1 And &H40) <> 0 Then fl.Add("no excess space is released at close (bit 6)")
                If (b1 And &H20) <> 0 Then fl.Add("written since the flag was last cleared (bit 5, DIR's U)")
                If d = Dialect.Newdos86 Then
                    Dim day As Integer = b1 And 31
                    fl.Add(If(day = 0, "no date (the day in bits 4-0 is 0)", "day " & Num(day) & " (bits 4-0)"))
                    Field(lb, DirStyle.C2, "01", Hx(b1), "Flags and day", String.Join(", ", fl))
                    Dim month As Integer = b2 And 15
                    Dim year As Integer = 1986 + (b2 >> 4)
                    Dim t As String = "month " & Num(month) & " (bits 3-0), year " & Num(year) & " (bits 7-4, counted from 1986)"
                    If day > 0 Then
                        dateText = IsoDate(year, month, day)
                        t &= ": " & dateText
                    End If
                    Field(lb, DirStyle.C3, "02", Hx(b2), "Month and year", t)
                Else
                    If fl.Count = 0 Then fl.Add("none set")
                    If (b1 And 31) <> 0 Then fl.Add("bits 4-0 are " & Hx(b1 And 31) & ", which NEWDOS/80 does not define")
                    Field(lb, DirStyle.C2, "01", Hx(b1), "Flags", String.Join(", ", fl))
                    Field(lb, DirStyle.C3, "02", Hx(b2), "Reserved", If(b2 = 0, "00, as NEWDOS/80 leaves it", "NEWDOS/80 keeps no date and leaves this 00; here it is " & Hx(b2)))
                End If
            Case Dialect.Trsdos2
                If b1 = 0 AndAlso b2 = 0 Then
                    Field(lb, DirStyle.C2, "01", Hx(b1), "Not used", "TRSDOS 2.x keeps no date")
                    Field(lb, DirStyle.C3, "02", Hx(b2), "Not used", "")
                Else
                    DateBytes(lb, b1, b2, d, h, False, 0, dateText)
                    SubNote(lb, "TRSDOS 2.x itself writes 00 in both bytes, so another DOS or program put these here.")
                End If
            Case Else
                ' LDOS line, DOSPLUS, MultiDOS 1.x, 2.00 and 2.10, and the plain layout: flags and month, day and year.
                Dim stampYear As Integer = -1
                If d = Dialect.Ldos AndAlso (gatVersion = &H53 OrElse gatVersion = &H63) AndAlso (b0 And &H40) = 0 AndAlso acc <> BlankHash Then
                    Dim m As Integer = b1 And 15
                    If m >= 1 AndAlso m <= 12 AndAlso (stampWord >> 11) < 24 AndAlso ((stampWord >> 5) And 63) < 60 AndAlso (stampWord And 7) = (b2 And 7) Then
                        stampYear = 1980 + (stampWord And 31)
                        ldosStamp = True
                    End If
                ElseIf d = Dialect.Multidos210 AndAlso (stampWord >> 11) < 24 AndAlso ((stampWord >> 5) And 63) < 60 Then
                    stampYear = 1980 + ((stampWord And &H18) Or (b2 And 7))
                End If
                DateBytes(lb, b1, b2, d, h, stampYear >= 0, stampYear, dateText)
        End Select

        ' --- EOF and LRL
        Dim eof As Integer = bytes(off + 3)
        Field(lb, DirStyle.C4, "03", Hx(eof), "EOF offset", If(eof = 0, "0: the file ends on a sector boundary", "the file ends " & Num(eof) & " bytes into its last sector"))
        Dim lrl As Integer = bytes(off + 4)
        Field(lb, DirStyle.C5, "04", Hx(lrl), "Record length", "logical record length " & Num(If(lrl = 0, 256, lrl)) & If(lrl = 0, " (00 stands for 256)", ""))
        Field(lb, DirStyle.C6, "05-0F", "", "Name", """" & AsciiOf(bytes, off + 5, 8) & """ and extension """ & AsciiOf(bytes, off + 13, 3) & """, each padded with spaces")

        ' --- bytes 16 to 19
        If d = Dialect.Multidos4 Then
            Dim dateWord As Integer = ((CInt(bytes(off + 16)) << 8) Or bytes(off + 17)) And &H7FFF
            Dim timeWord As Integer = stampWord
            Dim mm As Integer = (dateWord >> 5) And 15
            Dim dd As Integer = dateWord And 31
            Dim hh As Integer = timeWord >> 11
            Dim mi As Integer = (timeWord >> 5) And 63
            Dim isDate As Boolean = mm >= 1 AndAlso mm <= 12 AndAlso dd >= 1 AndAlso hh < 24 AndAlso mi < 60 AndAlso (timeWord And 31) < 30
            Dim megadisk As String = If((bytes(off + 16) And &H80) <> 0, "; bit 7 of byte 10h is set, MultiDOS's mark for a MEGADISK or XMEMDISK file", "")
            If isDate Then
                dateText = IsoDate(1980 + (dateWord >> 9), mm, dd) & "T" & ClockText(hh, mi)
                Field(lb, DirStyle.C7, "10-13", HexOf(bytes, off + 16, 4), "Date and time", IsoDate(1980 + (dateWord >> 9), mm, dd) & " " & ClockText(hh, mi) &
                      ", two words, high byte first, in MS-DOS's form" & megadisk)
            Else
                Field(lb, DirStyle.C7, "10-13", HexOf(bytes, off + 16, 4), "Date and time", "no date: these are not a date and time in MS-DOS's form" & megadisk)
            End If
        Else
            Field(lb, DirStyle.C7, "10-11", HexOf(bytes, off + 16, 2), "Update password", "hash " & Hx4(upd) & " (low byte first): " & PwText(upd, h.DosName))
            Dim stampText As String = ClockText(stampWord >> 11, (stampWord >> 5) And 63)
            If d = Dialect.Multidos210 Then
                If (stampWord >> 11) < 24 AndAlso ((stampWord >> 5) And 63) < 60 Then
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Time stamp", stampText & " (high byte first: hour in bits 15-11, minute in 10-5; bits 4-3 are the top of the year). MultiDOS 2.10 has no access password.")
                    If dateText.Length > 0 Then dateText &= "T" & stampText
                Else
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Time stamp", "not a time of day, so the file has no time. MultiDOS 2.10 has no access password.")
                End If
            ElseIf d = Dialect.Ldos AndAlso (gatVersion = &H53 OrElse gatVersion = &H63) Then
                If (b0 And &H40) <> 0 Then
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Access password", "hash " & Hx4(acc) & " (low byte first): " & PwText(acc, h.DosName) & ". This disk keeps time stamps here, but a system file's bytes are left as a password.")
                ElseIf acc = BlankHash Then
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Access password", "hash 4296: no password, and no time stamp yet (the entry is in the older style)")
                ElseIf ldosStamp Then
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Time stamp", stampText & ", year " & Num(1980 + (stampWord And 31)) & " (high byte first: hour in bits 15-11, minute in 10-5, year less 1980 in 4-0)")
                    dateText &= "T" & stampText
                Else
                    Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Access password", "hash " & Hx4(acc) & " (low byte first). This disk keeps time stamps here, but these bytes do not check out as one, so they stay a password.")
                End If
            Else
                Field(lb, DirStyle.C8, "12-13", HexOf(bytes, off + 18, 2), "Access password", "hash " & Hx4(acc) & " (low byte first): " & PwText(acc, h.DosName))
            End If
        End If

        ' --- sector count and size
        Dim count As Integer = bytes(off + 20) Or (CInt(bytes(off + 21)) << 8)
        Dim lastCounted As Boolean = Not If(h.DosName, "").Trim().ToUpperInvariant().StartsWith("TRSDOS 2.3B", StringComparison.Ordinal)
        Dim size As Long
        If lastCounted Then
            size = If(eof = 0 OrElse count = 0, CLng(count) * 256, CLng(count - 1) * 256 + eof)
        Else
            size = CLng(count) * 256 + eof
        End If
        Field(lb, DirStyle.C9, "14-15", HexOf(bytes, off + 20, 2), "Sector count", Num(count) & " sectors (low byte first)" &
              If(lastCounted, If(eof = 0, "", ", the last one partly filled"), ", all full, with the EOF offset counted on top") &
              ": " & size.ToString("N0", CultureInfo.InvariantCulture) & " bytes")

        ExtentFields(lb, bytes, off, h)
        HitLine(lb, bytes, sector, entry, sectors, hit, False)

        ' What trs80-tool makes of the same file, when it differs from the plain reading above.
        If inUse AndAlso hit <> 0 Then
            Dim key As String = name.Replace("/"c, "."c)
            Dim f As DiskFile = Nothing
            If h.Files.TryGetValue(key, f) AndAlso f IsNot Nothing Then
                If f.Size <> size Then SubNote(lb, "trs80-tool reads this file as " & f.Size.ToString("N0", CultureInfo.InvariantCulture) & " bytes.")
                Dim theirs As String = If(f.DateText, "").Trim().TrimEnd("Z"c)
                If theirs.EndsWith("T00:00", StringComparison.Ordinal) Then theirs = theirs.Substring(0, theirs.Length - 6)
                Dim mine As String = dateText
                If mine.EndsWith("T00:00", StringComparison.Ordinal) Then mine = mine.Substring(0, mine.Length - 6)
                If theirs.Length > 0 AndAlso Not String.Equals(theirs, mine, StringComparison.Ordinal) Then SubNote(lb, "trs80-tool dates this file " & theirs.Replace("T"c, " "c) & ".")
            End If
        End If
    End Sub

    ''' <summary>Bytes 1 and 2 where they are flags with the month, and the day with the year less 1980.</summary>
    Private Sub DateBytes(lb As Lb, b1 As Integer, b2 As Integer, d As Dialect, h As DirectoryHints, hasStampYear As Boolean, stampYear As Integer, ByRef dateText As String)
        Dim month As Integer = b1 And 15
        Dim day As Integer = b2 >> 3
        Dim year As Integer = 1980 + (b2 And 7)
        Dim fl As New List(Of String)
        Dim named As Boolean = If(h.CreatedAndModifiedBits.HasValue, h.CreatedAndModifiedBits.Value, d = Dialect.Ldos)
        If named Then
            If (b1 And &H80) <> 0 Then fl.Add("made by CREATE, so it never shrinks (bit 7)")
            If (b1 And &H40) <> 0 Then fl.Add("MOD: changed since its last backup (bit 6)")
            If (b1 And &H20) <> 0 Then fl.Add("bit 5 set (TRSDOS 6: the file is open for update)")
            If (b1 And &H10) <> 0 Then fl.Add("no date has been set (bit 4)")
        ElseIf (b1 And &HF0) <> 0 Then
            fl.Add("bits 7-4 are " & Hx(b1 >> 4) & "0, flags whose meaning depends on the DOS")
        End If
        fl.Add(If(month = 0, "month 0: no date", "month " & Num(month) & " (bits 3-0)"))
        Field(lb, DirStyle.C2, "01", Hx(b1), "Flags and month", String.Join(", ", fl))
        Dim t As String = "day " & Num(day) & " (bits 7-3), year " & Num(year) & " (bits 2-0, counted from 1980)"
        If month >= 1 AndAlso month <= 12 Then
            If hasStampYear AndAlso stampYear <> year Then t &= "; the time stamp below carries the full year, " & Num(stampYear)
            dateText = IsoDate(If(hasStampYear, stampYear, year), month, day)
            t &= ": " & dateText
        End If
        Field(lb, DirStyle.C3, "02", Hx(b2), "Day and year", t)
    End Sub

    ''' <summary>The five two-byte pairs at 22 to 31: extents, then FF for the end or FE and a DEC for an extended entry.</summary>
    Private Sub ExtentFields(lb As Lb, bytes As Byte(), off As Integer, h As DirectoryHints)
        Dim lump As String = LumpWord(h)
        For pair As Integer = 0 To 4
            Dim p As Integer = 22 + pair * 2
            Dim a As Integer = bytes(off + p)
            Dim b As Integer = bytes(off + p + 1)
            Dim st As DirStyle = If(pair Mod 2 = 0, DirStyle.C10, DirStyle.C11)
            Dim offsets As String = Hx(p) & "-" & Hx(p + 1)
            If a = &HFF Then
                Field(lb, st, offsets, HexOf(bytes, off + p, 2), "End of extents", "FF ends the list" & If(pair < 4, "; the bytes after it are not used", ""))
                Return
            ElseIf a = &HFE Then
                Field(lb, st, offsets, HexOf(bytes, off + p, 2), "Continued", "FE: the file's extents go on in the extended entry at " & DecText(b))
                Return
            End If
            Dim granules As Integer = (b And 31) + 1
            Dim text As String = lump & " " & Num(a) & ", from its granule " & Num(b >> 5) & " (bits 7-5), " & Num(granules) & If(granules = 1, " granule", " granules") & " (bits 4-0 plus 1)"
            If h.SectorsPerGranule > 0 Then text &= ": " & Num(granules * h.SectorsPerGranule) & " sectors"
            Field(lb, st, offsets, HexOf(bytes, off + p, 2), "Extent " & Num(pair + 1), text)
        Next
    End Sub

    ''' <summary>The name of the file an extended entry belongs to, found by following its "previous entry" links.</summary>
    Private Function PrimaryNameOf(bytes As Byte(), sector As Integer, entry As Integer, sectors As Integer) As String
        Dim s As Integer = sector
        Dim e As Integer = entry
        For hop As Integer = 1 To 64
            Dim off As Integer = s * SectorSize + e * EntrySize
            If Not IsExtended(bytes, s, e) Then
                If (bytes(off) And &H10) <> 0 AndAlso NameIsText(bytes, off) Then Return EntryName(bytes, off)
                Exit For
            End If
            Dim prev As Integer = bytes(off + 1)
            s = (prev And 31) + 2
            e = prev >> 5
            If s >= sectors Then Exit For
        Next
        Return "a file this view could not trace"
    End Function

    Private Sub HitLine(lb As Lb, bytes As Byte(), sector As Integer, entry As Integer, sectors As Integer, hit As Integer, extended As Boolean)
        Dim off As Integer = sector * SectorSize + entry * EntrySize
        Dim inUse As Boolean = (bytes(off) And &H10) <> 0
        If hit < 0 Then
            SubNote(lb, "The HIT has no slot for this sector.")
            Return
        End If
        Dim dec As Integer = (entry << 5) Or (sector - 2)
        Dim lead As String = "HIT byte " & Hx(hit) & " at " & Hx(dec) & ": "
        If Not inUse Then
            SubNote(lb, lead & If(hit = 0, "a free slot, as it should be for an entry not in use", "not 00, though the entry is not in use"), If(hit = 0, DirStyle.Note, DirStyle.Warn))
        ElseIf hit = 0 Then
            SubNote(lb, lead & "a free slot, so the DOS cannot find this entry: it is left over from an earlier directory, not a file", DirStyle.Warn)
        ElseIf extended Then
            SubNote(lb, lead & "an extended entry carries the hash of the file it continues")
        Else
            Dim want As Integer = NameHash(bytes, off)
            If want = hit Then
                SubNote(lb, lead & "matches the hash of the name")
            ElseIf hit = &H2C AndAlso want = &HC4 Then
                SubNote(lb, lead & "what TRSDOS 2.x and NEWDOS 2.1 write for DIR/SYS, whose name hashes to C4")
            Else
                SubNote(lb, lead & "the name hashes to " & Hx(want) & ", so the two do not match", DirStyle.Warn)
            End If
        End If
    End Sub

End Module
