' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  SectorEdit.vb — what the sector editor needs that is not a window.
'
'  The Sector map shows a floppy's sectors from "sectors --json --contents".
'  The sector editor lets one of them be changed as a hex dump and writes it
'  back with trs80-tool's own "disk IMAGE --force place FILE --at C/S/N": a
'  256-byte host file goes to that one sector, which keeps its place on the
'  track, its density and its data address mark, and gets a correct data CRC.
'  (Checked on trs80-tool 6.1.0 with a directory sector of a TRSDOS 2.3 DMK:
'  the address mark stayed FAh and the image differed only in the changed
'  byte and the CRC.) --force is needed because every sector is free, in a
'  file or in the directory, and place refuses all three without it.
'
'  This file says which sectors may not be edited, turns the edited dump back
'  into bytes, and does the write and the read back. A sector is refused when
'  writing it could hide damage or undo copy protection: no data, a CRC
'  error, a size other than 256 bytes, a number outside the usual ones or on
'  the track twice, or a sector or track that "sectors --protection" names.
' ============================================================================

Option Strict On
Option Explicit On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Threading.Tasks

''' <summary>What came of writing a sector.</summary>
Public Class SectorWriteOutcome
    ''' <summary>trs80-tool wrote the image.</summary>
    Public Property Written As Boolean
    ''' <summary>The sector reads back as edited, with a good CRC, and no other sector changed.</summary>
    Public Property Verified As Boolean
    ''' <summary>What trs80-tool printed.</summary>
    Public Property ToolText As String = ""
    ''' <summary>Why it failed, or what the read back found; "" when all is well.</summary>
    Public Property Problem As String = ""
    ''' <summary>The sectors as read after the write; Nothing when that read failed.</summary>
    Public Property After As Trs80Tool.SectorsInfileJson
End Class

Public NotInheritable Class SectorEdit

    Private Sub New()
    End Sub

    ''' <summary>The only sector size the editor takes on.</summary>
    Public Const SectorBytes As Integer = 256

    ''' <summary>A sector's place as "disk place --at" takes it: cylinder/side/sector, decimal.</summary>
    Public Shared Function PositionOf(sj As Trs80Tool.SectorJson) As String
        Dim inv As CultureInfo = CultureInfo.InvariantCulture
        Return sj.Cylinder.ToString(inv) & "/" & sj.Side.ToString(inv) & "/" & sj.Sector.ToString(inv)
    End Function

    ''' <summary>
    ''' Why a sector may not be edited, in the language in force; Nothing when it may. info is the whole
    ''' "sectors --contents --protection" reading the sector came from.
    ''' </summary>
    Public Shared Function Refusal(info As Trs80Tool.SectorsInfileJson, sj As Trs80Tool.SectorJson) As String
        If sj Is Nothing OrElse sj.Missing Then Return UiText.T("dlg.sectoredit.refuse.missing")
        If sj.CrcError.HasValue AndAlso sj.CrcError.Value Then Return UiText.T("dlg.sectoredit.refuse.crc")
        Dim data As Byte() = sj.GetBytes()
        If data Is Nothing Then Return UiText.T("dlg.sectoredit.refuse.missing")
        If data.Length <> SectorBytes OrElse (sj.Size.HasValue AndAlso sj.Size.Value <> SectorBytes) Then
            Return UiText.T("dlg.sectoredit.refuse.size", If(sj.Size.HasValue, sj.Size.Value, data.Length).ToString(CultureInfo.InvariantCulture))
        End If
        If sj.OutsideUsualNumbers Then Return UiText.T("dlg.sectoredit.refuse.stray")
        If info Is Nothing OrElse info.Sectors Is Nothing Then Return UiText.T("dlg.sectoredit.refuse.missing")
        Dim same As Integer = 0
        For Each other In info.Sectors
            If other.Cylinder = sj.Cylinder AndAlso other.Side = sj.Side AndAlso other.Sector = sj.Sector Then same += 1
        Next
        If same > 1 Then Return UiText.T("dlg.sectoredit.refuse.duplicate")
        ' Without the tool's word on copy protection nothing is written.
        If info.Protection Is Nothing Then Return UiText.T("dlg.sectoredit.refuse.noreport")
        For Each sign In info.Protection
            ' "info" is the tool saying that something odd is not protection.
            If String.Equals(sign.Verdict, "info", StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim named As Boolean = False
            If sign.Sectors IsNot Nothing Then
                For Each place In sign.Sectors
                    If place.Cylinder = sj.Cylinder AndAlso place.Side = sj.Side AndAlso place.Sector = sj.Sector Then named = True
                Next
            End If
            If sign.Tracks IsNot Nothing Then
                For Each track In sign.Tracks
                    If track.Cylinder = sj.Cylinder AndAlso track.Side = sj.Side Then named = True
                Next
            End If
            If named Then Return UiText.T("dlg.sectoredit.refuse.protection", If(sign.Message, ""))
        Next
        Return Nothing
    End Function

    ''' <summary>The dump the editor shows: TextUtil.HexDump's lines (offset, sixteen bytes, the characters between bars).</summary>
    Public Shared Function Dump(data As Byte()) As String
        Return TextUtil.HexDump(data).Replace(vbCrLf, vbLf).TrimEnd(ControlChars.Lf)
    End Function

    ''' <summary>
    ''' Reads an edited dump back into bytes. On each line a four-digit offset at the start and everything
    ''' from the first bar on are skipped; what is left must be hex bytes of one or two digits. False, with
    ''' the reason in the language in force, when a line is not that or the count is not the sector's.
    ''' </summary>
    Public Shared Function TryParse(text As String, expected As Integer, ByRef data As Byte(), ByRef problem As String) As Boolean
        data = Nothing
        problem = Nothing
        Dim bytes As New List(Of Byte)(expected)
        Dim lines As String() = If(text, "").Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(ControlChars.Lf)
        For n As Integer = 0 To lines.Length - 1
            Dim line As String = lines(n)
            Dim bar As Integer = line.IndexOf("|"c)
            If bar >= 0 Then line = line.Substring(0, bar)
            Dim tokens As String() = line.Split(New Char() {" "c, ControlChars.Tab, ","c}, StringSplitOptions.RemoveEmptyEntries)
            For k As Integer = 0 To tokens.Length - 1
                Dim token As String = tokens(k).TrimEnd(":"c)
                ' The offset column.
                If k = 0 AndAlso (token.Length = 4 OrElse tokens(k).EndsWith(":", StringComparison.Ordinal)) AndAlso IsHex(token) Then Continue For
                Dim value As Integer
                If token.Length < 1 OrElse token.Length > 2 OrElse Not IsHex(token) OrElse
                   Not Integer.TryParse(token, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, value) Then
                    problem = UiText.T("dlg.sectoredit.badhex", (n + 1).ToString(CultureInfo.InvariantCulture), tokens(k))
                    Return False
                End If
                bytes.Add(CByte(value))
            Next
        Next
        If bytes.Count <> expected Then
            problem = UiText.T("dlg.sectoredit.badcount", expected.ToString(CultureInfo.InvariantCulture), bytes.Count.ToString(CultureInfo.InvariantCulture))
            Return False
        End If
        data = bytes.ToArray()
        Return True
    End Function

    Private Shared Function IsHex(text As String) As Boolean
        If text.Length = 0 Then Return False
        For Each ch As Char In text
            If Not Uri.IsHexDigit(ch) Then Return False
        Next
        Return True
    End Function

    ''' <summary>How many bytes differ.</summary>
    Public Shared Function Differences(a As Byte(), b As Byte()) As Integer
        If a Is Nothing OrElse b Is Nothing Then Return 0
        Dim count As Integer = Math.Abs(a.Length - b.Length)
        For i As Integer = 0 To Math.Min(a.Length, b.Length) - 1
            If a(i) <> b(i) Then count += 1
        Next
        Return count
    End Function

    ''' <summary>
    ''' Writes the bytes to the sector with "disk place" and reads the whole floppy back. The outcome is
    ''' Verified only when the sector then holds exactly these bytes with a good CRC and every other
    ''' sector has the bytes and the state it had in before. Never throws.
    ''' </summary>
    Public Shared Async Function WriteAsync(tool As Trs80Tool, imagePath As String, before As Trs80Tool.SectorsInfileJson,
                                            sj As Trs80Tool.SectorJson, data As Byte()) As Task(Of SectorWriteOutcome)
        Dim outcome As New SectorWriteOutcome()
        Dim folder As String = Path.Combine(Path.GetTempPath(), "TRSToolGui-sector-" & Guid.NewGuid().ToString("N"))
        Try
            Directory.CreateDirectory(folder)
            ' Not .cmd or .3bn: place would lay those out as they load in memory.
            Dim host As String = Path.Combine(folder, "sector.bin")
            File.WriteAllBytes(host, data)
            Dim r As ToolResult = Await tool.DiskPlaceAsync(imagePath, host, PositionOf(sj), True)
            outcome.ToolText = (If(r.StdOut, "").Trim() & vbLf & If(r.StdErr, "").Trim()).Trim()
            outcome.Written = r.Succeeded
            If Not r.Succeeded Then
                outcome.Problem = r.ErrorText
                Return outcome
            End If
        Catch ex As Exception
            outcome.Problem = ex.Message
            Return outcome
        Finally
            Try
                If Directory.Exists(folder) Then Directory.Delete(folder, True)
            Catch
            End Try
        End Try

        Try
            outcome.After = Await tool.SectorsInfileAsync(imagePath, True, False, before IsNot Nothing AndAlso before.Protection IsNot Nothing)
        Catch ex As Exception
            outcome.Problem = ex.Message
            Return outcome
        End Try
        Dim found As Trs80Tool.SectorJson = Nothing
        Dim others As Integer = 0
        Dim afterList As List(Of Trs80Tool.SectorJson) = outcome.After.Sectors
        Dim beforeList As List(Of Trs80Tool.SectorJson) = If(before Is Nothing, Nothing, before.Sectors)
        For i As Integer = 0 To afterList.Count - 1
            Dim now As Trs80Tool.SectorJson = afterList(i)
            If now.Cylinder = sj.Cylinder AndAlso now.Side = sj.Side AndAlso now.Sector = sj.Sector Then
                found = now
                Continue For
            End If
            If beforeList Is Nothing Then Continue For
            ' The tool lists the sectors in the same order both times.
            Dim was As Trs80Tool.SectorJson = If(i < beforeList.Count, beforeList(i), Nothing)
            If was Is Nothing OrElse was.Cylinder <> now.Cylinder OrElse was.Side <> now.Side OrElse was.Sector <> now.Sector OrElse
               was.Missing <> now.Missing OrElse was.IsBad <> now.IsBad OrElse Not String.Equals(was.Contents, now.Contents, StringComparison.Ordinal) OrElse
               Not String.Equals(was.Density, now.Density, StringComparison.Ordinal) OrElse Not Nullable.Equals(was.DataAddressMark, now.DataAddressMark) Then
                others += 1
            End If
        Next
        If beforeList IsNot Nothing AndAlso beforeList.Count <> afterList.Count Then others += Math.Abs(beforeList.Count - afterList.Count)
        Dim faults As New List(Of String)()
        If found Is Nothing Then
            faults.Add(UiText.T("dlg.sectoredit.verify.gone"))
        Else
            Dim back As Byte() = found.GetBytes()
            If back Is Nothing OrElse Differences(back, data) <> 0 OrElse found.IsBad OrElse
               Not String.Equals(found.Density, sj.Density, StringComparison.Ordinal) OrElse Not Nullable.Equals(found.DataAddressMark, sj.DataAddressMark) Then
                faults.Add(UiText.T("dlg.sectoredit.verify.differs"))
            End If
        End If
        If others > 0 Then faults.Add(UiText.T("dlg.sectoredit.verify.other", others.ToString(CultureInfo.InvariantCulture)))
        outcome.Verified = faults.Count = 0
        outcome.Problem = String.Join("; ", faults)
        Return outcome
    End Function

End Class
