' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  SectorEditForm.vb — the sector editor in the Eto.Forms program, opened from
'  the Sector map with "Edit sector...". One 256-byte sector as a hex dump in
'  a text box: change the hex, press "Write to disk", and trs80-tool's "disk
'  place" puts the bytes back on that sector with a correct data CRC. The
'  floppy is then read again and the write is called good only when the
'  sector holds the edited bytes, its CRC checks, and no other sector
'  changed. The rules, the parsing and the write are in Core\SectorEdit.vb,
'  the same as the Windows program uses.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.Threading.Tasks
Imports Eto.Drawing
Imports Eto.Forms

Public Class SectorEditForm
    Inherits Dialog

    Private ReadOnly _disk As DiskImage
    Private _info As Trs80Tool.SectorsInfileJson
    Private _sector As Trs80Tool.SectorJson
    Private _original As Byte()

    Private ReadOnly _box As New TextArea With {.Wrap = False, .Font = Ui.Mono(10.0F)}
    Private ReadOnly _lblState As New Label()
    Private ReadOnly _btnWrite As New Button With {.Text = UiText.T("btn.writesector")}

    ''' <summary>True once a sector has been written, so the map that opened this reads the disk again.</summary>
    Public Property Wrote As Boolean

    Public Sub New(disk As DiskImage, info As Trs80Tool.SectorsInfileJson, sector As Trs80Tool.SectorJson)
        _disk = disk
        _info = info
        _sector = sector
        _original = sector.GetBytes()
        Dim inv As CultureInfo = CultureInfo.InvariantCulture
        Title = UiText.T("dlg.sectoredit.title", _sector.Cylinder.ToString(inv), _sector.Side.ToString(inv), _sector.Sector.ToString(inv), Path.GetFileName(_disk.Path))
        Icon = Ui.AppIcon
        ClientSize = New Size(780, 540)
        MinimumSize = New Size(640, 420)
        Resizable = True
        Padding = New Padding(Ui.Margin)

        Dim header As String = _sector.HeaderText & vbLf &
                               If(_sector.Files IsNot Nothing AndAlso _sector.Files.Count > 0,
                                  UiText.T(If(_sector.Files.Count = 1, "dlg.sectormap.fileat", "dlg.sectormap.filesat"), String.Join(", ", _sector.Files)),
                                  UiText.T("dlg.sectormap.nofile"))
        AddHandler _box.TextChanged, Sub() ShowState()
        AddHandler _btnWrite.Click, Async Sub() Await WriteAsync()
        Dim close As Button = Ui.Btn(UiText.T("btn.close"), Sub() Me.Close())
        Dim buttons As TableLayout = Ui.Across(_btnWrite, Ui.Btn(UiText.T("btn.tidydump"), Sub() Tidy()),
                                               Ui.Btn(UiText.T("btn.revert"), Sub() ShowBytes(_original)), Nothing, close)
        Content = Ui.Down(_box, Ui.Lbl(header), Ui.Wrapped(UiText.T("dlg.sectoredit.hint"), 740), _box, _lblState, buttons)
        AbortButton = close
        ShowBytes(_original)
    End Sub

    Private Sub ShowBytes(data As Byte())
        _box.Text = SectorEdit.Dump(data)
        Try
            _box.CaretIndex = 0
        Catch
        End Try
        ShowState()
    End Sub

    ''' <summary>The line under the box: how many bytes differ from the disk, or what is wrong with the hex.</summary>
    Private Sub ShowState()
        Dim data As Byte() = Nothing
        Dim problem As String = Nothing
        If Not SectorEdit.TryParse(_box.Text, _original.Length, data, problem) Then
            _lblState.TextColor = Colors.Firebrick
            _lblState.Text = problem
            _btnWrite.Enabled = False
            Return
        End If
        Dim changed As Integer = SectorEdit.Differences(_original, data)
        _lblState.TextColor = SystemColors.ControlText
        _lblState.Text = If(changed = 0, UiText.T("dlg.sectoredit.unchanged"),
                            UiText.T("dlg.sectoredit.changed", changed.ToString(CultureInfo.InvariantCulture), _original.Length.ToString(CultureInfo.InvariantCulture)))
        _btnWrite.Enabled = changed > 0
    End Sub

    ''' <summary>Writes the dump out again from the bytes in it, which brings the characters between the bars up to date.</summary>
    Private Sub Tidy()
        Dim data As Byte() = Nothing
        Dim problem As String = Nothing
        If SectorEdit.TryParse(_box.Text, _original.Length, data, problem) Then
            ShowBytes(data)
        Else
            Ui.Warn(Me, problem, UiText.T("caption.sectoredit"))
        End If
    End Sub

    Private Async Function WriteAsync() As Task
        Dim caption As String = UiText.T("caption.sectoredit")
        Dim data As Byte() = Nothing
        Dim problem As String = Nothing
        If Not SectorEdit.TryParse(_box.Text, _original.Length, data, problem) Then
            Ui.Warn(Me, problem, caption)
            Return
        End If
        Dim changed As Integer = SectorEdit.Differences(_original, data)
        If changed = 0 Then
            Ui.Info(Me, UiText.T("msg.sectoredit.nochange"), caption)
            Return
        End If
        Dim inv As CultureInfo = CultureInfo.InvariantCulture
        Dim question As String = UiText.T("msg.sectoredit.confirm", changed.ToString(inv), _sector.Cylinder.ToString(inv), _sector.Side.ToString(inv),
                                          _sector.Sector.ToString(inv), Path.GetFileName(_disk.Path))
        If _sector.Files IsNot Nothing AndAlso _sector.Files.Count > 0 Then question &= UiText.T("msg.sectoredit.confirm.files", String.Join(", ", _sector.Files))
        If Not Ui.Ask(Me, Ui.Lf(question), caption, MessageBoxType.Warning, True) Then Return

        _btnWrite.Enabled = False
        Dim outcome As SectorWriteOutcome = Await SectorEdit.WriteAsync(Program.Tool, _disk.Path, _info, _sector, data)
        If Not outcome.Written Then
            Ui.Fail(Me, Ui.Lf(UiText.T("msg.sectoredit.failed", outcome.Problem)), caption)
            ShowState()
            Return
        End If
        Wrote = True
        If outcome.After IsNot Nothing Then
            ' Go on from the disk as it now is: a second edit starts from these bytes.
            _info = outcome.After
            For Each sj In outcome.After.Sectors
                If sj.Cylinder = _sector.Cylinder AndAlso sj.Side = _sector.Side AndAlso sj.Sector = _sector.Sector AndAlso sj.GetBytes() IsNot Nothing Then
                    _sector = sj
                    _original = sj.GetBytes()
                    Exit For
                End If
            Next
        End If
        If outcome.Verified Then
            Ui.Info(Me, Ui.Lf(UiText.T("msg.sectoredit.written", data.Length.ToString(inv))), caption)
        Else
            Ui.Warn(Me, Ui.Lf(UiText.T("msg.sectoredit.notverified", outcome.Problem)), caption)
        End If
        ShowBytes(_original)
    End Function

End Class
