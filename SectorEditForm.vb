' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  SectorEditForm.vb — the sector editor, opened from the Sector map with
'  "Edit sector...". One 256-byte sector as a hex dump in a text box: change
'  the hex, press "Write to disk", and trs80-tool's "disk place" puts the
'  bytes back on that sector with a correct data CRC. The floppy is then read
'  again and the write is called good only when the sector holds the edited
'  bytes, its CRC checks, and no other sector changed. Which sectors are
'  refused, the parsing of the dump and the write itself are in
'  Core\SectorEdit.vb, shared with the Linux and Mac window.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Threading.Tasks
Imports System.Windows.Forms

Public Class SectorEditForm
    Inherits Form

    Private ReadOnly _disk As DiskImage
    Private _info As Trs80Tool.SectorsInfileJson
    Private _sector As Trs80Tool.SectorJson
    Private _original As Byte()

    Private ReadOnly _lblHeader As New Label()
    Private ReadOnly _lblHint As New Label()
    Private ReadOnly _box As New TextBox()
    Private ReadOnly _lblState As New Label()
    Private ReadOnly _btnWrite As New Button()
    Private ReadOnly _btnTidy As New Button()
    Private ReadOnly _btnRevert As New Button()
    Private ReadOnly _btnClose As New Button()
    Private ReadOnly _panelButtons As New Panel()

    Private Shared ReadOnly MonoFont As New Font(HostPlatform.MonospaceFontName, 10.0F)

    ''' <summary>True once a sector has been written, so the map that opened this reads the disk again.</summary>
    Public ReadOnly Property Wrote As Boolean
        Get
            Return _wrote
        End Get
    End Property
    Private _wrote As Boolean

    Public Sub New(disk As DiskImage, info As Trs80Tool.SectorsInfileJson, sector As Trs80Tool.SectorJson)
        Icon = Program.WindowIcon
        _disk = disk
        _info = info
        _sector = sector
        _original = sector.GetBytes()
        BuildUi()
        ShowBytes(_original)
    End Sub

    Private Sub BuildUi()
        Dim inv As CultureInfo = CultureInfo.InvariantCulture
        Text = UiText.T("dlg.sectoredit.title", _sector.Cylinder.ToString(inv), _sector.Side.ToString(inv), _sector.Sector.ToString(inv), Path.GetFileName(_disk.Path))
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(760, 520)
        MinimumSize = New Size(640, 420)
        ShowInTaskbar = False
        MinimizeBox = False

        _lblHeader.Dock = DockStyle.Top
        _lblHeader.Height = 40
        _lblHeader.Padding = New Padding(8, 6, 8, 0)
        _lblHeader.Text = _sector.HeaderText & vbCrLf &
                          If(_sector.Files IsNot Nothing AndAlso _sector.Files.Count > 0,
                             UiText.T(If(_sector.Files.Count = 1, "dlg.sectormap.fileat", "dlg.sectormap.filesat"), String.Join(", ", _sector.Files)),
                             UiText.T("dlg.sectormap.nofile"))

        _lblHint.Dock = DockStyle.Top
        _lblHint.Height = 36
        _lblHint.Padding = New Padding(8, 0, 8, 0)
        _lblHint.ForeColor = SystemColors.GrayText
        _lblHint.Text = UiText.T("dlg.sectoredit.hint")
        UiFit.FitWrapped(_lblHint, ClientSize.Width)

        With _box
            .Multiline = True
            .AcceptsReturn = True
            .ScrollBars = ScrollBars.Both
            .WordWrap = False
            .Font = MonoFont
            .Dock = DockStyle.Fill
            .BackColor = SystemColors.Window
            .MaxLength = 8192
        End With
        AddHandler _box.TextChanged, Sub() ShowState()

        _lblState.Dock = DockStyle.Bottom
        _lblState.Height = 22
        _lblState.Padding = New Padding(8, 0, 8, 0)
        _lblState.TextAlign = ContentAlignment.MiddleLeft

        _panelButtons.Dock = DockStyle.Bottom
        _panelButtons.Height = 40
        _btnWrite.Text = UiText.T("btn.writesector") : _btnWrite.Bounds = New Rectangle(8, 7, 120, 26)
        _btnTidy.Text = UiText.T("btn.tidydump") : _btnTidy.Bounds = New Rectangle(134, 7, 90, 26)
        _btnRevert.Text = UiText.T("btn.revert") : _btnRevert.Bounds = New Rectangle(230, 7, 90, 26)
        UiFit.ButtonRowLeft(8, 6, _btnWrite, _btnTidy, _btnRevert)
        _btnWrite.Top = 7 : _btnTidy.Top = 7 : _btnRevert.Top = 7
        _btnClose.Text = UiText.T("btn.close") : _btnClose.Bounds = New Rectangle(660, 7, 80, 26) : _btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
        UiFit.FitButton(_btnClose)
        _btnClose.Left = ClientSize.Width - _btnClose.Width - 12
        AddHandler _btnWrite.Click, Async Sub() Await WriteAsync()
        AddHandler _btnTidy.Click, Sub() Tidy()
        AddHandler _btnRevert.Click, Sub() ShowBytes(_original)
        AddHandler _btnClose.Click, Sub() Close()
        _panelButtons.Controls.AddRange(New Control() {_btnWrite, _btnTidy, _btnRevert, _btnClose})

        Controls.Add(_box)
        Controls.Add(_lblHint)
        Controls.Add(_lblHeader)
        Controls.Add(_lblState)
        Controls.Add(_panelButtons)
        CancelButton = _btnClose
    End Sub

    Private Sub ShowBytes(data As Byte())
        _box.Text = SectorEdit.Dump(data).Replace(vbLf, vbCrLf)
        _box.Select(0, 0)
        ShowState()
    End Sub

    ''' <summary>The line under the box: how many bytes differ from the disk, or what is wrong with the hex.</summary>
    Private Sub ShowState()
        Dim data As Byte() = Nothing
        Dim problem As String = Nothing
        If Not SectorEdit.TryParse(_box.Text, _original.Length, data, problem) Then
            _lblState.ForeColor = Color.Firebrick
            _lblState.Text = problem
            _btnWrite.Enabled = False
            Return
        End If
        Dim changed As Integer = SectorEdit.Differences(_original, data)
        _lblState.ForeColor = SystemColors.ControlText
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
            MessageBox.Show(Me, problem, UiText.T("caption.sectoredit"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub

    Private Async Function WriteAsync() As Task
        Dim title As String = UiText.T("caption.sectoredit")
        Dim data As Byte() = Nothing
        Dim problem As String = Nothing
        If Not SectorEdit.TryParse(_box.Text, _original.Length, data, problem) Then
            MessageBox.Show(Me, problem, title, MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Dim changed As Integer = SectorEdit.Differences(_original, data)
        If changed = 0 Then
            MessageBox.Show(Me, UiText.T("msg.sectoredit.nochange"), title, MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Dim inv As CultureInfo = CultureInfo.InvariantCulture
        Dim question As String = UiText.TCrLf("msg.sectoredit.confirm", changed.ToString(inv), _sector.Cylinder.ToString(inv), _sector.Side.ToString(inv),
                                              _sector.Sector.ToString(inv), Path.GetFileName(_disk.Path))
        If _sector.Files IsNot Nothing AndAlso _sector.Files.Count > 0 Then question &= UiText.TCrLf("msg.sectoredit.confirm.files", String.Join(", ", _sector.Files))
        If MessageBox.Show(Me, question, title, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return

        UseWaitCursor = True
        _btnWrite.Enabled = False
        Dim outcome As SectorWriteOutcome = Await SectorEdit.WriteAsync(Program.Tool, _disk.Path, _info, _sector, data)
        UseWaitCursor = False
        If Not outcome.Written Then
            MessageBox.Show(Me, UiText.TCrLf("msg.sectoredit.failed", outcome.Problem), title, MessageBoxButtons.OK, MessageBoxIcon.Error)
            ShowState()
            Return
        End If
        _wrote = True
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
            MessageBox.Show(Me, UiText.TCrLf("msg.sectoredit.written", data.Length.ToString(inv)), title, MessageBoxButtons.OK, MessageBoxIcon.Information)
        Else
            MessageBox.Show(Me, UiText.TCrLf("msg.sectoredit.notverified", outcome.Problem), title, MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
        ShowBytes(_original)
    End Function

End Class
