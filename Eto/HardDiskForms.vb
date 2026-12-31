' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  HardDiskForms.vb — hard disk dialogs of the Eto.Forms program:
'  CreateHardDiskForm (File → New hard disk image) and PartitionAddForm
'  (View → Partition → Add a partition). Each hands back a DOS name and the
'  option words for trs80-tool.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports Eto.Drawing
Imports Eto.Forms

''' <summary>File → New hard disk image: the words for "disk NEW.hdv create [DOS] ...".</summary>
Public Class CreateHardDiskForm
    Inherits OkCancelDialog

    Private ReadOnly _numCyl As New NumericStepper With {.MinValue = 1, .MaxValue = 1023, .Value = 840, .DecimalPlaces = 0, .Width = 90}
    Private ReadOnly _numHeads As New NumericStepper With {.MinValue = 1, .MaxValue = 8, .Value = 6, .DecimalPlaces = 0, .Width = 70}
    Private ReadOnly _rbBlank, _rbLdos, _rbLsdos As RadioButton
    Private ReadOnly _chkPartitions As New CheckBox With {.Text = UiText.T("dlg.newhd.parts")}
    Private ReadOnly _numPartitions As New NumericStepper With {.MinValue = 1, .MaxValue = 26, .Value = 4, .DecimalPlaces = 0, .Width = 70, .Enabled = False}
    Private ReadOnly _cmbModel As New DropDown With {.Width = 110}
    Private ReadOnly _txtName As New TextBox With {.Width = 110, .MaxLength = 8}
    Private ReadOnly _lblModel As New Label With {.Text = UiText.T("dlg.newhd.model"), .VerticalAlignment = VerticalAlignment.Center}
    Private ReadOnly _lblName As New Label With {.Text = UiText.T("dlg.newhd.name"), .VerticalAlignment = VerticalAlignment.Center}
    Private ReadOnly _chkBoot As New CheckBox With {.Text = UiText.T("dlg.newhd.boot")}
    Private ReadOnly _chkMinimal As New CheckBox With {.Text = UiText.T("dlg.newfloppy.minimal")}
    Private ReadOnly _canBoot As Boolean

    ''' <summary>canBoot: trs80-tool makes hard disks that boot ("create --system"), so the two rows for it are shown.</summary>
    Public Sub New(Optional canBoot As Boolean = False)
        MyBase.New(UiText.T("dlg.newhd.title"))
        _canBoot = canBoot
        _rbLsdos = New RadioButton With {.Text = UiText.T("dlg.newhd.lsdos"), .Checked = True}
        _rbLdos = New RadioButton(_rbLsdos) With {.Text = UiText.T("dlg.newhd.ldos")}
        _rbBlank = New RadioButton(_rbLsdos) With {.Text = UiText.T("dlg.newhd.blank")}
        _cmbModel.Items.Add(UiText.T("word.model3"))
        _cmbModel.Items.Add(UiText.T("word.model1"))
        _cmbModel.SelectedIndex = 0
        ' The four spaces before the second label are the gap between the two fields, not text.
        Dim g1 As GroupBox = Ui.Group(UiText.T("dlg.newhd.shape"),
            Ui.Across(New Label With {.Text = UiText.T("dlg.newhd.cylinders"), .VerticalAlignment = VerticalAlignment.Center}, _numCyl, New Label With {.Text = "    " & UiText.T("dlg.newhd.heads"), .VerticalAlignment = VerticalAlignment.Center}, _numHeads))
        Dim inner As TableLayout = Ui.Fields(
            _chkPartitions, Ui.Across(_numPartitions, Ui.Lbl(UiText.T("dlg.newhd.partshint"), True)),
            _lblModel, Ui.Across(_cmbModel),
            _lblName, Ui.Across(_txtName, Ui.Lbl(UiText.T("dlg.newhd.namehint"), True)))
        Dim contents As New List(Of Control) From {_rbLsdos, _rbLdos, _rbBlank, New Panel With {.Padding = New Padding(20, 4, 0, 0), .Content = inner}}
        If _canBoot Then
            _chkBoot.Checked = True
            contents.Add(New Panel With {.Padding = New Padding(20, 4, 0, 0), .Content = Ui.Down(Nothing, _chkBoot, New Panel With {.Padding = New Padding(20, 0, 0, 0), .Content = _chkMinimal})})
        End If
        Dim g2 As GroupBox = Ui.Group(UiText.T("dlg.newhd.contents"), Ui.Down(Nothing, contents.ToArray()))
        Finish(Ui.Down(Nothing, g1, g2), UiText.T("btn.create"))
        AddHandler _chkBoot.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _rbBlank.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _rbLdos.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _rbLsdos.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _chkPartitions.CheckedChanged, Sub() UpdateEnabled()
        UpdateEnabled()
    End Sub

    ''' <summary>True when the disk is to boot: "create --system".</summary>
    Private ReadOnly Property Bootable As Boolean
        Get
            Return _canBoot AndAlso Not _rbBlank.Checked AndAlso Ui.IsOn(_chkBoot)
        End Get
    End Property

    Private Sub UpdateEnabled()
        Dim withDos As Boolean = Not _rbBlank.Checked
        _chkPartitions.Enabled = withDos
        _numPartitions.Enabled = withDos AndAlso Ui.IsOn(_chkPartitions)
        _cmbModel.Enabled = _rbLdos.Checked
        _lblModel.Enabled = _rbLdos.Checked
        _txtName.Enabled = withDos
        _lblName.Enabled = withDos
        _chkBoot.Enabled = withDos
        _chkMinimal.Enabled = Bootable
        ' A disk that boots has six partitions at most: the DOS has eight drives and the floppies need some.
        Dim most As Double = If(Bootable, 6.0, 26.0)
        If _numPartitions.Value > most Then _numPartitions.Value = most
        _numPartitions.MaxValue = most
    End Sub

    ''' <summary>The DOS word for "create", or Nothing for a blank image.</summary>
    Public ReadOnly Property DosName As String
        Get
            If _rbBlank.Checked Then Return Nothing
            Return If(_rbLdos.Checked, "ldos-5.3", "lsdos-6.3")
        End Get
    End Property

    Public Function OptionWords() As List(Of String)
        Dim w As New List(Of String) From {
            "--cylinders", CInt(_numCyl.Value).ToString(CultureInfo.InvariantCulture),
            "--heads", CInt(_numHeads.Value).ToString(CultureInfo.InvariantCulture)}
        If Not _rbBlank.Checked Then
            If Ui.IsOn(_chkPartitions) Then
                w.Add("--partitions") : w.Add(CInt(_numPartitions.Value).ToString(CultureInfo.InvariantCulture))
            End If
            If _rbLdos.Checked Then
                w.Add("--model") : w.Add(If(_cmbModel.SelectedIndex = 1, "1", "3"))
            End If
            Dim name As String = _txtName.Text.Trim().ToUpperInvariant()
            If name.Length > 0 Then
                w.Add("--name") : w.Add(name)
            End If
            If Bootable Then
                w.Add("--system")
                If Ui.IsOn(_chkMinimal) Then w.Add("--minimal")
            End If
        End If
        Return w
    End Function
End Class

''' <summary>View → Partition → Add a partition: the words for "disk IMG partition --add DOS ...".</summary>
Public Class PartitionAddForm
    Inherits OkCancelDialog

    Private ReadOnly _rbLdos, _rbLsdos As RadioButton
    Private ReadOnly _cmbModel As New DropDown With {.Width = 110}
    Private ReadOnly _chkCyl As New CheckBox With {.Text = UiText.T("dlg.partadd.cylinders")}
    Private ReadOnly _numCyl As New NumericStepper With {.MinValue = 35, .MaxValue = 203, .Value = 203, .DecimalPlaces = 0, .Width = 80, .Enabled = False}
    Private ReadOnly _txtName As New TextBox With {.Width = 110, .MaxLength = 8}
    Private ReadOnly _lblModel As New Label With {.Text = "    " & UiText.T("dlg.partadd.model"), .VerticalAlignment = VerticalAlignment.Center}

    Public Sub New()
        MyBase.New(UiText.T("dlg.partadd.title"))
        _rbLsdos = New RadioButton With {.Text = UiText.T("dos.lsdos63.m4"), .Checked = True}
        _rbLdos = New RadioButton(_rbLsdos) With {.Text = UiText.T("dlg.partadd.ldos")}
        _cmbModel.Items.Add(UiText.T("word.model3"))
        _cmbModel.Items.Add(UiText.T("word.model1"))
        _cmbModel.SelectedIndex = 0
        Finish(Ui.Down(Nothing,
                       Ui.Lbl(UiText.T("dlg.partadd.intro")),
                       _rbLsdos,
                       Ui.Across(_rbLdos, _lblModel, _cmbModel),
                       Ui.Fields(_chkCyl, Ui.Across(_numCyl, Ui.Lbl(UiText.T("dlg.partadd.cylhint"), True)),
                                 UiText.T("dlg.partadd.name"), Ui.Across(_txtName, Ui.Lbl(UiText.T("dlg.partadd.namehint"), True)))), UiText.T("btn.add"))
        AddHandler _rbLdos.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _chkCyl.CheckedChanged, Sub() UpdateEnabled()
        UpdateEnabled()
    End Sub

    Private Sub UpdateEnabled()
        _cmbModel.Enabled = _rbLdos.Checked
        _lblModel.Enabled = _rbLdos.Checked
        _numCyl.Enabled = Ui.IsOn(_chkCyl)
    End Sub

    Public ReadOnly Property DosName As String
        Get
            Return If(_rbLdos.Checked, "ldos-5.3", "lsdos-6.3")
        End Get
    End Property

    Public Function OptionWords() As List(Of String)
        Dim w As New List(Of String)
        If Ui.IsOn(_chkCyl) Then
            w.Add("--cylinders") : w.Add(CInt(_numCyl.Value).ToString(CultureInfo.InvariantCulture))
        End If
        Dim name As String = _txtName.Text.Trim().ToUpperInvariant()
        If name.Length > 0 Then
            w.Add("--name") : w.Add(name)
        End If
        If _rbLdos.Checked Then
            w.Add("--model") : w.Add(If(_cmbModel.SelectedIndex = 1, "1", "3"))
        End If
        Return w
    End Function
End Class
