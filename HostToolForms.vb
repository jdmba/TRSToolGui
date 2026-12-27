' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  HostToolForms.vb — Tools menu windows that work on host files through
'  trs80-tool: Convert file(s) ("convert IN... OUT"), Convert line ends of a
'  text file ("text IN OUT")
'  and Assemble ("asm SRC OUT"). Each builds the option words, runs the tool,
'  shows what it printed, and tells MainForm the output path so it can offer
'  to add the result to the open disk.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Threading.Tasks
Imports System.Windows.Forms

' ---------------------------------------------------------------- Convert file(s)

''' <summary>
''' trs80-tool convert: BAS↔ASC/TXT, CMD↔3BN, programs → CAS/WAV (--baud), ROM/BIN → CMD/3BN (--start), EDTASM and Zeus → ASC/TXT,
''' several inputs → one CAS/WAV, floppy image → DMK/JV1/JV3/HFE/IMD (--force). The output extension decides.
''' </summary>
Public Class ConvertFileForm
    Inherits Form

    Private ReadOnly _lstIn As New ListBox()
    Private ReadOnly _txtOut As New TextBox()
    Private ReadOnly _cmbBaud As New ComboBox() With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 120}
    Private ReadOnly _txtStart As New TextBox() With {.Width = 120}
    Private ReadOnly _chkSystem As New CheckBox() With {.Text = UiText.T("dlg.convert.system"), .AutoSize = True}
    Private ReadOnly _chkCpm As New CheckBox() With {.Text = UiText.T("dlg.convert.cpm"), .AutoSize = True}
    Private ReadOnly _chkForce As New CheckBox() With {.Text = UiText.T("dlg.convert.force"), .AutoSize = True}
    Private ReadOnly _txtResult As New TextBox()
    Private ReadOnly _btnRun As New Button()
    Private ReadOnly _btnClose As New Button()
    Private _outputPath As String = Nothing

    ''' <param name="initialInputs">Files to start with (e.g. one staged from the open disk), or Nothing.</param>
    Public Sub New(initialInputs As IEnumerable(Of String))
        Icon = Program.WindowIcon
        Text = UiText.T("dlg.convert.title")
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(720, 560)
        MinimumSize = New Size(600, 480)
        ShowInTaskbar = False
        Dim y As Integer = 10
        Controls.Add(New Label() With {.Text = UiText.T("dlg.convert.inputs"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _lstIn.Bounds = New Rectangle(12, y, 560, 90)
        _lstIn.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        _lstIn.HorizontalScrollbar = True
        Controls.Add(_lstIn)
        Dim btnAdd As New Button() With {.Text = UiText.T("btn.addellipsis"), .Bounds = New Rectangle(584, y, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        Dim btnRemove As New Button() With {.Text = UiText.T("btn.remove"), .Bounds = New Rectangle(584, y + 32, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnAdd.Click, Sub() AddInputs()
        AddHandler btnRemove.Click, Sub()
                                        If _lstIn.SelectedIndex >= 0 Then _lstIn.Items.RemoveAt(_lstIn.SelectedIndex)
                                    End Sub
        Controls.Add(btnAdd) : Controls.Add(btnRemove)
        If initialInputs IsNot Nothing Then
            For Each f In initialInputs
                _lstIn.Items.Add(f)
            Next
        End If
        y += 100
        Controls.Add(New Label() With {.Text = UiText.T("dlg.convert.output"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _txtOut.Bounds = New Rectangle(12, y, 560, 23)
        _txtOut.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Controls.Add(_txtOut)
        Dim btnOut As New Button() With {.Text = UiText.T("btn.browse"), .Bounds = New Rectangle(584, y - 1, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnOut.Click, Sub() BrowseOutput()
        Controls.Add(btnOut)
        AddHandler _txtOut.TextChanged, Sub() UpdateEnabled()
        y += 34
        Dim lblBaud As New Label() With {.Text = UiText.T("dlg.convert.baud"), .AutoSize = True, .Location = New Point(12, y + 3)}
        Controls.Add(lblBaud)
        ' Only item 0 is text: the others are the numbers trs80-tool is given (SelectedIndex > 0 below).
        _cmbBaud.Items.AddRange(New Object() {UiText.T("dlg.convert.bauddefault"), "250", "500", "1500"})
        _cmbBaud.SelectedIndex = 0
        _cmbBaud.Location = New Point(230, y)
        Controls.Add(_cmbBaud)
        Dim lblStart As New Label() With {.Text = UiText.T("dlg.convert.start"), .AutoSize = True, .Location = New Point(370, y + 3)}
        Controls.Add(lblStart)
        y += 28
        _txtStart.Location = New Point(370, y)
        Controls.Add(_txtStart)
        y += 32
        _chkSystem.Location = New Point(12, y) : y += 24
        _chkCpm.Location = New Point(12, y) : y += 24
        _chkForce.Location = New Point(12, y) : y += 30
        Controls.AddRange(New Control() {_chkSystem, _chkCpm, _chkForce})
        Controls.Add(New Label() With {.Text = UiText.T("msg.engineoutput"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        With _txtResult
            .Multiline = True
            .ReadOnly = True
            .ScrollBars = ScrollBars.Both
            .WordWrap = False
            .Font = New Font(HostPlatform.MonospaceFontName, 9.0F)
            .Bounds = New Rectangle(12, y, 672, 110)
            .Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Bottom
            .BackColor = SystemColors.Window
        End With
        Controls.Add(_txtResult)
        _btnRun.Text = UiText.T("btn.convert")
        _btnRun.Bounds = New Rectangle(504, 486, 90, 26)
        _btnRun.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        AddHandler _btnRun.Click, Async Sub() Await RunAsync()
        _btnClose.Text = UiText.T("btn.close")
        _btnClose.DialogResult = DialogResult.Cancel
        _btnClose.Bounds = New Rectangle(604, 486, 80, 26)
        _btnClose.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        Controls.Add(_btnRun) : Controls.Add(_btnClose)

        ' Make room for the language in force (UiFit.vb); in English nothing here moves. The baud
        ' row is the tight one: the French of "Start address (--start, hex or auto; ROM/BIN -> CMD)"
        ' runs past the window's edge where the English fits.
        UiFit.AfterAll(lblBaud, 8, _cmbBaud)
        UiFit.SpreadRow(16, _cmbBaud, lblStart)
        If _txtStart.Left < lblStart.Left Then _txtStart.Left = lblStart.Left
        UiFit.GrowForm(Me)
        UiFit.ButtonRow(ClientSize.Width - 12, 10, _btnRun, _btnClose)
        _lstIn.Width = Math.Max(_lstIn.Width, btnAdd.Left - _lstIn.Left - 12)
        _txtOut.Width = Math.Max(_txtOut.Width, btnOut.Left - _txtOut.Left - 12)
        _txtResult.Width = Math.Max(_txtResult.Width, ClientSize.Width - 24)

        CancelButton = _btnClose
        UpdateEnabled()
    End Sub

    ''' <summary>The last output written successfully, or Nothing.</summary>
    Public ReadOnly Property OutputPath As String
        Get
            Return _outputPath
        End Get
    End Property

    Private Sub UpdateEnabled()
        Dim ext As String = Path.GetExtension(_txtOut.Text.Trim()).ToLowerInvariant()
        _cmbBaud.Enabled = (ext = ".cas" OrElse ext = ".wav")
        _txtStart.Enabled = (ext = ".cmd" OrElse ext = ".3bn")
        _chkForce.Enabled = (ext = ".dmk" OrElse ext = ".jv1" OrElse ext = ".jv3" OrElse ext = ".hfe" OrElse ext = ".imd")
    End Sub

    Private Sub AddInputs()
        Using ofd As New OpenFileDialog()
            ofd.Title = UiText.T("dlg.convert.pickinputs")
            ofd.Filter = UiText.T("filter.convertin")
            ofd.Multiselect = True
            If ofd.ShowDialog(Me) = DialogResult.OK Then
                For Each f In ofd.FileNames
                    If Not _lstIn.Items.Contains(f) Then _lstIn.Items.Add(f)
                Next
                If _txtOut.Text.Trim().Length = 0 AndAlso _lstIn.Items.Count = 1 Then
                    ' Suggest the natural partner: BAS→ASC, ASC→BAS, CMD→3BN, 3BN→CMD, CAS→CMD, WAV→CAS, image→DMK.
                    Dim first As String = _lstIn.Items(0).ToString()
                    Dim e As String = Path.GetExtension(first).ToLowerInvariant()
                    Dim suggest As String = Nothing
                    Select Case e
                        Case ".bas" : suggest = ".asc"
                        Case ".asc" : suggest = ".bas"
                        Case ".cmd" : suggest = ".3bn"
                        Case ".3bn", ".cas" : suggest = ".cmd"
                        Case ".wav" : suggest = ".cas"
                        Case ".rom", ".bin", ".hex" : suggest = ".cmd"
                        Case ".jv1", ".jv3", ".dsk", ".hfe", ".mfm", ".imd", ".scp" : suggest = ".dmk"
                        Case ".dmk" : suggest = ".jv3"
                    End Select
                    If suggest IsNot Nothing Then _txtOut.Text = Path.ChangeExtension(first, suggest)
                End If
            End If
        End Using
    End Sub

    Private Sub BrowseOutput()
        Using sfd As New SaveFileDialog()
            sfd.Title = UiText.T("dlg.convert.pickoutput")
            sfd.Filter = UiText.T("filter.convertout")
            sfd.OverwritePrompt = True
            If _txtOut.Text.Trim().Length > 0 Then
                Try
                    sfd.InitialDirectory = Path.GetDirectoryName(_txtOut.Text.Trim())
                    sfd.FileName = Path.GetFileName(_txtOut.Text.Trim())
                Catch
                End Try
            End If
            If sfd.ShowDialog(Me) = DialogResult.OK Then _txtOut.Text = sfd.FileName
        End Using
    End Sub

    Public Function OptionWords() As List(Of String)
        Dim w As New List(Of String)
        If _cmbBaud.Enabled AndAlso _cmbBaud.SelectedIndex > 0 Then
            w.Add("--baud") : w.Add(_cmbBaud.SelectedItem.ToString())
        End If
        If _txtStart.Enabled AndAlso _txtStart.Text.Trim().Length > 0 Then
            w.Add("--start") : w.Add(_txtStart.Text.Trim())
        End If
        If _chkSystem.Checked Then w.Add("--system")
        If _chkCpm.Checked Then w.Add("--cpm-records")
        If _chkForce.Enabled AndAlso _chkForce.Checked Then w.Add("--force")
        Return w
    End Function

    Private Async Function RunAsync() As Task
        If _lstIn.Items.Count = 0 Then
            MessageBox.Show(Me, UiText.T("dlg.convert.noinputs"), UiText.T("btn.convert"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Dim outFile As String = _txtOut.Text.Trim()
        If outFile.Length = 0 OrElse Path.GetExtension(outFile).Length = 0 Then
            MessageBox.Show(Me, UiText.T("dlg.convert.nooutput"), UiText.T("btn.convert"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        Dim inputs As New List(Of String)
        For Each o In _lstIn.Items
            inputs.Add(o.ToString())
        Next
        _btnRun.Enabled = False
        UseWaitCursor = True
        Try
            Dim r As ToolResult = Await Program.Tool.ConvertFilesAsync(inputs, outFile, OptionWords())
            _txtResult.Text = (r.CommandLine & vbCrLf & vbCrLf & If(r.Succeeded, r.StdOut, r.ErrorText)).Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Replace(vbLf, vbCrLf)
            If r.Succeeded AndAlso File.Exists(outFile) Then _outputPath = outFile
        Catch ex As Exception
            _txtResult.Text = ex.Message
        Finally
            UseWaitCursor = False
            _btnRun.Enabled = True
        End Try
    End Function
End Class

' ---------------------------------------------------------------- Convert line ends

''' <summary>
''' trs80-tool text IN OUT [--cr | --crlf | --lf]: copy a text file with its line ends converted (trs80-tool
''' 5.14.0). The input may have any line ends, and the output may be the input file.
''' </summary>
Public Class LineEndsForm
    Inherits Form

    Private ReadOnly _txtIn As New TextBox()
    Private ReadOnly _txtOut As New TextBox()
    Private ReadOnly _cmbEnds As New ComboBox() With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 420}
    Private ReadOnly _txtResult As New TextBox()
    Private ReadOnly _btnRun As New Button()
    Private ReadOnly _btnClose As New Button()
    Private _outputPath As String = Nothing
    ''' <summary>An output path already agreed to: the save dialog asked about replacing it, or this window did.</summary>
    Private _agreedOut As String = ""

    Public Sub New()
        Icon = Program.WindowIcon
        Text = UiText.T("dlg.ends.title")
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(720, 400)
        MinimumSize = New Size(600, 340)
        ShowInTaskbar = False
        Dim y As Integer = 10
        Controls.Add(New Label() With {.Text = UiText.T("dlg.ends.input"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _txtIn.Bounds = New Rectangle(12, y, 560, 23) : _txtIn.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Controls.Add(_txtIn)
        Dim btnIn As New Button() With {.Text = UiText.T("btn.browse"), .Bounds = New Rectangle(584, y - 1, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnIn.Click, Sub() BrowseInput()
        Controls.Add(btnIn)
        y += 34
        Controls.Add(New Label() With {.Text = UiText.T("dlg.ends.output"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _txtOut.Bounds = New Rectangle(12, y, 560, 23) : _txtOut.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Controls.Add(_txtOut)
        Dim btnOut As New Button() With {.Text = UiText.T("btn.browse"), .Bounds = New Rectangle(584, y - 1, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnOut.Click, Sub() BrowseOutput()
        Controls.Add(btnOut)
        y += 34
        Dim lblEnds As New Label() With {.Text = UiText.T("dlg.ends.ends"), .AutoSize = True, .Location = New Point(12, y + 3)}
        Controls.Add(lblEnds)
        ' The order is OptionWords': no flag, --cr, --crlf, --lf.
        _cmbEnds.Items.AddRange(New Object() {UiText.T("dlg.ends.host"), UiText.T("dlg.ends.cr"), UiText.T("dlg.ends.crlf"), UiText.T("dlg.ends.lf")})
        _cmbEnds.SelectedIndex = 0
        _cmbEnds.Location = New Point(230, y)
        Controls.Add(_cmbEnds)
        y += 36
        Controls.Add(New Label() With {.Text = UiText.T("msg.engineoutput"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        With _txtResult
            .Multiline = True
            .ReadOnly = True
            .ScrollBars = ScrollBars.Both
            .WordWrap = False
            .Font = New Font(HostPlatform.MonospaceFontName, 9.0F)
            .Bounds = New Rectangle(12, y, 672, 116)
            .Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Bottom
            .BackColor = SystemColors.Window
        End With
        Controls.Add(_txtResult)
        _btnRun.Text = UiText.T("btn.convert")
        _btnRun.Bounds = New Rectangle(504, 326, 90, 26)
        _btnRun.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        AddHandler _btnRun.Click, Async Sub() Await RunAsync()
        _btnClose.Text = UiText.T("btn.close")
        _btnClose.DialogResult = DialogResult.Cancel
        _btnClose.Bounds = New Rectangle(604, 326, 80, 26)
        _btnClose.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        Controls.Add(_btnRun) : Controls.Add(_btnClose)

        ' Make room for the language in force (UiFit.vb); in English nothing here moves.
        UiFit.AfterAll(lblEnds, 8, _cmbEnds)
        UiFit.GrowForm(Me)
        UiFit.ButtonRow(ClientSize.Width - 12, 10, _btnRun, _btnClose)
        _txtIn.Width = Math.Max(_txtIn.Width, btnIn.Left - _txtIn.Left - 12)
        _txtOut.Width = Math.Max(_txtOut.Width, btnOut.Left - _txtOut.Left - 12)
        _txtResult.Width = Math.Max(_txtResult.Width, ClientSize.Width - 24)

        CancelButton = _btnClose
    End Sub

    ''' <summary>The last output written successfully, or Nothing.</summary>
    Public ReadOnly Property OutputPath As String
        Get
            Return _outputPath
        End Get
    End Property

    Private Sub BrowseInput()
        Using ofd As New OpenFileDialog()
            ofd.Title = UiText.T("dlg.ends.pickinput")
            ofd.Filter = UiText.T("filter.endsinput")
            If ofd.ShowDialog(Me) <> DialogResult.OK Then Return
            _txtIn.Text = ofd.FileName
            If _txtOut.Text.Trim().Length = 0 Then _txtOut.Text = HostFiles.WithSuffix(ofd.FileName, "-converted")
        End Using
    End Sub

    Private Sub BrowseOutput()
        Using sfd As New SaveFileDialog()
            sfd.Title = UiText.T("dlg.ends.pickoutput")
            sfd.Filter = UiText.T("filter.endsinput")
            sfd.OverwritePrompt = True
            If _txtOut.Text.Trim().Length > 0 Then
                Try
                    sfd.InitialDirectory = Path.GetDirectoryName(_txtOut.Text.Trim())
                    sfd.FileName = Path.GetFileName(_txtOut.Text.Trim())
                Catch
                End Try
            End If
            If sfd.ShowDialog(Me) = DialogResult.OK Then
                _txtOut.Text = sfd.FileName
                _agreedOut = sfd.FileName
            End If
        End Using
    End Sub

    Public Function OptionWords() As List(Of String)
        Dim w As New List(Of String)
        Select Case _cmbEnds.SelectedIndex
            Case 1 : w.Add("--cr")
            Case 2 : w.Add("--crlf")
            Case 3 : w.Add("--lf")
        End Select
        Return w
    End Function

    Private Async Function RunAsync() As Task
        Dim inFile As String = _txtIn.Text.Trim()
        Dim outFile As String = _txtOut.Text.Trim()
        If inFile.Length = 0 OrElse Not File.Exists(inFile) Then
            MessageBox.Show(Me, UiText.T("dlg.ends.noinput"), UiText.T("btn.convert"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If outFile.Length = 0 Then
            MessageBox.Show(Me, UiText.T("dlg.ends.nooutput"), UiText.T("btn.convert"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If File.Exists(outFile) AndAlso Not String.Equals(outFile, _agreedOut, StringComparison.Ordinal) Then
            If MessageBox.Show(Me, UiText.T("dlg.ends.replace", outFile), UiText.T("btn.convert"), MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
        End If
        _agreedOut = outFile
        _btnRun.Enabled = False
        UseWaitCursor = True
        Try
            Dim r As ToolResult = Await Program.Tool.TextFileAsync(inFile, outFile, OptionWords())
            _txtResult.Text = (r.CommandLine & vbCrLf & vbCrLf & If(r.Succeeded, r.StdOut, r.ErrorText)).Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Replace(vbLf, vbCrLf)
            If r.Succeeded AndAlso File.Exists(outFile) Then _outputPath = outFile
        Catch ex As Exception
            _txtResult.Text = ex.Message
        Finally
            UseWaitCursor = False
            _btnRun.Enabled = True
        End Try
    End Function
End Class

' ---------------------------------------------------------------- Assemble

''' <summary>
''' trs80-tool asm SRC OUT [--model 1|3|4] [--listing FILE] [--baud N] [--edtasm]. OUT's extension picks
''' CMD / 3BN / CAS / WAV. The EDTASM mode box appears only when the engine's "help --json" lists the option
''' (trs80-tool 5.8.0), and is preset from the source's dialect (AsmDialects.WantsEdtasmMode) whenever the source
''' changes; the user's own tick stands until then.
''' </summary>
Public Class AssembleForm
    Inherits Form

    Private ReadOnly _txtSrc As New TextBox()
    Private ReadOnly _txtOut As New TextBox()
    Private ReadOnly _rbM1 As New RadioButton() With {.Text = UiText.T("dlg.asm.m1"), .AutoSize = True}
    Private ReadOnly _rbM3 As New RadioButton() With {.Text = UiText.T("dlg.asm.m3"), .AutoSize = True, .Checked = True}
    Private ReadOnly _rbM4 As New RadioButton() With {.Text = UiText.T("dlg.asm.m4"), .AutoSize = True}
    Private ReadOnly _chkListing As New CheckBox() With {.Text = UiText.T("dlg.asm.listing"), .AutoSize = True, .Checked = True}
    Private ReadOnly _chkEdtasm As New CheckBox() With {.Text = UiText.T("dlg.asm.edtasm"), .AutoSize = True}
    Private ReadOnly _lblDialect As New Label() With {.AutoSize = True, .ForeColor = SystemColors.GrayText}
    Private ReadOnly _cmbBaud As New ComboBox() With {.DropDownStyle = ComboBoxStyle.DropDownList, .Width = 120}
    Private ReadOnly _txtResult As New TextBox()
    Private ReadOnly _btnRun As New Button()
    Private ReadOnly _btnClose As New Button()
    Private _outputPath As String = Nothing
    ''' <summary>True when the engine takes "asm --edtasm"; the box and its note exist only then.</summary>
    Private ReadOnly _offerEdtasm As Boolean
    ''' <summary>The source path the EDTASM mode box was last preset for.</summary>
    Private _presetFor As String = ""

    Public Sub New()
        _offerEdtasm = Program.Tool.CanAsmEdtasm
        Dim extra As Integer = If(_offerEdtasm, 48, 0)
        Icon = Program.WindowIcon
        Text = UiText.T("dlg.asm.title")
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(720, 500 + extra)
        MinimumSize = New Size(600, 420 + extra)
        ShowInTaskbar = False
        Dim y As Integer = 10
        Controls.Add(New Label() With {.Text = UiText.T("dlg.asm.source"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _txtSrc.Bounds = New Rectangle(12, y, 560, 23) : _txtSrc.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Controls.Add(_txtSrc)
        AddHandler _txtSrc.Leave, Sub() PresetEdtasm()
        Dim btnSrc As New Button() With {.Text = UiText.T("btn.browse"), .Bounds = New Rectangle(584, y - 1, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnSrc.Click, Sub() BrowseSource()
        Controls.Add(btnSrc)
        y += 34
        Controls.Add(New Label() With {.Text = UiText.T("dlg.asm.output"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        _txtOut.Bounds = New Rectangle(12, y, 560, 23) : _txtOut.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Controls.Add(_txtOut)
        Dim btnOut As New Button() With {.Text = UiText.T("btn.browse"), .Bounds = New Rectangle(584, y - 1, 100, 26), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
        AddHandler btnOut.Click, Sub() BrowseOutput()
        Controls.Add(btnOut)
        AddHandler _txtOut.TextChanged, Sub() UpdateEnabled()
        y += 34
        Dim grp As New GroupBox() With {.Text = UiText.T("dlg.asm.target"), .Bounds = New Rectangle(12, y, 400, 50)}
        _rbM1.Location = New Point(14, 20) : _rbM3.Location = New Point(100, 20) : _rbM4.Location = New Point(250, 20)
        grp.Controls.AddRange(New Control() {_rbM1, _rbM3, _rbM4})
        Controls.Add(grp)
        Dim lblAsmBaud As New Label() With {.Text = UiText.T("dlg.asm.baud"), .AutoSize = True, .Location = New Point(430, y + 20)}
        Controls.Add(lblAsmBaud)
        ' Only item 0 is text; the rest are the numbers trs80-tool is given.
        _cmbBaud.Items.AddRange(New Object() {UiText.T("dlg.asm.bauddefault"), "250", "500", "1500"})
        _cmbBaud.SelectedIndex = 0
        _cmbBaud.Location = New Point(570, y + 16)
        Controls.Add(_cmbBaud)
        y += 60
        _chkListing.Location = New Point(12, y)
        Controls.Add(_chkListing)
        y += 30
        If _offerEdtasm Then
            _chkEdtasm.Location = New Point(12, y)
            Controls.Add(_chkEdtasm)
            y += 24
            _lblDialect.Location = New Point(30, y)
            Controls.Add(_lblDialect)
            y += 24
        End If
        Controls.Add(New Label() With {.Text = UiText.T("msg.engineoutput"), .AutoSize = True, .Location = New Point(12, y)})
        y += 20
        With _txtResult
            .Multiline = True
            .ReadOnly = True
            .ScrollBars = ScrollBars.Both
            .WordWrap = False
            .Font = New Font(HostPlatform.MonospaceFontName, 9.0F)
            .Bounds = New Rectangle(12, y, 672, 150)
            .Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Bottom
            .BackColor = SystemColors.Window
        End With
        Controls.Add(_txtResult)
        _btnRun.Text = UiText.T("btn.assemble")
        _btnRun.Bounds = New Rectangle(494, 426 + extra, 100, 26)
        _btnRun.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        AddHandler _btnRun.Click, Async Sub() Await RunAsync()
        _btnClose.Text = UiText.T("btn.close")
        _btnClose.DialogResult = DialogResult.Cancel
        _btnClose.Bounds = New Rectangle(604, 426 + extra, 80, 26)
        _btnClose.Anchor = AnchorStyles.Bottom Or AnchorStyles.Right
        Controls.Add(_btnRun) : Controls.Add(_btnClose)

        ' Make room for the language in force (UiFit.vb); in English nothing here moves.
        UiFit.SpreadRow(12, _rbM1, _rbM3, _rbM4)
        UiFit.GrowToFit(grp)
        UiFit.SpreadRow(16, grp, lblAsmBaud)
        UiFit.AfterAll(lblAsmBaud, 8, _cmbBaud)
        UiFit.GrowForm(Me)
        UiFit.ButtonRow(ClientSize.Width - 12, 10, _btnRun, _btnClose)
        _txtSrc.Width = Math.Max(_txtSrc.Width, btnSrc.Left - _txtSrc.Left - 12)
        _txtOut.Width = Math.Max(_txtOut.Width, btnOut.Left - _txtOut.Left - 12)
        _txtResult.Width = Math.Max(_txtResult.Width, ClientSize.Width - 24)

        CancelButton = _btnClose
        UpdateEnabled()
    End Sub

    Public ReadOnly Property OutputPath As String
        Get
            Return _outputPath
        End Get
    End Property

    Private Sub UpdateEnabled()
        Dim ext As String = Path.GetExtension(_txtOut.Text.Trim()).ToLowerInvariant()
        _cmbBaud.Enabled = (ext = ".cas" OrElse ext = ".wav")
    End Sub

    Private Sub BrowseSource()
        Using ofd As New OpenFileDialog()
            ofd.Title = UiText.T("dlg.asm.picksource")
            ofd.Filter = UiText.T("filter.asmsource")
            If ofd.ShowDialog(Me) = DialogResult.OK Then
                _txtSrc.Text = ofd.FileName
                If _txtOut.Text.Trim().Length = 0 Then _txtOut.Text = Path.ChangeExtension(ofd.FileName, ".cmd")
                PresetEdtasm()
            End If
        End Using
    End Sub

    ''' <summary>
    ''' When the source path has changed: tick EDTASM mode for a file EDTASM saved and for EDAS, MRAS and Zeus source, untick it for another
    ''' identified dialect, and leave it alone when the dialect can't be told; the note under the box says which.
    ''' </summary>
    Private Sub PresetEdtasm()
        If Not _offerEdtasm Then Return
        Dim src As String = _txtSrc.Text.Trim()
        If String.Equals(src, _presetFor, StringComparison.Ordinal) Then Return
        _presetFor = src
        Dim info As AsmSourceInfo = AsmSource.AnalyzeFile(src)
        If info Is Nothing Then
            _lblDialect.Text = ""
        ElseIf info.IsNumbered Then
            ' Saved by EDTASM with its line numbers: trs80-tool turns the mode on by itself for such a file.
            _chkEdtasm.Checked = True
            _lblDialect.Text = UiText.T("dlg.asm.dialectsaved")
        ElseIf info.Dialect = AsmDialect.Unidentified Then
            _lblDialect.Text = UiText.T("dlg.asm.dialectnone")
        Else
            Dim ltr As Boolean = AsmDialects.WantsEdtasmMode(info.Dialect)
            _chkEdtasm.Checked = ltr
            _lblDialect.Text = UiText.T(If(ltr, "dlg.asm.dialectedtasm", "dlg.asm.dialectother"), AsmDialects.DisplayName(info.Dialect))
        End If
    End Sub

    Private Sub BrowseOutput()
        Using sfd As New SaveFileDialog()
            sfd.Title = UiText.T("dlg.asm.pickoutput")
            sfd.Filter = UiText.T("filter.asmoutput")
            sfd.OverwritePrompt = True
            If _txtOut.Text.Trim().Length > 0 Then
                Try
                    sfd.InitialDirectory = Path.GetDirectoryName(_txtOut.Text.Trim())
                    sfd.FileName = Path.GetFileName(_txtOut.Text.Trim())
                Catch
                End Try
            End If
            If sfd.ShowDialog(Me) = DialogResult.OK Then _txtOut.Text = sfd.FileName
        End Using
    End Sub

    Public Function OptionWords() As List(Of String)
        Dim w As New List(Of String) From {"--model", If(_rbM1.Checked, "1", If(_rbM4.Checked, "4", "3"))}
        If _chkListing.Checked AndAlso _txtOut.Text.Trim().Length > 0 Then
            w.Add("--listing") : w.Add(Path.ChangeExtension(_txtOut.Text.Trim(), ".lst"))
        End If
        If _cmbBaud.Enabled AndAlso _cmbBaud.SelectedIndex > 0 Then
            w.Add("--baud") : w.Add(_cmbBaud.SelectedItem.ToString())
        End If
        If _offerEdtasm AndAlso _chkEdtasm.Checked Then w.Add("--edtasm")
        Return w
    End Function

    Private Async Function RunAsync() As Task
        Dim src As String = _txtSrc.Text.Trim()
        Dim outFile As String = _txtOut.Text.Trim()
        If src.Length = 0 OrElse Not File.Exists(src) Then
            MessageBox.Show(Me, UiText.T("dlg.asm.nosource"), UiText.T("btn.assemble"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        If outFile.Length = 0 OrElse Path.GetExtension(outFile).Length = 0 Then
            MessageBox.Show(Me, UiText.T("dlg.asm.nooutput"), UiText.T("btn.assemble"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        _btnRun.Enabled = False
        UseWaitCursor = True
        Try
            Dim r As ToolResult = Await Program.Tool.AsmAsync(src, outFile, OptionWords())
            Dim zeusNote As String = If(Not r.Succeeded AndAlso Not Program.Tool.ReadsZeus AndAlso AsmSource.FileLooksZeusTokenized(src), UiText.T("dlg.asm.zeustokenized") & vbCrLf & vbCrLf, "")
            _txtResult.Text = TextUtil.ForDisplay((r.CommandLine & vbCrLf & vbCrLf & zeusNote & If(r.Succeeded, If(r.StdOut.Trim().Length = 0, UiText.T("dlg.asm.nomessages"), r.StdOut), r.ErrorText)).Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Replace(vbLf, vbCrLf))
            If r.Succeeded AndAlso File.Exists(outFile) Then _outputPath = outFile
        Catch ex As Exception
            _txtResult.Text = ex.Message
        Finally
            UseWaitCursor = False
            _btnRun.Enabled = True
        End Try
    End Function
End Class
