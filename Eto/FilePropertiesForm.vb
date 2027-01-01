' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  FilePropertiesForm.vb — the File Properties dialog of the Eto.Forms program:
'  name, date, size, kind, protection level, attributes and passwords. OK hands
'  the changes back as "attrib" option words and a new name.
'  MultiFilePropertiesForm is the same command with several files selected:
'  the attributes the files share, changed on all of them at once.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Text.RegularExpressions
Imports Eto.Drawing
Imports Eto.Forms

Public Class FilePropertiesForm
    Inherits OkCancelDialog

    Private ReadOnly _disk As DiskImage
    Private ReadOnly _file As DiskFile
    Private ReadOnly _txtName As New TextBox With {.Width = 170}
    Private ReadOnly _txtDate As New TextBox With {.Width = 170}
    Private ReadOnly _chkNoDate As New CheckBox With {.Text = UiText.T("dlg.fileprops.nodate")}
    Private ReadOnly _chkInvisible As New CheckBox With {.Text = UiText.T("dlg.fileprops.invisible")}
    Private ReadOnly _chkSystem As New CheckBox With {.Text = UiText.T("dlg.fileprops.system")}
    Private ReadOnly _cmbProtect As New DropDown With {.Width = 230}
    Private ReadOnly _txtPassword As New TextBox With {.Width = 120, .MaxLength = 8}
    Private ReadOnly _chkSetPassword As New CheckBox With {.Text = UiText.T("dlg.fileprops.setupdate")}
    Private ReadOnly _txtAccess As New TextBox With {.Width = 120, .MaxLength = 8}
    Private ReadOnly _chkSetAccess As New CheckBox With {.Text = UiText.T("dlg.fileprops.setaccess")}
    Private ReadOnly _chkCpmReadOnly As New CheckBox With {.Text = UiText.T("dlg.fileprops.cpmro")}
    Private ReadOnly _chkCpmSys As New CheckBox With {.Text = UiText.T("dlg.fileprops.cpmsys")}
    Private _cpmEditable As Boolean
    Private _nameEditable As Boolean
    Private _attribEditable As Boolean
    Private _hasProtect As Boolean


    ''' <summary>What a CMD file loads, one line each (Trs80Tool.CmdLoadMapLines); Nothing when there is nothing to show.</summary>
    Private ReadOnly _loadMap As List(Of String)

    Public Sub New(disk As DiskImage, file As DiskFile, Optional loadMap As List(Of String) = Nothing)
        MyBase.New(UiText.T("dlg.fileprops.title"))
        _disk = disk
        _file = file
        _loadMap = loadMap
        BuildUi()
    End Sub

    ''' <summary>The new name, or Nothing when it was not changed (or can't be).</summary>
    Public ReadOnly Property NewName As String
        Get
            If Not _nameEditable OrElse _file.IsPathName Then Return Nothing
            Dim n As String = TextUtil.NormalizeTrsName(_txtName.Text.Trim().ToUpperInvariant())
            If n Is Nothing Then Return Nothing
            If String.Equals(n, _file.TrsName, StringComparison.OrdinalIgnoreCase) Then Return Nothing
            Return n
        End Get
    End Property

    ''' <summary>The words for "disk attrib NAME ...": only what was changed.</summary>
    Public Function AttribOptionWords() As List(Of String)
        Dim w As New List(Of String)
        If _cpmEditable Then Return _file.CpmAttribWords(Ui.IsOn(_chkCpmReadOnly), Ui.IsOn(_chkCpmSys))
        If Not _attribEditable Then Return w
        If Ui.IsOn(_chkInvisible) <> _file.Hidden Then w.Add(If(Ui.IsOn(_chkInvisible), "--invisible", "--visible"))
        If Ui.IsOn(_chkSystem) <> _file.IsSystem Then w.Add(If(Ui.IsOn(_chkSystem), "--system", "--no-system"))
        If _hasProtect AndAlso _cmbProtect.SelectedIndex >= 0 AndAlso _cmbProtect.SelectedIndex <> OriginalProtectIndex() Then
            w.Add("--protect") : w.Add(_cmbProtect.SelectedIndex.ToString(CultureInfo.InvariantCulture))
        End If
        If Ui.IsOn(_chkNoDate) Then
            If _file.DateText.Length > 0 Then w.Add("--no-date")
        Else
            Dim t As String = _txtDate.Text.Trim()
            If t.Length > 0 AndAlso Not String.Equals(t, _file.DateText, StringComparison.Ordinal) Then
                Dim ymd As String = TextUtil.ToYmd(t)
                If ymd IsNot Nothing AndAlso Not String.Equals(ymd, _file.DateText, StringComparison.Ordinal) Then
                    w.Add("--date") : w.Add(ymd)
                End If
            End If
        End If
        If Ui.IsOn(_chkSetPassword) Then
            w.Add("--password") : w.Add(_txtPassword.Text.Trim())
        End If
        If Ui.IsOn(_chkSetAccess) Then
            w.Add("--access-password") : w.Add(_txtAccess.Text.Trim())
        End If
        Return w
    End Function

    ''' <summary>
    ''' The names of levels 0 to 7 on this disk: trs80-tool's own list for the disk's DOS when it gives one
    ''' (5.7.0 and later), else worked out from the DOS's name and the file's own protection string.
    ''' </summary>
    Private Function ProtectNames() As String()
        Return MultiAttrib.ProtectNames(_disk, New DiskFile() {_file})
    End Function

    ''' <summary>The line under the date box: the form to type, with the years the disk takes when trs80-tool gives them.</summary>
    Private Function DateHint(editable As Boolean) As String
        If editable AndAlso Not _disk.CanSetFileDate Then Return UiText.T("dlg.fileprops.datenochange")
        Dim years As Trs80Tool.DateYearsJson = _disk.FileDateYears
        If years IsNot Nothing Then Return UiText.T("dlg.fileprops.datehintyears", years.First.ToString(CultureInfo.InvariantCulture), years.Last.ToString(CultureInfo.InvariantCulture))
        Return UiText.T("dlg.fileprops.datehint")
    End Function

    Private Shared Function ProtectLabel(level As Integer, names As String()) As String
        Dim n As String = names(level)
        Select Case n
            Case "FULL" : n = UiText.T("dlg.fileprops.prot.full")
            Case "UNUSED" : n = UiText.T("dlg.fileprops.prot.unused")
            Case "NO_ACCESS" : n = UiText.T("dlg.fileprops.prot.noaccess")
        End Select
        Return UiText.T("dlg.fileprops.prot.item", level.ToString(CultureInfo.InvariantCulture), n)
    End Function

    Private Function OriginalProtectIndex() As Integer
        Return Math.Max(0, MultiAttrib.LevelOf(_file, ProtectNames()))
    End Function

    Private Sub BuildUi()
        Dim editable As Boolean = _disk.IsWritable AndAlso _disk.IsTrsdosFamily
        Dim caps As EngineCapabilities = Program.Tool.Capabilities
        ' trs80-tool 5.2.0 writes CP/M floppies: a file there can be renamed and its R/O and SYS attributes set.
        _cpmEditable = _disk.IsWritable AndAlso _disk.IsCpm AndAlso Not _disk.IsHardDisk AndAlso caps IsNot Nothing AndAlso caps.HasDiskOption("attrib", "--read-only")
        _nameEditable = editable OrElse _cpmEditable
        _attribEditable = editable

        Dim rows As New List(Of Object)
        _txtName.Text = _file.SlashName
        _txtName.Enabled = _nameEditable
        rows.Add(UiText.T("dlg.fileprops.filename")) : rows.Add(Ui.Across(_txtName))
        _txtDate.Text = _file.DateText
        ' trs80-tool says which disks keep a file date it can change, and which years fit.
        Dim dateEditable As Boolean = editable AndAlso _disk.CanSetFileDate
        _txtDate.Enabled = dateEditable
        _chkNoDate.Enabled = dateEditable
        ' A program on a cassette has no date and no DOS to keep one, so a tape gets no Date row at all.
        If Not _disk.IsCassette Then
            rows.Add(UiText.T("dlg.fileprops.date")) : rows.Add(Ui.Across(_txtDate, _chkNoDate))
            rows.Add("") : rows.Add(Ui.Lbl(DateHint(editable), True))
        End If
        rows.Add(UiText.T("dlg.fileprops.size")) : rows.Add(Ui.Lbl(UiText.T("dlg.fileprops.sizevalue", TextUtil.FormatBytes(_file.Size))))
        rows.Add(UiText.T("dlg.fileprops.kind")) : rows.Add(Ui.Lbl(If(_file.ContentType.Length > 0, UiText.T("dlg.fileprops.kindvalue", _file.Description, _file.ContentType), _file.Description)))
        If _file.Damage.Length > 0 Then rows.Add(UiText.T("dlg.fileprops.damage")) : rows.Add(Ui.Lbl(_file.Damage))
        If _file.Sha256.Length > 0 Then rows.Add(UiText.T("dlg.fileprops.sha")) : rows.Add(New Label With {.Text = _file.Sha256, .Font = Ui.Mono(8.5F)})
        ' trs80-tool 6.2.0: the entry point of a CMD program and the memory it loads into.
        If _loadMap IsNot Nothing Then
            For i As Integer = 0 To _loadMap.Count - 1
                rows.Add(If(i = 0, UiText.T("dlg.fileprops.loadmap"), "")) : rows.Add(Ui.Lbl(_loadMap(i)))
            Next
        End If

        If _disk.IsTrsdosFamily Then
            _hasProtect = True
            Dim names As String() = ProtectNames()
            For level As Integer = 0 To names.Length - 1
                _cmbProtect.Items.Add(ProtectLabel(level, names))
            Next
            _cmbProtect.SelectedIndex = OriginalProtectIndex()
            _cmbProtect.Enabled = editable
            rows.Add(UiText.T("dlg.fileprops.protection")) : rows.Add(Ui.Across(_cmbProtect))

            _chkInvisible.Checked = _file.Hidden
            _chkSystem.Checked = _file.IsSystem
            _chkInvisible.Enabled = editable : _chkSystem.Enabled = editable
            Dim attrRow As TableLayout = If(_file.HasLdosBits,
                Ui.Across(_chkInvisible, _chkSystem, Ui.Lbl("    " & UiText.T("dlg.fileprops.ldosbits", If(_file.IsCreated, UiText.T("word.yes"), UiText.T("word.no")), If(_file.IsModified, UiText.T("word.yes"), UiText.T("word.no"))))),
                Ui.Across(_chkInvisible, _chkSystem))
            rows.Add(UiText.T("dlg.fileprops.attributes")) : rows.Add(attrRow)

            ' What the passwords are now. A file with a password shows the text of the list's Password
            ' column; one with none says so.
            Dim updateNow As String = DiskFile.PasswordText(_file.UpdatePassword, _file.UpdatePasswordHash)
            Dim accessNow As String = If(_file.TimeStampsReplaceAccessPassword, "", DiskFile.PasswordText(_file.AccessPassword, _file.AccessPasswordHash))
            Dim pwShown As String = PasswordDisplay.ColumnText(_file, _disk)
            If pwShown.Length > 0 Then
                rows.Add(UiText.T("dlg.fileprops.pwnow"))
                rows.Add(Ui.Lbl(pwShown))
            ElseIf updateNow.Length > 0 OrElse accessNow.Length > 0 Then
                Dim pwText As String = UiText.T("dlg.fileprops.pwnow.update", If(updateNow.Length > 0, updateNow, "?"))
                If Not _file.TimeStampsReplaceAccessPassword Then pwText = UiText.T("dlg.fileprops.pwnow.access", pwText, If(accessNow.Length > 0, accessNow, "?"))
                rows.Add(UiText.T("dlg.fileprops.pwnow"))
                rows.Add(Ui.Lbl(pwText))
            End If

            _chkSetPassword.Enabled = editable AndAlso _disk.CanSetUpdatePassword
            _txtPassword.Enabled = False
            AddHandler _chkSetPassword.CheckedChanged, Sub() _txtPassword.Enabled = Ui.IsOn(_chkSetPassword)
            rows.Add(_chkSetPassword) : rows.Add(Ui.Across(_txtPassword, Ui.Lbl(If(editable AndAlso Not _disk.CanSetUpdatePassword, UiText.T("dlg.fileprops.pwnochange"), UiText.T("dlg.fileprops.blankremove")), True)))

            ' On DOSes that keep a time stamp where the access password would be, there is none to set.
            Dim accessIsTimeStamp As Boolean = _file.TimeStampsReplaceAccessPassword
            _chkSetAccess.Enabled = editable AndAlso Not accessIsTimeStamp AndAlso _disk.CanSetAccessPassword
            _txtAccess.Enabled = False
            AddHandler _chkSetAccess.CheckedChanged, Sub() _txtAccess.Enabled = Ui.IsOn(_chkSetAccess)
            rows.Add(_chkSetAccess) : rows.Add(Ui.Across(_txtAccess, Ui.Lbl(If(accessIsTimeStamp, UiText.T("dlg.fileprops.accessistimestamp"), If(editable AndAlso Not _disk.CanSetAccessPassword, UiText.T("dlg.fileprops.pwnochange"), UiText.T("dlg.fileprops.blankremove"))), True)))
        Else
            Dim attrs As String = _file.AttributeLetters
            If _file.CpmUser.HasValue Then attrs = UiText.T("dlg.fileprops.cpmuserin", attrs, _file.CpmUser.Value.ToString(CultureInfo.InvariantCulture))
            If _file.CpmAttributes.Length > 0 Then attrs &= "  " & _file.CpmAttributes
            ' A program on a cassette has no attributes; as in the file list, the row shows its speed, and on a WAV its track and copy.
            If _file.CassetteText.Length > 0 Then attrs = _file.CassetteText
            ' Nor has an MMSFORTH block; the row shows its first line, which says what the block is.
            If _file.BlockTitle.Length > 0 Then attrs = _file.BlockTitle
            ' A file of an archive: how it is packed, and in an ARC archive its packed size.
            If _file.ArchiveText.Length > 0 Then attrs = _file.ArchiveText
            ' CP/M 3's date stamps, on a disk that keeps them.
            Dim stamped As Boolean = _file.CpmCreated.Length > 0 OrElse _file.CpmUpdated.Length > 0 OrElse _file.CpmAccessed.Length > 0
            If _file.CpmCreated.Length > 0 Then rows.Add(UiText.T("dlg.fileprops.cpmcreated")) : rows.Add(Ui.Lbl(_file.CpmCreated.Replace("T"c, " "c)))
            If _file.CpmUpdated.Length > 0 Then rows.Add(UiText.T("dlg.fileprops.cpmupdated")) : rows.Add(Ui.Lbl(_file.CpmUpdated.Replace("T"c, " "c)))
            If _file.CpmAccessed.Length > 0 Then rows.Add(UiText.T("dlg.fileprops.cpmaccessed")) : rows.Add(Ui.Lbl(_file.CpmAccessed.Replace("T"c, " "c)))
            If _cpmEditable Then
                _chkCpmReadOnly.Checked = _file.CpmReadOnly
                _chkCpmSys.Checked = _file.CpmSys
                rows.Add(UiText.T("dlg.fileprops.attributes")) : rows.Add(Ui.Across(_chkCpmReadOnly, _chkCpmSys))
                If _file.CpmUser.HasValue AndAlso _file.CpmUser.Value <> 0 Then rows.Add(UiText.T("dlg.fileprops.cpmuserarea")) : rows.Add(Ui.Lbl(_file.CpmUser.Value.ToString(CultureInfo.InvariantCulture)))
                If Not stamped Then rows.Add("") : rows.Add(Ui.Lbl(UiText.T("dlg.fileprops.cpmnone"), True))
            Else
                rows.Add(UiText.T("dlg.fileprops.attributes")) : rows.Add(Ui.Lbl(If(attrs.Trim().Length > 0, attrs, UiText.T("dlg.fileprops.attrsnone"))))
                ' A tape is not a disk: it gets the sentence the status bar and Disk properties use for a cassette.
                rows.Add("") : rows.Add(Ui.Lbl(If(_disk.IsCassette, UiText.T("disk.readonly.cassette"), If(_disk.IsArchive, UiText.T("disk.readonly.archive"), If(_disk.IsCpm, UiText.T("dlg.fileprops.cpmneeds520"), UiText.T("dlg.fileprops.nochange")))), True))
            End If
        End If

        Finish(Ui.Fields(rows.ToArray()))
        OkButton.Enabled = editable OrElse _cpmEditable
    End Sub
End Class

''' <summary>
''' Properties with several files selected. It shows what the files have in common (protection level, Invisible
''' and System, or R/O and SYS on a CP/M disk) and OK changes what was changed on every one of them. Where the
''' files differ the box starts greyed, or the list starts on "leave each file as it is", and stays out of the
''' change unless the user sets it. Names, dates and passwords belong to one file and are not here.
''' </summary>
Public Class MultiFilePropertiesForm
    Inherits OkCancelDialog

    Private ReadOnly _disk As DiskImage
    Private ReadOnly _files As List(Of DiskFile)
    Private ReadOnly _chkInvisible As New CheckBox With {.Text = UiText.T("dlg.fileprops.invisible")}
    Private ReadOnly _chkSystem As New CheckBox With {.Text = UiText.T("dlg.fileprops.system")}
    Private ReadOnly _cmbProtect As New DropDown With {.Width = 230}
    Private ReadOnly _chkCpmReadOnly As New CheckBox With {.Text = UiText.T("dlg.fileprops.cpmro")}
    Private ReadOnly _chkCpmSys As New CheckBox With {.Text = UiText.T("dlg.fileprops.cpmsys")}
    Private _names As String() = MultiAttrib.LdosNames
    ''' <summary>1 when the protection list starts with "leave each file as it is", because the files differ.</summary>
    Private _protectOffset As Integer
    Private _cpm As Boolean

    ''' <summary>True when the attributes of several files can be changed on this disk: it is one trs80-tool writes, and a DOS whose attributes it changes.</summary>
    Public Shared Function CanEdit(disk As DiskImage) As Boolean
        If disk Is Nothing OrElse Not disk.IsWritable Then Return False
        If disk.IsTrsdosFamily Then Return True
        Dim caps As EngineCapabilities = Program.Tool.Capabilities
        Return disk.IsCpm AndAlso Not disk.IsHardDisk AndAlso caps IsNot Nothing AndAlso caps.HasDiskOption("attrib", "--read-only")
    End Function

    Public Sub New(disk As DiskImage, files As List(Of DiskFile))
        MyBase.New(UiText.T("dlg.multiprops.title", files.Count.ToString(CultureInfo.InvariantCulture)))
        _disk = disk
        _files = files
        BuildUi()
    End Sub

    ''' <summary>The "disk attrib" commands for whatever was changed, for one run of trs80-tool; empty if nothing.</summary>
    Public Function AttribCommands() As List(Of IEnumerable(Of String))
        If _cpm Then
            Dim ro As Boolean? = _chkCpmReadOnly.Checked
            Dim cpmSys As Boolean? = _chkCpmSys.Checked
            Return MultiAttrib.Commands(_files, Function(f) MultiAttrib.CpmWords(f, ro, cpmSys))
        End If
        Dim inv As Boolean? = _chkInvisible.Checked
        Dim sys As Boolean? = _chkSystem.Checked
        Dim level As Integer = _cmbProtect.SelectedIndex - _protectOffset
        Dim names As String() = _names
        Return MultiAttrib.Commands(_files, Function(f) MultiAttrib.TrsdosWords(f, inv, sys, level, names))
    End Function

    ''' <summary>Shows what the files share. Only a box whose files differ has the third state (leave each file as it is).</summary>
    Private Shared Sub SetTri(box As CheckBox, value As Boolean?)
        box.ThreeState = Not value.HasValue
        box.Checked = value
    End Sub

    Private Sub BuildUi()
        _cpm = Not _disk.IsTrsdosFamily
        Dim total As Long = 0
        For Each f In _files
            total += f.Size
        Next
        Dim differ As Boolean = False
        Dim rows As New List(Of Object)
        rows.Add(UiText.T("dlg.multiprops.files")) : rows.Add(Ui.Lbl(UiText.T("dlg.multiprops.filesvalue", _files.Count.ToString(CultureInfo.InvariantCulture), TextUtil.FormatBytes(total))))

        If _cpm Then
            Dim ro As Boolean? = MultiAttrib.Common(_files, Function(f) f.CpmReadOnly)
            Dim cpmSys As Boolean? = MultiAttrib.Common(_files, Function(f) f.CpmSys)
            differ = Not ro.HasValue OrElse Not cpmSys.HasValue
            SetTri(_chkCpmReadOnly, ro)
            SetTri(_chkCpmSys, cpmSys)
            rows.Add(UiText.T("dlg.fileprops.attributes")) : rows.Add(Ui.Across(_chkCpmReadOnly, _chkCpmSys))
        Else
            _names = MultiAttrib.ProtectNames(_disk, _files)
            Dim level As Integer = MultiAttrib.CommonLevel(_files, _names)
            Dim inv As Boolean? = MultiAttrib.Common(_files, Function(f) f.Hidden)
            Dim sys As Boolean? = MultiAttrib.Common(_files, Function(f) f.IsSystem)
            differ = level < 0 OrElse Not inv.HasValue OrElse Not sys.HasValue
            If level < 0 Then
                _cmbProtect.Items.Add(UiText.T("dlg.multiprops.leave"))
                _protectOffset = 1
            End If
            For i As Integer = 0 To _names.Length - 1
                _cmbProtect.Items.Add(ProtectLabel(i, _names))
            Next
            _cmbProtect.SelectedIndex = If(level < 0, 0, level)
            rows.Add(UiText.T("dlg.fileprops.protection")) : rows.Add(Ui.Across(_cmbProtect))
            SetTri(_chkInvisible, inv)
            SetTri(_chkSystem, sys)
            rows.Add(UiText.T("dlg.fileprops.attributes")) : rows.Add(Ui.Across(_chkInvisible, _chkSystem))
        End If
        If differ Then rows.Add("") : rows.Add(Ui.Lbl(UiText.T("dlg.multiprops.differhint"), True))

        Finish(Ui.Fields(rows.ToArray()))
    End Sub

    ''' <summary>List text for one level, as File Properties words it.</summary>
    Private Shared Function ProtectLabel(level As Integer, names As String()) As String
        Dim n As String = names(level)
        Select Case n
            Case "FULL" : n = UiText.T("dlg.fileprops.prot.full")
            Case "UNUSED" : n = UiText.T("dlg.fileprops.prot.unused")
            Case "NO_ACCESS" : n = UiText.T("dlg.fileprops.prot.noaccess")
        End Select
        Return UiText.T("dlg.fileprops.prot.item", level.ToString(CultureInfo.InvariantCulture), n)
    End Function
End Class
