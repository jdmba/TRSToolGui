' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  DiskModel.vb — what the GUI knows about the open image, built from the
'  engine's JSON answers (info, dir, and one "disk info : check" run; on a
'  CP/M disk "disk info : free").
'  Deleted files ("dir --deleted", issue #63) are kept in DiskImage.DeletedFiles
'  and never in AllFiles, so nothing that works on live files (kill, rename,
'  attrib, the name check before an add) can ever be handed a deleted one.
'  Nothing here parses trs80-tool output; everything comes through
'  Trs80Tool's typed wrappers.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Threading.Tasks

''' <summary>One file on the disk, as shown in the list.</summary>
Public Class DiskFile
    ''' <summary>The name as trs80-tool gives it: NAME.EXT, or PARTDIR/NAME.EXT on a hard disk.</summary>
    Public Property FullName As String = ""
    ''' <summary>Partition directory ("HARDA") for hard disks, else "".</summary>
    Public Property PartitionDir As String = ""
    ''' <summary>
    ''' True for a file of an MNFS floppy (trs80-tool 5.10.0): TrsName is then the whole path from the top
    ''' level, such as DOCS/Letter.txt, in the file's own letter case, and that is what every command is given.
    ''' </summary>
    Public Property IsPathName As Boolean
    ''' <summary>
    ''' The name is one word with no extension part, kept exactly as the DOS has it (Percom MicroDOS: up to ten
    ''' characters of almost anything, a dot or a slash included). Nothing in it is split or rewritten.
    ''' </summary>
    Public Property IsWholeName As Boolean
    ''' <summary>Xenix: the permission bits in octal ("0755"), the owner as "uid/gid", and the first name of a hard link; "" elsewhere.</summary>
    Public Property UnixMode As String = ""
    Public Property UnixOwner As String = ""
    Public Property UnixLinkName As String = ""
    ''' <summary>NAME.EXT without the partition directory.</summary>
    Public Property TrsName As String = ""
    Public Property BaseName As String = ""
    Public Property Extension As String = ""
    Public Property Size As Long
    Public Property DateText As String = ""
    Public Property DateValue As DateTime? = Nothing
    Public Property Hidden As Boolean
    Public Property IsSystem As Boolean
    Public Property Protection As String = ""
    Public Property CpmUser As Integer? = Nothing
    Public Property CpmAttributes As String = ""
    ''' <summary>CP/M 3's date stamps as trs80-tool gives them; "" where the disk records none for the file.</summary>
    Public Property CpmCreated As String = ""
    Public Property CpmAccessed As String = ""
    Public Property CpmUpdated As String = ""
    Public Property ContentType As String = ""
    Public Property Description As String = ""
    Public Property DecodeError As String = ""
    Public Property Damage As String = ""
    Public Property Sha256 As String = ""
    ''' <summary>A program on a cassette: 250, 500 or 1500; Nothing for a file of a disk.</summary>
    Public Property CassetteBaud As Integer? = Nothing
    ''' <summary>WAV only: the track (a group of copies of one program) and the copy within it, from 1.</summary>
    Public Property CassetteTrack As Integer? = Nothing
    Public Property CassetteCopy As Integer? = Nothing
    ''' <summary>The name the program has on the tape: six characters for SYSTEM, one for BASIC; "" when it has none or it wasn't read.</summary>
    Public Property TapeName As String = ""
    ''' <summary>SYSTEM programs: how many load blocks the tape has and how many of them fail their checksum.</summary>
    Public Property ChecksumBlocks As Integer = 0
    Public Property BadChecksums As Integer = 0
    ''' <summary>WAV, trs80-tool 5.15.0: how far into the recording the program starts, in seconds; Nothing when not known.</summary>
    Public Property CassetteStartSeconds As Double? = Nothing
    ''' <summary>WAV, trs80-tool 5.15.0: the audio frames the program runs from and to, and the bits that couldn't be read.</summary>
    Public Property CassetteStartFrame As Long? = Nothing
    Public Property CassetteEndFrame As Long? = Nothing
    Public Property CassetteBadBits As Integer? = Nothing
    ''' <summary>WAV, trs80-tool 5.16.0: where each unreadable bit is; Nothing when the tool did not say.</summary>
    Public Property CassetteBadBitPlaces As List(Of Trs80Tool.CassetteBadBitJson) = Nothing
    ''' <summary>
    ''' The unreadable bits that fall inside the program's own bytes. A bit of the leader or the sync byte is
    ''' not part of the program and can't make a byte of it wrong. When trs80-tool gives only a count, every
    ''' bad bit is taken to be in the program.
    ''' </summary>
    Public ReadOnly Property CassetteBadBitsInProgram As Integer
        Get
            Dim all As Integer = If(CassetteBadBits, 0)
            If all = 0 OrElse CassetteBadBitPlaces Is Nothing OrElse CassetteBadBitPlaces.Count <> all Then Return all
            Dim n As Integer = 0
            For Each b In CassetteBadBitPlaces
                If b IsNot Nothing AndAlso b.Offset.HasValue Then n += 1
            Next
            Return n
        End Get
    End Property
    ''' <summary>A BASIC program of a tape, whose lines were followed (CassetteTools.BasicStructure): whether that was possible, how many lines linked up, and whether all did to the end.</summary>
    Public Property BasicChecked As Boolean = False
    Public Property BasicLines As Integer = 0
    Public Property BasicGood As Boolean = False
    ''' <summary>WAV: what comparing this copy with the track's other copies found, ready to follow the track and copy in the Attributes column (", same as copy 1"); "" when there is nothing to say.</summary>
    Public Property CassetteCopyNote As String = ""
    ''' <summary>
    ''' trs80-tool 6.2.0: why the file's contents can't be read (a member of an archive packed in a way
    ''' trs80-tool doesn't unpack, or a crunched or CrLZH file); "" when they can be. Such a file has no bytes
    ''' to view, extract or copy.
    ''' </summary>
    Public Property Unreadable As String = ""
    ''' <summary>
    ''' What the Attributes column shows for a file of an archive: how it is packed, and in an ARC archive the
    ''' packed size ("squeezed, 1,234 bytes packed"). "" for a file of a disk or a tape.
    ''' </summary>
    Public Property ArchiveText As String = ""

    ''' <summary>What the Attributes column shows for a tape program: "500 baud", and on a WAV "500 baud, track 1 copy 2, at 0:12". "" for a disk's file.</summary>
    Public ReadOnly Property CassetteText As String
        Get
            If Not CassetteBaud.HasValue Then Return ""
            Dim s As String = UiText.T("cassette.baud", CassetteBaud.Value.ToString(CultureInfo.InvariantCulture))
            If CassetteTrack.HasValue AndAlso CassetteCopy.HasValue Then s &= UiText.T("cassette.trackcopy", CassetteTrack.Value.ToString(CultureInfo.InvariantCulture), CassetteCopy.Value.ToString(CultureInfo.InvariantCulture))
            If CassetteStartSeconds.HasValue Then
                Dim whole As Integer = CInt(Math.Floor(CassetteStartSeconds.Value))
                s &= UiText.T("cassette.at", (whole \ 60).ToString(CultureInfo.InvariantCulture) & ":" & (whole Mod 60).ToString("00", CultureInfo.InvariantCulture))
            End If
            s &= CassetteCopyNote
            ' The verdict goes first, so it shows however narrow the column is.
            Return CassetteCheckText & ", " & s
        End Get
    End Property
    ''' <summary>
    ''' How the tape's own check on this program came out, said for every tape program so none is left unstated:
    ''' a SYSTEM program's block checksums good or bad, that a BASIC tape carries no checksum at all, and on a
    ''' WAV whether every bit could be read. It opens the Attributes column with Good, BAD, Doubtful or Not checked. "" for a disk's file.
    ''' </summary>
    Public ReadOnly Property CassetteCheckText As String
        Get
            If Not CassetteBaud.HasValue Then Return ""
            Dim badBits As Integer = If(CassetteBadBits, 0)
            Dim s As String
            If ChecksumBlocks > 0 Then
                If BadChecksums = 0 Then
                    s = UiText.T("cassette.v.good", UiText.T("cassette.sum.good", ChecksumBlocks.ToString(CultureInfo.InvariantCulture)))
                Else
                    s = UiText.T("cassette.v.bad", UiText.T("cassette.sum.bad", BadChecksums.ToString(CultureInfo.InvariantCulture), ChecksumBlocks.ToString(CultureInfo.InvariantCulture)))
                End If
            ElseIf String.Equals(ContentType, "basicProgram", StringComparison.Ordinal) Then
                ' No checksum on a BASIC tape; what can be tested is whether its lines link up. A bit that
                ' could not be read is a guess somewhere in the text, which the links do not cover.
                If Not BasicChecked Then
                    s = UiText.T("cassette.sum.none")
                ElseIf Not BasicGood Then
                    s = UiText.T("cassette.v.bad", UiText.T("cassette.basic.bad", BasicLines.ToString(CultureInfo.InvariantCulture)))
                ElseIf CassetteBadBitsInProgram > 0 Then
                    s = UiText.T("cassette.v.doubt", UiText.T("cassette.basic.good", BasicLines.ToString(CultureInfo.InvariantCulture)))
                Else
                    s = UiText.T("cassette.v.good", UiText.T("cassette.basic.good", BasicLines.ToString(CultureInfo.InvariantCulture)))
                End If
            Else
                s = UiText.T("cassette.sum.unchecked")
            End If
            If CassetteBadBits.HasValue Then
                If badBits = 0 Then
                    s &= UiText.T("cassette.bits.good")
                ElseIf CassetteBadBitsInProgram = 0 Then
                    s &= UiText.T("cassette.bits.leader", badBits.ToString(CultureInfo.InvariantCulture))
                Else
                    s &= UiText.T("cassette.bits.bad", badBits.ToString(CultureInfo.InvariantCulture))
                End If
            End If
            Return s
        End Get
    End Property
    ''' <summary>A block of an MMSFORTH disk (trs80-tool 6.1.0). Its text is lines of 64 characters with no line ends.</summary>
    Public Property IsForthBlock As Boolean
    ''' <summary>The first line of an MMSFORTH block of source text, which says what the block is; "" otherwise.</summary>
    Public Property BlockTitle As String = ""
    ''' <summary>True for a file of a TRSDOS-family disk (the properties below apply only then).</summary>
    Public Property IsTrsdosEntry As Boolean
    ''' <summary>"" = no update password, "PASSWORD", or Nothing when it is some other password (or not known).</summary>
    Public Property UpdatePassword As String = Nothing
    Public Property UpdatePasswordHash As Integer? = Nothing
    ''' <summary>"" = no access password, "PASSWORD", or Nothing when it is some other password (or not known).</summary>
    Public Property AccessPassword As String = Nothing
    Public Property AccessPasswordHash As Integer? = Nothing
    ''' <summary>The disk keeps a time stamp where the access password would go, so none can be set (LDOS 5.3, LS-DOS 6.3).</summary>
    Public Property TimeStampsReplaceAccessPassword As Boolean
    ''' <summary>Directory entry bytes 0 and 1 as stored, when the tool gives them.</summary>
    Public Property EntryByte0 As Integer? = Nothing
    Public Property EntryByte1 As Integer? = Nothing
    ''' <summary>The disk's DOS is of the LDOS line (LDOS 5, TRSDOS 6, LS-DOS 6), where byte 1 has the CREATEd and MOD bits.</summary>
    Public Property HasLdosBits As Boolean
    ''' <summary>What trs80-tool says about a deleted file; Nothing for a live one.</summary>
    Public Property Deleted As Trs80Tool.DeletedFileJson = Nothing

    ''' <summary>A file KILL left behind, listed by "dir --deleted".</summary>
    Public ReadOnly Property IsDeleted As Boolean
        Get
            Return Deleted IsNot Nothing
        End Get
    End Property

    ''' <summary>
    ''' A deleted file "extract --deleted" writes as it is: trs80-tool's own "extractable" flag, so the rule
    ''' (recoverable or doubtful, not damaged, size known) lives in one place. This is what the
    ''' RECOVERABLE / NOT RECOVERABLE label goes by.
    ''' </summary>
    Public ReadOnly Property IsRecoverable As Boolean
        Get
            Return Deleted IsNot Nothing AndAlso Deleted.Extractable
        End Get
    End Property

    ''' <summary>
    ''' A deleted file that is not recoverable but that "--include-partial" still writes, with the lost
    ''' sectors as zeros: a partly overwritten one or one that shares granules with another deleted file.
    ''' </summary>
    Public ReadOnly Property IsPartlyRecoverable As Boolean
        Get
            If Deleted Is Nothing OrElse Deleted.Extractable Then Return False
            If Deleted.SizeUnknown.GetValueOrDefault() Then Return False
            Return String.Equals(Deleted.Status, "partlyOverwritten", StringComparison.Ordinal) OrElse String.Equals(Deleted.Status, "conflict", StringComparison.Ordinal)
        End Get
    End Property

    ''' <summary>The deleted file's directory slot, the N of "NAME@N"; -1 for a live file.</summary>
    Public ReadOnly Property DeletedSlot As Integer
        Get
            If Deleted Is Nothing OrElse Deleted.DirectorySlot Is Nothing Then Return -1
            Return Deleted.DirectorySlot.HitIndex
        End Get
    End Property

    ''' <summary>"HARDA/HELLO.BAS@37": how top-level "extract --deleted" picks exactly this deleted file.</summary>
    Public ReadOnly Property DeletedSelector As String
        Get
            Return FullName & "@" & DeletedSlot.ToString(CultureInfo.InvariantCulture)
        End Get
    End Property

    ''' <summary>"HELLO/BAS@37": how "disk unkill" picks it inside the open partition.</summary>
    Public ReadOnly Property DeletedDiskSelector As String
        Get
            Return SlashName & "@" & DeletedSlot.ToString(CultureInfo.InvariantCulture)
        End Get
    End Property

    ''' <summary>"(DELETED - RECOVERABLE)" or "(DELETED - NOT RECOVERABLE)", by IsRecoverable; "" for a live file.</summary>
    Public ReadOnly Property DeletedLabel As String
        Get
            If Not IsDeleted Then Return ""
            Return UiText.T(If(IsRecoverable, "file.deleted.recoverable", "file.deleted.notrecoverable"))
        End Get
    End Property

    ''' <summary>
    ''' The state of a deleted file in a few words: its status, then what else is worth knowing (no size, a
    ''' verdict from the allocation alone, trs80-tool's own content note, which stays in English).
    ''' </summary>
    Public ReadOnly Property DeletedStateText As String
        Get
            If Not IsDeleted Then Return ""
            Dim parts As New List(Of String)
            Select Case Deleted.Status
                Case "recoverable" : parts.Add(UiText.T("deleted.status.recoverable"))
                Case "doubtful" : parts.Add(UiText.T("deleted.status.doubtful"))
                Case "conflict" : parts.Add(UiText.T("deleted.status.conflict"))
                Case "partlyOverwritten" : parts.Add(UiText.T("deleted.status.partlyOverwritten"))
                Case "overwritten" : parts.Add(UiText.T("deleted.status.overwritten"))
                Case Else : If Not String.IsNullOrEmpty(Deleted.Status) Then parts.Add(Deleted.Status)
            End Select
            If Deleted.SizeUnknown.GetValueOrDefault() Then parts.Add(UiText.T("deleted.sizeunknown"))
            If IsRecoverable AndAlso String.Equals(Deleted.Evidence, "allocation", StringComparison.Ordinal) Then parts.Add(UiText.T("deleted.byallocation"))
            If Not String.IsNullOrEmpty(Deleted.ContentNote) Then parts.Add(Deleted.ContentNote)
            Return String.Join("; ", parts)
        End Get
    End Property

    ''' <summary>The Kind column of a deleted file: the label, what the file is, and its state.</summary>
    Public ReadOnly Property DeletedKindText As String
        Get
            If Not IsDeleted Then Return ""
            Dim s As String = DeletedLabel
            If Description.Length > 0 Then s &= " " & Description
            Dim state As String = DeletedStateText
            If state.Length > 0 Then s &= " - " & state
            Return s
        End Get
    End Property

    ''' <summary>The tooltip of a deleted file: its slot, who has its space now, and why Unkill would refuse it.</summary>
    Public ReadOnly Property DeletedTooltip As String
        Get
            If Not IsDeleted Then Return ""
            Dim lines As New List(Of String) From {UiText.T("tip.deleted.slot", DeletedSlot.ToString(CultureInfo.InvariantCulture)), DeletedKindText}
            If Deleted.OverwrittenBy IsNot Nothing AndAlso Deleted.OverwrittenBy.Count > 0 Then lines.Add(UiText.T("tip.deleted.overwrittenby", String.Join(", ", Deleted.OverwrittenBy)))
            If Deleted.ConflictsWith IsNot Nothing AndAlso Deleted.ConflictsWith.Count > 0 Then lines.Add(UiText.T("tip.deleted.conflicts", String.Join(", ", Deleted.ConflictsWith)))
            If Deleted.AttributesUnknown Then lines.Add(UiText.T("tip.deleted.attributes"))
            If Not String.IsNullOrEmpty(Deleted.UnkillRefusal) Then lines.Add(UiText.T("tip.deleted.unkillrefusal", Deleted.UnkillRefusal))
            Return String.Join(vbLf, lines)
        End Get
    End Property

    ''' <summary>What tells two list entries apart: the name of a live file, the selector of a deleted one.</summary>
    Public ReadOnly Property ListKey As String
        Get
            Return If(IsDeleted, DeletedSelector, TrsName)
        End Get
    End Property

    ''' <summary>The file was made by CREATE (pre-allocated): LDOS line, entry byte 1 bit 7.</summary>
    Public ReadOnly Property IsCreated As Boolean
        Get
            Return HasLdosBits AndAlso EntryByte1.HasValue AndAlso (EntryByte1.Value And &H80) <> 0
        End Get
    End Property

    ''' <summary>The file has changed since the last backup (MOD): LDOS line, entry byte 1 bit 6.</summary>
    Public ReadOnly Property IsModified As Boolean
        Get
            Return HasLdosBits AndAlso EntryByte1.HasValue AndAlso (EntryByte1.Value And &H40) <> 0
        End Get
    End Property

    ''' <summary>
    ''' Attribute letters in TRSTool's style: I invisible, S system, C created and * MOD (LDOS line), plus CP/M
    ''' R (read-only) and * (archive).
    ''' </summary>
    Public ReadOnly Property AttributeLetters As String
        Get
            Dim s As String = ""
            If Hidden Then s &= "I"
            If IsSystem Then s &= "S"
            If IsCreated Then s &= "C"
            If IsModified Then s &= "*"
            If CpmAttributes.Contains("R/O") Then s &= "R"
            If CpmAttributes.Contains("ARC") Then s &= "*"
            Return s
        End Get
    End Property

    ''' <summary>CP/M: the file is read-only (R/O).</summary>
    Public ReadOnly Property CpmReadOnly As Boolean
        Get
            Return CpmAttributes.Contains("R/O")
        End Get
    End Property

    ''' <summary>CP/M: the file has the SYS attribute, which hides it from DIR. trs80-tool reports it as both hidden and system.</summary>
    Public ReadOnly Property CpmSys As Boolean
        Get
            Return CpmAttributes.Contains("SYS") OrElse (CpmUser.HasValue AndAlso (Hidden OrElse IsSystem))
        End Get
    End Property

    ''' <summary>
    ''' The option words of "disk attrib" that give a CP/M file these two attributes; empty when it has them already.
    ''' (--read-only and --no-read-only are trs80-tool 5.2.0's; SYS is its --system.)
    ''' </summary>
    Public Function CpmAttribWords(wantReadOnly As Boolean, wantSys As Boolean) As List(Of String)
        Dim w As New List(Of String)
        If wantReadOnly <> CpmReadOnly Then w.Add(If(wantReadOnly, "--read-only", "--no-read-only"))
        If wantSys <> CpmSys Then w.Add(If(wantSys, "--system", "--no-system"))
        Return w
    End Function

    ''' <summary>"none", "PASSWORD" or "set (hash 0x....)" for a password of this file; "" when not known.</summary>
    Public Shared Function PasswordText(known As String, hash As Integer?) As String
        If known IsNot Nothing Then Return If(known.Length = 0, "none", known)
        If hash.HasValue Then Return "set (hash 0x" & hash.Value.ToString("X4", CultureInfo.InvariantCulture) & ")"
        Return ""
    End Function

    ''' <summary>The TRS-80 name in NAME/EXT form, as DOS commands show it.</summary>
    Public ReadOnly Property SlashName As String
        Get
            If IsPathName OrElse IsWholeName Then Return TrsName
            If Extension.Length = 0 Then Return BaseName
            Return BaseName & "/" & Extension
        End Get
    End Property

    ''' <summary>True for trs80-tool's content types of an archive kept as a file: an ARC archive, an LBR library, or a squeezed, crunched or CrLZH file.</summary>
    Public Shared Function IsArchiveContent(contentType As String) As Boolean
        Return contentType = "arcArchive" OrElse contentType = "lbrArchive" OrElse contentType = "cpmCompressed"
    End Function

    Public Shared Function FromJson(j As Trs80Tool.FileJson) As DiskFile
        Dim f As New DiskFile With {.FullName = If(j.Name, ""), .Size = j.Size, .ContentType = If(j.ContentType, ""), .Description = If(j.Description, ""), .DecodeError = If(j.Error, ""), .Sha256 = If(j.Sha256, "")}
        If j.Cassette IsNot Nothing Then
            f.CassetteBaud = j.Cassette.Baud
            f.CassetteTrack = j.Cassette.Track
            f.CassetteCopy = j.Cassette.Copy
            f.CassetteStartFrame = j.Cassette.StartFrame
            f.CassetteEndFrame = j.Cassette.EndFrame
            f.CassetteBadBits = j.Cassette.BadBits
            f.CassetteBadBitPlaces = j.Cassette.BadBitPositions
            ' trs80-tool 5.16.0 follows a BASIC program's lines itself; its "warning" says when they stop.
            If j.Cassette.LinkedLines.HasValue Then
                f.BasicChecked = True
                f.BasicLines = j.Cassette.LinkedLines.Value
                f.BasicGood = j.Cassette.LinksComplete.GetValueOrDefault(False)
            End If
            ' trs80-tool 5.15.0 reports the tape name and the checksum counts itself.
            CassetteTools.ApplyReported(f, j.Cassette.Name, j.Cassette.Blocks, j.Cassette.BadChecksums)
        End If
        ' A warning is about contents that did decode; it shows where a decoding error would.
        If f.DecodeError.Length = 0 AndAlso Not String.IsNullOrEmpty(j.Warning) Then f.DecodeError = j.Warning
        Dim slash As Integer = f.FullName.LastIndexOf("/"c)
        If j.MicroDos IsNot Nothing Then
            ' A MicroDOS name is one word of up to ten characters; a dot or slash in it is part of the name.
            f.IsWholeName = True
            f.TrsName = f.FullName
            f.BaseName = f.FullName
            f.Extension = ""
            slash = -2
        ElseIf j.Mnfs IsNot Nothing OrElse j.Xenix IsNot Nothing Then
            ' An MNFS floppy and a Xenix file system have folders, and the path is the name. BaseName keeps the folders, so the Name column shows them.
            f.IsPathName = True
            f.TrsName = f.FullName
            Dim pathDot As Integer = f.FullName.LastIndexOf("."c)
            If pathDot > slash + 1 Then
                f.BaseName = f.FullName.Substring(0, pathDot)
                f.Extension = f.FullName.Substring(pathDot + 1)
            Else
                f.BaseName = f.FullName
                f.Extension = ""
            End If
            If j.Mnfs IsNot Nothing Then
                f.Hidden = j.Mnfs.Hidden
                f.IsSystem = j.Mnfs.OsFile
            Else
                f.Hidden = j.Xenix.Hidden
                f.IsSystem = j.Xenix.OsFile
                f.UnixMode = If(j.Xenix.Mode, "")
                f.UnixOwner = j.Xenix.Uid.ToString(CultureInfo.InvariantCulture) & "/" & j.Xenix.Gid.ToString(CultureInfo.InvariantCulture)
                f.UnixLinkName = If(j.Xenix.LinkName, "")
                ' The Attributes column shows a file's protection; on Xenix that is its permission bits.
                f.Protection = f.UnixMode
            End If
            slash = -2
        ElseIf slash >= 0 Then
            f.PartitionDir = f.FullName.Substring(0, slash)
            f.TrsName = f.FullName.Substring(slash + 1)
        Else
            f.TrsName = f.FullName
        End If
        Dim dot As Integer = f.TrsName.LastIndexOf("."c)
        If slash = -2 Then
            ' MNFS: split above.
        ElseIf dot > 0 Then
            f.BaseName = f.TrsName.Substring(0, dot)
            f.Extension = f.TrsName.Substring(dot + 1)
        Else
            f.BaseName = f.TrsName
            f.Extension = ""
        End If
        If j.Date IsNot Nothing Then
            f.DateText = j.Date
            f.DateValue = ParseToolDate(j.Date)
        End If
        If j.Trsdos IsNot Nothing Then
            f.IsTrsdosEntry = True
            f.Hidden = j.Trsdos.Hidden
            f.IsSystem = j.Trsdos.OsFile
            f.Protection = If(j.Trsdos.Protection, "")
            f.UpdatePassword = j.Trsdos.UpdatePassword
            f.UpdatePasswordHash = j.Trsdos.UpdatePasswordHash
            f.AccessPassword = j.Trsdos.AccessPassword
            f.AccessPasswordHash = j.Trsdos.AccessPasswordHash
            f.TimeStampsReplaceAccessPassword = j.Trsdos.TimeStampsReplaceAccessPassword
            f.EntryByte0 = j.Trsdos.EntryByte0
            f.EntryByte1 = j.Trsdos.EntryByte1
        ElseIf j.Cpm IsNot Nothing Then
            f.Hidden = j.Cpm.Hidden
            f.IsSystem = j.Cpm.OsFile
            f.CpmUser = j.Cpm.User
            If j.Cpm.Attributes IsNot Nothing Then f.CpmAttributes = String.Join(",", j.Cpm.Attributes)
            f.CpmCreated = If(j.Cpm.Created, "")
            f.CpmAccessed = If(j.Cpm.Accessed, "")
            f.CpmUpdated = If(j.Cpm.Updated, "")
        ElseIf j.MmsForth IsNot Nothing Then
            f.Hidden = j.MmsForth.Hidden
            f.IsSystem = j.MmsForth.OsFile
            f.IsForthBlock = True
            f.BlockTitle = If(j.MmsForth.Title, "").Trim()
        Else
            For Each g In New Trs80Tool.GenericContainerJson() {j.MicroDos, j.UcsdPascal, j.ModelIITrsdos, j.TrsdosII, j.XenixTar}
                If g IsNot Nothing Then
                    f.Hidden = g.Hidden
                    f.IsSystem = g.OsFile
                    Exit For
                End If
            Next
        End If
        If j.Damage IsNot Nothing Then f.Damage = j.Damage.ToString()
        f.Deleted = j.Deleted
        ' A file of an archive (trs80-tool 6.2.0).
        If j.Arc IsNot Nothing Then
            f.ArchiveText = If(j.Arc.Method, "")
            If j.Arc.CompressedSize > 0 Then
                f.ArchiveText &= If(f.ArchiveText.Length > 0, ", ", "") & UiText.T("archive.packed", j.Arc.CompressedSize.ToString("N0", CultureInfo.CurrentCulture))
            End If
            ' A member that can't be unpacked has size 0; the archive still says how big it was.
            If Not String.IsNullOrEmpty(j.Unreadable) AndAlso j.Arc.OriginalSize > 0 Then f.Size = j.Arc.OriginalSize
        ElseIf j.CpmCompressed IsNot Nothing Then
            f.ArchiveText = If(j.CpmCompressed.Method, "")
        ElseIf j.Lbr IsNot Nothing Then
            ' A library keeps a created and an updated stamp; the later one is the file's date.
            Dim stamp As String = If(String.IsNullOrEmpty(j.Lbr.Updated), j.Lbr.Created, j.Lbr.Updated)
            If f.DateText.Length = 0 AndAlso Not String.IsNullOrEmpty(stamp) Then
                f.DateText = stamp
                f.DateValue = ParseToolDate(stamp)
            End If
        End If
        If Not String.IsNullOrEmpty(j.Unreadable) Then
            f.Unreadable = j.Unreadable
            If f.DecodeError.Length = 0 Then f.DecodeError = j.Unreadable
        End If
        Return f
    End Function

    ''' <summary>"YYYY-MM-DD", "YYYY-MM-DDTHH:MM", "YYYY-MM" (a DOS that records no day), "YYYY", optional trailing Z.</summary>
    Public Shared Function ParseToolDate(text As String) As DateTime?
        If String.IsNullOrWhiteSpace(text) Then Return Nothing
        Dim t As String = text.Trim().TrimEnd("Z"c)
        Dim formats As String() = {"yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd", "yyyy-MM", "yyyy"}
        Dim d As DateTime
        If DateTime.TryParseExact(t, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then Return d
        Return Nothing
    End Function

    ''' <summary>Date for the list: local short date, with time when the DOS recorded one.</summary>
    Public ReadOnly Property DateDisplay As String
        Get
            If Not DateValue.HasValue Then Return DateText
            If DateText.Contains("T") Then Return DateValue.Value.ToString("d", CultureInfo.CurrentCulture) & " " & DateValue.Value.ToString("t", CultureInfo.CurrentCulture)
            If DateText.Length <= 4 Then Return DateText
            If DateText.Length <= 7 Then Return DateValue.Value.ToString("MMM yyyy", CultureInfo.CurrentCulture)
            Return DateValue.Value.ToString("d", CultureInfo.CurrentCulture)
        End Get
    End Property
End Class

''' <summary>A partition of a hard-disk image.</summary>
Public Class DiskPartition
    Public Property Number As Integer
    Public Property DirName As String = ""
    Public Property DiskName As String = ""
    Public Property Dos As String = ""
    Public Property Location As String = ""
    Public Property FileCount As Integer
    Public Property Writable As Boolean = True
    Public Property ReadOnlyReason As String = ""
    Public Property CylinderCount As Integer
    Public Property HeadCount As Integer
    Public Property Info As Trs80Tool.OsInfoJson
    Public ReadOnly Property Display As String
        Get
            Dim n As String = If(DiskName.Length = 0, "(no name)", DiskName)
            Return Number.ToString(CultureInfo.InvariantCulture) & ": " & n & "  (" & Dos & ", " & FileCount.ToString(CultureInfo.InvariantCulture) & " files" & If(Writable, "", ", read-only") & ")"
        End Get
    End Property
End Class

''' <summary>The open disk image.</summary>
Public Class DiskImage
    Public Property Path As String = ""
    Public Property ImageFormat As String = ""        ' JV1 JV3 DMK HFE IMD SCP HDV CAS WAV
    Public Property IsHardDisk As Boolean
    Public Property IsCassette As Boolean
    ''' <summary>
    ''' An ARC archive, an LBR library or a squeezed file (trs80-tool 6.2.0): its files are listed, viewed,
    ''' extracted and copied to a disk image, and nothing in it is changed. ImageFormat is "ARC", "LBR" or "SQ".
    ''' </summary>
    Public Property IsArchive As Boolean
    ''' <summary>True for what is opened like a disk and isn't one: a cassette or an archive. No sectors, no DOS, read-only.</summary>
    Public ReadOnly Property IsNotDisk As Boolean
        Get
            Return IsCassette OrElse IsArchive
        End Get
    End Property
    ''' <summary>A WAV's INFO tags (title, artist and the like) as trs80-tool names them; empty for anything else.</summary>
    Public ReadOnly Property CassetteMetadata As New List(Of KeyValuePair(Of String, String))
    ''' <summary>A WAV file's audio frames per second (trs80-tool 5.15.0); Nothing for a CAS or an older tool.</summary>
    Public Property CassetteSampleRate As Integer? = Nothing
    Public Property Description As String = ""        ' tool's one-line description
    Public Property DosName As String = ""            ' e.g. "LDOS 5.3.1"
    ''' <summary>True for a system disk, False for a data disk, Nothing when trs80-tool doesn't say (before 5.8.0, or not a TRSDOS-family disk).</summary>
    Public Property SystemDisk As Boolean?
    ''' <summary>The program the boot sector starts when it isn't the DOS's own (FreHD's loader, SuperMOVE, ZIPCOPY), as trs80-tool 5.9.0 names it; empty when it doesn't say.</summary>
    Public Property BootLoader As String = ""
    ''' <summary>The TRS-80 model the floppy is for (1, 3 or 4) as trs80-tool 5.8.0 chooses it; 0 when it doesn't say.</summary>
    Public Property BootModel As Integer
    ''' <summary>True when only the disk's density chose BootModel.</summary>
    Public Property BootModelGuessed As Boolean
    ''' <summary>The boot sector each model's ROM finds, as trs80-tool 5.13.0 reports it; Nothing when it doesn't say.</summary>
    Public Property BootPaths As Trs80Tool.BootPathsInfoJson = Nothing
    ''' <summary>
    ''' A Xenix or TRSDOS-II hard disk (trs80-tool 5.13.0): one file system fills it, there are no partitions,
    ''' and trs80-tool reads it without changing it.
    ''' </summary>
    Public Property IsRawHardDisk As Boolean
    Public Property VolumeName As String = ""
    Public Property VolumeDate As String = ""
    Public Property AutoCommand As String = ""
    Public Property MasterPassword As String = ""     ' "PASSWORD", "blank", "set (hash ...)" or ""
    ''' <summary>The NEWDOS/80 PDRIVE line as trs80-tool gives it, or "".</summary>
    Public Property PdriveText As String = ""
    ''' <summary>Where trs80-tool got PdriveText: the disk's own drive table, or worked out from the layout.</summary>
    Public Property PdriveSource As String = ""
    Public Property Geometry As Trs80Tool.GeometryInfoJson = Nothing
    Public Property HardDiskGeometry As Trs80Tool.HardDiskGeometryJson = Nothing
    Public Property AllocationSides As Integer
    ''' <summary>Free space in words, e.g. "90 KB free (72 granules of 1,280 bytes each)"; "" when not known.</summary>
    Public Property FreeText As String = ""
    ''' <summary>Bytes new files could be given; -1 when not known.</summary>
    Public Property FreeBytes As Long = -1
    Public Property FreeGranules As Integer
    Public Property GranuleBytes As Integer
    ''' <summary>Granules in one lump of the allocation table, from "info"; 0 when trs80-tool doesn't say.</summary>
    Public Property GranulesPerLump As Integer
    ''' <summary>Sectors in one granule, from "info"; 0 when trs80-tool doesn't say.</summary>
    Public Property SectorsPerGranule As Integer
    ''' <summary>"cylinder" or "lump", trs80-tool's word for the unit the allocation table counts in; "" when it doesn't say.</summary>
    Public Property LumpTerm As String = ""
    Public Property WriteProtected As Boolean? = Nothing
    ''' <summary>Nothing when writable, else trs80-tool's reason.</summary>
    Public Property ReadOnlyReason As String = Nothing
    ''' <summary>Which DOS's rules a change follows, by trs80-tool's name ("ldos-5"); "" when it has none for the disk.</summary>
    Public Property Rules As String = ""
    ''' <summary>
    ''' Which of a file's attributes trs80-tool changes on this disk, as "disk --json info" says (5.7.0 and
    ''' later); Nothing when it doesn't say, and then the windows offer everything and let the tool refuse.
    ''' </summary>
    Public Property AttribAbilities As Trs80Tool.AttributeAbilitiesJson = Nothing
    ''' <summary>The DOS's names for protection levels 0 to 7, from trs80-tool 5.7.0 and later; Nothing otherwise.</summary>
    Public Property ProtectionNames As String() = Nothing
    ''' <summary>Whether the DOS keeps the CREATEd and MOD bits, from trs80-tool 5.7.0 and later; Nothing otherwise.</summary>
    Public Property CreatedAndModifiedBits As Boolean? = Nothing
    ''' <summary>"check" found damage or a doubtful layout.</summary>
    Public Property Damaged As Boolean
    ''' <summary>What "check" printed; "" when it doesn't apply to this disk.</summary>
    Public Property CheckText As String = ""
    ''' <summary>What "check" found, most serious first.</summary>
    Public Property Findings As New List(Of Trs80Tool.FindingJson)
    ''' <summary>Signs of copy protection trs80-tool found (floppies).</summary>
    Public Property ProtectionSigns As New List(Of Trs80Tool.ProtectionSignJson)
    ''' <summary>What the imaging did to the disk that looks like damage (floppies).</summary>
    Public Property ImagingArtifacts As New List(Of Trs80Tool.ImagingArtifactJson)
    Public Property Warnings As New List(Of String)
    Public Property Partitions As New List(Of DiskPartition)
    Public Property ActivePartition As DiskPartition = Nothing
    Public Property AllFiles As New List(Of DiskFile)
    ''' <summary>The deleted files, when the image was read with "--deleted"; never mixed into AllFiles.</summary>
    Public Property DeletedFiles As New List(Of DiskFile)
    ''' <summary>The image was read with "--deleted", so DeletedFiles and the two below mean something.</summary>
    Public Property DeletedListed As Boolean
    ''' <summary>False when trs80-tool can't look for deleted files on this file system (CP/M, so far).</summary>
    Public Property DeletedSupported As Boolean = True
    ''' <summary>trs80-tool's note on why none are listed, or why they can't be; "" when it has none.</summary>
    Public Property DeletedNote As String = ""
    Public Property DetailLines As New List(Of String)  ' from "disk info"

    Public ReadOnly Property IsWritable As Boolean
        Get
            Return ReadOnlyReason Is Nothing AndAlso Not IsNotDisk
        End Get
    End Property

    ''' <summary>True unless trs80-tool says it doesn't change the update password on this disk.</summary>
    Public ReadOnly Property CanSetUpdatePassword As Boolean
        Get
            Return AttribAbilities Is Nothing OrElse AttribAbilities.UpdatePassword
        End Get
    End Property

    ''' <summary>True unless trs80-tool says it doesn't change the access password on this disk.</summary>
    Public ReadOnly Property CanSetAccessPassword As Boolean
        Get
            Return AttribAbilities Is Nothing OrElse AttribAbilities.AccessPassword
        End Get
    End Property

    ''' <summary>True unless trs80-tool says it doesn't change file dates on this disk.</summary>
    Public ReadOnly Property CanSetFileDate As Boolean
        Get
            Return AttribAbilities Is Nothing OrElse AttribAbilities.Date
        End Get
    End Property

    ''' <summary>The first and last year a file date can have on this disk, when trs80-tool says; else Nothing.</summary>
    Public ReadOnly Property FileDateYears As Trs80Tool.DateYearsJson
        Get
            If AttribAbilities Is Nothing OrElse Not AttribAbilities.Date Then Return Nothing
            Return AttribAbilities.DateYears
        End Get
    End Property

    ''' <summary>An MNFS floppy, MyDOS/80's file system (trs80-tool 5.10.0): folders, long names that keep their case.</summary>
    Public ReadOnly Property IsMnfs As Boolean
        Get
            Return Not IsHardDisk AndAlso DosName.StartsWith("MNFS", StringComparison.OrdinalIgnoreCase)
        End Get
    End Property

    ''' <summary>A Percom MicroDOS disk for the Model I, whose names are one word of up to ten characters (trs80-tool 5.13.0 writes them).</summary>
    Public ReadOnly Property IsMicroDos As Boolean
        Get
            Return Not IsHardDisk AndAlso DosName.IndexOf("MicroDOS", StringComparison.OrdinalIgnoreCase) >= 0
        End Get
    End Property

    ''' <summary>
    ''' The Boot sectors line of Disk properties: what each model's ROM finds on cylinder 0, such as
    ''' "Model I: a loader; Model III: no loader". "" when trs80-tool doesn't say.
    ''' </summary>
    Public ReadOnly Property BootSectorsText As String
        Get
            If BootPaths Is Nothing Then Return ""
            Dim parts As New List(Of String)
            If BootPaths.ModelI IsNot Nothing Then parts.Add(UiText.T("dlg.diskprops.bootsectors.m1", BootKindText(BootPaths.ModelI.Kind)))
            If BootPaths.ModelIII IsNot Nothing Then parts.Add(UiText.T("dlg.diskprops.bootsectors.m3", BootKindText(BootPaths.ModelIII.Kind)))
            Return String.Join("; ", parts)
        End Get
    End Property

    Private Shared Function BootKindText(kind As String) As String
        Select Case If(kind, "").ToLowerInvariant()
            Case "loader" : Return UiText.T("dlg.diskprops.bootsectors.loader")
            Case "message" : Return UiText.T("dlg.diskprops.bootsectors.message")
            Case "fill" : Return UiText.T("dlg.diskprops.bootsectors.fill")
        End Select
        Return If(kind, "")
    End Function

    Public ReadOnly Property IsCpm As Boolean
        Get
            Return DosName.IndexOf("CP/M", StringComparison.OrdinalIgnoreCase) >= 0
        End Get
    End Property

    ''' <summary>DOS family is TRSDOS-like (the viewer treats BASIC/CMD/EDTASM only on these, as TRSTool did).</summary>
    Public ReadOnly Property IsTrsdosFamily As Boolean
        Get
            If DosName.Length = 0 Then Return False
            Dim d As String = DosName.ToUpperInvariant()
            If d.Contains("CP/M") OrElse d.Contains("PASCAL") OrElse d.Contains("XENIX") OrElse d.Contains("MICRODOS") Then Return False
            Return True
        End Get
    End Property

    ''' <summary>True for the DOSes of the LDOS line, whose directory entries have the CREATEd and MOD bits.</summary>
    Public Shared Function IsLdosLine(dosName As String) As Boolean
        If String.IsNullOrEmpty(dosName) Then Return False
        Dim d As String = dosName.Trim().ToUpperInvariant()
        Return d.StartsWith("LDOS", StringComparison.Ordinal) OrElse d.StartsWith("LS-DOS", StringComparison.Ordinal) OrElse d.StartsWith("TRSDOS 6", StringComparison.Ordinal)
    End Function

    ''' <summary>The --partition argument for mutations, or Nothing for floppies.</summary>
    Public ReadOnly Property PartitionArg As String
        Get
            If Not IsHardDisk OrElse ActivePartition Is Nothing Then Return Nothing
            Return ActivePartition.Number.ToString(CultureInfo.InvariantCulture)
        End Get
    End Property

    ''' <summary>Number of signs of copy protection that say "protected" (a program's own scheme or the DOS's).</summary>
    Public ReadOnly Property ProtectedSignCount As Integer
        Get
            Dim n As Integer = 0
            For Each s In ProtectionSigns
                If String.Equals(s.Verdict, "protected", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(s.Verdict, "dosProtected", StringComparison.OrdinalIgnoreCase) Then n += 1
            Next
            Return n
        End Get
    End Property

    ''' <summary>Files of the active partition (or all files on a floppy), optionally filtered.</summary>
    Public Function VisibleFiles(showInvisible As Boolean, showSystem As Boolean) As List(Of DiskFile)
        Dim result As New List(Of DiskFile)
        For Each f In AllFiles
            If IsHardDisk AndAlso ActivePartition IsNot Nothing AndAlso Not String.Equals(f.PartitionDir, ActivePartition.DirName, StringComparison.OrdinalIgnoreCase) Then Continue For
            If f.Hidden AndAlso Not showInvisible Then Continue For
            If f.IsSystem AndAlso Not showSystem Then Continue For
            result.Add(f)
        Next
        Return result
    End Function

    ''' <summary>
    ''' The status line's word on deleted files: "3 deleted, 2 recoverable", "no deleted files (note)" or
    ''' "deleted files can't be listed on this disk"; "" when the image wasn't read with "--deleted".
    ''' </summary>
    Public ReadOnly Property DeletedStatusText As String
        Get
            If Not DeletedListed Then Return ""
            If Not DeletedSupported Then
                Return If(DeletedNote.Length > 0, UiText.T("status.deleted.unsupported.note", DeletedNote), UiText.T("status.deleted.unsupported"))
            End If
            Dim shown As List(Of DiskFile) = VisibleDeletedFiles()
            If shown.Count = 0 Then
                Return If(DeletedNote.Length > 0, UiText.T("status.deleted.none.note", DeletedNote), UiText.T("status.deleted.none"))
            End If
            Dim recoverable As Integer = shown.Where(Function(f) f.IsRecoverable).Count()
            Return UiText.T("status.deleted.count", shown.Count.ToString(CultureInfo.InvariantCulture), recoverable.ToString(CultureInfo.InvariantCulture))
        End Get
    End Property

    ''' <summary>The deleted files of the active partition (or of the floppy), in the order trs80-tool lists them.</summary>
    Public Function VisibleDeletedFiles() As List(Of DiskFile)
        Dim result As New List(Of DiskFile)
        For Each f In DeletedFiles
            If IsHardDisk AndAlso ActivePartition IsNot Nothing AndAlso Not String.Equals(f.PartitionDir, ActivePartition.DirName, StringComparison.OrdinalIgnoreCase) Then Continue For
            result.Add(f)
        Next
        Return result
    End Function

    Public Function FindFile(trsName As String) As DiskFile
        Dim wanted As String = If(IsMnfs OrElse IsMicroDos OrElse IsRawHardDisk, trsName, trsName.Replace("/"c, "."c))
        For Each f In AllFiles
            If IsHardDisk AndAlso ActivePartition IsNot Nothing AndAlso Not String.Equals(f.PartitionDir, ActivePartition.DirName, StringComparison.OrdinalIgnoreCase) Then Continue For
            If String.Equals(f.TrsName, wanted, StringComparison.OrdinalIgnoreCase) Then Return f
        Next
        Return Nothing
    End Function

    ''' <summary>Approximate capacity in bytes from the geometry (data-track layout × cylinders × sides used). 0 when unknown.</summary>
    Public ReadOnly Property ApproxCapacityBytes As Long
        Get
            If IsHardDisk Then
                If ActivePartition Is Nothing OrElse HardDiskGeometry Is Nothing Then Return 0
                Return CLng(ActivePartition.CylinderCount) * ActivePartition.HeadCount * HardDiskGeometry.SectorsPerTrack * HardDiskGeometry.SectorSize
            End If
            If Geometry Is Nothing OrElse Geometry.DataTrack Is Nothing Then Return 0
            Dim sides As Integer = If(AllocationSides > 0, AllocationSides, Geometry.SideCount)
            Return CLng(Geometry.CylinderCount) * sides * Geometry.DataTrack.SectorSpan * Geometry.DataTrack.SectorSize
        End Get
    End Property

    Public ReadOnly Property DensityText As String
        Get
            If Geometry Is Nothing Then Return ""
            Dim data As String = If(Geometry.DataTrack IsNot Nothing, Geometry.DataTrack.Density, "")
            Dim boot As String = If(Geometry.BootTrack IsNot Nothing, Geometry.BootTrack.Density, data)
            If data.Length = 0 Then Return ""
            If Geometry.Homogeneous OrElse String.Equals(boot, data, StringComparison.OrdinalIgnoreCase) Then Return Capitalize(data)
            Return "Mixed (boot " & boot & ", data " & data & ")"
        End Get
    End Property

    Private Shared Function Capitalize(s As String) As String
        If String.IsNullOrEmpty(s) Then Return s
        Return Char.ToUpperInvariant(s(0)) & s.Substring(1)
    End Function

    ''' <summary>
    ''' Load everything about an image: "info" and "dir" (which also read cassettes), then one
    ''' "disk info : check" run for the status. Throws ToolException if the image can't be read at all.
    ''' With includeDeleted (and a trs80-tool that has "--deleted") the "dir" call lists the deleted files
    ''' too, and they go to DeletedFiles.
    ''' </summary>
    Public Shared Async Function LoadAsync(tool As Trs80Tool, imagePath As String, keepPartitionNumber As Integer, Optional includeDeleted As Boolean = False) As Task(Of DiskImage)
        Dim img As New DiskImage With {.Path = imagePath}
        Dim withDeleted As Boolean = includeDeleted AndAlso tool.CanListDeleted

        Dim infoTask As Task(Of Trs80Tool.InfoJson) = tool.InfoJsonAsync(imagePath)
        Dim dirTask As Task(Of Trs80Tool.FilesInfileJson) = tool.DirJsonAsync(imagePath, True, withDeleted)
        Dim info As Trs80Tool.InfoJson = Await infoTask
        Dim notAnImage As String = Nothing
        ' An archive (trs80-tool 6.2.0): "info" names it by its content type, and gives "archive" for an ARC or an LBR.
        Dim archiveFormat As String = ""
        Select Case If(info.ContentType, "")
            Case "arcArchive" : archiveFormat = "ARC"
            Case "lbrArchive" : archiveFormat = "LBR"
            Case "cpmCompressed" : archiveFormat = "SQ"
        End Select
        If archiveFormat.Length > 0 AndAlso info.Floppy Is Nothing AndAlso info.HardDisk Is Nothing AndAlso info.Cassette Is Nothing Then
            ' Opened below, with the cassettes.
        ElseIf info.Error IsNot Nothing AndAlso info.Floppy Is Nothing AndAlso info.HardDisk Is Nothing AndAlso info.Cassette Is Nothing Then
            notAnImage = info.Error
        ElseIf info.Floppy Is Nothing AndAlso info.HardDisk Is Nothing AndAlso info.Cassette Is Nothing Then
            notAnImage = """" & imagePath & """ is not a floppy, hard disk or cassette image." & If(info.Description Is Nothing, "", " It is: " & info.Description)
        End If
        If notAnImage IsNot Nothing Then
            ' Let the other call finish before giving up, so nothing is left running.
            Try
                Await dirTask
            Catch ex As Exception
            End Try
            Throw New ToolException(notAnImage)
        End If
        img.Description = If(info.Description, "")
        If info.Warnings IsNot Nothing Then img.Warnings.AddRange(info.Warnings)
        If info.Error IsNot Nothing Then img.Warnings.Add(info.Error)

        If info.Floppy IsNot Nothing Then
            img.ImageFormat = If(info.Floppy.Format, "")
            img.Geometry = info.Floppy.Geometry
            If info.Floppy.Model IsNot Nothing Then
                img.BootModel = info.Floppy.Model.Number
                img.BootModelGuessed = info.Floppy.Model.Guessed
            End If
            img.BootPaths = info.Floppy.BootPaths
            If info.Floppy.Os IsNot Nothing Then
                img.DosName = If(info.Floppy.Os.Name, "")
                img.ApplyOsInfo(info.Floppy.Os)
            End If
        ElseIf info.HardDisk IsNot Nothing Then
            img.IsHardDisk = True
            img.ImageFormat = If(String.IsNullOrEmpty(info.HardDisk.Format), "HDV", info.HardDisk.Format.ToUpperInvariant())
            ' A Xenix or TRSDOS-II hard disk: no partitions, its file system is in "os", and only the
            ' top-level commands read it.
            img.IsRawHardDisk = img.ImageFormat <> "HDV"
            If img.IsRawHardDisk AndAlso info.HardDisk.Os IsNot Nothing Then
                img.DosName = If(info.HardDisk.Os.Name, "")
                img.ApplyOsInfo(info.HardDisk.Os)
            End If
            If info.HardDisk.Partitions IsNot Nothing Then
                For Each p In info.HardDisk.Partitions
                    Dim dp As New DiskPartition With {.Number = p.Number, .CylinderCount = p.CylinderCount, .HeadCount = p.HeadCount, .Info = p.Os}
                    If p.Os IsNot Nothing Then
                        dp.Dos = If(p.Os.Name, "")
                        dp.FileCount = p.Os.FileCount
                        If p.Os.Trsdos IsNot Nothing AndAlso p.Os.Trsdos.DiskName IsNot Nothing Then dp.DiskName = p.Os.Trsdos.DiskName.Trim()
                    End If
                    img.Partitions.Add(dp)
                Next
            End If
        ElseIf info.Cassette Is Nothing Then
            img.IsArchive = True
            img.ImageFormat = archiveFormat
            img.ReadOnlyReason = UiText.T("disk.readonly.archive")
        Else
            img.IsCassette = True
            img.ImageFormat = If(HostFiles.ImageExtension(imagePath) = ".wav", "WAV", "CAS")
            img.ReadOnlyReason = UiText.T("disk.readonly.cassette")
            img.CassetteSampleRate = info.Cassette.SampleRate
            If info.Cassette.Metadata IsNot Nothing Then
                For Each kv In info.Cassette.Metadata
                    img.CassetteMetadata.Add(New KeyValuePair(Of String, String)(kv.Key, If(kv.Value, "")))
                Next
            End If
        End If

        ' A cassette, like a Xenix hard disk, is read by the top-level commands only: "disk" refuses it.
        Trs80Tool.SetTopLevelOnly(imagePath, img.IsRawHardDisk OrElse img.IsNotDisk)
        ' "extract" cuts an archive's text members at their Ctrl-Z unless it is told "--raw".
        Trs80Tool.SetRawExtract(imagePath, img.IsArchive)

        Dim dirJson As Trs80Tool.FilesInfileJson = Await dirTask
        If img.IsArchive Then
            ' Listed again with "--raw", so that each file's size is the size "extract" writes. If that fails the first list stands.
            Try
                dirJson = Await tool.DirJsonRawAsync(imagePath)
            Catch ex As Exception
            End Try
        End If
        If dirJson.Warnings IsNot Nothing Then
            For Each w In dirJson.Warnings
                If Not img.Warnings.Contains(w) Then img.Warnings.Add(w)
            Next
        End If
        If dirJson.Error IsNot Nothing AndAlso Not img.Warnings.Contains(dirJson.Error) Then img.Warnings.Add(dirJson.Error)
        For Each fj In dirJson.Files
            Dim df As DiskFile = DiskFile.FromJson(fj)
            If df.IsDeleted Then img.DeletedFiles.Add(df) Else img.AllFiles.Add(df)
        Next
        If withDeleted AndAlso Not img.IsNotDisk Then
            img.DeletedListed = True
            If dirJson.DeletedFiles IsNot Nothing Then
                img.DeletedSupported = dirJson.DeletedFiles.Supported
                img.DeletedNote = If(dirJson.DeletedFiles.Note, "")
            End If
        End If
        If img.DosName.Length = 0 AndAlso dirJson.Os IsNot Nothing Then img.DosName = dirJson.Os

        If img.IsHardDisk Then
            img.Partitions.Sort(Function(a, b) a.Number.CompareTo(b.Number))
            ' The files of a hard disk are named PARTDIR/NAME.EXT; the directory names come in disk order,
            ' which is the partitions' order.
            Dim dirNames As New List(Of String)
            For Each f In img.AllFiles
                If f.PartitionDir.Length > 0 AndAlso Not dirNames.Contains(f.PartitionDir) Then dirNames.Add(f.PartitionDir)
            Next
            For i As Integer = 0 To img.Partitions.Count - 1
                If i < dirNames.Count Then img.Partitions(i).DirName = dirNames(i) Else img.Partitions(i).DirName = img.Partitions(i).DiskName
            Next
            If img.Partitions.Count > 0 Then
                img.ActivePartition = img.Partitions.Find(Function(x) x.Number = keepPartitionNumber)
                If img.ActivePartition Is Nothing Then img.ActivePartition = img.Partitions(0)
                img.DosName = img.ActivePartition.Dos
                If img.ActivePartition.Info IsNot Nothing Then img.ApplyOsInfo(img.ActivePartition.Info)
            End If
        End If

        If img.IsCassette AndAlso img.CassetteSampleRate.HasValue AndAlso img.CassetteSampleRate.Value > 0 Then
            For Each f In img.AllFiles
                If f.CassetteStartFrame.HasValue Then f.CassetteStartSeconds = f.CassetteStartFrame.Value / CDbl(img.CassetteSampleRate.Value)
            Next
        End If

        If img.IsCassette AndAlso img.AllFiles.Count > 0 AndAlso
           (Not tool.ReportsTapeDetails OrElse
            (Not tool.ReportsLineLinks AndAlso img.AllFiles.Exists(Function(x) String.Equals(x.ContentType, "basicProgram", StringComparison.Ordinal)))) Then
            ' Before trs80-tool 5.15.0 "dir" gives neither a BASIC program's tape name nor a verdict on a SYSTEM
            ' program's checksums, so read the programs' bytes once and work both out here. Before 5.16.0 the
            ' bytes are also what a BASIC program is judged by: its tape has no checksum, so its lines are
            ' followed instead. From 5.16.0 "dir" reports the lines too and nothing is read here. A tape that
            ' can't be extracted keeps its list.
            Try
                Dim contents As List(Of Trs80Tool.FileJson) = Await tool.ExtractCassetteJsonAsync(imagePath)
                For Each fj In contents
                    If fj.Contents Is Nothing Then Continue For
                    Dim df As DiskFile = img.AllFiles.Find(Function(x) String.Equals(x.FullName, fj.Name, StringComparison.Ordinal))
                    If df Is Nothing Then Continue For
                    Dim programBytes As Byte() = Convert.FromBase64String(fj.Contents)
                    If Not tool.ReportsTapeDetails Then CassetteTools.Examine(df, programBytes)
                    If Not df.BasicChecked Then CassetteTools.ExamineBasic(df, programBytes)
                Next
            Catch ex As Exception
            End Try
        End If

        ' A WAV often holds the same program more than once. Copies that read alike confirm each other; one
        ' that differs was misread, whether or not the decoder counted a bad bit.
        If img.IsCassette Then CassetteTools.CompareCopies(img.AllFiles)

        If Not img.IsNotDisk Then Await img.RefreshStatusAsync(tool)
        img.MarkLdosBits()
        Return img
    End Function

    ''' <summary>
    ''' Tell each file whether its DOS has the LDOS line's CREATEd and MOD bits: by what trs80-tool says of the
    ''' disk (or of the file's partition) when it says, and by the DOS's name on an older tool.
    ''' </summary>
    Private Sub MarkLdosBits()
        For Each f In AllFiles.Concat(DeletedFiles)
            Dim dos As String = DosName
            Dim told As Boolean? = CreatedAndModifiedBits
            If IsHardDisk Then
                Dim dirName As String = f.PartitionDir
                Dim p As DiskPartition = Partitions.Find(Function(x) String.Equals(x.DirName, dirName, StringComparison.OrdinalIgnoreCase))
                dos = If(p IsNot Nothing, p.Dos, "")
                told = Nothing
                If p IsNot Nothing AndAlso p.Info IsNot Nothing AndAlso p.Info.Trsdos IsNot Nothing Then told = p.Info.Trsdos.CreatedAndModifiedBits
            End If
            f.HasLdosBits = f.IsTrsdosEntry AndAlso If(told.HasValue, told.Value, IsLdosLine(dos))
        Next
    End Sub

    ''' <summary>BootModel as "I", "III" or "4", the way the models are written; "" when unknown.</summary>
    Public ReadOnly Property BootModelName As String
        Get
            Select Case BootModel
                Case 1 : Return "I"
                Case 2 : Return "II"
                Case 3 : Return "III"
                Case 0 : Return ""
                Case Else : Return BootModel.ToString(Globalization.CultureInfo.InvariantCulture)
            End Select
        End Get
    End Property

    Private Sub ApplyOsInfo(os As Trs80Tool.OsInfoJson)
        VolumeName = ""
        VolumeDate = ""
        AutoCommand = ""
        MasterPassword = ""
        PdriveText = ""
        PdriveSource = ""
        ProtectionNames = Nothing
        CreatedAndModifiedBits = Nothing
        GranulesPerLump = 0
        SectorsPerGranule = 0
        LumpTerm = ""
        SystemDisk = os.SystemDisk
        BootLoader = If(os.BootLoader, "").Trim()
        If os.Trsdos IsNot Nothing Then
            Dim t As Trs80Tool.TrsdosInfoJson = os.Trsdos
            If t.ProtectionNames IsNot Nothing AndAlso t.ProtectionNames.Count = 8 Then ProtectionNames = t.ProtectionNames.ToArray()
            CreatedAndModifiedBits = t.CreatedAndModifiedBits
            GranulesPerLump = t.GranulesPerLump
            SectorsPerGranule = t.SectorsPerGranule
            LumpTerm = If(t.LumpTerm, "")
            VolumeName = If(t.DiskName, "").Trim()
            VolumeDate = If(t.DiskDate, "").Trim()
            AutoCommand = If(t.AutoCommand, "")
            AllocationSides = t.AllocationSides
            ' trs80-tool names the two passwords every DOS writes by default (by the hash of the disk's own layout).
            If t.GatPasswordText IsNot Nothing Then
                MasterPassword = If(t.GatPasswordText.Length = 0, "blank", t.GatPasswordText)
            ElseIf t.GatPassword.HasValue Then
                MasterPassword = "set (hash 0x" & t.GatPassword.Value.ToString("X4", CultureInfo.InvariantCulture) & ")"
            End If
            If t.Pdrive IsNot Nothing AndAlso Not String.IsNullOrEmpty(t.Pdrive.Text) Then
                PdriveText = t.Pdrive.Text
                If String.Equals(t.Pdrive.Source, "table", StringComparison.OrdinalIgnoreCase) Then
                    PdriveSource = "from the disk's own drive table" & If(t.Pdrive.TableCylinder.HasValue AndAlso t.Pdrive.TableCylinder.Value > 0, " on cylinder " & t.Pdrive.TableCylinder.Value.ToString(CultureInfo.InvariantCulture), "") & ", read by trs80-tool"
                Else
                    PdriveSource = "worked out by trs80-tool from the layout; the disk has no drive table, so TI's letter and TSR aren't known"
                End If
            End If
            If t.GatError IsNot Nothing AndAlso Not Warnings.Contains("Allocation table: " & t.GatError) Then Warnings.Add("Allocation table: " & t.GatError)
        ElseIf os.Cpm IsNot Nothing Then
            AllocationSides = os.Cpm.AllocationSides
        ElseIf os.Mnfs IsNot Nothing Then
            VolumeName = If(os.Mnfs.Label, "").Trim()
        End If
    End Sub

    ''' <summary>Free space in words, with the granules (CP/M: blocks) new files can't use counted apart.</summary>
    Private Shared Function FreeSpaceText(f As Trs80Tool.FreeResultJson) As String
        Dim kb As Long = f.FreeBytes \ 1024
        If f.IsBlocks Then
            Dim blockText As String = kb.ToString("N0", CultureInfo.InvariantCulture) & " KB free (" &
                f.FreeBlocks.ToString("N0", CultureInfo.InvariantCulture) & If(f.FreeBlocks = 1, " block of ", " blocks of ") &
                f.BlockBytes.ToString("N0", CultureInfo.InvariantCulture) & " bytes each)"
            If f.MissingBlocks > 0 Then blockText &= "; not usable: " & f.MissingBlocks.ToString("N0", CultureInfo.InvariantCulture) & " more that the image doesn't fully hold"
            Return blockText
        End If
        If f.IsClusters Then
            Return kb.ToString("N0", CultureInfo.InvariantCulture) & " KB free (" &
                f.FreeClusters.ToString("N0", CultureInfo.InvariantCulture) & If(f.FreeClusters = 1, " cluster of ", " clusters of ") &
                f.ClusterBytes.ToString("N0", CultureInfo.InvariantCulture) & " bytes each)"
        End If
        Dim text As String = kb.ToString("N0", CultureInfo.InvariantCulture) & " KB free (" &
            f.FreeGranules.ToString("N0", CultureInfo.InvariantCulture) & If(f.FreeGranules = 1, " granule of ", " granules of ") &
            f.GranuleBytes.ToString("N0", CultureInfo.InvariantCulture) & " bytes each)"
        Dim extra As New List(Of String)
        If f.MissingGranules > 0 Then extra.Add(f.MissingGranules.ToString("N0", CultureInfo.InvariantCulture) & " more that the image doesn't fully hold")
        If f.PastEndGranules > 0 Then extra.Add(f.PastEndGranules.ToString("N0", CultureInfo.InvariantCulture) & " more past the disk's proven end")
        If extra.Count > 0 Then text &= "; not usable: " & String.Join(", ", extra)
        Return text
    End Function

    ''' <summary>
    ''' Re-read the partition-dependent status in one run: free space, write-protect flag, whether and why the
    ''' disk is read-only, the partitions, and what "check" finds (damage, signs of copy protection, imaging artifacts).
    ''' </summary>
    Public Async Function RefreshStatusAsync(tool As Trs80Tool) As Task
        If IsRawHardDisk Then
            ' "disk" doesn't open these, so there is no status to ask for.
            WriteProtected = Nothing
            ReadOnlyReason = UiText.T("disk.readonly.rawharddisk")
            Return
        End If
        Dim st As Trs80Tool.DiskStatus = Await tool.DiskStatusAsync(Path, PartitionArg, IsCpm AndAlso Not IsHardDisk)
        FreeText = ""
        FreeBytes = -1
        FreeGranules = 0
        GranuleBytes = 0
        Rules = ""
        AttribAbilities = Nothing
        Damaged = False
        CheckText = ""
        Findings.Clear()
        ProtectionSigns.Clear()
        ImagingArtifacts.Clear()
        DetailLines.Clear()
        For Each w In st.Warnings
            If Not Warnings.Contains(w) Then Warnings.Add(w)
        Next
        If st.Info Is Nothing Then
            WriteProtected = Nothing
            ReadOnlyReason = If(String.IsNullOrWhiteSpace(st.Error), UiText.T("disk.readonly.nodescribe"), st.Error)
            Return
        End If
        Dim info As Trs80Tool.InfoResultJson = st.Info
        For Each line In st.InfoLines
            If line.StartsWith("    ", StringComparison.Ordinal) Then DetailLines.Add(line.Trim())
        Next
        WriteProtected = info.WriteProtected
        Rules = If(info.Rules, "")
        AttribAbilities = info.Attributes
        If info.HardDiskGeometry IsNot Nothing Then HardDiskGeometry = info.HardDiskGeometry
        If info.Writable Then
            ReadOnlyReason = Nothing
        ElseIf WriteProtected.GetValueOrDefault() Then
            ' The image's own write-protect flag, which this program reads itself and offers as a
            ' box to clear in Disk properties, so the reason is said in the user's language rather
            ' than passed through from trs80-tool in English.
            ReadOnlyReason = UiText.T("disk.readonly.writeprotected")
        Else
            ReadOnlyReason = If(String.IsNullOrWhiteSpace(info.ReadOnlyReason), UiText.T("disk.readonly.cantwrite"), info.ReadOnlyReason)
        End If
        ' A CP/M disk's free space comes from "free" (in blocks); "info" gives it only for TRSDOS-family disks.
        Dim free As Trs80Tool.FreeResultJson = If(info.Free, st.Free)
        If free IsNot Nothing Then
            FreeBytes = free.FreeBytes
            FreeGranules = free.FreeGranules
            GranuleBytes = free.GranuleBytes
            FreeText = FreeSpaceText(free)
        End If
        If info.Os IsNot Nothing Then
            If Not String.IsNullOrEmpty(info.Os.Name) Then DosName = info.Os.Name
            ApplyOsInfo(info.Os)
        End If

        If IsHardDisk AndAlso info.Partitions IsNot Nothing Then
            For Each pj In info.Partitions
                Dim number As Integer = pj.Number
                Dim dp As DiskPartition = Partitions.Find(Function(x) x.Number = number)
                If dp Is Nothing Then
                    dp = New DiskPartition With {.Number = pj.Number}
                    Partitions.Add(dp)
                End If
                If Not String.IsNullOrEmpty(pj.DiskName) Then dp.DiskName = pj.DiskName.Trim()
                If dp.DirName.Length = 0 Then dp.DirName = dp.DiskName
                If Not String.IsNullOrEmpty(pj.Os) Then dp.Dos = pj.Os
                dp.FileCount = pj.FileCount
                dp.Writable = pj.Writable
                dp.ReadOnlyReason = If(pj.ReadOnlyReason, "")
                If pj.Location IsNot Nothing Then
                    dp.CylinderCount = pj.Location.CylinderCount
                    dp.HeadCount = pj.Location.HeadCount
                    dp.Location = "cylinders " & pj.Location.CylinderOffset.ToString(CultureInfo.InvariantCulture) & "-" &
                        (pj.Location.CylinderOffset + pj.Location.CylinderCount - 1).ToString(CultureInfo.InvariantCulture) & ", heads " &
                        pj.Location.HeadOffset.ToString(CultureInfo.InvariantCulture) & "-" &
                        (pj.Location.HeadOffset + pj.Location.HeadCount - 1).ToString(CultureInfo.InvariantCulture)
                    ' trs80-tool 6.2.0: a NEWDOS/80 partition that doesn't fill that block (lkesteloot/trs80#293).
                    If pj.Location.SectorRun IsNot Nothing Then
                        dp.Location &= ", " & pj.Location.SectorRun.SectorCount.ToString("N0", CultureInfo.InvariantCulture) & " sectors from sector " &
                            pj.Location.SectorRun.FirstSector.ToString("N0", CultureInfo.InvariantCulture)
                    End If
                End If
            Next
            Partitions.Sort(Function(a, b) a.Number.CompareTo(b.Number))
        End If
        If IsHardDisk AndAlso Partitions.Count = 0 Then
            ReadOnlyReason = UiText.T("disk.readonly.nopartitions")
        End If

        If st.Check IsNot Nothing Then
            CheckText = String.Join(vbCrLf, st.CheckLines)
            If st.Check.Findings IsNot Nothing Then
                Findings.AddRange(st.Check.Findings)
                For Each f In st.Check.Findings
                    If String.Equals(f.Severity, "damage", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(f.Severity, "layout", StringComparison.OrdinalIgnoreCase) Then Damaged = True
                Next
            End If
            If st.Check.Protection IsNot Nothing Then ProtectionSigns.AddRange(st.Check.Protection)
            If st.Check.ImagingArtifacts IsNot Nothing Then ImagingArtifacts.AddRange(st.Check.ImagingArtifacts)
        End If
        MarkLdosBits()
    End Function
End Class
