' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  WordProcessorDocument.vb — word processor documents read as formatted text.
'
'  Three Tandy word processors keep their documents in formats of their own:
'  SuperSCRIPSIT (Model I, III and 4), SCRIPSIT Pro (Model 4) and the original
'  disk Scripsit (Model I and III). This file reads all three into paragraphs
'  of styled runs and writes them out as plain text or as RTF, so that the
'  viewer can show bold, underline, double underline, strike-through, super-
'  and subscript, centering, margins, indents, line spacing, tab stops and
'  forced pages, and so that a copy pasted into a word processor keeps them.
'
'  SuperSCRIPSIT file, 256-byte records:
'    record 0      header. Byte 0 is E0h. Name at 01h (24), printer driver at
'                  1Ch (8), tab line 0 at 31h (21), tab line 1 at 46h (21),
'                  the block holding tab lines 2 to 49 at 76h (FFh: none),
'                  author at 78h, operator at 98h, comments at B8h (32 each).
'                  Text fields are padded with 84h (Model I/III) or "_".
'    record 1...   block index. Byte 0 is the number of blocks in use, byte 1
'                  the first block, then 5 bytes a block in reading order:
'                  length (2), line count, flags, next block (FFh: last).
'    record 6+4n   block n, 1,024 bytes: its text length (2), the format of
'                  the paragraph in force (5), then the text.
'  The text of the blocks, joined in index order, is one stream:
'    5 format bytes, EFh, text ... FDh, 5 format bytes, EFh, text ... FFh.
'  The 5 format bytes: left margin, right margin, indent tab (each in tenths
'  of an inch from the left edge of the paper, which is one screen column),
'  the number of the paragraph's tab line, and a flag byte whose low three
'  bits are the line spacing in half lines and whose bit 3 means centered.
'  A tab line is a bitmap of 21 bytes, one bit a column, the high bit first.
'
'  Text codes: FDh ends a paragraph; F8h, F9h and F1h are line ends where the
'  words wrapped; F7h is two fixed spaces; F2h a tab; F3h a tab to an align
'  tab; E5h the indent tab; EDh a forced new page; FAh a hyphenation point;
'  F5h and one character is a print code (- underscore, = double underscore,
'  + bold, / strike-through, * up half a line, . down half a line, > top of
'  form, ? pause, digits the user's own printer codes). The first four are
'  toggles, as the SuperSCRIPSIT Reference Manual describes them.
'
'  SCRIPSIT Pro file: byte 0 is E1h, a D2h-byte header (name at 03h), then one
'  stream to FFh. A format block is EEh, 25 bytes, EDh: the flag byte, left
'  margin, right margin, indent, and a 21-byte tab line. E0h tab, E1h align
'  tab, E9h two spaces, EAh and a character a print code, F8h line end, FAh
'  hyphenation point, FDh end of paragraph.
'
'  Scripsit file: text with 8Dh ending a line and 8Eh a paragraph, 00h after
'  the last character. A line that begins with ">" is a format line; LM, RM,
'  LS, C (center), FR (flush right) and J (justify) are honored here.
'
'  Scripsit as changed by SuperScript (Acorn, 1980) adds print codes typed
'  with the CLEAR key: underline, superscript, subscript and, after an escape
'  code, boldface. No document that uses them is in the trs-80.com archive,
'  so the byte values here (the control code with its high bit set, the way
'  Scripsit keeps its own 8Dh and 8Eh) are from the manual and are untested.
'
'  LeScript (Anitek) file: D5h, three characters of line width, then the
'  text to 00h. After every screen line come four status codes: F0h to F7h
'  (low two bits: left, right, both, centered), the left column (one-based,
'  bit 7 a hanging indent), the line width, and the first code again. 0Dh
'  ends a paragraph; a screen line with no 0Dh before its status codes was
'  wrapped. A line that begins with 8Ah is a printer command line. A styled
'  character is FEh, mask, character, mask, FEh (1 superscript, 2 subscript,
'  4 bold, 8 underline, 16 italic). 8Ch and 7Fh are fixed blanks, "|" before
'  a character makes it double width. LeScript 2 files begin with D6h and
'  have no status codes: FBh begins a command line, FDh is a wrapped line
'  end, FAh a fixed blank, and a styled character is FEh, mask, character,
'  FEh. Their lines are stored already spaced out to both margins.
'
'  Zorlof (Anitek) file: D4h, the same three characters, the same layout,
'  with three status codes: 1 to 4 (left, right, both, centered), the line
'  width less one with bit 7 set, and the indent with bit 7 set. A command
'  line begins with "<". A character with bit 7 set is underlined. The
'  commands B, U and V bold, underline and italicize a string in the line
'  that follows; S names the characters that stand at the up and down arrows.
'
'  Lazy Writer file: text, 0Dh ending a paragraph and 0Ah a line. A line
'  that begins with ">" holds printer commands, and "*>...*" puts them in
'  the middle of a line. A character with bit 7 set is underlined, or bold,
'  double width or italic when a command says so. Files written on a Model I
'  without lower case have the case of every letter turned round.
'
'  NewScript and Allwrite (ProSoft) files: text with control words on lines
'  of their own, ".xx" in NewScript and ";xx" in Allwrite, several to a line
'  with ";" between. Lines are joined into paragraphs until a control word
'  breaks them. Emphasis marks in the text begin with "!" (NewScript) or "@"
'  (Allwrite): $ and % underline, ( and ) double width, / and ? italics,
'  bold (!* and !: in NewScript, @*n and @*0 in Allwrite), and + - = for
'  half lines up and down (which way round differs between the two).
'
'  Electric Pencil file (told by its /PCL extension): text, 0Dh ending a
'  paragraph, 0Ch a page, B0h a hard space, "$" and a title at the top of a
'  page. The format codes of Pencil-Plus ("<fL063", "<fM006", "<fS2",
'  "<fJ1") are honored and its printer codes ("<P" and a character) dropped.
'
'  Headers, footers and footnotes are part of the document and are shown:
'  each run of them under a label ("Header:", "Footer (odd pages):"), where
'  the file defines them, and footnotes numbered at the end with their
'  numbers raised in the text. SuperSCRIPSIT's header and footer pages are
'  shown as "Header or footer", since which is which is not worked out.
'
'  No window code: both viewers draw what this returns.
' ============================================================================

Option Strict On
Option Explicit On

Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text

''' <summary>Which word processor wrote a document.</summary>
Public Enum WpKind
    None
    SuperScripsit
    ScripsitPro
    Scripsit
    LeScript
    Zorlof
    LazyWriter
    NewScript
    Allwrite
    ElectricPencil
End Enum

''' <summary>
''' What a paragraph is to its document: the text itself, or a header, footer or footnote the
''' document defines. Those are shown with the text, under a label, where the file has them
''' (footnotes at the end).
''' </summary>
Public Enum WpRole
    Body
    Header
    HeaderOdd
    HeaderEven
    Footer
    FooterOdd
    FooterEven
    ''' <summary>Zorlof's page number line.</summary>
    PageLine
    ''' <summary>SuperSCRIPSIT keeps header and footer pages without saying here which is which.</summary>
    HeaderOrFooter
    Footnote
End Enum

''' <summary>A stretch of text in one style, or a tab.</summary>
Public Class WpRun
    Public Property Text As String = ""
    Public Property IsTab As Boolean
    Public Property Bold As Boolean
    Public Property Underline As Boolean
    Public Property DoubleUnderline As Boolean
    Public Property Strike As Boolean
    Public Property Italic As Boolean
    ''' <summary>Printed double width.</summary>
    Public Property Wide As Boolean
    ''' <summary>Above zero superscript, below zero subscript.</summary>
    Public Property Level As Integer

    Public Function SameStyle(other As WpRun) As Boolean
        Return Bold = other.Bold AndAlso Underline = other.Underline AndAlso DoubleUnderline = other.DoubleUnderline AndAlso
               Strike = other.Strike AndAlso Level = other.Level AndAlso Italic = other.Italic AndAlso Wide = other.Wide
    End Function
End Class

''' <summary>A tab stop, in tenths of an inch from the left edge of the paper.</summary>
Public Class WpTabStop
    Public Property Position As Integer
    ''' <summary>The paragraph tabs to it with the align tab key, so text ends there.</summary>
    Public Property Aligned As Boolean
End Class

''' <summary>One paragraph. Positions are tenths of an inch from the left edge of the paper; -1 means not known.</summary>
Public Class WpParagraph
    Public ReadOnly Property Runs As New List(Of WpRun)()
    Public ReadOnly Property Tabs As New List(Of WpTabStop)()
    Public Property LeftMargin As Integer = -1
    Public Property RightMargin As Integer = -1
    ''' <summary>Where the first line starts; -1 or the left margin when it is not indented.</summary>
    Public Property FirstLine As Integer = -1
    Public Property Centered As Boolean
    Public Property FlushRight As Boolean
    Public Property Justified As Boolean
    ''' <summary>Line spacing in half lines: 2 single, 3 one and a half, 4 double.</summary>
    Public Property SpacingHalves As Integer = 2
    Public Property PageBreakBefore As Boolean
    Public Property Role As WpRole = WpRole.Body

    Public Function PlainText() As String
        Dim sb As New StringBuilder()
        For Each r In Runs
            If r.IsTab Then sb.Append(ControlChars.Tab) Else sb.Append(r.Text)
        Next
        Return sb.ToString().Replace(ChrW(&HA0), " "c).Replace(ChrW(&HAD), "").TrimEnd(" "c)
    End Function
End Class

''' <summary>A decoded document.</summary>
Public Class WpDocument
    Public Property Kind As WpKind = WpKind.None
    Public Property Name As String = ""
    Public Property Author As String = ""
    Public Property [Operator] As String = ""
    Public Property Comments As String = ""
    Public Property Printer As String = ""
    ''' <summary>
    ''' Tenths of an inch of paper to the left of column 0. SuperSCRIPSIT and SCRIPSIT Pro measure from the
    ''' edge of the paper, so theirs is 0; the others count columns of text and get a one-inch margin.
    ''' </summary>
    Public Property PageLeft As Integer = 0
    Public ReadOnly Property Paragraphs As New List(Of WpParagraph)()
    ''' <summary>Things that were not as expected; the text is still the best reading.</summary>
    Public ReadOnly Property Problems As New List(Of String)()

    ''' <summary>The program's name, which is the same in every language.</summary>
    Public ReadOnly Property ProductName As String
        Get
            Select Case Kind
                Case WpKind.SuperScripsit : Return "SuperSCRIPSIT"
                Case WpKind.ScripsitPro : Return "SCRIPSIT Pro"
                Case WpKind.Scripsit : Return "Scripsit"
                Case WpKind.LeScript : Return "LeScript"
                Case WpKind.Zorlof : Return "Zorlof"
                Case WpKind.LazyWriter : Return "Lazy Writer"
                Case WpKind.NewScript : Return "NewScript"
                Case WpKind.Allwrite : Return "Allwrite"
                Case WpKind.ElectricPencil : Return "Electric Pencil"
                Case Else : Return ""
            End Select
        End Get
    End Property

    ''' <summary>
    ''' The paragraphs as they are shown: a label goes in front of each run of header, footer or
    ''' footnote paragraphs, in the language in force, and an empty line after it.
    ''' </summary>
    Public Function Labelled() As List(Of WpParagraph)
        Dim shown As New List(Of WpParagraph)(Paragraphs.Count + 8)
        Dim previous As WpRole = WpRole.Body
        For Each p In Paragraphs
            If p.Role <> previous Then
                If p.Role = WpRole.Body Then
                    shown.Add(New WpParagraph())
                Else
                    Dim label As New WpParagraph With {.Role = p.Role}
                    label.Runs.Add(New WpRun With {.Text = RoleName(p.Role), .Bold = True, .Italic = True})
                    shown.Add(label)
                End If
                previous = p.Role
            End If
            shown.Add(p)
        Next
        Return shown
    End Function

    Private Shared Function RoleName(role As WpRole) As String
        Select Case role
            Case WpRole.Header : Return UiText.T("doc.role.header")
            Case WpRole.HeaderOdd : Return UiText.T("doc.role.headerodd")
            Case WpRole.HeaderEven : Return UiText.T("doc.role.headereven")
            Case WpRole.Footer : Return UiText.T("doc.role.footer")
            Case WpRole.FooterOdd : Return UiText.T("doc.role.footerodd")
            Case WpRole.FooterEven : Return UiText.T("doc.role.footereven")
            Case WpRole.PageLine : Return UiText.T("doc.role.pageline")
            Case WpRole.HeaderOrFooter : Return UiText.T("doc.role.headerorfooter")
            Case WpRole.Footnote : Return UiText.T("doc.role.footnote")
            Case Else : Return ""
        End Select
    End Function

    ''' <summary>The document as text, one paragraph a line.</summary>
    Public Function ToText(newline As String) As String
        Dim sb As New StringBuilder()
        For Each p In Labelled()
            sb.Append(p.PlainText()).Append(newline)
        Next
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' The document as RTF. Paragraph indents are measured from the document's own left margin (the
    ''' smallest one any paragraph has), so that a paste into a word processor, which drops the page
    ''' setup, still puts every paragraph where it belongs against the others.
    ''' </summary>
    Public Function ToRtf(fontName As String, pointSize As Single) As String
        Const TwipsPerTenth As Integer = 144
        Dim minLeft As Integer = Integer.MaxValue
        Dim maxRight As Integer = -1
        For Each p In Paragraphs
            If p.LeftMargin >= 0 AndAlso p.LeftMargin < minLeft Then minLeft = p.LeftMargin
            If p.FirstLine >= 0 AndAlso p.FirstLine < minLeft Then minLeft = p.FirstLine
            If p.RightMargin > maxRight Then maxRight = p.RightMargin
        Next
        If minLeft = Integer.MaxValue Then minLeft = 10
        If maxRight <= minLeft Then maxRight = minLeft + 65
        Dim paperWidth As Integer = Math.Max(12240, (maxRight + 10 + PageLeft) * TwipsPerTenth)
        Dim inv As CultureInfo = CultureInfo.InvariantCulture

        Dim sb As New StringBuilder()
        sb.Append("{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\froman ").Append(RtfEscape(fontName)).Append(";}}")
        sb.Append("\paperw").Append(paperWidth.ToString(inv)).Append("\paperh15840")
        sb.Append("\margl").Append(((minLeft + PageLeft) * TwipsPerTenth).ToString(inv))
        sb.Append("\margr").Append((paperWidth - (maxRight + PageLeft) * TwipsPerTenth).ToString(inv))
        sb.Append("\margt1440\margb1440\widowctrl").AppendLine()
        Dim halfPoints As String = CInt(Math.Round(pointSize * 2.0F)).ToString(inv)
        For Each p In Labelled()
            sb.Append("\pard\plain\f0\fs").Append(halfPoints)
            If p.PageBreakBefore Then sb.Append("\pagebb")
            If p.Centered Then
                sb.Append("\qc")
            ElseIf p.FlushRight Then
                sb.Append("\qr")
            ElseIf p.Justified Then
                sb.Append("\qj")
            Else
                sb.Append("\ql")
            End If
            Dim left As Integer = If(p.LeftMargin >= 0, p.LeftMargin, minLeft)
            If left > minLeft Then sb.Append("\li").Append(((left - minLeft) * TwipsPerTenth).ToString(inv))
            If p.FirstLine >= 0 AndAlso p.FirstLine <> left Then sb.Append("\fi").Append(((p.FirstLine - left) * TwipsPerTenth).ToString(inv))
            If p.RightMargin >= 0 AndAlso p.RightMargin < maxRight Then sb.Append("\ri").Append(((maxRight - p.RightMargin) * TwipsPerTenth).ToString(inv))
            If p.SpacingHalves > 2 Then sb.Append("\sl").Append((120 * p.SpacingHalves).ToString(inv)).Append("\slmult1")
            For Each t In p.Tabs
                If t.Position <= minLeft Then Continue For
                If t.Aligned Then sb.Append("\tqdec")
                sb.Append("\tx").Append(((t.Position - minLeft) * TwipsPerTenth).ToString(inv))
            Next
            sb.Append(" "c)
            For Each r In p.Runs
                If r.IsTab Then
                    sb.Append("\tab ")
                    Continue For
                End If
                If r.Text.Length = 0 Then Continue For
                Dim styled As Boolean = r.Bold OrElse r.Underline OrElse r.DoubleUnderline OrElse r.Strike OrElse r.Level <> 0 OrElse r.Italic OrElse r.Wide
                If styled Then
                    sb.Append("{"c)
                    If r.Bold Then sb.Append("\b")
                    If r.Italic Then sb.Append("\i")
                    If r.Wide Then sb.Append("\charscalex200")
                    If r.DoubleUnderline Then
                        sb.Append("\uldb")
                    ElseIf r.Underline Then
                        sb.Append("\ul")
                    End If
                    If r.Strike Then sb.Append("\strike")
                    If r.Level > 0 Then sb.Append("\super")
                    If r.Level < 0 Then sb.Append("\sub")
                    sb.Append(" "c)
                End If
                sb.Append(RtfEscape(r.Text))
                If styled Then sb.Append("}"c)
            Next
            sb.Append("\par").AppendLine()
        Next
        sb.Append("}"c)
        Return sb.ToString()
    End Function

    Private Shared Function RtfEscape(text As String) As String
        Dim sb As New StringBuilder(text.Length + 8)
        For Each ch As Char In text
            Dim code As Integer = AscW(ch)
            Select Case code
                Case &H5C : sb.Append("\\")
                Case &H7B : sb.Append("\{")
                Case &H7D : sb.Append("\}")
                Case &HA0 : sb.Append("\~")
                Case &HAD : sb.Append("\-")
                Case Else
                    If code >= 32 AndAlso code < 127 Then
                        sb.Append(ch)
                    Else
                        sb.Append("\u").Append(If(code > 32767, code - 65536, code).ToString(CultureInfo.InvariantCulture)).Append("?"c)
                    End If
            End Select
        Next
        Return sb.ToString()
    End Function
End Class

''' <summary>Tells the three document formats apart and decodes them.</summary>
Public NotInheritable Class WordProcessorDocuments

    Private Sub New()
    End Sub

    Private Const RecordSize As Integer = 256
    Private Const SsFirstBlockRecord As Integer = 6
    Private Const SsBlockBytes As Integer = 1024
    Private Const SsBlockHeader As Integer = 7
    Private Const SsFormatLength As Integer = 5
    Private Const TabLineBytes As Integer = 21
    Private Const ProHeaderLength As Integer = &HD2
    Private Const ProFormatLength As Integer = 25
    Private Const FixedSpace As Char = ChrW(&HA0)
    Private Const SoftHyphen As Char = ChrW(&HAD)

    ''' <summary>Which word processor's document the bytes are; None when they are none of them.</summary>
    Public Shared Function Detect(b As Byte()) As WpKind
        Return Detect(b, "")
    End Function

    ''' <summary>
    ''' The same with the file's extension to go by, which is all that tells an Electric Pencil file
    ''' from other text. The kinds with a signature come first; the rest are told by what is in them.
    ''' </summary>
    Public Shared Function Detect(b As Byte(), extension As String) As WpKind
        If b Is Nothing Then Return WpKind.None
        If SuperScripsitBlocks(b, Nothing) IsNot Nothing Then Return WpKind.SuperScripsit
        If IsScripsitPro(b) Then Return WpKind.ScripsitPro
        Dim anitek As WpKind = AnitekKind(b)
        If anitek <> WpKind.None Then Return anitek
        If IsScripsit(b) Then Return WpKind.Scripsit
        If IsElectricPencil(b, extension) Then Return WpKind.ElectricPencil
        If IsControlWordText(b, "."c, NewScriptWords) Then Return WpKind.NewScript
        If IsControlWordText(b, ";"c, AllwriteWords) Then Return WpKind.Allwrite
        If IsLazyWriter(b) Then Return WpKind.LazyWriter
        Return WpKind.None
    End Function

    ''' <summary>
    ''' True for the kinds a signature byte proves (SuperSCRIPSIT, SCRIPSIT Pro, LeScript, Zorlof). The
    ''' others are read from the text itself, so a viewer tries its own file types before them.
    ''' </summary>
    Public Shared Function HasSignature(kind As WpKind) As Boolean
        Return kind = WpKind.SuperScripsit OrElse kind = WpKind.ScripsitPro OrElse kind = WpKind.LeScript OrElse kind = WpKind.Zorlof
    End Function

    ''' <summary>The document, or Nothing when the bytes are not one.</summary>
    Public Shared Function Decode(b As Byte()) As WpDocument
        Return Decode(b, "")
    End Function

    Public Shared Function Decode(b As Byte(), extension As String) As WpDocument
        Select Case Detect(b, extension)
            Case WpKind.SuperScripsit : Return DecodeSuperScripsit(b)
            Case WpKind.ScripsitPro : Return DecodeScripsitPro(b)
            Case WpKind.Scripsit : Return DecodeScripsit(b)
            Case WpKind.LeScript, WpKind.Zorlof : Return DecodeAnitek(b)
            Case WpKind.LazyWriter : Return DecodeLazyWriter(b)
            Case WpKind.NewScript : Return DecodeControlWords(b, False)
            Case WpKind.Allwrite : Return DecodeControlWords(b, True)
            Case WpKind.ElectricPencil : Return DecodeElectricPencil(b)
            Case Else : Return Nothing
        End Select
    End Function

    ' ------------------------------------------------------------------ shared pieces

    ''' <summary>Collects one paragraph's runs, keeping the print toggles from paragraph to paragraph as a printer does.</summary>
    Private NotInheritable Class Writer
        Public ReadOnly Doc As WpDocument
        Public Current As WpParagraph
        ' The style of what is added next. The Tandy formats toggle these with print codes; the others set them.
        Public Bold, Underline, DoubleUnder, Strike, Italic, Wide As Boolean
        Public Level As Integer
        ''' <summary>Print column, in tenths of an inch, for telling which tab stop a tab reaches.</summary>
        Public Column As Integer
        Public PendingPageBreak As Boolean
        ''' <summary>What the paragraphs being written are: the text, or a header, footer or footnote.</summary>
        Public Role As WpRole = WpRole.Body

        Public Sub New(doc As WpDocument)
            Me.Doc = doc
            Current = New WpParagraph()
        End Sub

        Public Sub Add(text As String)
            If text.Length = 0 Then Return
            Dim last As WpRun = If(Current.Runs.Count > 0, Current.Runs(Current.Runs.Count - 1), Nothing)
            Dim probe As New WpRun With {.Bold = Bold, .Underline = Underline, .DoubleUnderline = DoubleUnder, .Strike = Strike,
                                         .Italic = Italic, .Wide = Wide, .Level = Level}
            If last IsNot Nothing AndAlso Not last.IsTab AndAlso last.SameStyle(probe) Then
                last.Text &= text
            Else
                probe.Text = text
                Current.Runs.Add(probe)
            End If
        End Sub

        Public Sub AddTab(aligned As Boolean)
            Current.Runs.Add(New WpRun With {.IsTab = True})
            For Each t In Current.Tabs
                If t.Position > Column Then
                    If aligned Then t.Aligned = True
                    Column = t.Position
                    Return
                End If
            Next
        End Sub

        ''' <summary>A print code. The letters are the same in SuperSCRIPSIT and SCRIPSIT Pro.</summary>
        Public Sub PrintCode(name As Byte)
            Select Case ChrW(name)
                Case "-"c : Underline = Not Underline
                Case "="c : DoubleUnder = Not DoubleUnder
                Case "+"c : Bold = Not Bold
                Case "/"c : Strike = Not Strike
                Case "*"c : If Level < 1 Then Level += 1
                Case "."c : If Level > -1 Then Level -= 1
                Case "p"c
                    ' The page number, in a header or footer.
                    Add("#")
                Case ">"c
                    ' Top of form: what follows starts a page.
                    If Current.Runs.Count = 0 Then Current.PageBreakBefore = True Else PendingPageBreak = True
            End Select
            ' A pause and the user's own printer codes print nothing here.
        End Sub

        ''' <summary>
        ''' Called at the end of a paragraph, with the stream and the place just past it. A toggle still
        ''' on carries into the next paragraphs only when one of them closes it: the first later
        ''' paragraph that has the code must have it an odd number of times. A code left open by an
        ''' edit, with whole on-and-off pairs after it, ends with its paragraph instead of turning the
        ''' rest of the document inside out.
        ''' </summary>
        Public Sub SettleToggles(stream As Byte(), from As Integer, lead As Byte)
            If Underline AndAlso Not ClosesLater(stream, from, lead, AscW("-"c)) Then Underline = False
            If DoubleUnder AndAlso Not ClosesLater(stream, from, lead, AscW("="c)) Then DoubleUnder = False
            If Bold AndAlso Not ClosesLater(stream, from, lead, AscW("+"c)) Then Bold = False
            If Strike AndAlso Not ClosesLater(stream, from, lead, AscW("/"c)) Then Strike = False
        End Sub

        Private Shared Function ClosesLater(stream As Byte(), from As Integer, lead As Byte, code As Integer) As Boolean
            Dim count As Integer = 0
            Dim i As Integer = from
            While i < stream.Length
                Dim c As Integer = stream(i)
                If c = lead Then
                    If i + 1 < stream.Length AndAlso stream(i + 1) = code Then count += 1
                    i += 2
                    Continue While
                End If
                If c = &HFF Then Exit While
                If c = &HFD AndAlso count > 0 Then Exit While
                i += 1
            End While
            Return (count And 1) = 1
        End Function

        Public Sub EndParagraph()
            Current.Role = Role
            Doc.Paragraphs.Add(Current)
            Current = New WpParagraph()
            If PendingPageBreak Then
                Current.PageBreakBefore = True
                PendingPageBreak = False
            End If
        End Sub

        Public Sub Finish()
            Current.Role = Role
            If Current.Runs.Count > 0 Then Doc.Paragraphs.Add(Current)
        End Sub

        ''' <summary>Back to plain text.</summary>
        Public Sub ClearStyle()
            Bold = False : Underline = False : DoubleUnder = False : Strike = False : Italic = False : Wide = False : Level = 0
        End Sub
    End Class

    ''' <summary>The tab stops of a tab line: one bit a column, the high bit of each byte first.</summary>
    Private Shared Sub ReadTabLine(b As Byte(), offset As Integer, into As List(Of WpTabStop))
        If offset < 0 OrElse offset + TabLineBytes > b.Length Then Return
        For i As Integer = 0 To TabLineBytes - 1
            Dim v As Integer = b(offset + i)
            If v = 0 Then Continue For
            For bit As Integer = 0 To 7
                If (v And (&H80 >> bit)) <> 0 Then into.Add(New WpTabStop With {.Position = i * 8 + bit})
            Next
        Next
    End Sub

    Private Shared Function Field(b As Byte(), start As Integer, length As Integer) As String
        If start + length > b.Length Then Return ""
        Dim sb As New StringBuilder()
        For i As Integer = start To start + length - 1
            Dim c As Integer = b(i)
            If c = &H84 Then
                sb.Append(" "c)
            ElseIf c >= &H20 AndAlso c < &H7F Then
                sb.Append(ChrW(c))
            End If
        Next
        Return sb.ToString().TrimEnd(" "c, "_"c).Trim()
    End Function

    ' ------------------------------------------------------------------ SuperSCRIPSIT

    ''' <summary>
    ''' Follows the block index and returns the text of the blocks joined in reading order, or Nothing
    ''' when the file is not laid out as a SuperSCRIPSIT document.
    ''' </summary>
    Private Shared Function SuperScripsitBlocks(b As Byte(), problems As List(Of String)) As Byte()
        If b.Length < 2 * RecordSize OrElse b(0) <> &HE0 Then Return Nothing
        For i As Integer = 1 To 24
            Dim c As Integer = b(i)
            If c <> &H84 AndAlso (c < &H20 OrElse c >= &H7F) Then Return Nothing
        Next
        Dim count As Integer = b(RecordSize)
        If count = 0 Then Return Nothing
        Dim maxLength As Integer = SsBlockBytes - SsBlockHeader
        Dim seen As New HashSet(Of Integer)()
        Dim text As New List(Of Byte)()
        Dim block As Integer = b(RecordSize + 1)
        For i As Integer = 0 To count - 1
            Dim entry As Integer = RecordSize + 2 + i * 5
            If entry + 5 > SsFirstBlockRecord * RecordSize OrElse entry + 5 > b.Length Then Return Nothing
            Dim indexLength As Integer = b(entry) Or (CInt(b(entry + 1)) << 8)
            Dim nextBlock As Integer = b(entry + 4)
            If indexLength > maxLength OrElse seen.Contains(block) OrElse ((nextBlock = &HFF) <> (i = count - 1)) Then Return Nothing
            seen.Add(block)
            Dim start As Integer = SsFirstBlockRecord * RecordSize + SsBlockBytes * block
            If start + SsBlockHeader > b.Length Then
                If problems IsNot Nothing Then problems.Add("block " & block.ToString(CultureInfo.InvariantCulture) & " is past the end of the file")
            Else
                ' The block's own length is the one SuperSCRIPSIT keeps current; the index copy can be stale.
                Dim length As Integer = b(start) Or (CInt(b(start + 1)) << 8)
                If length > maxLength Then
                    If problems IsNot Nothing Then problems.Add("block " & block.ToString(CultureInfo.InvariantCulture) & " has an impossible length")
                    length = indexLength
                End If
                If start + SsBlockHeader + length > b.Length Then
                    If problems IsNot Nothing Then problems.Add("the file ends inside block " & block.ToString(CultureInfo.InvariantCulture))
                    length = b.Length - start - SsBlockHeader
                End If
                For k As Integer = start + SsBlockHeader To start + SsBlockHeader + length - 1
                    text.Add(b(k))
                Next
            End If
            block = nextBlock
        Next
        Return text.ToArray()
    End Function

    ''' <summary>Sets a paragraph up from its 5 format bytes.</summary>
    Private Shared Sub ApplySsFormat(b As Byte(), t As Byte(), at As Integer, w As Writer)
        Dim p As WpParagraph = w.Current
        If at < 0 OrElse at + SsFormatLength > t.Length Then Return
        p.LeftMargin = t(at)
        p.RightMargin = t(at + 1)
        Dim flags As Integer = t(at + 4)
        p.Centered = (flags And 8) <> 0
        Dim spacing As Integer = flags And 7
        If spacing >= 2 Then p.SpacingHalves = spacing
        If p.RightMargin <= p.LeftMargin Then p.RightMargin = -1
        ' Tab line 0 and 1 are in the header; the rest are in a block of their own.
        Dim line As Integer = t(at + 3)
        Dim offset As Integer = -1
        If line = 0 Then
            offset = &H31
        ElseIf line = 1 Then
            offset = &H46
        ElseIf b(&H76) <> &HFF Then
            offset = SsFirstBlockRecord * RecordSize + SsBlockBytes * b(&H76) + TabLineBytes * (line - 2)
            If TabLineBytes * (line - 1) > SsBlockBytes Then offset = -1
        End If
        ReadTabLine(b, offset, p.Tabs)
        w.Column = p.LeftMargin
    End Sub

    Private Shared Function DecodeSuperScripsit(b As Byte()) As WpDocument
        Dim doc As New WpDocument With {.Kind = WpKind.SuperScripsit}
        Dim t As Byte() = SuperScripsitBlocks(b, doc.Problems)
        doc.Name = Field(b, &H1, 24)
        doc.Printer = Field(b, &H1C, 8)
        doc.Author = Field(b, &H78, 32)
        doc.Operator = Field(b, &H98, 32)
        doc.Comments = Field(b, &HB8, 32)
        Dim w As New Writer(doc)
        ' Header and footer pages are blocks of their own, named at 72h to 75h of the header and not in
        ' the block index. Which of the four is a header and which a footer, odd or even, is not known.
        Dim pages As New List(Of Integer)()
        For at As Integer = &H72 To &H75
            Dim block As Integer = b(at)
            Dim start As Integer = SsFirstBlockRecord * RecordSize + SsBlockBytes * block
            If block = &HFF OrElse pages.Contains(block) OrElse start + SsBlockHeader > b.Length Then Continue For
            pages.Add(block)
            Dim length As Integer = b(start) Or (CInt(b(start + 1)) << 8)
            If length <= SsFormatLength OrElse length > SsBlockBytes - SsBlockHeader OrElse start + SsBlockHeader + length > b.Length Then Continue For
            Dim page(length - 1) As Byte
            Array.Copy(b, start + SsBlockHeader, page, 0, length)
            If page(SsFormatLength) <> &HEF Then Continue For
            w.Role = WpRole.HeaderOrFooter
            SuperScripsitStream(b, page, w, Nothing)
            w.Finish()
            w.Current = New WpParagraph()
            w.ClearStyle()
        Next
        w.Role = WpRole.Body
        If Not SuperScripsitStream(b, t, w, doc.Problems) Then doc.Problems.Add("no end-of-text mark")
        w.Finish()
        Return doc
    End Function

    ''' <summary>
    ''' Reads one stream of SuperSCRIPSIT text (the document, or a header or footer page) into the
    ''' writer. True when the stream ended with its end-of-text mark.
    ''' </summary>
    Private Shared Function SuperScripsitStream(b As Byte(), t As Byte(), w As Writer, problems As List(Of String)) As Boolean
        Dim ended As Boolean = False
        Dim i As Integer = 0
        Dim format As Integer = -1
        If t.Length > SsFormatLength AndAlso t(SsFormatLength) = &HEF Then
            format = 0
            ApplySsFormat(b, t, 0, w)
            i = SsFormatLength + 1
        Else
            If problems IsNot Nothing Then problems.Add("no format block at the start of the text")
        End If
        Dim atStart As Boolean = True
        While i < t.Length AndAlso Not ended
            Dim c As Integer = t(i)
            i += 1
            If c >= &H20 AndAlso c < &H7F Then
                w.Add(ChrW(c))
                w.Column += 1
                atStart = False
                Continue While
            End If
            Select Case c
                Case &HFD
                    ' End of paragraph, then the next paragraph's format and EFh.
                    w.SettleToggles(t, i, &HF5)
                    w.EndParagraph()
                    atStart = True
                    If i + SsFormatLength < t.Length AndAlso t(i + SsFormatLength) = &HEF Then
                        format = i
                        i += SsFormatLength + 1
                    Else
                        Dim mark As Integer = Array.IndexOf(t, CByte(&HEF), i)
                        If mark < 0 OrElse mark - i > 16 Then
                            If i < t.Length AndAlso problems IsNot Nothing Then problems.Add("a paragraph format block is damaged")
                        Else
                            i = mark + 1
                        End If
                    End If
                    ApplySsFormat(b, t, format, w)
                Case &HFF
                    ended = True
                Case &HF8, &HF9, &HF1
                    ' A line end where the words wrapped.
                    w.Add(" ")
                    w.Column = w.Current.LeftMargin
                Case &HF7
                    w.Add(New String(FixedSpace, 2))
                    w.Column += 2
                Case &HF2
                    w.AddTab(False)
                Case &HF3
                    w.AddTab(True)
                Case &HE5
                    ' The indent tab: at the start of a paragraph it is the first-line indent itself.
                    If atStart AndAlso format >= 0 AndAlso format + SsFormatLength <= t.Length Then
                        w.Current.FirstLine = t(format + 2)
                        w.Column = w.Current.FirstLine
                    Else
                        w.AddTab(False)
                    End If
                Case &HED
                    w.Current.PageBreakBefore = True
                Case &HFA
                    w.Add(SoftHyphen)
                Case &HF5
                    If i < t.Length AndAlso t(i) >= &H20 AndAlso t(i) < &H7F Then
                        w.PrintCode(t(i))
                        i += 1
                    End If
                Case Else
                    ' F6h and FCh fill and close a gap opened for an insert; F0h is not understood. Nothing prints.
            End Select
            If c <> &HED AndAlso c <> &HF5 AndAlso c <> &HFD Then atStart = False
        End While
        Return ended
    End Function

    ' ------------------------------------------------------------------ SCRIPSIT Pro

    Private Shared Function IsScripsitPro(b As Byte()) As Boolean
        Return b.Length > ProHeaderLength + ProFormatLength + 1 AndAlso b(0) = &HE1 AndAlso b(ProHeaderLength) = &HEE AndAlso
               b(ProHeaderLength + ProFormatLength + 1) = &HED
    End Function

    Private Shared Function DecodeScripsitPro(b As Byte()) As WpDocument
        Dim doc As New WpDocument With {.Kind = WpKind.ScripsitPro}
        doc.Name = Field(b, &H3, 24)
        doc.Printer = Field(b, &H1D, 8)
        Dim w As New Writer(doc)
        Dim ended As Boolean = False
        Dim format As Integer = -1
        Dim i As Integer = ProHeaderLength
        While i < b.Length AndAlso Not ended
            Dim c As Integer = b(i)
            i += 1
            If c >= &H20 AndAlso c < &H7F Then
                w.Add(ChrW(c))
                w.Column += 1
                Continue While
            End If
            Select Case c
                Case &HEE
                    ' A format block, to EDh. It holds until the next one.
                    If i + ProFormatLength < b.Length AndAlso b(i + ProFormatLength) = &HED Then
                        format = i
                        i += ProFormatLength + 1
                        ApplyProFormat(b, format, w)
                    Else
                        Dim mark As Integer = Array.IndexOf(b, CByte(&HED), i)
                        If mark < 0 Then
                            doc.Problems.Add("a format block has no end")
                            i = b.Length
                        Else
                            i = mark + 1
                        End If
                    End If
                Case &HFD
                    w.SettleToggles(b, i, &HEA)
                    w.EndParagraph()
                    ApplyProFormat(b, format, w)
                Case &HFF
                    ended = True
                Case &HF8
                    w.Add(" ")
                    w.Column = w.Current.LeftMargin
                Case &HE9
                    w.Add(New String(FixedSpace, 2))
                    w.Column += 2
                Case &HE0
                    w.AddTab(False)
                Case &HE1
                    w.AddTab(True)
                Case &HFA
                    w.Add(SoftHyphen)
                Case &HEA
                    If i < b.Length AndAlso b(i) >= &H20 AndAlso b(i) < &H7F Then
                        w.PrintCode(b(i))
                        i += 1
                    End If
            End Select
        End While
        If Not ended Then doc.Problems.Add("no end-of-text mark")
        w.Finish()
        Return doc
    End Function

    Private Shared Sub ApplyProFormat(b As Byte(), at As Integer, w As Writer)
        If at < 0 OrElse at + ProFormatLength > b.Length Then Return
        Dim p As WpParagraph = w.Current
        Dim flags As Integer = b(at)
        p.Centered = (flags And 8) <> 0
        Dim spacing As Integer = flags And 7
        If spacing >= 2 Then p.SpacingHalves = spacing
        p.LeftMargin = b(at + 1)
        p.RightMargin = b(at + 2)
        If p.RightMargin <= p.LeftMargin Then p.RightMargin = -1
        p.Tabs.Clear()
        ReadTabLine(b, at + 4, p.Tabs)
        ' Stops at or left of the margin are the bitmap's unused filler.
        p.Tabs.RemoveAll(Function(t) t.Position <= p.LeftMargin)
        w.Column = p.LeftMargin
    End Sub

    ' ------------------------------------------------------------------ Scripsit

    ''' <summary>
    ''' The original Scripsit has no header, so this only says that the file reads as one: text up to a
    ''' 00h, with 8Dh or 8Eh ending lines and no carriage returns.
    ''' </summary>
    Private Shared Function IsScripsit(b As Byte()) As Boolean
        Dim [end] As Integer = Array.IndexOf(b, CByte(0))
        If [end] < 0 Then [end] = b.Length
        If [end] < 16 Then Return False
        Dim marks As Integer = 0
        For i As Integer = 0 To [end] - 1
            Dim c As Integer = b(i)
            If c = &H8D OrElse c = &H8E Then
                marks += 1
            ElseIf c < &H20 OrElse c = &H7F OrElse c >= &HA0 Then
                Return False
            End If
        Next
        Return marks > 0
    End Function

    Private Shared Function DecodeScripsit(b As Byte()) As WpDocument
        Dim doc As New WpDocument With {.Kind = WpKind.Scripsit}
        Dim w As New Writer(doc)
        Dim [end] As Integer = Array.IndexOf(b, CByte(0))
        If [end] < 0 Then [end] = b.Length
        Dim left As Integer = -1, right As Integer = -1, spacing As Integer = 2
        Dim centered As Boolean = False, flushRight As Boolean = False, justified As Boolean = False
        Dim lineStart As Integer = 0
        While lineStart <= [end]
            Dim lineEnd As Integer = lineStart
            While lineEnd < [end] AndAlso Not (b(lineEnd) = &H8D OrElse b(lineEnd) = &H8E OrElse b(lineEnd) = &H8C OrElse b(lineEnd) = &HD)
                lineEnd += 1
            End While
            If lineEnd > lineStart AndAlso b(lineStart) = AscW(">"c) Then
                ' A format line (">*" is a comment). It prints nothing and sets up what follows.
                Dim text As String = AsciiText(b, lineStart, lineEnd)
                If Not text.StartsWith(">*", StringComparison.Ordinal) Then
                    ScripsitFormat(text, left, right, spacing, centered, flushRight, justified)
                End If
            ElseIf lineEnd < [end] OrElse lineEnd > lineStart Then
                Dim p As WpParagraph = w.Current
                p.LeftMargin = left
                p.RightMargin = If(right > left, right, -1)
                p.SpacingHalves = spacing
                p.Centered = centered
                p.FlushRight = flushRight AndAlso Not centered
                p.Justified = justified
                ScripsitLine(b, lineStart, lineEnd, w)
                ' SuperScript's underline and half-line codes come in pairs inside a line; only boldface carries on.
                w.Underline = False
                w.Level = 0
                w.EndParagraph()
            End If
            lineStart = lineEnd + 1
        End While
        Return doc
    End Function

    ''' <summary>
    ''' One line of Scripsit text. 89h is a tab. The codes SuperScript adds are taken to be the CLEAR-key
    ''' control codes with the high bit set (or bare): U underline, T superscript, B subscript, and Y as an
    ''' escape before U for boldface. 97h, a letter and ">" is a block marker and 9Bh ends a block.
    ''' </summary>
    Private Shared Sub ScripsitLine(b As Byte(), from As Integer, [to] As Integer, w As Writer)
        Dim i As Integer = from
        While i < [to]
            Dim c As Integer = b(i)
            i += 1
            Select Case c
                Case &H89
                    w.AddTab(False)
                Case &H95, &H15
                    w.Underline = Not w.Underline
                Case &H94, &H14
                    w.Level = If(w.Level > 0, 0, 1)
                Case &H82, &H2
                    w.Level = If(w.Level < 0, 0, -1)
                Case &H99, &H19
                    If i < [to] AndAlso (b(i) = &H95 OrElse b(i) = &H15) Then
                        w.Bold = Not w.Bold
                        i += 1
                    End If
                Case &H97
                    If i + 1 < [to] AndAlso b(i + 1) = AscW(">"c) Then i += 2
                Case Else
                    Dim ch As Integer = c And &H7F
                    If c < &H80 AndAlso ch >= &H20 AndAlso ch < &H7F Then w.Add(ChrW(ch))
            End Select
        End While
    End Sub

    ''' <summary>Reads the commands of a Scripsit format line: NAME=VALUE, separated by spaces or commas.</summary>
    Private Shared Sub ScripsitFormat(text As String, ByRef left As Integer, ByRef right As Integer, ByRef spacing As Integer,
                                      ByRef centered As Boolean, ByRef flushRight As Boolean, ByRef justified As Boolean)
        For Each part As String In text.Substring(1).Split(New Char() {" "c, ","c}, StringSplitOptions.RemoveEmptyEntries)
            Dim eq As Integer = part.IndexOf("="c)
            If eq <= 0 Then Continue For
            Dim name As String = part.Substring(0, eq).Trim().ToUpperInvariant()
            Dim value As String = part.Substring(eq + 1).Trim().ToUpperInvariant()
            Dim n As Integer
            Dim isNumber As Boolean = Integer.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, n)
            Dim yes As Boolean = value.StartsWith("Y", StringComparison.Ordinal)
            Select Case name
                Case "LM" : If isNumber AndAlso n < 200 Then left = n
                Case "RM" : If isNumber AndAlso n < 250 Then right = n
                Case "LS" : If isNumber AndAlso n >= 1 AndAlso n <= 3 Then spacing = 2 * n
                Case "C" : centered = yes
                Case "FR" : flushRight = yes
                Case "J" : justified = yes
            End Select
        Next
    End Sub

    ' ------------------------------------------------------------------ pieces the text formats share

    ''' <summary>The printable ASCII of a stretch of bytes, high bits dropped.</summary>
    Private Shared Function AsciiText(b As Byte(), from As Integer, [to] As Integer) As String
        Dim sb As New StringBuilder(Math.Max(0, [to] - from))
        For i As Integer = from To [to] - 1
            Dim ch As Integer = b(i) And &H7F
            If ch >= &H20 AndAlso ch < &H7F Then sb.Append(ChrW(ch))
        Next
        Return sb.ToString()
    End Function

    ''' <summary>Where the text stops: the first 00h, or the end of the file.</summary>
    Private Shared Function TextEnd(b As Byte()) As Integer
        Dim [end] As Integer = Array.IndexOf(b, CByte(0))
        Return If([end] < 0, b.Length, [end])
    End Function

    ''' <summary>
    ''' True when the bytes up to the first 00h read as text: letters, digits, punctuation, line ends and
    ''' a few control codes, with at most three in a hundred of anything else. With highBit, characters
    ''' with bit 7 set count as text (Lazy Writer marks underlined characters that way).
    ''' </summary>
    Private Shared Function ReadsAsText(b As Byte(), highBit As Boolean) As Boolean
        Dim [end] As Integer = TextEnd(b)
        If [end] < 8 Then Return False
        Dim odd As Integer = 0
        For i As Integer = 0 To [end] - 1
            Dim c As Integer = b(i)
            If c >= &H20 AndAlso c < &H7F Then Continue For
            If c = &HD OrElse c = &HA OrElse c = &H9 OrElse c = &H7 OrElse c = &HC Then Continue For
            If c >= &H80 AndAlso highBit Then Continue For
            odd += 1
        Next
        Return odd * 100 <= [end] * 3
    End Function

    ''' <summary>The lines of a text file as byte ranges; 0Dh ends a line, and so does 0Ah when asked.</summary>
    Private Shared Function LineRanges(b As Byte(), [end] As Integer, lineFeedToo As Boolean) As List(Of Integer())
        Dim lines As New List(Of Integer())()
        Dim start As Integer = 0
        For i As Integer = 0 To [end] - 1
            If b(i) = &HD OrElse (lineFeedToo AndAlso b(i) = &HA) Then
                lines.Add(New Integer() {start, i, b(i)})
                start = i + 1
            End If
        Next
        If start < [end] Then lines.Add(New Integer() {start, [end], 0})
        Return lines
    End Function

    ''' <summary>The number that begins a string ("12", "+3", "-2"); found is False when there is none.</summary>
    Private Shared Function LeadingNumber(text As String, ByRef found As Boolean) As Integer
        Dim i As Integer = 0
        Dim t As String = text.TrimStart()
        If t.Length > 0 AndAlso (t(0) = "+"c OrElse t(0) = "-"c) Then i = 1
        Dim digits As Integer = i
        While digits < t.Length AndAlso Char.IsDigit(t(digits)) AndAlso digits < 6
            digits += 1
        End While
        found = digits > i
        If Not found Then Return 0
        Return Integer.Parse(t.Substring(0, digits), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture)
    End Function

    ''' <summary>
    ''' Restyles the first place a string stands in a paragraph, for the Zorlof commands that name the
    ''' words to be bolded, underlined or italicized in the line that follows them.
    ''' </summary>
    Private Shared Sub StyleFirst(p As WpParagraph, needle As String, style As Integer)
        If needle.Length = 0 Then Return
        Dim plain As New StringBuilder()
        For Each r In p.Runs
            If r.IsTab Then plain.Append(ControlChars.Tab) Else plain.Append(r.Text)
        Next
        Dim at As Integer = plain.ToString().Replace(FixedSpace, " "c).IndexOf(needle, StringComparison.Ordinal)
        If at < 0 Then Return
        Dim last As Integer = at + needle.Length
        Dim rebuilt As New List(Of WpRun)()
        Dim pos As Integer = 0
        For Each r In p.Runs
            Dim length As Integer = If(r.IsTab, 1, r.Text.Length)
            Dim a As Integer = Math.Max(at, pos), z As Integer = Math.Min(last, pos + length)
            If r.IsTab OrElse z <= a Then
                rebuilt.Add(r)
            Else
                If a > pos Then rebuilt.Add(CopyRun(r, r.Text.Substring(0, a - pos), 0))
                rebuilt.Add(CopyRun(r, r.Text.Substring(a - pos, z - a), style))
                If z < pos + length Then rebuilt.Add(CopyRun(r, r.Text.Substring(z - pos), 0))
            End If
            pos += length
        Next
        p.Runs.Clear()
        p.Runs.AddRange(rebuilt)
    End Sub

    Private Shared Function CopyRun(r As WpRun, text As String, style As Integer) As WpRun
        Return New WpRun With {.Text = text, .Bold = r.Bold OrElse style = 1, .Underline = r.Underline OrElse style = 2,
                               .Italic = r.Italic OrElse style = 3, .DoubleUnderline = r.DoubleUnderline, .Strike = r.Strike,
                               .Wide = r.Wide, .Level = r.Level}
    End Function

    ' ------------------------------------------------------------------ LeScript and Zorlof (Anitek)

    Private Shared Function AnitekKind(b As Byte()) As WpKind
        If b.Length < 5 OrElse b(0) < &HD4 OrElse b(0) > &HD6 Then Return WpKind.None
        For i As Integer = 1 To 3
            If b(i) <> &H20 AndAlso (b(i) < &H30 OrElse b(i) > &H39) Then Return WpKind.None
        Next
        Return If(b(0) = &HD4, WpKind.Zorlof, WpKind.LeScript)
    End Function

    ''' <summary>What the printer commands have set, as a LeScript or Zorlof file is read.</summary>
    Private NotInheritable Class AnitekState
        Public Zorlof As Boolean
        ''' <summary>A LeScript 2 file (D6h): no status codes, lines stored spaced out.</summary>
        Public Second As Boolean
        Public FieldWidth As Integer = 64
        ''' <summary>0 left, 1 right, 2 both margins, 3 centered.</summary>
        Public Just As Integer
        Public Indent As Integer
        Public IndentRight As Integer
        Public Hanging As Boolean
        Public Spacing As Integer = 2
        Public ReadOnly Tabs As New List(Of Integer)()
        Public PrintOff As Boolean
        ''' <summary>LeScript: between HO, HE, FO or FE (or H or F) and Z, the lines are a header or footer.</summary>
        Public Role As WpRole = WpRole.Body
        ''' <summary>Zorlof: the line after a header, footer or page number format command is that line.</summary>
        Public NextRole As WpRole = WpRole.Body
        ''' <summary>LeScript's FN command names the two characters a footnote stands between in the text.</summary>
        Public NoteOpen As Integer = -1
        Public NoteClose As Integer = -1
        Public InNote As Boolean
        Public ReadOnly NoteText As New StringBuilder()
        Public ReadOnly Notes As New List(Of String)()
        Public BlankLines As Integer
        Public PageBreak As Boolean
        Public Wide As Boolean
        Public ReadOnly BoldText As New List(Of String)()
        Public ReadOnly UnderText As New List(Of String)()
        Public ReadOnly ItalicText As New List(Of String)()
        Public ReadOnly Raised As New Queue(Of Char)()
    End Class

    ''' <summary>One screen line of a LeScript or Zorlof file, with the status codes that follow it.</summary>
    Private NotInheritable Class AnitekLine
        Public From As Integer
        Public [To] As Integer
        Public Wrapped As Boolean
        Public HasStatus As Boolean
        Public Just As Integer
        Public Left As Integer
        Public Hanging As Boolean
        Public Width As Integer
    End Class

    Private Shared Function DecodeAnitek(b As Byte()) As WpDocument
        Dim st As New AnitekState With {.Zorlof = (b(0) = &HD4), .Second = (b(0) = &HD6)}
        Dim doc As New WpDocument With {.Kind = If(st.Zorlof, WpKind.Zorlof, WpKind.LeScript), .PageLeft = 10}
        Dim found As Boolean
        Dim field As Integer = LeadingNumber(AsciiText(b, 1, 4), found)
        If found AndAlso field >= 5 AndAlso field <= 252 Then st.FieldWidth = field
        For Each t As Integer In New Integer() {6, 14, 22, 30, 38, 46, 54, 62, 70, 78, 86, 94, 102, 110, 118}
            st.Tabs.Add(t)
        Next
        Dim w As New Writer(doc)

        ' Cut the text into screen lines.
        Dim lines As New List(Of AnitekLine)()
        Dim i As Integer = 4
        Dim start As Integer = 4
        Dim ended As Boolean = False
        While i < b.Length AndAlso Not ended
            Dim c As Integer = b(i)
            Dim line As AnitekLine = Nothing
            If c = 0 Then
                If i > start Then lines.Add(New AnitekLine With {.From = start, .[To] = i})
                ended = True
                Exit While
            ElseIf c = &HD Then
                line = New AnitekLine With {.From = start, .[To] = i}
                i += 1
            ElseIf st.Second AndAlso c = &HFD Then
                line = New AnitekLine With {.From = start, .[To] = i, .Wrapped = True}
                i += 1
            ElseIf Not st.Second AndAlso AnitekStatusLength(b, i, st.Zorlof) > 0 Then
                line = New AnitekLine With {.From = start, .[To] = i, .Wrapped = True}
            ElseIf c = &HFE AndAlso Not st.Zorlof Then
                ' A styled character: FEh, mask, character, (mask,) FEh.
                Dim span As Integer = If(st.Second, 4, 5)
                i += If(i + span - 1 < b.Length AndAlso b(i + span - 1) = &HFE, span, 1)
                Continue While
            Else
                i += 1
                Continue While
            End If
            Dim statusLength As Integer = If(st.Second, 0, AnitekStatusLength(b, i, st.Zorlof))
            If statusLength > 0 Then
                line.HasStatus = True
                If st.Zorlof Then
                    line.Just = Math.Max(0, Math.Min(3, b(i) - 1))
                    line.Width = (b(i + 1) And &H7F) + 1
                    line.Left = If(statusLength > 2 AndAlso b(i + 2) >= &H80, b(i + 2) And &H7F, -1)
                Else
                    line.Just = b(i) And 3
                    line.Left = Math.Max(0, (b(i + 1) And &H7F) - 1)
                    line.Hanging = (b(i + 1) And &H80) <> 0
                    line.Width = b(i + 2)
                End If
                i += statusLength
            End If
            lines.Add(line)
            start = i
        End While
        If Not ended Then
            If start < b.Length Then lines.Add(New AnitekLine With {.From = start, .[To] = b.Length})
            doc.Problems.Add("no end-of-text mark")
        End If

        ' Paragraphs: screen lines up to one that ends with a carriage return. A printer command line can
        ' stand between two lines of one paragraph (it is how a hanging indent is made), so it is taken
        ' out as it is met and the paragraph goes on after it.
        Dim para As New List(Of AnitekLine)()
        Dim commandLead As Integer = If(st.Zorlof, AscW("<"c), If(st.Second, &HFB, &H8A))
        Dim command As StringBuilder = Nothing
        Dim role As WpRole = WpRole.Body
        For Each line In lines
            If command IsNot Nothing OrElse (line.[To] > line.From AndAlso b(line.From) = commandLead) Then
                ' A header or footer line ends where the next command line begins, wrapped or not.
                If command Is Nothing AndAlso para.Count > 0 AndAlso role <> WpRole.Body Then
                    AnitekParagraph(b, para, st, w, role)
                    para.Clear()
                End If
                If command Is Nothing Then
                    command = New StringBuilder(AsciiText(b, line.From + 1, line.[To]))
                Else
                    command.Append(AsciiText(b, line.From, line.[To]))
                End If
                If Not line.Wrapped Then
                    AnitekCommands(command.ToString(), st)
                    command = Nothing
                End If
                Continue For
            End If
            If para.Count = 0 Then
                ' What the paragraph is, as things stand at its first line.
                role = If(st.NextRole <> WpRole.Body, st.NextRole, st.Role)
                st.NextRole = WpRole.Body
            End If
            para.Add(line)
            If Not line.Wrapped Then
                AnitekParagraph(b, para, st, w, role)
                para.Clear()
            End If
        Next
        If para.Count > 0 Then AnitekParagraph(b, para, st, w, role)
        w.Finish()
        AppendNotes(doc, st.Notes)
        Return doc
    End Function

    ''' <summary>
    ''' How many bytes of line status codes stand at a place, or 0. LeScript: F0h to F7h, two bytes, and
    ''' the first again. Zorlof: 01h to 04h, a byte with bit 7 set, and a third that has bit 7 set or is
    ''' a blank (the blank the words were wrapped at).
    ''' </summary>
    Private Shared Function AnitekStatusLength(b As Byte(), at As Integer, zorlof As Boolean) As Integer
        If at >= b.Length Then Return 0
        If zorlof Then
            If b(at) < 1 OrElse b(at) > 4 OrElse at + 1 >= b.Length OrElse b(at + 1) < &H80 Then Return 0
            If at + 2 < b.Length AndAlso (b(at + 2) >= &H80 OrElse b(at + 2) = &H20) Then Return 3
            Return 2
        End If
        If b(at) < &HF0 OrElse b(at) > &HF7 OrElse at + 3 >= b.Length OrElse b(at + 3) <> b(at) Then Return 0
        Return 4
    End Function

    Private Shared Sub AnitekParagraph(b As Byte(), para As List(Of AnitekLine), st As AnitekState, w As Writer, role As WpRole)
        Dim first As AnitekLine = para(0)
        If st.PrintOff Then Return
        w.Role = role

        For k As Integer = 1 To Math.Min(st.BlankLines, 12)
            w.EndParagraph()
        Next
        st.BlankLines = 0
        Dim p As WpParagraph = w.Current
        Dim just As Integer = st.Just, indent As Integer = st.Indent, hanging As Boolean = st.Hanging
        Dim width As Integer = st.FieldWidth - st.Indent - st.IndentRight
        Dim firstLeft As Integer = -1
        If first.HasStatus Then
            just = first.Just
            width = first.Width
            ' The first line's own indent, and the indent the paragraph settles at.
            For Each line In para
                If line.HasStatus AndAlso line.Left >= 0 Then
                    If firstLeft < 0 Then firstLeft = line.Left
                    indent = line.Left
                    width = line.Width
                    hanging = hanging OrElse line.Hanging
                End If
            Next
        End If
        p.Centered = (just = 3)
        p.FlushRight = (just = 1)
        p.Justified = (just = 2)
        p.LeftMargin = indent
        If hanging AndAlso indent > 0 Then
            p.FirstLine = 0
        ElseIf firstLeft >= 0 AndAlso firstLeft <> indent Then
            p.FirstLine = firstLeft
        End If
        p.RightMargin = If(width > 0, indent + width, -1)
        p.SpacingHalves = st.Spacing
        If st.PageBreak Then
            p.PageBreakBefore = True
            st.PageBreak = False
        End If
        For Each t As Integer In st.Tabs
            p.Tabs.Add(New WpTabStop With {.Position = t})
        Next
        w.Column = indent
        w.ClearStyle()

        For k As Integer = 0 To para.Count - 1
            Dim line As AnitekLine = para(k)
            Dim from As Integer = line.From
            If st.Second Then
                ' A LeScript 2 line is stored as it stood on the screen: indented, and spaced out to both margins.
                Dim strip As Integer = If(just = 1 OrElse just = 3, Integer.MaxValue, indent)
                While from < line.[To] AndAlso b(from) = &H20 AndAlso strip > 0
                    from += 1
                    strip -= 1
                End While
            End If
            If k > 0 AndAlso st.InNote Then
                st.NoteText.Append(" "c)
            ElseIf k > 0 AndAlso Not EndsWithBlank(p) AndAlso from < line.[To] AndAlso b(from) <> &H20 Then
                w.Add(" ")
            End If
            AnitekText(b, from, line.[To], st, w, st.Second AndAlso just = 2 AndAlso k < para.Count - 1)
        Next
        w.ClearStyle()
        For Each s As String In st.BoldText
            StyleFirst(p, s, 1)
        Next
        For Each s As String In st.UnderText
            StyleFirst(p, s, 2)
        Next
        For Each s As String In st.ItalicText
            StyleFirst(p, s, 3)
        Next
        st.BoldText.Clear()
        st.UnderText.Clear()
        st.ItalicText.Clear()
        w.EndParagraph()
    End Sub

    ''' <summary>The footnotes, numbered, after the text.</summary>
    Private Shared Sub AppendNotes(doc As WpDocument, notes As List(Of String))
        For n As Integer = 0 To notes.Count - 1
            Dim p As New WpParagraph With {.Role = WpRole.Footnote}
            p.Runs.Add(New WpRun With {.Text = (n + 1).ToString(CultureInfo.InvariantCulture) & ". " & notes(n)})
            doc.Paragraphs.Add(p)
        Next
    End Sub

    Private Shared Function EndsWithBlank(p As WpParagraph) As Boolean
        If p.Runs.Count = 0 Then Return True
        Dim last As WpRun = p.Runs(p.Runs.Count - 1)
        If last.IsTab OrElse last.Text.Length = 0 Then Return True
        Dim ch As Char = last.Text(last.Text.Length - 1)
        Return ch = " "c OrElse ch = "-"c
    End Function

    ''' <summary>The characters of one screen line. squeeze takes out the blanks that spread a line to both margins.</summary>
    Private Shared Sub AnitekText(b As Byte(), from As Integer, [to] As Integer, st As AnitekState, w As Writer, squeeze As Boolean)
        Dim i As Integer = from
        Dim lastBlank As Boolean = False
        While i < [to]
            Dim c As Integer = b(i)
            i += 1
            Dim mask As Integer = 0
            Dim wide As Boolean = st.Wide
            If c = &HFE AndAlso Not st.Zorlof Then
                Dim span As Integer = If(st.Second, 3, 4)
                If i + span - 1 < [to] AndAlso b(i + span - 1) = &HFE Then
                    mask = b(i)
                    c = b(i + 1)
                    i += span
                Else
                    Continue While
                End If
            ElseIf c = &H7C AndAlso Not st.Second AndAlso i < [to] AndAlso b(i) >= &H20 AndAlso b(i) <> &H7C Then
                ' The thin line in front of a double-width character.
                wide = True
                c = b(i)
                i += 1
            End If
            If st.InNote Then
                ' Inside a footnote: its words are kept for the end of the document.
                If c = st.NoteClose AndAlso mask = 0 Then
                    st.Notes.Add(st.NoteText.ToString().Trim())
                    st.NoteText.Clear()
                    st.InNote = False
                ElseIf c = &H8C OrElse c = &H7F OrElse c = &HFA Then
                    st.NoteText.Append(" "c)
                ElseIf c >= &H20 AndAlso c < &H7F Then
                    If Not (c = &H20 AndAlso st.NoteText.Length > 0 AndAlso st.NoteText(st.NoteText.Length - 1) = " "c) Then st.NoteText.Append(ChrW(c))
                End If
                Continue While
            End If
            If c = st.NoteOpen AndAlso mask = 0 AndAlso st.NoteOpen >= 0 AndAlso w.Role = WpRole.Body Then
                ' A footnote begins: its number goes here, raised.
                st.InNote = True
                w.ClearStyle()
                w.Level = 1
                w.Add((st.Notes.Count + 1).ToString(CultureInfo.InvariantCulture))
                w.Level = 0
                Continue While
            End If
            Dim underline As Boolean = (mask And 8) <> 0
            Dim level As Integer = If((mask And 1) <> 0, 1, If((mask And 2) <> 0, -1, 0))
            Dim text As String = Nothing
            If c = &H9 Then
                w.AddTab(False)
                lastBlank = False
                Continue While
            ElseIf c = &H8C OrElse c = &H7F OrElse (st.Second AndAlso c = &HFA) Then
                text = FixedSpace
            ElseIf st.Zorlof AndAlso c >= &HA0 Then
                underline = True
                text = ChrW(c And &H7F)
                If text = ChrW(&H7F) Then text = FixedSpace
            ElseIf st.Zorlof AndAlso (c = &H5B OrElse c = &H5C) AndAlso st.Raised.Count > 0 Then
                ' The up or down arrow: the next character the S command named, half a line up or down.
                level = If(c = &H5B, 1, -1)
                text = st.Raised.Dequeue()
            ElseIf c >= &H20 AndAlso c < &H7F Then
                text = ChrW(c)
            Else
                Continue While
            End If
            If squeeze AndAlso text = " " Then
                If lastBlank Then Continue While
                lastBlank = True
            Else
                lastBlank = False
            End If
            w.Bold = (mask And 4) <> 0
            w.Underline = underline
            w.Italic = (mask And 16) <> 0
            w.Wide = wide
            w.Level = level
            w.Add(text)
            w.Column += If(wide, 2, 1)
        End While
    End Sub

    ''' <summary>A printer command line: commands with commas between, upper or lower case.</summary>
    Private Shared Sub AnitekCommands(text As String, st As AnitekState)
        Dim at As Integer = 0
        While at < text.Length
            Dim comma As Integer = text.IndexOf(","c, at)
            If comma < 0 Then comma = text.Length
            Dim part As String = text.Substring(at, comma - at).Trim()
            Dim lower As String = part.ToLowerInvariant()
            Dim found As Boolean
            If lower.Length = 0 Then
                ' nothing between two commas
            ElseIf st.Zorlof AndAlso "buvs".IndexOf(lower(0)) >= 0 Then
                ' The rest of the line, commas and all, is the string the command names.
                Dim rest As String = text.Substring(at).TrimStart().Substring(1)
                Select Case lower(0)
                    Case "b"c : st.BoldText.Add(rest)
                    Case "u"c : st.UnderText.Add(rest)
                    Case "v"c : st.ItalicText.Add(rest)
                    Case Else
                        For Each ch As Char In rest
                            st.Raised.Enqueue(ch)
                        Next
                End Select
                Return
            ElseIf lower = "jl" Then
                st.Just = 0
            ElseIf lower = "jr" Then
                st.Just = 1
            ElseIf lower = "jb" Then
                st.Just = 2
            ElseIf lower = "jc" Then
                st.Just = 3
            ElseIf lower = "off" Then
                st.PrintOff = True
            ElseIf lower = "on" Then
                st.PrintOff = False
            ElseIf lower.StartsWith("tab", StringComparison.Ordinal) Then
                st.Tabs.Clear()
                For Each stopText As String In lower.Substring(3).Split(";"c)
                    Dim n As Integer = LeadingNumber(stopText, found)
                    If found AndAlso n > 0 AndAlso n < 253 Then st.Tabs.Add(n)
                Next
            ElseIf lower.StartsWith("il", StringComparison.Ordinal) Then
                Dim n As Integer = LeadingNumber(lower.Substring(2), found)
                If found AndAlso n >= 0 AndAlso n < 250 Then
                    st.Indent = n
                    st.Hanging = lower.Contains(";h")
                End If
            ElseIf lower.StartsWith("ir", StringComparison.Ordinal) Then
                Dim n As Integer = LeadingNumber(lower.Substring(2), found)
                If found AndAlso n >= 0 AndAlso n < 250 Then st.IndentRight = n
            ElseIf lower.StartsWith("gr", StringComparison.Ordinal) Then
                Dim n As Integer = LeadingNumber(lower.Substring(2), found)
                If found AndAlso n > 0 Then st.BlankLines += n
            ElseIf Not st.Zorlof AndAlso (lower = "ho" OrElse lower = "he" OrElse lower = "fo" OrElse lower = "fe" OrElse lower = "h" OrElse lower = "f") Then
                ' H and F alone are how later LeScript versions begin a header or footer for every page.
                Select Case lower
                    Case "ho" : st.Role = WpRole.HeaderOdd
                    Case "he" : st.Role = WpRole.HeaderEven
                    Case "fo" : st.Role = WpRole.FooterOdd
                    Case "fe" : st.Role = WpRole.FooterEven
                    Case "h" : st.Role = WpRole.Header
                    Case Else : st.Role = WpRole.Footer
                End Select
            ElseIf Not st.Zorlof AndAlso lower = "z" Then
                st.Role = WpRole.Body
            ElseIf Not st.Zorlof AndAlso lower.StartsWith("fn", StringComparison.Ordinal) AndAlso part.Length >= 4 Then
                ' FN and two characters: a footnote stands between them in the text. What follows them sets
                ' how the number prints, and may hold commas, so the rest of the line is the command's.
                st.NoteOpen = AscW(part(2))
                st.NoteClose = AscW(part(3))
                Return
            ElseIf st.Zorlof AndAlso lower.Length = 4 AndAlso "hfp".IndexOf(lower(0)) >= 0 AndAlso (lower(1) = "o"c OrElse lower(1) = "e"c) AndAlso
                   lower(2) = "j"c Then
                Dim odd As Boolean = lower(1) = "o"c
                Select Case lower(0)
                    Case "h"c : st.NextRole = If(odd, WpRole.HeaderOdd, WpRole.HeaderEven)
                    Case "f"c : st.NextRole = If(odd, WpRole.FooterOdd, WpRole.FooterEven)
                    Case Else : st.NextRole = WpRole.PageLine
                End Select
            ElseIf st.Zorlof AndAlso lower = "w" Then
                st.Wide = True
            ElseIf st.Zorlof AndAlso (lower = "n" OrElse lower = "q") Then
                st.Wide = False
            ElseIf lower(0) = "g"c Then
                Dim n As Integer = LeadingNumber(lower.Substring(1), found)
                If found AndAlso n = 1 Then st.PageBreak = True
            ElseIf lower(0) = "l"c AndAlso lower <> "lf" Then
                Dim n As Integer = LeadingNumber(lower.Substring(1), found)
                If found AndAlso n >= 1 AndAlso n <= 3 AndAlso lower.Length <= 2 Then st.Spacing = 2 * n
            End If
            at = comma + 1
        End While
    End Sub

    ' ------------------------------------------------------------------ Lazy Writer

    Private Shared ReadOnly LazyWords As String() = {
        "title", "center", "left", "right", "width", "indent", "rev", "doub", "formfeed", "justif", "bold", "head", "foot",
        "number", "page", "len", "absolute", "margin", "tm", "atm", "tex", "remain", "soft", "set", "pica", "elite", "comp",
        "cond", "prop", "sub", "su", "upper", "stop", "spr", "chain", "skip", "feed", "vertical", "line", "def", "repe",
        "odd", "even", "dark", "emph", "cmd", "under"}

    ''' <summary>The Lazy Writer command a word is, or "" (commands may be cut short or spelled out).</summary>
    Private Shared Function LazyCommand(word As String) As String
        If word.Length = 1 Then
            ' Capitals matter for a few letters (P, R, D, F, N, E, O, X, S); older files write the rest either way.
            If "txclrwidDfjbhFnNpPamugsSveERXO".IndexOf(word(0)) >= 0 Then Return word
            If "HLWCIBJMAGVU".IndexOf(word(0)) >= 0 Then Return word.ToLowerInvariant()
            Return ""
        End If
        Dim lower As String = word.ToLowerInvariant()
        For Each known As String In LazyWords
            If lower = known OrElse (known.Length >= 3 AndAlso lower.StartsWith(known, StringComparison.Ordinal)) OrElse
               (lower.Length >= 3 AndAlso known.StartsWith(lower, StringComparison.Ordinal)) Then Return known
        Next
        Return ""
    End Function

    ''' <summary>Splits a command ("center 64", "d2", "bold off") into its word and what follows.</summary>
    Private Shared Sub LazySplit(part As String, ByRef word As String, ByRef rest As String)
        Dim t As String = part.Trim()
        If t.StartsWith(">", StringComparison.Ordinal) Then t = t.Substring(1).TrimStart()
        Dim n As Integer = 0
        While n < t.Length AndAlso Char.IsLetter(t(n))
            n += 1
        End While
        word = t.Substring(0, n)
        rest = t.Substring(n).Trim()
        ' "toff" and "Boff" are a command and "off" written together.
        If word.Length > 3 AndAlso word.EndsWith("off", StringComparison.OrdinalIgnoreCase) AndAlso rest.Length = 0 AndAlso
           LazyCommand(word.Substring(0, word.Length - 3)).Length > 0 Then
            rest = "off"
            word = word.Substring(0, word.Length - 3)
        End If
    End Sub

    ''' <summary>
    ''' Lazy Writer files have no signature. This says the file reads as text and has at least one line
    ''' of printer commands (">" and a known command), and that most of its ">" lines are commands.
    ''' </summary>
    Private Shared Function IsLazyWriter(b As Byte()) As Boolean
        If Not ReadsAsText(b, True) Then Return False
        Dim [end] As Integer = TextEnd(b)
        Dim turned As Boolean = LazyCaseTurned(b, [end])
        Dim marked As Integer = 0, known As Integer = 0
        For Each line As Integer() In LineRanges(b, [end], True)
            If line(1) <= line(0) OrElse b(line(0)) <> AscW(">"c) Then Continue For
            marked += 1
            Dim text As String = LazyCase(AsciiText(b, line(0) + 1, line(1)), turned).TrimStart()
            If text.StartsWith("'", StringComparison.Ordinal) Then
                ' A comment.
                known += 1
                Continue For
            End If
            Dim cut As Integer = text.IndexOfAny(New Char() {"/"c, ":"c, ","c, ";"c, "*"c})
            ' A letter or two, a number and a colon is a VisiCalc cell (">B12:"), which Lazy Writer never writes.
            If cut > 1 AndAlso cut <= 5 AndAlso text(cut) = ":"c AndAlso Char.IsLetter(text(0)) AndAlso Char.IsDigit(text(cut - 1)) AndAlso
               cut + 1 < text.Length AndAlso Not Char.IsLetter(text(cut + 1)) Then Return False
            If cut >= 0 Then text = text.Substring(0, cut)
            If text.Contains("=") Then Continue For
            Dim word As String = Nothing, rest As String = Nothing
            LazySplit(text, word, rest)
            If word.Length = 0 Then Continue For
            Dim command As String = LazyCommand(word)
            If command.Length = 0 Then Continue For
            Dim found As Boolean
            LeadingNumber(rest, found)
            Dim numberOnly As Boolean = found AndAlso rest.TrimStart("+"c, "-"c).All(Function(ch) Char.IsDigit(ch))
            Dim off As Boolean = String.Equals(rest, "off", StringComparison.OrdinalIgnoreCase)
            Dim ok As Boolean
            If command.Length = 1 Then
                ' These mean nothing without their number.
                ok = If("PNplrwidmanRc".IndexOf(command(0)) >= 0, numberOnly OrElse (off AndAlso "iRc".IndexOf(command(0)) >= 0), rest.Length = 0 OrElse numberOnly OrElse off)
            Else
                ok = rest.Length = 0 OrElse numberOnly OrElse off OrElse command = "set" OrElse command = "bold" OrElse command = "chain" OrElse
                     command = "def" OrElse command = "repe" OrElse command = "line"
            End If
            If ok Then known += 1
        Next
        Return known >= 1 AndAlso known * 10 >= marked * 6
    End Function

    Private NotInheritable Class LazyState
        Public PageWidth As Integer = 80
        Public Left As Integer = 0
        Public Right As Integer = -1
        Public Indent As Integer
        Public Reverse As Integer
        Public Title As Boolean
        Public Spacing As Integer = 2
        Public Justify As Boolean
        ''' <summary>How a marked (underlined) character prints: 0 underlined, 1 bold, 2 double width, 3 italic.</summary>
        Public Mark As Integer
        ''' <summary>Between a header or footer command and X, the lines are that header or footer.</summary>
        Public Role As WpRole = WpRole.Body
        Public PageBreak As Boolean
        Public Stopped As Boolean
        Public Level As Integer
    End Class

    Private Shared Function DecodeLazyWriter(b As Byte()) As WpDocument
        Dim doc As New WpDocument With {.Kind = WpKind.LazyWriter, .PageLeft = 10}
        Dim w As New Writer(doc)
        Dim st As New LazyState()
        Dim [end] As Integer = TextEnd(b)
        Dim turned As Boolean = LazyCaseTurned(b, [end])
        For Each line As Integer() In LineRanges(b, [end], True)
            If st.Stopped Then Exit For
            Dim from As Integer = line(0), [to] As Integer = line(1)
            If [to] > from AndAlso b(from) = AscW(">"c) Then
                LazyCommands(LazyCase(AsciiText(b, from + 1, [to]), turned), st)
                Continue For
            End If
            w.Role = st.Role
            Dim p As WpParagraph = w.Current
            Dim leftEdge As Integer = st.Left + st.Indent
            p.LeftMargin = leftEdge + st.Reverse
            If st.Reverse > 0 Then p.FirstLine = leftEdge
            p.RightMargin = If(st.Right > p.LeftMargin, st.Right, -1)
            p.Centered = st.Title
            p.Justified = st.Justify AndAlso Not st.Title
            p.SpacingHalves = st.Spacing
            If st.PageBreak Then
                p.PageBreakBefore = True
                st.PageBreak = False
            End If
            If st.Title Then
                While from < [to] AndAlso b(from) = &H20
                    from += 1
                End While
            End If
            Dim i As Integer = from
            While i < [to]
                Dim c As Integer = b(i)
                i += 1
                If c = AscW("*"c) AndAlso i < [to] AndAlso b(i) = AscW(">"c) Then
                    ' A command in the middle of the text, closed by the next asterisk.
                    Dim close As Integer = i + 1
                    While close < [to] AndAlso b(close) <> AscW("*"c)
                        close += 1
                    End While
                    LazyCommands(LazyCase(AsciiText(b, i + 1, close), turned), st)
                    i = Math.Min([to], close + 1)
                    Continue While
                End If
                If c = &H9 Then
                    w.AddTab(False)
                    Continue While
                End If
                Dim marked As Boolean = c >= &H80
                Dim ch As Integer = c And &H7F
                ' The mandatory space, which keeps two words on one line.
                If ch = &H7 OrElse ch = &H1A Then ch = &HA0
                If ch < &H20 OrElse ch = &H7F Then Continue While
                If ch = &HA0 Then marked = False
                w.ClearStyle()
                If marked Then
                    Select Case st.Mark
                        Case 1 : w.Bold = True
                        Case 2 : w.Wide = True
                        Case 3 : w.Italic = True
                        Case Else : w.Underline = True
                    End Select
                End If
                w.Level = st.Level
                Dim letter As Char = ChrW(ch)
                If turned AndAlso Char.IsLetter(letter) Then letter = If(Char.IsUpper(letter), Char.ToLowerInvariant(letter), Char.ToUpperInvariant(letter))
                w.Add(letter)
            End While
            w.ClearStyle()
            w.EndParagraph()
        Next
        w.Finish()
        Return doc
    End Function

    ''' <summary>
    ''' True when the letters' case is turned round, as a Model I without lower case stored it: words
    ''' that begin small and go on in capitals ("tHIS") outnumber the ones written the usual way.
    ''' </summary>
    Private Shared Function LazyCaseTurned(b As Byte(), [end] As Integer) As Boolean
        Dim turned As Integer = 0, usual As Integer = 0
        For i As Integer = 0 To [end] - 2
            Dim a As Integer = b(i) And &H7F, z As Integer = b(i + 1) And &H7F
            Dim startsWord As Boolean = (i = 0) OrElse Not Char.IsLetter(ChrW(b(i - 1) And &H7F))
            If Not startsWord Then Continue For
            If a >= &H61 AndAlso a <= &H7A AndAlso z >= &H41 AndAlso z <= &H5A Then turned += 1
            If a >= &H41 AndAlso a <= &H5A AndAlso z >= &H61 AndAlso z <= &H7A Then usual += 1
        Next
        Return turned >= 3 AndAlso turned > usual * 2
    End Function

    Private Shared Function LazyCase(text As String, turned As Boolean) As String
        If Not turned Then Return text
        Dim sb As New StringBuilder(text.Length)
        For Each ch As Char In text
            sb.Append(If(Char.IsUpper(ch), Char.ToLowerInvariant(ch), Char.ToUpperInvariant(ch)))
        Next
        Return sb.ToString()
    End Function

    ''' <summary>The commands of a Lazy Writer command line, with "/", ":", "," or ";" between them.</summary>
    Private Shared Sub LazyCommands(text As String, st As LazyState)
        For Each part As String In text.Split(New Char() {"/"c, ":"c, ","c, ";"c})
            Dim trimmed As String = part.Trim()
            If trimmed.StartsWith(">", StringComparison.Ordinal) Then trimmed = trimmed.Substring(1).TrimStart()
            ' A comment runs to the end of the line.
            If trimmed.StartsWith("'", StringComparison.Ordinal) Then Return
            Dim word As String = Nothing, rest As String = Nothing
            LazySplit(trimmed, word, rest)
            If word.Length = 0 Then Continue For
            ' Z and a number begins a stored command line that runs to the end of this one.
            If word = "Z" AndAlso rest.Length > 0 AndAlso Char.IsDigit(rest(0)) Then Return
            Dim command As String = LazyCommand(word)
            Dim found As Boolean
            Dim n As Integer = LeadingNumber(rest, found)
            Dim off As Boolean = rest.ToLowerInvariant().StartsWith("off", StringComparison.Ordinal)
            Select Case command
                Case "t", "title"
                    st.Title = Not off
                Case "x", "X"
                    st.Title = False
                    st.Indent = 0
                    st.Reverse = 0
                    st.Role = WpRole.Body
                Case "c", "center"
                    st.Title = False
                    st.Indent = 0
                    st.Reverse = 0
                    If found AndAlso n > 0 AndAlso n < 250 Then
                        st.Left = Math.Max(0, (st.PageWidth - n) \ 2)
                        st.Right = st.Left + n
                    End If
                Case "p", "page"
                    If found AndAlso n > 0 AndAlso n < 250 Then st.PageWidth = n
                Case "l", "left"
                    st.Title = False
                    If found AndAlso n >= 0 AndAlso n < 250 Then st.Left = n
                Case "r", "right"
                    st.Title = False
                    If found AndAlso n > 0 AndAlso n < 250 Then st.Right = n
                Case "w", "width"
                    If found AndAlso n > 0 AndAlso n < 250 Then st.Right = st.Left + n
                Case "m", "margin"
                    If found AndAlso n >= 0 AndAlso n < 250 Then
                        st.Left += n
                        If st.Right >= 0 Then st.Right += n
                    End If
                Case "i", "indent"
                    st.Indent = If(found AndAlso Not off AndAlso n >= 0 AndAlso n < 250, n, 0)
                Case "R", "rev"
                    st.Reverse = If(found AndAlso Not off AndAlso n >= 0 AndAlso n < 250, n, 0)
                Case "d"
                    If found AndAlso n >= 1 AndAlso n <= 3 Then st.Spacing = 2 * n
                Case "D", "doub"
                    st.Mark = If(off, 0, 2)
                Case "b", "bold"
                    st.Mark = If(off OrElse rest.ToLowerInvariant() = "u" OrElse (found AndAlso n = 0), 0, 1)
                Case "g"
                    st.Mark = If(off, 0, 3)
                Case "set"
                    Dim what As String = LazyCommand(rest.Split(" "c)(0))
                    If off OrElse what = "under" OrElse what = "" Then
                        st.Mark = 0
                    ElseIf what = "b" OrElse what = "bold" OrElse what = "dark" OrElse what = "emph" Then
                        st.Mark = 1
                    ElseIf what = "D" OrElse what = "doub" OrElse what = "d" Then
                        st.Mark = 2
                    End If
                Case "j", "justif"
                    st.Justify = Not off
                Case "f", "formfeed"
                    st.PageBreak = True
                Case "h", "head"
                    st.Role = If(off, WpRole.Body, WpRole.Header)
                Case "F", "foot"
                    st.Role = If(off, WpRole.Body, WpRole.Footer)
                Case "su"
                    st.Level = If(off, 0, 1)
                Case "sub"
                    st.Level = If(off, 0, -1)
                Case "s", "stop"
                    st.Stopped = True
            End Select
        Next
    End Sub

    ' ------------------------------------------------------------------ NewScript and Allwrite (ProSoft)

    Private Shared ReadOnly NewScriptWords As New HashSet(Of String)(
        ("AD AP BF BM BR BT CE CM CO CP DA DS EB ES ET FM FO FS HI HM HS HY IM IN IX JU KE LI LL LM LS NU OB OF OT PA PL PN PP PS " &
         "PT RD SD SH SK SP SS ST TB TC TM TR TT US").Split(" "c))

    Private Shared ReadOnly AllwriteWords As New HashSet(Of String)(
        ("AD AP BF BM BR BT CE CM CO CP DA DS EB ES ET FM FO FS HI HM HS HY IM IN IX JU KE LI LL LM LS NU OB OF OT PA PL PN PP PS " &
         "PT RD SD SH SK SP SS ST TB TC TM TR TT US AR BA CB CC CS CW DF EM EN ER FF FL FN FT GO HE IF LB LG NA NO OM PG PI RM " &
         "SE SM SY VC VI VS WC WT XT").Split(" "c))

    ''' <summary>Control words that take the rest of their line, so nothing after them is another control word.</summary>
    Private Shared ReadOnly LastOnLine As New HashSet(Of String)(
        "CM TT BT OT ET OB EB AP IM RD ST TC IX KE US TB PP SY HE".Split(" "c))

    ''' <summary>Control words that do not end the line of text being built.</summary>
    Private Shared ReadOnly NoBreak As New HashSet(Of String)(
        ("CM ES DA TR SD BF PS PN HY TT BT OT ET OB EB IX TC PI WT XT DF SY TM BM PL HM HS FM FS LI NU CP TB LL LM AD JU HI OF " &
         "RD KE ST BA EN FN FF FT HE").Split(" "c))

    ''' <summary>The control word at a place in a line (the lead character, two letters, then a blank, a digit, a sign, ";" or the end), or "".</summary>
    Private Shared Function ControlWordAt(text As String, at As Integer, lead As Char) As String
        If at + 2 >= text.Length OrElse text(at) <> lead Then Return ""
        If Not Char.IsLetter(text(at + 1)) OrElse Not Char.IsLetter(text(at + 2)) Then Return ""
        If at + 3 < text.Length AndAlso " ;0123456789+-/".IndexOf(text(at + 3)) < 0 Then Return ""
        Return text.Substring(at + 1, 2).ToUpperInvariant()
    End Function

    ''' <summary>
    ''' NewScript and Allwrite files are plain text. This says the file has at least two lines that
    ''' begin with a known control word, and that most of its lines beginning with that character do.
    ''' </summary>
    Private Shared Function IsControlWordText(b As Byte(), lead As Char, words As HashSet(Of String)) As Boolean
        If Not ReadsAsText(b, False) Then Return False
        Dim [end] As Integer = TextEnd(b)
        Dim marked As Integer = 0, known As Integer = 0
        For Each line As Integer() In LineRanges(b, [end], True)
            If line(1) <= line(0) OrElse b(line(0)) <> AscW(lead) Then Continue For
            marked += 1
            Dim word As String = ControlWordAt(AsciiText(b, line(0), Math.Min(line(1), line(0) + 5)), 0, lead)
            If word.Length > 0 AndAlso words.Contains(word) Then known += 1
        Next
        Return known >= 2 AndAlso known * 10 >= marked * 6
    End Function

    Private NotInheritable Class ControlState
        Public Allwrite As Boolean
        Public Lead As Char
        Public Escape As Char
        Public Fill As Boolean = True
        Public Justify As Boolean = True
        Public Center As Integer
        Public Indent As Integer
        Public Hang As Integer
        ''' <summary>.HI comes back after every break; .OF is used up by one.</summary>
        Public HangKept As Boolean
        Public LineLength As Integer = 65
        Public Spacing As Integer = 2
        Public ParagraphIndent As Integer = 5
        Public ParagraphSkip As Integer = 2
        Public FirstIndent As Integer
        Public PageBreak As Boolean
        Public TabChar As Char = ChrW(0)
        Public HyphenChar As Char = ChrW(0)
        Public ReadOnly Tabs As New List(Of Integer)()
        Public Dark As Boolean
        ''' <summary>Allwrite: between ;FN and ;FN END the lines are a footnote, kept for the end of the document.</summary>
        Public InNote As Boolean
        Public NoteCount As Integer
    End Class

    Private Shared Function DecodeControlWords(b As Byte(), allwrite As Boolean) As WpDocument
        Dim doc As New WpDocument With {.Kind = If(allwrite, WpKind.Allwrite, WpKind.NewScript), .PageLeft = 10}
        Dim w As New Writer(doc)
        Dim st As New ControlState With {.Allwrite = allwrite, .Lead = If(allwrite, ";"c, "."c), .Escape = If(allwrite, "@"c, "!"c)}
        Dim words As HashSet(Of String) = If(allwrite, AllwriteWords, NewScriptWords)
        Dim [end] As Integer = TextEnd(b)
        ' open: a paragraph is being built from the lines of text.
        Dim open As Boolean = False
        Dim notes As New Writer(New WpDocument()) With {.Role = WpRole.Footnote}
        For Each line As Integer() In LineRanges(b, [end], True)
            Dim text As String = AsciiText(b, line(0), line(1))
            Dim word As String = ControlWordAt(text, 0, st.Lead)
            If allwrite AndAlso word = "FN" Then
                ' A footnote does not break the line of text it stands in: its number goes there, raised.
                If text.ToUpperInvariant().Contains("END") Then
                    If st.InNote Then notes.EndParagraph()
                    st.InNote = False
                ElseIf Not st.InNote Then
                    st.InNote = True
                    st.NoteCount += 1
                    Dim number As String = st.NoteCount.ToString(CultureInfo.InvariantCulture)
                    If open Then
                        Dim level As Integer = w.Level
                        w.Level = 1
                        w.Add(number)
                        w.Level = level
                    End If
                    notes.Add(number & ". ")
                End If
                Continue For
            End If
            If st.InNote Then
                If word.Length > 0 AndAlso words.Contains(word) Then Continue For
                If Not EndsWithBlank(notes.Current) Then notes.Add(" ")
                ControlText(text, st, notes)
                Continue For
            End If
            If word.Length > 0 AndAlso words.Contains(word) Then
                ControlLine(text, st, w, open)
                Continue For
            End If
            If text.Trim().Length = 0 Then
                ' An empty line ends the paragraph and leaves a line.
                ControlBreak(st, w, open)
                ControlStart(st, w)
                w.EndParagraph()
                Continue For
            End If
            If open AndAlso (Not st.Fill OrElse st.Center > 0 OrElse text.StartsWith(" ", StringComparison.Ordinal)) Then ControlBreak(st, w, open)
            If Not open Then
                ControlStart(st, w)
                open = True
            ElseIf Not EndsWithBlank(w.Current) Then
                w.Add(" ")
            End If
            ControlText(text, st, w)
            If st.Center > 0 Then
                If st.Center < Integer.MaxValue Then st.Center -= 1
                ControlBreak(st, w, open)
            ElseIf Not st.Fill Then
                ControlBreak(st, w, open)
            End If
        Next
        ControlBreak(st, w, open)
        w.Finish()
        notes.Finish()
        doc.Paragraphs.AddRange(notes.Doc.Paragraphs)
        Return doc
    End Function

    ''' <summary>Ends the paragraph being built, if one is.</summary>
    Private Shared Sub ControlBreak(st As ControlState, w As Writer, ByRef open As Boolean)
        If Not open Then Return
        w.EndParagraph()
        open = False
        If Not st.HangKept Then st.Hang = 0
    End Sub

    ''' <summary>Sets a new paragraph up from the state.</summary>
    Private Shared Sub ControlStart(st As ControlState, w As Writer)
        Dim p As WpParagraph = w.Current
        p.LeftMargin = st.Indent + st.Hang
        If st.Hang <> 0 OrElse st.FirstIndent <> 0 Then p.FirstLine = Math.Max(0, st.Indent + st.FirstIndent)
        st.FirstIndent = 0
        p.RightMargin = If(st.LineLength > p.LeftMargin, st.LineLength, -1)
        p.Centered = st.Center > 0
        p.Justified = st.Fill AndAlso st.Justify AndAlso st.Center = 0
        p.SpacingHalves = st.Spacing
        If st.PageBreak Then
            p.PageBreakBefore = True
            st.PageBreak = False
        End If
        For Each t As Integer In st.Tabs
            p.Tabs.Add(New WpTabStop With {.Position = t})
        Next
        w.Column = p.LeftMargin
    End Sub

    ''' <summary>A line of control words, with ";" between them.</summary>
    Private Shared Sub ControlLine(text As String, st As ControlState, w As Writer, ByRef open As Boolean)
        Dim at As Integer = 0
        While at < text.Length
            ' The word, with or without its lead character after a ";".
            While at < text.Length AndAlso (text(at) = " "c OrElse text(at) = ";"c)
                at += 1
            End While
            If at < text.Length AndAlso text(at) = st.Lead Then at += 1
            If at + 2 > text.Length Then Exit While
            Dim word As String = text.Substring(at, 2).ToUpperInvariant()
            at += 2
            Dim [stop] As Integer = If(LastOnLine.Contains(word), text.Length, text.IndexOf(";"c, at))
            If [stop] < 0 Then [stop] = text.Length
            Dim arg As String = text.Substring(at, [stop] - at).Trim()
            at = [stop]
            Dim upper As String = arg.ToUpperInvariant()
            Dim found As Boolean
            Dim n As Integer = LeadingNumber(arg, found)
            Dim relative As Boolean = arg.StartsWith("+", StringComparison.Ordinal) OrElse arg.StartsWith("-", StringComparison.Ordinal)
            If Not NoBreak.Contains(word) Then ControlBreak(st, w, open)
            Select Case word
                Case "CE"
                    If upper.StartsWith("OFF", StringComparison.Ordinal) Then
                        st.Center = 0
                    ElseIf upper.StartsWith("ON", StringComparison.Ordinal) Then
                        st.Center = Integer.MaxValue
                    Else
                        st.Center = If(found AndAlso n > 0, n, 1)
                    End If
                Case "PP"
                    Dim parts As String() = arg.Split(","c)
                    Dim value As Integer
                    If parts.Length > 1 Then
                        value = LeadingNumber(parts(1), found)
                        If found AndAlso value >= 1 AndAlso value < 10 Then st.ParagraphSkip = value
                    End If
                    If parts.Length > 2 Then
                        value = LeadingNumber(parts(2), found)
                        If found AndAlso value >= 0 AndAlso value < 60 Then st.ParagraphIndent = value
                    End If
                    ControlBlankLines(st, w, st.ParagraphSkip - 1)
                    st.FirstIndent = st.ParagraphIndent
                Case "SK", "SP"
                    ControlBlankLines(st, w, If(found AndAlso n > 0, n, 1))
                Case "PA"
                    st.PageBreak = True
                Case "IN"
                    If Not found Then
                        st.Indent = 0
                    ElseIf relative Then
                        st.Indent = Math.Max(0, st.Indent + n)
                    Else
                        st.Indent = n
                    End If
                Case "HI", "OF"
                    st.Hang = If(found, If(relative, Math.Max(0, st.Hang + n), n), 0)
                    st.HangKept = (word = "HI") AndAlso st.Hang > 0
                Case "LL"
                    If found Then st.LineLength = If(relative, st.LineLength + n, n)
                    If st.LineLength < 10 OrElse st.LineLength > 250 Then st.LineLength = 65
                Case "FO"
                    st.Fill = Not upper.StartsWith("OFF", StringComparison.Ordinal)
                    st.Justify = st.Fill
                Case "CO"
                    st.Fill = Not upper.StartsWith("OFF", StringComparison.Ordinal)
                Case "JU"
                    st.Justify = Not upper.StartsWith("OFF", StringComparison.Ordinal)
                Case "DS"
                    st.Spacing = 4
                Case "SS"
                    st.Spacing = 2
                Case "LS"
                    If st.Allwrite AndAlso found AndAlso n >= 1 AndAlso n <= 3 Then st.Spacing = 2 * n
                Case "DA"
                    st.Dark = found AndAlso n > 0
                Case "ES"
                    If arg.Length > 0 Then st.Escape = arg(0)
                Case "HY"
                    st.HyphenChar = If(arg.Length > 0 AndAlso Not arg.StartsWith("OFF", StringComparison.OrdinalIgnoreCase), arg(0), ChrW(0))
                Case "TB"
                    st.Tabs.Clear()
                    Dim list As String = arg
                    If list.Length > 0 AndAlso Not Char.IsDigit(list(0)) Then
                        st.TabChar = list(0)
                        list = list.Substring(1)
                    End If
                    For Each stopText As String In list.Split(","c)
                        Dim column As Integer = LeadingNumber(stopText, found)
                        If found AndAlso column > 0 AndAlso column < 250 Then st.Tabs.Add(column - 1)
                    Next
                Case "TT", "BT", "OT", "ET", "OB", "EB", "HE"
                    ' A title for the top or bottom of every page, /left/center/right/ between any one
                    ' character; HE is Allwrite's heading, which is all on the left.
                    Dim role As WpRole = If(word = "TT" OrElse word = "HE", WpRole.Header, If(word = "BT", WpRole.Footer,
                                         If(word = "OT", WpRole.HeaderOdd, If(word = "ET", WpRole.HeaderEven,
                                         If(word = "OB", WpRole.FooterOdd, WpRole.FooterEven)))))
                    If arg.Length > 0 AndAlso Not upper.StartsWith("OFF", StringComparison.Ordinal) Then
                        Dim title As New WpParagraph With {.Role = role}
                        Dim middle As Integer = st.LineLength \ 2
                        title.Tabs.Add(New WpTabStop With {.Position = middle})
                        title.Tabs.Add(New WpTabStop With {.Position = st.LineLength})
                        ' Written without its dividing character, the whole of it is the title.
                        Dim pieces As String() = If(word = "HE" OrElse Char.IsLetterOrDigit(arg(0)), New String() {arg}, arg.Substring(1).Split(arg(0)))
                        Dim keep As WpParagraph = w.Current
                        Dim keepRole As WpRole = w.Role
                        w.Current = title
                        For k As Integer = 0 To Math.Min(pieces.Length, 3) - 1
                            If k > 0 Then title.Runs.Add(New WpRun With {.IsTab = True})
                            ControlText(pieces(k), st, w)
                        Next
                        w.ClearStyle()
                        w.Current = keep
                        w.Role = keepRole
                        If title.PlainText().Trim().Length > 0 Then w.Doc.Paragraphs.Add(title)
                    End If
                Case "US"
                    ' The text of the control word itself, underscored.
                    If Not open Then
                        ControlStart(st, w)
                        open = True
                    ElseIf Not EndsWithBlank(w.Current) Then
                        w.Add(" ")
                    End If
                    Dim was As Boolean = w.Underline
                    w.Underline = True
                    ControlText(arg, st, w)
                    w.Underline = was
            End Select
        End While
    End Sub

    Private Shared Sub ControlBlankLines(st As ControlState, w As Writer, count As Integer)
        For k As Integer = 1 To Math.Min(count, 20)
            w.Current.SpacingHalves = 2
            w.EndParagraph()
        Next
    End Sub

    ''' <summary>
    ''' A line of text with its emphasis marks: the escape character and $ % (underline), ( ) (double
    ''' width), bold, italics and the half-line moves, which NewScript and Allwrite spell differently.
    ''' </summary>
    Private Shared Sub ControlText(text As String, st As ControlState, w As Writer)
        Dim i As Integer = 0
        Dim plain As New StringBuilder()
        While i < text.Length
            Dim ch As Char = text(i)
            i += 1
            If ch = st.TabChar AndAlso Not st.Fill AndAlso st.Tabs.Count > 0 Then
                w.Bold = w.Bold OrElse st.Dark
                w.Add(plain.ToString())
                plain.Clear()
                w.AddTab(False)
                Continue While
            End If
            If ch = st.HyphenChar Then
                ' A place where the word may be divided.
                plain.Append(SoftHyphen)
                Continue While
            End If
            If ch <> st.Escape OrElse i >= text.Length Then
                plain.Append(ch)
                Continue While
            End If
            Dim mark As Char = text(i)
            Dim known As Boolean = "$%()*+-=<>?/".IndexOf(mark) >= 0 OrElse
                                   (st.Allwrite AndAlso "#""'".IndexOf(mark) >= 0) OrElse (Not st.Allwrite AndAlso mark = ":"c)
            If Not known Then
                plain.Append(ch)
                Continue While
            End If
            i += 1
            w.Add(plain.ToString())
            w.Column += plain.Length
            plain.Clear()
            Select Case mark
                Case "$"c : w.Underline = True
                Case "%"c : w.Underline = False
                Case "("c : w.Wide = True
                Case ")"c : w.Wide = False
                Case "*"c
                    If st.Allwrite Then
                        ' A digit follows: the boldface level, 0 for off.
                        If i < text.Length AndAlso Char.IsDigit(text(i)) Then
                            w.Bold = text(i) <> "0"c
                            i += 1
                        Else
                            w.Bold = True
                        End If
                    Else
                        w.Bold = True
                    End If
                Case ":"c : w.Bold = False
                Case "/"c : w.Italic = True
                Case "?"c : w.Italic = False
                Case "+"c
                    ' NewScript: forward half a line (down). Allwrite: a superscript.
                    w.Level = If(st.Allwrite, If(w.Level < 0, 0, 1), If(w.Level > 0, 0, -1))
                Case "-"c
                    w.Level = If(st.Allwrite, If(w.Level > 0, 0, -1), If(w.Level < 0, 0, 1))
                Case "="c : w.Level = 0
                Case "#"c
                    ' A ribbon colour number follows.
                    If i < text.Length AndAlso Char.IsDigit(text(i)) Then i += 1
            End Select
            If st.Dark Then w.Bold = True
        End While
        If st.Dark Then w.Bold = True
        w.Add(plain.ToString())
        w.Column += plain.Length
    End Sub

    ' ------------------------------------------------------------------ Electric Pencil

    ''' <summary>An Electric Pencil file is text and nothing else, so its /PCL extension is what tells it.</summary>
    Private Shared Function IsElectricPencil(b As Byte(), extension As String) As Boolean
        If extension Is Nothing Then Return False
        Dim ext As String = extension.Trim().TrimStart("."c, "/"c)
        If Not String.Equals(ext, "PCL", StringComparison.OrdinalIgnoreCase) Then Return False
        Return ReadsAsText(b, True)
    End Function

    Private Shared Function DecodeElectricPencil(b As Byte()) As WpDocument
        Dim doc As New WpDocument With {.Kind = WpKind.ElectricPencil, .PageLeft = 10}
        Dim w As New Writer(doc)
        Dim [end] As Integer = TextEnd(b)
        ' Pencil-Plus is taken to be in use when a format code with its digits is in the file.
        Dim plus As Boolean = False
        For i As Integer = 0 To [end] - 4
            If b(i) = AscW("<"c) AndAlso (b(i + 1) = AscW("F"c) OrElse b(i + 1) = AscW("f"c)) AndAlso "LMSJlmsj".IndexOf(ChrW(b(i + 2))) >= 0 AndAlso
               b(i + 3) >= &H30 AndAlso b(i + 3) <= &H39 Then
                plus = True
                Exit For
            End If
        Next
        Dim left As Integer = 0, length As Integer = -1, spacing As Integer = 2
        Dim justified As Boolean = False
        Dim topOfPage As Boolean = True, pageBreak As Boolean = False
        Dim start As Integer = 0
        While start < [end]
            Dim lineEnd As Integer = start
            While lineEnd < [end] AndAlso b(lineEnd) <> &HD AndAlso b(lineEnd) <> &HC
                lineEnd += 1
            End While
            Dim p As WpParagraph = w.Current
            Dim from As Integer = start
            Dim title As Boolean = topOfPage AndAlso lineEnd > start AndAlso b(start) = AscW("$"c)
            If title Then
                ' "$" and a title at the top of a page is the heading Pencil prints on every page.
                from += 1
                p.Centered = True
                w.Bold = True
            End If
            Dim i As Integer = from
            While i < lineEnd
                Dim c As Integer = b(i)
                i += 1
                If plus AndAlso c = AscW("<"c) AndAlso i < lineEnd Then
                    Dim kind As Char = Char.ToUpperInvariant(ChrW(b(i)))
                    If kind = "P"c AndAlso i + 1 < lineEnd Then
                        ' A printer code: one character names it.
                        i += 2
                        Continue While
                    ElseIf kind = "F"c AndAlso i + 1 < lineEnd Then
                        Dim what As Char = Char.ToUpperInvariant(ChrW(b(i + 1)))
                        i += 2
                        Dim digits As Integer = i
                        While digits < lineEnd AndAlso b(digits) >= &H30 AndAlso b(digits) <= &H39 AndAlso digits - i < 3
                            digits += 1
                        End While
                        Dim found As Boolean
                        Dim n As Integer = LeadingNumber(AsciiText(b, i, digits), found)
                        Select Case what
                            Case "L"c : If found AndAlso n > 0 Then length = n
                            Case "M"c : If found Then left = n
                            Case "S"c : If found AndAlso n >= 1 AndAlso n <= 3 Then spacing = 2 * n
                            Case "J"c : If found Then justified = n <> 0
                            Case Else
                                ' A comment, a chained file or a keyboard entry: the rest of the line belongs to it.
                                digits = lineEnd
                        End Select
                        i = digits
                        Continue While
                    End If
                End If
                If c = &HB0 Then
                    w.Add(FixedSpace)
                ElseIf c = &H9 Then
                    w.AddTab(False)
                ElseIf c >= &H20 AndAlso c < &H7F Then
                    w.Add(ChrW(c))
                End If
            End While
            Dim printed As Boolean = p.Runs.Count > 0
            Dim codesOnly As Boolean = plus AndAlso Not printed AndAlso lineEnd > start
            If Not codesOnly Then
                If Not title Then
                    p.LeftMargin = left
                    p.RightMargin = If(length > 0, left + length, -1)
                    p.Justified = justified
                End If
                p.SpacingHalves = spacing
                If pageBreak Then
                    p.PageBreakBefore = True
                    pageBreak = False
                End If
                w.ClearStyle()
                w.EndParagraph()
            End If
            topOfPage = False
            If lineEnd < [end] AndAlso b(lineEnd) = &HC Then
                pageBreak = True
                topOfPage = True
            End If
            start = lineEnd + 1
        End While
        w.Finish()
        Return doc
    End Function

End Class
