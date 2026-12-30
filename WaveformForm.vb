' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  WaveformForm.vb — Disk → Waveform, for an open WAV cassette.
'
'  The recording drawn as a trace: each program trs80-tool found in its own
'  colour with its name above it (the copies of one program share a colour),
'  the tape outside any program in grey, and a time scale underneath. The wheel zooms, dragging moves, a click on a band
'  says which program it is, a double click fills the window with it.
'  Nothing here decodes the tape: the samples are read by Core\WavTrace.vb
'  and the bands are the start and end frames of trs80-tool's own listing.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.IO
Imports System.Threading.Tasks
Imports System.Windows.Forms

Public Class WaveformForm
    Inherits Form

    ''' <summary>A panel that paints without flicker.</summary>
    Private Class Canvas
        Inherits Panel
        Public Sub New()
            DoubleBuffered = True
            ResizeRedraw = True
            ' A Panel cannot take the focus unless told it may; without it the wheel and the keys go to a button.
            SetStyle(ControlStyles.Selectable, True)
        End Sub
    End Class

    Private ReadOnly _disk As DiskImage
    Private _trace As WavTrace = Nothing
    Private _view As WaveView = Nothing
    Private _spans As New List(Of WaveSpan)
    Private _picked As WaveSpan = Nothing
    Private _lows As Single() = Array.Empty(Of Single)()
    Private _highs As Single() = Array.Empty(Of Single)()

    Private _dragging As Boolean
    Private _dragMoved As Boolean
    Private _dragX As Integer

    Private ReadOnly _canvas As New Canvas() With {.Dock = DockStyle.Fill, .BackColor = SystemColors.Window, .Cursor = Cursors.Hand}
    Private ReadOnly _lblSummary As New Label() With {.Dock = DockStyle.Top, .Height = 22, .Padding = New Padding(6, 4, 0, 0), .Text = UiText.T("dlg.wave.reading")}
    Private ReadOnly _lblInfo As New Label() With {.Dock = DockStyle.Bottom, .Height = 22, .Padding = New Padding(6, 4, 0, 0)}
    Private ReadOnly _btnIn As New Button() With {.Text = UiText.T("btn.wave.zoomin"), .Width = 80, .Height = 26}
    Private ReadOnly _btnOut As New Button() With {.Text = UiText.T("btn.wave.zoomout"), .Width = 80, .Height = 26}
    Private ReadOnly _btnAll As New Button() With {.Text = UiText.T("btn.wave.all"), .Width = 90, .Height = 26}
    Private ReadOnly _btnLeft As New Button() With {.Text = "<", .Width = 34, .Height = 26}
    Private ReadOnly _btnRight As New Button() With {.Text = ">", .Width = 34, .Height = 26}
    Private ReadOnly _btnClose As New Button() With {.Text = UiText.T("btn.close"), .Width = 80, .Height = 26}

    Private Const ScaleHeight As Integer = 20
    Private Const LabelHeight As Integer = 22

    ''' <summary>Band colours, one per track (they repeat past the end).</summary>
    Private Shared ReadOnly BandColors As Color() = {
        Color.FromArgb(174, 214, 241), Color.FromArgb(171, 235, 198), Color.FromArgb(249, 231, 159), Color.FromArgb(245, 183, 177),
        Color.FromArgb(215, 189, 226), Color.FromArgb(250, 215, 160), Color.FromArgb(162, 217, 206), Color.FromArgb(241, 196, 223)}

    ''' <summary>The colour each track's programs are drawn in (they repeat past the end); BandColors are the paler ones behind their names.</summary>
    Private Shared ReadOnly TraceColors As Color() = {
        Color.FromArgb(31, 97, 141), Color.FromArgb(30, 132, 73), Color.FromArgb(154, 125, 10), Color.FromArgb(176, 58, 46),
        Color.FromArgb(108, 52, 131), Color.FromArgb(186, 100, 20), Color.FromArgb(17, 122, 101), Color.FromArgb(160, 60, 120)}
    ''' <summary>Tape outside any program: the trace, the strip above it and the words on that strip.</summary>
    Private Shared ReadOnly GapInk As Color = Color.FromArgb(140, 140, 140)
    Private Shared ReadOnly GapBack As Color = Color.FromArgb(232, 232, 232)
    Private Shared ReadOnly GapText As Color = Color.FromArgb(90, 90, 90)
    ''' <summary>Which colour each pixel column is drawn in: -1 outside any program, else an index into TraceColors.</summary>
    Private _inks As Integer() = Array.Empty(Of Integer)()

    Public Sub New(disk As DiskImage)
        Icon = Program.WindowIcon
        _disk = disk
        Text = UiText.T("dlg.wave.title", Path.GetFileName(disk.Path))
        StartPosition = FormStartPosition.CenterParent
        Size = New Size(980, 460)
        MinimumSize = New Size(560, 300)
        ShowInTaskbar = True
        KeyPreview = True

        Dim bottom As New Panel() With {.Dock = DockStyle.Bottom, .Height = 40}
        UiFit.ButtonRowLeft(8, 8, _btnIn, _btnOut, _btnAll, _btnLeft, _btnRight)
        For Each b In New Button() {_btnIn, _btnOut, _btnAll, _btnLeft, _btnRight}
            b.Top = 7
        Next
        UiFit.FitButton(_btnClose)
        _btnClose.Anchor = AnchorStyles.Top Or AnchorStyles.Right
        _btnClose.Location = New Point(bottom.Width - _btnClose.Width - 10, 7)
        bottom.Controls.AddRange(New Control() {_btnIn, _btnOut, _btnAll, _btnLeft, _btnRight, _btnClose})

        Controls.Add(_canvas)
        Controls.Add(_lblSummary)
        Controls.Add(_lblInfo)
        Controls.Add(bottom)
        CancelButton = _btnClose

        AddHandler _btnClose.Click, Sub() Close()
        AddHandler _btnIn.Click, Sub() Zoom(_canvas.ClientSize.Width / 2.0, 2.0)
        AddHandler _btnOut.Click, Sub() Zoom(_canvas.ClientSize.Width / 2.0, 0.5)
        AddHandler _btnAll.Click, Sub()
                                      If _view Is Nothing Then Return
                                      _view.ShowAll(_canvas.ClientSize.Width)
                                      Redraw()
                                  End Sub
        AddHandler _btnLeft.Click, Sub() PanBy(-_canvas.ClientSize.Width * 0.8)
        AddHandler _btnRight.Click, Sub() PanBy(_canvas.ClientSize.Width * 0.8)
        AddHandler _canvas.Paint, AddressOf OnCanvasPaint
        AddHandler _canvas.Resize, Sub()
                                       If _view IsNot Nothing Then _view.Clamp(_canvas.ClientSize.Width)
                                       ShowSummary()
                                   End Sub
        AddHandler _canvas.MouseWheel, Sub(s, e) Zoom(e.X, If(e.Delta > 0, 1.5, 1 / 1.5))
        AddHandler _canvas.MouseEnter, Sub() _canvas.Focus()
        AddHandler _canvas.MouseDown, AddressOf OnCanvasMouseDown
        AddHandler _canvas.MouseMove, AddressOf OnCanvasMouseMove
        AddHandler _canvas.MouseUp, AddressOf OnCanvasMouseUp
        AddHandler _canvas.MouseDoubleClick, AddressOf OnCanvasDoubleClick
        SetButtons(False)
    End Sub

    Private Sub SetButtons(enabled As Boolean)
        For Each b In New Button() {_btnIn, _btnOut, _btnAll, _btnLeft, _btnRight}
            b.Enabled = enabled
        Next
    End Sub

    Protected Overrides Async Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        UseWaitCursor = True
        Try
            Dim wavPath As String = _disk.Path
            Dim problem As String() = {""}
            Dim trace As WavTrace = Await Task.Run(Function() As WavTrace
                                                       Dim why As String = ""
                                                       Dim t As WavTrace = WavTrace.Load(wavPath, why)
                                                       problem(0) = why
                                                       Return t
                                                   End Function)
            If IsDisposed Then Return
            If trace Is Nothing Then
                _lblSummary.Text = UiText.T("dlg.wave.failed", problem(0))
                Return
            End If
            _trace = trace
            _spans = WavTrace.SpansOf(_disk)
            _view = New WaveView(trace.FrameCount)
            _view.ShowAll(_canvas.ClientSize.Width)
            _lblInfo.Text = UiText.T("dlg.wave.hint")
            SetButtons(True)
            Redraw()
        Catch ex As Exception
            _lblSummary.Text = UiText.T("dlg.wave.failed", ex.Message)
        Finally
            UseWaitCursor = False
        End Try
    End Sub

    Private Sub ShowSummary()
        If _trace Is Nothing OrElse _view Is Nothing Then Return
        _lblSummary.Text = _trace.Summary(_view, _canvas.ClientSize.Width)
    End Sub

    Private Sub Redraw()
        ShowSummary()
        _canvas.Invalidate()
    End Sub

    Private Sub Zoom(x As Double, factor As Double)
        If _view Is Nothing Then Return
        _view.ZoomAt(x, factor, _canvas.ClientSize.Width)
        Redraw()
    End Sub

    Private Sub PanBy(pixels As Double)
        If _view Is Nothing Then Return
        _view.Pan(pixels, _canvas.ClientSize.Width)
        Redraw()
    End Sub

    Private Sub OnCanvasMouseDown(sender As Object, e As MouseEventArgs)
        If e.Button <> MouseButtons.Left OrElse _view Is Nothing Then Return
        _dragging = True
        _dragMoved = False
        _dragX = e.X
    End Sub

    Private Sub OnCanvasMouseMove(sender As Object, e As MouseEventArgs)
        If Not _dragging OrElse _view Is Nothing Then Return
        Dim dx As Integer = e.X - _dragX
        If Not _dragMoved AndAlso Math.Abs(dx) < 4 Then Return
        _dragMoved = True
        _dragX = e.X
        PanBy(-dx)
    End Sub

    Private Sub OnCanvasMouseUp(sender As Object, e As MouseEventArgs)
        If Not _dragging Then Return
        _dragging = False
        If _dragMoved OrElse _view Is Nothing Then Return
        ' A plain click: say what is under it.
        Dim frame As Double = _view.FrameAt(e.X)
        _picked = WaveView.SpanAt(_spans, frame)
        _lblInfo.Text = If(_picked Is Nothing, UiText.T("dlg.wave.nospan", _trace.TimeText(frame, _trace.ViewDecimals(_view, _canvas.ClientSize.Width))), _trace.DescribeSpan(_picked))
        _canvas.Invalidate()
    End Sub

    Private Sub OnCanvasDoubleClick(sender As Object, e As MouseEventArgs)
        If _view Is Nothing Then Return
        Dim span As WaveSpan = WaveView.SpanAt(_spans, _view.FrameAt(e.X))
        If span Is Nothing Then Return
        _picked = span
        _lblInfo.Text = _trace.DescribeSpan(span)
        _view.ShowRange(span.StartFrame, span.EndFrame, _canvas.ClientSize.Width)
        Redraw()
    End Sub

    Protected Overrides Sub OnKeyDown(e As KeyEventArgs)
        MyBase.OnKeyDown(e)
        If _view Is Nothing Then Return
        Select Case e.KeyCode
            Case Keys.Add, Keys.Oemplus : Zoom(_canvas.ClientSize.Width / 2.0, 2.0) : e.Handled = True
            Case Keys.Subtract, Keys.OemMinus : Zoom(_canvas.ClientSize.Width / 2.0, 0.5) : e.Handled = True
        End Select
    End Sub

    ''' <summary>
    ''' Left, Right and Home. Windows Forms hands the arrow keys to whichever button has the focus (to step to
    ''' the next button) before KeyDown is raised, so they are taken here, ahead of that.
    ''' </summary>
    Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
        If _view IsNot Nothing Then
            Select Case keyData
                Case Keys.Left : PanBy(-_canvas.ClientSize.Width * 0.2) : Return True
                Case Keys.Right : PanBy(_canvas.ClientSize.Width * 0.2) : Return True
                Case Keys.Home : _view.ShowAll(_canvas.ClientSize.Width) : Redraw() : Return True
            End Select
        End If
        Return MyBase.ProcessCmdKey(msg, keyData)
    End Function

    ''' <summary>"no program" on the grey strip between pixels lo and hi, when the stretch is wide enough to hold it.</summary>
    Private Sub DrawGapLabel(g As Graphics, lo As Integer, hi As Integer)
        If hi - lo < 90 Then Return
        TextRenderer.DrawText(g, UiText.T("dlg.wave.gap"), Font, New Rectangle(lo + 3, 0, hi - lo - 6, LabelHeight), GapText, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine)
    End Sub

    Private Sub OnCanvasPaint(sender As Object, e As PaintEventArgs)
        Dim g As Graphics = e.Graphics
        Dim w As Integer = _canvas.ClientSize.Width
        Dim h As Integer = _canvas.ClientSize.Height
        If _trace Is Nothing OrElse _view Is Nothing OrElse w < 2 OrElse h < ScaleHeight + LabelHeight + 10 Then Return

        Dim top As Integer = LabelHeight
        Dim traceHeight As Integer = h - ScaleHeight - top
        Dim middle As Integer = top + traceHeight \ 2

        ' The strip of names along the top, and which colour each column of the trace gets. A program is its
        ' track's colour, name and trace alike; tape outside any program is grey and says so where there is room.
        If _inks.Length <> w Then ReDim _inks(w - 1)
        For x As Integer = 0 To w - 1
            _inks(x) = -1
        Next
        Using b As New SolidBrush(GapBack)
            g.FillRectangle(b, 0, 0, w, LabelHeight)
        End Using
        Dim tapeStart As Integer = CInt(Math.Max(0.0, Math.Min(CDbl(w), Math.Ceiling(_view.PixelOf(0)))))
        Dim tapeEnd As Integer = CInt(Math.Max(0.0, Math.Min(CDbl(w), Math.Floor(_view.PixelOf(_trace.FrameCount)))))
        Dim gapFrom As Integer = tapeStart
        Dim pickedLeft As Integer = -1, pickedRight As Integer = -1
        For i As Integer = 0 To _spans.Count - 1
            Dim span As WaveSpan = _spans(i)
            Dim x1 As Double = _view.PixelOf(span.StartFrame)
            Dim x2 As Double = _view.PixelOf(span.EndFrame)
            If x2 < 0 OrElse x1 > w Then Continue For
            Dim left As Integer = CInt(Math.Max(0.0, Math.Floor(x1)))
            Dim right As Integer = CInt(Math.Min(CDbl(w), Math.Ceiling(x2)))
            If right <= left Then right = Math.Min(w, left + 1)
            Dim idx As Integer = If(span.Track > 0, span.Track - 1, i) Mod BandColors.Length
            DrawGapLabel(g, gapFrom, left)
            gapFrom = Math.Max(gapFrom, right)
            Using b As New SolidBrush(BandColors(idx))
                g.FillRectangle(b, left, 0, right - left, LabelHeight)
            End Using
            For x As Integer = left To right - 1
                _inks(x) = idx
            Next
            If span Is _picked Then
                pickedLeft = left : pickedRight = right
            End If
            If right - left > 24 Then
                Dim box As New Rectangle(left + 3, 0, right - left - 6, LabelHeight)
                TextRenderer.DrawText(g, span.Label, Font, box, If(span.BadBits > 0, Color.Firebrick, Color.Black), TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine)
            End If
        Next
        DrawGapLabel(g, gapFrom, tapeEnd)

        ' The silence line, then the trace, drawn to the height of the loudest sample.
        Using p As New Pen(SystemColors.ControlDark)
            g.DrawLine(p, 0, middle, w, middle)
        End Using
        If _lows.Length <> w Then
            ReDim _lows(w - 1)
            ReDim _highs(w - 1)
        End If
        _trace.Envelope(_view.FirstFrame, _view.FramesPerPixel, w, _lows, _highs)
        Dim gain As Single = (traceHeight / 2.0F - 2.0F) / Math.Max(_trace.Peak, 0.001F)
        Dim pens(TraceColors.Length) As Pen
        Try
            For k As Integer = 0 To TraceColors.Length - 1
                pens(k) = New Pen(TraceColors(k))
            Next
            pens(TraceColors.Length) = New Pen(GapInk)
            For x As Integer = 0 To w - 1
                If Single.IsNaN(_lows(x)) Then Continue For
                Dim y1 As Integer = middle - CInt(_highs(x) * gain)
                Dim y2 As Integer = middle - CInt(_lows(x) * gain)
                If y2 = y1 Then y2 = y1 + 1
                g.DrawLine(pens(If(_inks(x) < 0, TraceColors.Length, _inks(x))), x, y1, x, y2)
            Next
        Finally
            For Each p In pens
                If p IsNot Nothing Then p.Dispose()
            Next
        End Try
        ' Each bit trs80-tool could not read: a red mark at the top and the bottom of the trace.
        Using p As New Pen(Color.Firebrick, 2.0F)
            For Each span In _spans
                For Each b In span.BadBitPlaces
                    If b Is Nothing Then Continue For
                    Dim bx As Double = _view.PixelOf(b.Frame)
                    If bx < 0 OrElse bx >= w Then Continue For
                    Dim x As Integer = CInt(Math.Floor(bx))
                    g.DrawLine(p, x, top + 1, x, top + 9)
                    g.DrawLine(p, x, h - ScaleHeight - 10, x, h - ScaleHeight - 2)
                Next
            Next
        End Using
        ' The program that was clicked: a frame round all of it, over the trace so it shows.
        If pickedLeft >= 0 Then
            Using p As New Pen(Color.FromArgb(40, 40, 40), 2.0F)
                g.DrawRectangle(p, pickedLeft, 1, Math.Max(1, pickedRight - pickedLeft - 1), h - ScaleHeight - 2)
            End Using
        End If

        ' The time scale.
        Dim stepSeconds As Double = _trace.TickSeconds(_view.FramesPerPixel, 90)
        Dim stepFrames As Double = stepSeconds * _trace.SampleRate
        Using p As New Pen(SystemColors.ControlDarkDark)
            g.DrawLine(p, 0, h - ScaleHeight, w, h - ScaleHeight)
            Dim n As Long = CLng(Math.Floor(_view.FirstFrame / stepFrames))
            Do
                Dim x As Integer = CInt(Math.Round(_view.PixelOf(n * stepFrames)))
                If x > w Then Exit Do
                If x >= 0 Then
                    g.DrawLine(p, x, h - ScaleHeight, x, h - ScaleHeight + 4)
                    TextRenderer.DrawText(g, WavTrace.TickText(n * stepSeconds, stepSeconds), Font, New Point(x + 2, h - ScaleHeight + 3), SystemColors.ControlText, TextFormatFlags.NoPrefix)
                End If
                n += 1
            Loop
        End Using
    End Sub
End Class
