' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  WaveformForm.vb — Disk → Waveform in the Eto.Forms program, for an open WAV
'  cassette: the recording drawn as a trace, a coloured band over each program
'  trs80-tool found in it (the copies of one program share a colour) and a time
'  scale underneath. The wheel zooms, dragging moves, a click on a band says
'  which program it is, a double click fills the window with it. The samples
'  are read by Core\WavTrace.vb; the bands are trs80-tool's own frames.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.IO
Imports System.Threading.Tasks
Imports Eto.Drawing
Imports Eto.Forms

Public Class WaveformForm
    Inherits ToolWindow

    Private ReadOnly _disk As DiskImage
    Private _trace As WavTrace = Nothing
    Private _view As WaveView = Nothing
    Private _spans As New List(Of WaveSpan)
    Private _picked As WaveSpan = Nothing
    Private _lows As Single() = Array.Empty(Of Single)()
    Private _highs As Single() = Array.Empty(Of Single)()
    Private _closed As Boolean

    Private _dragging As Boolean
    Private _dragMoved As Boolean
    Private _dragX As Single

    Private ReadOnly _canvas As New Drawable With {.BackgroundColor = Colors.White, .Size = New Size(960, 320)}
    Private ReadOnly _lblSummary As New Label With {.Text = UiText.T("dlg.wave.reading"), .Wrap = WrapMode.Word}
    Private ReadOnly _lblInfo As New Label With {.Text = " ", .Wrap = WrapMode.Word}
    Private ReadOnly _btnIn As New Button With {.Text = UiText.T("btn.wave.zoomin")}
    Private ReadOnly _btnOut As New Button With {.Text = UiText.T("btn.wave.zoomout")}
    Private ReadOnly _btnAll As New Button With {.Text = UiText.T("btn.wave.all")}
    Private ReadOnly _btnLeft As New Button With {.Text = "<"}
    Private ReadOnly _btnRight As New Button With {.Text = ">"}
    Private ReadOnly _font As Font = SystemFonts.Default()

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
        _disk = disk
        Title = UiText.T("dlg.wave.title", Path.GetFileName(disk.Path))
        ClientSize = New Size(1000, 460)
        MinimumSize = New Size(560, 300)
        Padding = New Padding(Ui.Margin)

        AddHandler _btnIn.Click, Sub() Zoom(CanvasWidth() / 2.0, 2.0)
        AddHandler _btnOut.Click, Sub() Zoom(CanvasWidth() / 2.0, 0.5)
        AddHandler _btnAll.Click, Sub()
                                      If _view Is Nothing Then Return
                                      _view.ShowAll(CanvasWidth())
                                      Redraw()
                                  End Sub
        AddHandler _btnLeft.Click, Sub() PanBy(-CanvasWidth() * 0.8)
        AddHandler _btnRight.Click, Sub() PanBy(CanvasWidth() * 0.8)
        AddHandler _canvas.Paint, AddressOf OnCanvasPaint
        AddHandler _canvas.SizeChanged, Sub()
                                            If _view IsNot Nothing Then _view.Clamp(CanvasWidth())
                                            ShowSummary()
                                            _canvas.Invalidate()
                                        End Sub
        AddHandler _canvas.MouseWheel, Sub(s, e)
                                           Zoom(e.Location.X, If(e.Delta.Height > 0, 1.5, 1 / 1.5))
                                           e.Handled = True
                                       End Sub
        AddHandler _canvas.MouseDown, AddressOf OnCanvasMouseDown
        AddHandler _canvas.MouseMove, AddressOf OnCanvasMouseMove
        AddHandler _canvas.MouseUp, AddressOf OnCanvasMouseUp
        AddHandler _canvas.MouseDoubleClick, AddressOf OnCanvasDoubleClick
        AddHandler Closed, Sub() _closed = True
        SetButtons(False)

        Content = Ui.Down(_canvas,
                          _lblSummary,
                          _canvas,
                          _lblInfo,
                          Ui.Across(_btnIn, _btnOut, _btnAll, _btnLeft, _btnRight, Nothing, Ui.Btn(UiText.T("btn.close"), Sub() Close())))
    End Sub

    Private Function CanvasWidth() As Integer
        Return Math.Max(1, _canvas.Width)
    End Function

    Private Sub SetButtons(enabled As Boolean)
        For Each b In New Button() {_btnIn, _btnOut, _btnAll, _btnLeft, _btnRight}
            b.Enabled = enabled
        Next
    End Sub

    Protected Overrides Async Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        Try
            Dim wavPath As String = _disk.Path
            Dim problem As String() = {""}
            Dim trace As WavTrace = Await Task.Run(Function() As WavTrace
                                                       Dim why As String = ""
                                                       Dim t As WavTrace = WavTrace.Load(wavPath, why)
                                                       problem(0) = why
                                                       Return t
                                                   End Function)
            If _closed Then Return
            If trace Is Nothing Then
                _lblSummary.Text = UiText.T("dlg.wave.failed", problem(0))
                Return
            End If
            _trace = trace
            _spans = WavTrace.SpansOf(_disk)
            _view = New WaveView(trace.FrameCount)
            _view.ShowAll(CanvasWidth())
            _lblInfo.Text = UiText.T("dlg.wave.hint")
            SetButtons(True)
            Redraw()
        Catch ex As Exception
            _lblSummary.Text = UiText.T("dlg.wave.failed", ex.Message)
        End Try
    End Sub

    Private Sub ShowSummary()
        If _trace Is Nothing OrElse _view Is Nothing Then Return
        _lblSummary.Text = _trace.Summary(_view, CanvasWidth())
    End Sub

    Private Sub Redraw()
        ShowSummary()
        _canvas.Invalidate()
    End Sub

    Private Sub Zoom(x As Double, factor As Double)
        If _view Is Nothing Then Return
        _view.ZoomAt(x, factor, CanvasWidth())
        Redraw()
    End Sub

    Private Sub PanBy(pixels As Double)
        If _view Is Nothing Then Return
        _view.Pan(pixels, CanvasWidth())
        Redraw()
    End Sub

    Private Sub OnCanvasMouseDown(sender As Object, e As MouseEventArgs)
        If e.Buttons <> MouseButtons.Primary OrElse _view Is Nothing Then Return
        _dragging = True
        _dragMoved = False
        _dragX = e.Location.X
    End Sub

    Private Sub OnCanvasMouseMove(sender As Object, e As MouseEventArgs)
        If Not _dragging OrElse _view Is Nothing Then Return
        Dim dx As Single = e.Location.X - _dragX
        If Not _dragMoved AndAlso Math.Abs(dx) < 4 Then Return
        _dragMoved = True
        _dragX = e.Location.X
        PanBy(-dx)
    End Sub

    Private Sub OnCanvasMouseUp(sender As Object, e As MouseEventArgs)
        If Not _dragging Then Return
        _dragging = False
        If _dragMoved OrElse _view Is Nothing Then Return
        ' A plain click: say what is under it.
        Dim frame As Double = _view.FrameAt(e.Location.X)
        _picked = WaveView.SpanAt(_spans, frame)
        _lblInfo.Text = If(_picked Is Nothing, UiText.T("dlg.wave.nospan", _trace.TimeText(frame, _trace.ViewDecimals(_view, CanvasWidth()))), _trace.DescribeSpan(_picked))
        _canvas.Invalidate()
    End Sub

    Private Sub OnCanvasDoubleClick(sender As Object, e As MouseEventArgs)
        If _view Is Nothing Then Return
        Dim span As WaveSpan = WaveView.SpanAt(_spans, _view.FrameAt(e.Location.X))
        If span Is Nothing Then Return
        _dragging = False
        _picked = span
        _lblInfo.Text = _trace.DescribeSpan(span)
        _view.ShowRange(span.StartFrame, span.EndFrame, CanvasWidth())
        Redraw()
    End Sub

    ''' <summary>"no program" on the grey strip between pixels lo and hi, when the stretch is wide enough to hold it.</summary>
    Private Sub DrawGapLabel(g As Graphics, lo As Integer, hi As Integer)
        If hi - lo < 90 Then Return
        g.SetClip(New RectangleF(lo + 3, 0, hi - lo - 6, LabelHeight))
        g.DrawText(_font, GapText, lo + 3, 3, UiText.T("dlg.wave.gap"))
        g.ResetClip()
    End Sub

    Private Sub OnCanvasPaint(sender As Object, e As PaintEventArgs)
        Dim g As Graphics = e.Graphics
        Dim w As Integer = _canvas.Width
        Dim h As Integer = _canvas.Height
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
        g.FillRectangle(GapBack, 0, 0, w, LabelHeight)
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
            g.FillRectangle(BandColors(idx), left, 0, right - left, LabelHeight)
            For x As Integer = left To right - 1
                _inks(x) = idx
            Next
            If span Is _picked Then
                pickedLeft = left : pickedRight = right
            End If
            If right - left > 24 Then
                g.SetClip(New RectangleF(left + 3, 0, right - left - 6, LabelHeight))
                g.DrawText(_font, If(span.BadBits > 0, Colors.Firebrick, Colors.Black), left + 3, 3, span.Label)
                g.ResetClip()
            End If
        Next
        DrawGapLabel(g, gapFrom, tapeEnd)

        ' The silence line, then the trace, drawn to the height of the loudest sample.
        g.DrawLine(Colors.Silver, 0, middle, w, middle)
        If _lows.Length <> w Then
            ReDim _lows(w - 1)
            ReDim _highs(w - 1)
        End If
        _trace.Envelope(_view.FirstFrame, _view.FramesPerPixel, w, _lows, _highs)
        Dim gain As Single = (traceHeight / 2.0F - 2.0F) / Math.Max(_trace.Peak, 0.001F)
        For x As Integer = 0 To w - 1
            If Single.IsNaN(_lows(x)) Then Continue For
            Dim y1 As Integer = middle - CInt(_highs(x) * gain)
            Dim y2 As Integer = middle - CInt(_lows(x) * gain)
            If y2 = y1 Then y2 = y1 + 1
            g.DrawLine(If(_inks(x) < 0, GapInk, TraceColors(_inks(x))), x, y1, x, y2)
        Next
        ' Each bit trs80-tool could not read: a red mark at the top and the bottom of the trace.
        Dim badPen As New Pen(Colors.Firebrick, 2.0F)
        For Each span In _spans
            For Each b In span.BadBitPlaces
                If b Is Nothing Then Continue For
                Dim bx As Double = _view.PixelOf(b.Frame)
                If bx < 0 OrElse bx >= w Then Continue For
                Dim x As Integer = CInt(Math.Floor(bx))
                g.DrawLine(badPen, x, top + 1, x, top + 9)
                g.DrawLine(badPen, x, h - ScaleHeight - 10, x, h - ScaleHeight - 2)
            Next
        Next
        ' The program that was clicked: a frame round all of it, over the trace so it shows.
        If pickedLeft >= 0 Then
            g.DrawRectangle(New Pen(Color.FromArgb(40, 40, 40), 2.0F), pickedLeft, 1, Math.Max(1, pickedRight - pickedLeft - 1), h - ScaleHeight - 2)
        End If

        ' The time scale.
        Dim stepSeconds As Double = _trace.TickSeconds(_view.FramesPerPixel, 90)
        Dim stepFrames As Double = stepSeconds * _trace.SampleRate
        g.DrawLine(Colors.Gray, 0, h - ScaleHeight, w, h - ScaleHeight)
        Dim n As Long = CLng(Math.Floor(_view.FirstFrame / stepFrames))
        Do
            Dim x As Integer = CInt(Math.Round(_view.PixelOf(n * stepFrames)))
            If x > w Then Exit Do
            If x >= 0 Then
                g.DrawLine(Colors.Gray, x, h - ScaleHeight, x, h - ScaleHeight + 4)
                g.DrawText(_font, Colors.Black, x + 2, h - ScaleHeight + 2, WavTrace.TickText(n * stepSeconds, stepSeconds))
            End If
            n += 1
        Loop
    End Sub
End Class
