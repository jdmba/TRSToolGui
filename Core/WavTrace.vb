' TRSToolGui — the sound of a WAV cassette recording, read for drawing.
' Copyright (c) 2026 Ira Goldklang and Claude AI. MIT license (see Help\License.txt).
'
' trs80-tool decodes a WAV and says where each program starts and ends in it (startFrame, endFrame, sampleRate
' in "dir --json", 5.15.0). Nothing here decodes anything: WavTrace reads the recording's samples so a window
' can draw them, WaveSpan pairs a program of the open cassette with its frames, and WaveView keeps the part of
' the recording a window shows (zoom and position) so the Windows and the Eto windows share one piece of
' arithmetic. Only 8 and 16 bit PCM is read, and of a stereo file the first channel: that is what trs80-tool
' itself decodes.

Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO

''' <summary>One program of the cassette and the audio frames it runs from and to.</summary>
Public Class WaveSpan
    Public Property File As DiskFile
    Public Property StartFrame As Long
    Public Property EndFrame As Long
    ''' <summary>The track from 1 (0 when trs80-tool gave none): spans of one track are copies of one program and share a colour.</summary>
    Public Property Track As Integer
    Public Property BadBits As Integer
    ''' <summary>Where each unreadable bit is, when trs80-tool says (5.16.0); empty otherwise.</summary>
    Public Property BadBitPlaces As List(Of Trs80Tool.CassetteBadBitJson) = New List(Of Trs80Tool.CassetteBadBitJson)
    Public Property Label As String = ""
End Class

''' <summary>The samples of a WAV file's first channel, and the low and high of any stretch of them.</summary>
Public Class WavTrace
    Private _samples As Short() = Array.Empty(Of Short)()

    Public Property SampleRate As Integer
    Public Property BitsPerSample As Integer
    Public Property Channels As Integer
    ''' <summary>The loudest sample of the recording as 0 to 1, so a quiet tape can be drawn at full height.</summary>
    Public Property Peak As Single

    Public ReadOnly Property FrameCount As Long
        Get
            Return _samples.LongLength
        End Get
    End Property

    ''' <summary>
    ''' Read a WAV file. Returns Nothing with the reason (already in the language in force) in problem when the
    ''' file is not RIFF/WAVE, holds no sound, or is not 8 or 16 bit PCM.
    ''' </summary>
    Public Shared Function Load(path As String, ByRef problem As String) As WavTrace
        problem = ""
        Try
            Using fs As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                Dim head(11) As Byte
                If ReadFully(fs, head, 12) < 12 OrElse head(0) <> &H52 OrElse head(1) <> &H49 OrElse head(2) <> &H46 OrElse head(3) <> &H46 OrElse
                   head(8) <> &H57 OrElse head(9) <> &H41 OrElse head(10) <> &H56 OrElse head(11) <> &H45 Then
                    problem = UiText.T("dlg.wave.notwav")
                    Return Nothing
                End If
                Dim t As New WavTrace()
                Dim format As Integer = 0
                Dim haveFormat As Boolean = False
                Dim chunk(7) As Byte
                While ReadFully(fs, chunk, 8) = 8
                    Dim id As String = ChrW(chunk(0)) & ChrW(chunk(1)) & ChrW(chunk(2)) & ChrW(chunk(3))
                    Dim size As Long = BitConverter.ToUInt32(chunk, 4)
                    Dim nextChunk As Long = fs.Position + size + (size And 1L)
                    If id = "fmt " Then
                        Dim f(CInt(Math.Min(size, 40L)) - 1) As Byte
                        If f.Length < 16 OrElse ReadFully(fs, f, f.Length) < f.Length Then Exit While
                        format = BitConverter.ToUInt16(f, 0)
                        t.Channels = BitConverter.ToUInt16(f, 2)
                        t.SampleRate = BitConverter.ToInt32(f, 4)
                        t.BitsPerSample = BitConverter.ToUInt16(f, 14)
                        ' WAVE_FORMAT_EXTENSIBLE keeps the real format in the first two bytes of its sub-format.
                        If format = &HFFFE AndAlso f.Length >= 26 Then format = BitConverter.ToUInt16(f, 24)
                        haveFormat = True
                    ElseIf id = "data" Then
                        If Not haveFormat OrElse format <> 1 OrElse t.Channels < 1 OrElse t.SampleRate < 1 OrElse (t.BitsPerSample <> 8 AndAlso t.BitsPerSample <> 16) Then
                            problem = UiText.T("dlg.wave.notpcm")
                            Return Nothing
                        End If
                        ' A recorder that was stopped by hand can leave a size longer than the file: take what is there.
                        size = Math.Min(size, fs.Length - fs.Position)
                        t.ReadSamples(fs, size)
                        If t.FrameCount = 0 Then
                            problem = UiText.T("dlg.wave.empty")
                            Return Nothing
                        End If
                        Return t
                    End If
                    If nextChunk > fs.Length Then Exit While
                    fs.Position = nextChunk
                End While
                problem = UiText.T("dlg.wave.empty")
                Return Nothing
            End Using
        Catch ex As Exception
            problem = ex.Message
            Return Nothing
        End Try
    End Function

    Private Shared Function ReadFully(fs As Stream, buffer As Byte(), count As Integer) As Integer
        Dim got As Integer = 0
        While got < count
            Dim n As Integer = fs.Read(buffer, got, count - got)
            If n <= 0 Then Exit While
            got += n
        End While
        Return got
    End Function

    Private Sub ReadSamples(fs As Stream, dataBytes As Long)
        Dim bytesPerSample As Integer = BitsPerSample \ 8
        Dim frameBytes As Integer = bytesPerSample * Channels
        Dim frames As Long = dataBytes \ frameBytes
        If frames > Integer.MaxValue - 64 Then frames = Integer.MaxValue - 64
        Dim samples(CInt(frames) - 1) As Short
        Dim framesPerRead As Integer = Math.Max(1, (1 << 20) \ frameBytes)
        Dim buffer(framesPerRead * frameBytes - 1) As Byte
        Dim done As Long = 0
        While done < frames
            Dim want As Integer = CInt(Math.Min(CLng(framesPerRead), frames - done)) * frameBytes
            Dim got As Integer = ReadFully(fs, buffer, want)
            Dim gotFrames As Integer = got \ frameBytes
            If gotFrames = 0 Then Exit While
            Dim pos As Integer = 0
            For i As Integer = 0 To gotFrames - 1
                If bytesPerSample = 1 Then
                    ' 8 bit PCM is unsigned around 128.
                    samples(CInt(done) + i) = CShort((CInt(buffer(pos)) - 128) * 256)
                Else
                    samples(CInt(done) + i) = BitConverter.ToInt16(buffer, pos)
                End If
                pos += frameBytes
            Next
            done += gotFrames
            If got < want Then Exit While
        End While
        If done < frames Then ReDim Preserve samples(CInt(done) - 1)
        Dim loudest As Integer = 0
        For Each v As Short In samples
            Dim a As Integer = Math.Abs(CInt(v))
            If a > loudest Then loudest = a
        Next
        Peak = loudest / 32768.0F
        _samples = samples
    End Sub

    ''' <summary>
    ''' The lowest and highest sample under each of count columns, as -1 to 1, for a drawing that starts at
    ''' firstFrame and gives each column framesPerColumn frames. Each column also reaches the sample before it,
    ''' so the trace is one unbroken line however far it is zoomed in. A column past either end of the recording
    ''' gets NaN in both.
    ''' </summary>
    Public Sub Envelope(firstFrame As Double, framesPerColumn As Double, count As Integer, lows As Single(), highs As Single())
        Dim total As Long = _samples.LongLength
        For c As Integer = 0 To count - 1
            Dim a As Long = CLng(Math.Floor(firstFrame + c * framesPerColumn))
            Dim b As Long = CLng(Math.Floor(firstFrame + (c + 1) * framesPerColumn))
            If b <= a Then b = a + 1
            If b <= 0 OrElse a >= total Then
                lows(c) = Single.NaN
                highs(c) = Single.NaN
                Continue For
            End If
            If a > 0 Then a -= 1
            If a < 0 Then a = 0
            If b > total Then b = total
            Dim lo As Short = Short.MaxValue
            Dim hi As Short = Short.MinValue
            For i As Long = a To b - 1
                Dim v As Short = _samples(CInt(i))
                If v < lo Then lo = v
                If v > hi Then hi = v
            Next
            lows(c) = lo / 32768.0F
            highs(c) = hi / 32768.0F
        Next
    End Sub

    ''' <summary>The programs of an open cassette that trs80-tool placed in the recording, in the order they play.</summary>
    Public Shared Function SpansOf(disk As DiskImage) As List(Of WaveSpan)
        Dim spans As New List(Of WaveSpan)
        If disk Is Nothing Then Return spans
        For Each f In disk.AllFiles
            If Not f.CassetteStartFrame.HasValue OrElse Not f.CassetteEndFrame.HasValue Then Continue For
            If f.CassetteEndFrame.Value <= f.CassetteStartFrame.Value Then Continue For
            spans.Add(New WaveSpan With {.File = f, .StartFrame = f.CassetteStartFrame.Value, .EndFrame = f.CassetteEndFrame.Value,
                                         .Track = If(f.CassetteTrack, 0), .BadBits = If(f.CassetteBadBits, 0),
                                         .BadBitPlaces = If(f.CassetteBadBitPlaces, New List(Of Trs80Tool.CassetteBadBitJson)),
                                         .Label = If(f.TrsName.Length > 0, f.TrsName, f.FullName)})
        Next
        spans.Sort(Function(x, y) x.StartFrame.CompareTo(y.StartFrame))
        Return spans
    End Function

    ''' <summary>A place in the recording as minutes, seconds and tenths: 1:05.3.</summary>
    Public Function TimeText(frame As Double) As String
        Return TimeText(frame, 1)
    End Function

    ''' <summary>A place in the recording as minutes and seconds to decimals places (1 to 5): 1:05.3, 1:05.3072. Cut, not rounded.</summary>
    Public Function TimeText(frame As Double, decimals As Integer) As String
        If SampleRate <= 0 Then Return ""
        decimals = Math.Max(1, Math.Min(5, decimals))
        Dim scale As Long = CLng(Math.Pow(10, decimals))
        ' A whisker is added before cutting so a frame that falls exactly on a mark is not shown one unit short.
        Dim units As Long = CLng(Math.Floor(Math.Max(0.0, frame) * scale / SampleRate + 0.000001))
        Dim whole As Long = units \ scale
        Return (whole \ 60).ToString(CultureInfo.InvariantCulture) & ":" & (whole Mod 60).ToString("00", CultureInfo.InvariantCulture) & "." &
               (units Mod scale).ToString(New String("0"c, decimals), CultureInfo.InvariantCulture)
    End Function

    ''' <summary>
    ''' How many decimal places a time needs at the zoom in force so the two ends of the window, and two clicks
    ''' a few pixels apart, read differently: tenths for the whole tape, down to 1/100,000 s at single samples.
    ''' </summary>
    Public Function ViewDecimals(view As WaveView, width As Integer) As Integer
        If SampleRate <= 0 OrElse view Is Nothing Then Return 1
        Dim onScreen As Double = view.FramesPerPixel * Math.Max(1, width) / SampleRate
        If onScreen <= 0 Then Return 1
        Dim d As Integer = CInt(Math.Ceiling(-Math.Log10(onScreen / 100.0) - 0.000001))
        Return Math.Max(1, Math.Min(5, d))
    End Function

    ''' <summary>
    ''' The gap in seconds between the marks of the time scale: the smallest round step that leaves at least
    ''' minPixels between two marks at the zoom in force.
    ''' </summary>
    Public Function TickSeconds(framesPerPixel As Double, minPixels As Integer) As Double
        Dim steps As Double() = {0.0001, 0.0002, 0.0005, 0.001, 0.002, 0.005, 0.01, 0.02, 0.05, 0.1, 0.2, 0.5, 1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 1800, 3600}
        If SampleRate <= 0 Then Return 1
        Dim needed As Double = framesPerPixel * minPixels / SampleRate
        For Each s In steps
            If s >= needed Then Return s
        Next
        Return steps(steps.Length - 1)
    End Function

    ''' <summary>The text of a mark of the time scale: 1:05 for whole seconds, 1:05.25 and finer when the step is.</summary>
    Public Shared Function TickText(seconds As Double, stepSeconds As Double) As String
        Dim decimals As Integer = 0
        If stepSeconds < 1 Then decimals = CInt(Math.Ceiling(-Math.Log10(stepSeconds) - 0.000001))
        Dim scale As Double = Math.Pow(10, decimals)
        Dim units As Long = CLng(Math.Round(seconds * scale))
        Dim whole As Long = CLng(Math.Floor(units / scale))
        Dim text As String = (whole \ 60).ToString(CultureInfo.InvariantCulture) & ":" & (whole Mod 60).ToString("00", CultureInfo.InvariantCulture)
        If decimals > 0 Then text &= "." & (units - CLng(whole * scale)).ToString(New String("0"c, decimals), CultureInfo.InvariantCulture)
        Return text
    End Function

    ''' <summary>How many unreadable bits the line for a clicked program names one by one.</summary>
    Public Const MaxBadBitsNamed As Integer = 4

    ''' <summary>The line shown for a program that was clicked: its name, where it runs from and to, and what the file list says of it.</summary>
    Public Function DescribeSpan(span As WaveSpan) As String
        Dim s As String = UiText.T("dlg.wave.span", span.Label, TimeText(span.StartFrame), TimeText(span.EndFrame), span.File.CassetteText)
        If span.BadBits > 0 Then s &= UiText.T("dlg.wave.badbits", span.BadBits.ToString(CultureInfo.InvariantCulture))
        ' Where the first few are: the time in the recording, and the byte of the program each one falls in.
        If span.BadBitPlaces.Count > 0 Then
            Dim shown As Integer = Math.Min(MaxBadBitsNamed, span.BadBitPlaces.Count)
            Dim parts As New List(Of String)
            For i As Integer = 0 To shown - 1
                Dim b As Trs80Tool.CassetteBadBitJson = span.BadBitPlaces(i)
                If b Is Nothing Then Continue For
                If b.Offset.HasValue Then
                    parts.Add(UiText.T("dlg.wave.bit.byte", TimeText(b.Frame, 3), b.Offset.Value.ToString("X4", CultureInfo.InvariantCulture)))
                Else
                    parts.Add(UiText.T("dlg.wave.bit.leader", TimeText(b.Frame, 3)))
                End If
            Next
            s &= ": " & String.Join(", ", parts)
            If span.BadBitPlaces.Count > shown Then s &= UiText.T("dlg.wave.bit.more", (span.BadBitPlaces.Count - shown).ToString(CultureInfo.InvariantCulture))
        End If
        Return s
    End Function

    ''' <summary>The line under the drawing: what the recording is and which part of it is on screen.</summary>
    Public Function Summary(view As WaveView, width As Integer) As String
        Dim places As Integer = ViewDecimals(view, width)
        Return UiText.T("dlg.wave.summary", SampleRate.ToString("N0", CultureInfo.InvariantCulture), BitsPerSample.ToString(CultureInfo.InvariantCulture),
                        Channels.ToString(CultureInfo.InvariantCulture), TimeText(FrameCount), TimeText(view.FirstFrame, places), TimeText(Math.Min(CDbl(FrameCount), view.FirstFrame + view.FramesPerPixel * width), places))
    End Function
End Class

''' <summary>Which part of a recording a window shows: the frame at its left edge and how many frames one pixel covers.</summary>
Public Class WaveView
    Private ReadOnly _frames As Long

    Public Property FirstFrame As Double
    Public Property FramesPerPixel As Double = 1.0

    ''' <summary>The closest zoom: one sample every four pixels.</summary>
    Private Const MinFramesPerPixel As Double = 0.25

    Public Sub New(frameCount As Long)
        _frames = Math.Max(1L, frameCount)
    End Sub

    ''' <summary>The whole recording across width pixels.</summary>
    Public Sub ShowAll(width As Integer)
        FramesPerPixel = Math.Max(MinFramesPerPixel, _frames / CDbl(Math.Max(1, width)))
        FirstFrame = 0
    End Sub

    ''' <summary>Frames from first to last across width pixels, with a little room either side.</summary>
    Public Sub ShowRange(first As Long, last As Long, width As Integer)
        Dim length As Double = Math.Max(1.0, last - first)
        Dim room As Double = length * 0.05
        FramesPerPixel = (length + 2 * room) / Math.Max(1, width)
        FirstFrame = first - room
        Clamp(width)
    End Sub

    ''' <summary>Zoom by factor (above 1 is closer) keeping the frame under pixel x where it is.</summary>
    Public Sub ZoomAt(x As Double, factor As Double, width As Integer)
        Dim anchor As Double = FirstFrame + x * FramesPerPixel
        FramesPerPixel /= factor
        Clamp(width)
        FirstFrame = anchor - x * FramesPerPixel
        Clamp(width)
    End Sub

    ''' <summary>Move the drawing by pixels (positive shows later sound).</summary>
    Public Sub Pan(pixels As Double, width As Integer)
        FirstFrame += pixels * FramesPerPixel
        Clamp(width)
    End Sub

    ''' <summary>The frame under pixel x.</summary>
    Public Function FrameAt(x As Double) As Double
        Return FirstFrame + x * FramesPerPixel
    End Function

    ''' <summary>The pixel a frame is drawn at (it can be off either side).</summary>
    Public Function PixelOf(frame As Double) As Double
        Return (frame - FirstFrame) / FramesPerPixel
    End Function

    ''' <summary>Keep the zoom between the whole recording and the closest zoom, and the drawing inside the recording.</summary>
    Public Sub Clamp(width As Integer)
        Dim w As Integer = Math.Max(1, width)
        Dim widest As Double = Math.Max(MinFramesPerPixel, _frames / CDbl(w))
        If FramesPerPixel > widest Then FramesPerPixel = widest
        If FramesPerPixel < MinFramesPerPixel Then FramesPerPixel = MinFramesPerPixel
        Dim lastStart As Double = Math.Max(0.0, _frames - FramesPerPixel * w)
        If FirstFrame > lastStart Then FirstFrame = lastStart
        If FirstFrame < 0 Then FirstFrame = 0
    End Sub

    ''' <summary>The span under a frame, or Nothing.</summary>
    Public Shared Function SpanAt(spans As List(Of WaveSpan), frame As Double) As WaveSpan
        For Each s In spans
            If frame >= s.StartFrame AndAlso frame < s.EndFrame Then Return s
        Next
        Return Nothing
    End Function
End Class
