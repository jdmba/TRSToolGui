' ============================================================================
'  TRSToolGui — Copyright (c) 2026 Ira Goldklang.
'  Written by Ira Goldklang and Claude AI.
'  SPDX-License-Identifier: MIT   (full text: Help\License.txt)
'
'  RelocatableCmd.vb — reads a relocatable load module: a CMD-format file whose
'  code is assembled from address 0000 and whose two-byte addresses are left
'  out of the code and carried in records of their own, for the DOS to fill in
'  once it knows where the module goes. ULC on a TRSDOS 2.8 disk is one.
'  trs80-tool's disassembler does not follow those records and prints nothing
'  for such a file, so the viewer puts the module together here, as it would
'  sit in memory if it were loaded at its own starting address, and hands that
'  to trs80-tool as plain bytes.
'
'  The file is a run of records, each a type byte and a length byte:
'    05 or 06  header (the module's name); skipped
'    01        code: two bytes of load address, then the bytes
'    04        length 3: a marker byte (0F), then the two-byte address that
'              belongs at this point in the code, relative to the start
'    02        the entry address; the end of the module
'  Every code record must begin exactly where the one before it, plus any
'  address record, left off. Anything else and the file is not taken for one.
' ============================================================================
Option Strict On
Option Explicit On

Imports System.Collections.Generic

Public NotInheritable Class RelocatableCmd
    Private Sub New()
    End Sub

    ''' <summary>The module as it would sit in memory loaded at Origin.</summary>
    Public Class Image
        ''' <summary>The address of the first code byte (0000 in every module seen).</summary>
        Public Property Origin As Integer
        ''' <summary>The code with every address put back where it belongs.</summary>
        Public Property Bytes As Byte()
        ''' <summary>How many addresses the DOS fills in at load time.</summary>
        Public Property AddressCount As Integer
    End Class

    ''' <summary>
    ''' The module put together, or Nothing when the file is not a relocatable load module: any record that
    ''' does not fit the layout above, a gap or an overlap between code records, or no address record at all
    ''' (a file without one is an ordinary CMD program, and trs80-tool disassembles those itself).
    ''' </summary>
    Public Shared Function TryRead(file As Byte()) As Image
        If file Is Nothing OrElse file.Length < 8 Then Return Nothing
        Dim code As New List(Of Byte)
        Dim origin As Integer = -1
        Dim nextAddress As Integer = -1
        Dim addresses As Integer = 0
        Dim i As Integer = 0
        Dim ended As Boolean = False
        While i + 1 < file.Length AndAlso Not ended
            Dim kind As Integer = file(i)
            Dim length As Integer = file(i + 1)
            Select Case kind
                Case &H5, &H6
                    If i + 2 + length > file.Length Then Return Nothing
                    i += 2 + length
                Case &H1
                    ' A code record's length counts its two address bytes; 0, 1 and 2 stand for 256, 257 and 258.
                    If length < 3 Then length += 256
                    If i + 2 + length > file.Length Then Return Nothing
                    Dim address As Integer = file(i + 2) Or (CInt(file(i + 3)) << 8)
                    If origin < 0 Then
                        origin = address
                    ElseIf address <> nextAddress Then
                        Return Nothing
                    End If
                    For k As Integer = i + 4 To i + 1 + length
                        code.Add(file(k))
                    Next
                    nextAddress = address + length - 2
                    i += 2 + length
                Case &H4
                    If length <> 3 OrElse origin < 0 OrElse i + 5 > file.Length OrElse file(i + 2) <> &HF Then Return Nothing
                    code.Add(file(i + 3))
                    code.Add(file(i + 4))
                    nextAddress += 2
                    addresses += 1
                    i += 5
                Case &H2
                    ended = True
                Case Else
                    Return Nothing
            End Select
        End While
        If Not ended OrElse addresses = 0 OrElse code.Count = 0 Then Return Nothing
        Return New Image With {.Origin = origin, .Bytes = code.ToArray(), .AddressCount = addresses}
    End Function

End Class
