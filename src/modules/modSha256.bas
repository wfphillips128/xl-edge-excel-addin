Attribute VB_Name = "modSha256"
Option Explicit
' Option Private Module: hides this module's procedures from other workbooks' code and from
' the Macros list. It does NOT stop a worksheet formula calling a Public Function (tested), so
' functions that read data or act also check modXLEdgeHelpers.FromCell().
Option Private Module

' ============================================================================
'  modSha256
'  SHA-256 of a file or a byte array, in plain VBA (FIPS 180-4).
'
'  Why write it out by hand: the updater must check a download against the
'  SHA-256 published with the release before it ever opens the file. Windows'
'  .NET hash object is not reachable from VBA on every PC (it needs .NET 3.5,
'  which is often not installed), and calling Windows APIs (Declare) is what
'  Microsoft Defender's "block Win32 API calls from Office macros" rule stops.
'  Plain VBA works everywhere.
'
'  64-bit Office uses LongLong arithmetic (fast: about a second for a 1.3 MB
'  add-in). 32-bit Office has no LongLong, so it uses 32-bit helpers that
'  emulate unsigned arithmetic (correct, but several times slower).
'  tools\tests check both against Python's hashlib on edge-case lengths.
' ============================================================================

Private K(0 To 63) As Long
Private mReady As Boolean

' SHA-256 of a file on disk, as 64 lower-case hex characters. "" if unreadable.
Public Function Sha256File(ByVal path As String, Optional ByVal force32 As Boolean = False) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    On Error GoTo Failed
    Dim f As Integer, b() As Byte, n As Long
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, , b
    End If
    Close #f
    If n = 0 Then
        Sha256File = Sha256Bytes(b, 0, force32)
    Else
        Sha256File = Sha256Bytes(b, n, force32)
    End If
    Exit Function
Failed:
    On Error Resume Next
    Close #f
    Sha256File = ""
End Function

' SHA-256 of the first `length` bytes of b (b may be unallocated when length = 0).
Public Function Sha256Bytes(b() As Byte, ByVal length As Long, Optional ByVal force32 As Boolean = False) As String
    If modXLEdgeHelpers.FromCell() Then Exit Function   ' never from a worksheet cell
    InitK
    ' Pad: 0x80, zeros, then the bit length as 64-bit big-endian -> multiple of 64 bytes
    Dim total As Long, m() As Byte, i As Long
    total = ((length + 8) \ 64 + 1) * 64
    ReDim m(0 To total - 1)
    For i = 0 To length - 1
        m(i) = b(i)
    Next i
    m(length) = &H80
    Dim bits As Double
    bits = CDbl(length) * 8#
    For i = 0 To 7
        m(total - 1 - i) = CByte(Int(bits - Int(bits / 256#) * 256#))
        bits = Int(bits / 256#)
    Next i
#If Win64 Then
    If Not force32 Then
        Sha256Bytes = Digest64(m, total)
        Exit Function
    End If
#End If
    Sha256Bytes = Digest32(m, total)
End Function

Private Sub InitK()
    If mReady Then Exit Sub
    Dim hexK As Variant, i As Long
    hexK = Split( _
        "428a2f98 71374491 b5c0fbcf e9b5dba5 3956c25b 59f111f1 923f82a4 ab1c5ed5 " & _
        "d807aa98 12835b01 243185be 550c7dc3 72be5d74 80deb1fe 9bdc06a7 c19bf174 " & _
        "e49b69c1 efbe4786 0fc19dc6 240ca1cc 2de92c6f 4a7484aa 5cb0a9dc 76f988da " & _
        "983e5152 a831c66d b00327c8 bf597fc7 c6e00bf3 d5a79147 06ca6351 14292967 " & _
        "27b70a85 2e1b2138 4d2c6dfc 53380d13 650a7354 766a0abb 81c2c92e 92722c85 " & _
        "a2bfe8a1 a81a664b c24b8b70 c76c51a3 d192e819 d6990624 f40e3585 106aa070 " & _
        "19a4c116 1e376c08 2748774c 34b0bcb5 391c0cb3 4ed8aa4a 5b9cca4f 682e6ff3 " & _
        "748f82ee 78a5636f 84c87814 8cc70208 90befffa a4506ceb bef9a3f7 c67178f2", " ")
    For i = 0 To 63
        K(i) = CLng("&H" & hexK(i))
    Next i
    mReady = True
End Sub

#If Win64 Then
' ---------------------------------------------------------------- 64-bit Office
' Every value is held in a LongLong between 0 and 2^32-1; MASK keeps it there.
Private Function Digest64(m() As Byte, ByVal total As Long) As String
    Const MASK As LongLong = 4294967295^
    Dim h(0 To 7) As LongLong, w(0 To 63) As LongLong, kk(0 To 63) As LongLong
    Dim a As LongLong, b As LongLong, c As LongLong, d As LongLong
    Dim e As LongLong, f As LongLong, g As LongLong, hh As LongLong
    Dim s0 As LongLong, s1 As LongLong, t1 As LongLong, t2 As LongLong, x As LongLong
    Dim i As Long, j As Long, p As Long, blk As Long

    For i = 0 To 63
        kk(i) = K(i) And MASK
    Next i
    h(0) = &H6A09E667^: h(1) = &HBB67AE85^: h(2) = &H3C6EF372^: h(3) = &HA54FF53A^
    h(4) = &H510E527F^: h(5) = &H9B05688C^: h(6) = &H1F83D9AB^: h(7) = &H5BE0CD19^

    For blk = 0 To total - 1 Step 64
        For j = 0 To 15
            p = blk + j * 4
            w(j) = CLngLng(m(p)) * 16777216^ + CLngLng(m(p + 1)) * 65536^ + CLngLng(m(p + 2)) * 256^ + m(p + 3)
        Next j
        For j = 16 To 63
            x = w(j - 15)
            s0 = (((x \ 128^) Or (x * 33554432^)) Xor ((x \ 262144^) Or (x * 16384^)) Xor (x \ 8^)) And MASK
            x = w(j - 2)
            s1 = (((x \ 131072^) Or (x * 32768^)) Xor ((x \ 524288^) Or (x * 8192^)) Xor (x \ 1024^)) And MASK
            w(j) = (w(j - 16) + s0 + w(j - 7) + s1) And MASK
        Next j
        a = h(0): b = h(1): c = h(2): d = h(3): e = h(4): f = h(5): g = h(6): hh = h(7)
        For j = 0 To 63
            ' S1 = rotr(e,6) xor rotr(e,11) xor rotr(e,25)
            s1 = (((e \ 64^) Or (e * 67108864^)) Xor ((e \ 2048^) Or (e * 2097152^)) _
                  Xor ((e \ 33554432^) Or (e * 128^))) And MASK
            t1 = (hh + s1 + ((e And f) Xor ((e Xor MASK) And g)) + kk(j) + w(j)) And MASK
            ' S0 = rotr(a,2) xor rotr(a,13) xor rotr(a,22)
            s0 = (((a \ 4^) Or (a * 1073741824^)) Xor ((a \ 8192^) Or (a * 524288^)) _
                  Xor ((a \ 4194304^) Or (a * 1024^))) And MASK
            t2 = (s0 + ((a And b) Xor (a And c) Xor (b And c))) And MASK
            hh = g: g = f: f = e
            e = (d + t1) And MASK
            d = c: c = b: b = a
            a = (t1 + t2) And MASK
        Next j
        h(0) = (h(0) + a) And MASK: h(1) = (h(1) + b) And MASK
        h(2) = (h(2) + c) And MASK: h(3) = (h(3) + d) And MASK
        h(4) = (h(4) + e) And MASK: h(5) = (h(5) + f) And MASK
        h(6) = (h(6) + g) And MASK: h(7) = (h(7) + hh) And MASK
    Next blk

    Dim s As String
    For i = 0 To 7
        s = s & Right$("0000000" & LCase$(Hex$(h(i))), 8)
    Next i
    Digest64 = s
End Function
#End If

' ---------------------------------------------------------------- 32-bit-safe path
' Compiled on every Office: used by 32-bit Office, and by the tests on 64-bit.
' Longs are signed, so unsigned add and logical shifts are emulated.
Private Function Digest32(m() As Byte, ByVal total As Long) As String
    Dim h(0 To 7) As Long, w(0 To 63) As Long
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, f As Long, g As Long, hh As Long
    Dim t1 As Long, t2 As Long, i As Long, j As Long, p As Long, blk As Long

    h(0) = &H6A09E667: h(1) = &HBB67AE85: h(2) = &H3C6EF372: h(3) = &HA54FF53A
    h(4) = &H510E527F: h(5) = &H9B05688C: h(6) = &H1F83D9AB: h(7) = &H5BE0CD19

    For blk = 0 To total - 1 Step 64
        For j = 0 To 15
            p = blk + j * 4
            w(j) = ShL(m(p), 24) Or ShL(m(p + 1), 16) Or ShL(m(p + 2), 8) Or m(p + 3)
        Next j
        For j = 16 To 63
            w(j) = Add4(SmallS1(w(j - 2)), w(j - 7), SmallS0(w(j - 15)), w(j - 16))
        Next j
        a = h(0): b = h(1): c = h(2): d = h(3): e = h(4): f = h(5): g = h(6): hh = h(7)
        For j = 0 To 63
            t1 = Add4(hh, BigS1(e), (e And f) Xor ((Not e) And g), Add2(K(j), w(j)))
            t2 = Add2(BigS0(a), (a And b) Xor (a And c) Xor (b And c))
            hh = g: g = f: f = e: e = Add2(d, t1)
            d = c: c = b: b = a: a = Add2(t1, t2)
        Next j
        h(0) = Add2(h(0), a): h(1) = Add2(h(1), b): h(2) = Add2(h(2), c): h(3) = Add2(h(3), d)
        h(4) = Add2(h(4), e): h(5) = Add2(h(5), f): h(6) = Add2(h(6), g): h(7) = Add2(h(7), hh)
    Next blk

    Dim s As String
    For i = 0 To 7
        s = s & Right$("0000000" & LCase$(Hex$(h(i))), 8)
    Next i
    Digest32 = s
End Function

' Unsigned 32-bit addition (wraps modulo 2^32), done in two 16-bit halves.
Private Function Add2(ByVal x As Long, ByVal y As Long) As Long
    Dim lo As Long, hi As Long
    lo = (x And &HFFFF&) + (y And &HFFFF&)
    hi = ((x And &HFFFF0000) \ &H10000 And &HFFFF&) + ((y And &HFFFF0000) \ &H10000 And &HFFFF&) + (lo \ &H10000)
    Add2 = ShL(hi And &HFFFF&, 16) Or (lo And &HFFFF&)
End Function

Private Function Add4(ByVal a As Long, ByVal b As Long, ByVal c As Long, ByVal d As Long) As Long
    Add4 = Add2(Add2(a, b), Add2(c, d))
End Function

' Logical shift right by n (0..31).
Private Function ShR(ByVal x As Long, ByVal n As Long) As Long
    If n = 0 Then
        ShR = x
    ElseIf x < 0 Then
        ShR = ((x And &H7FFFFFFF) \ (2 ^ n)) Or (2 ^ (31 - n))
    Else
        ShR = x \ (2 ^ n)
    End If
End Function

' Shift left by n (0..31), dropping bits that leave the top.
Private Function ShL(ByVal x As Long, ByVal n As Long) As Long
    If n = 0 Then
        ShL = x
        Exit Function
    End If
    Dim keep As Long
    keep = x And (2 ^ (31 - n) - 1)             ' bits that stay below bit 31
    ShL = keep * (2 ^ n)
    If x And (2 ^ (31 - n)) Then ShL = ShL Or &H80000000
End Function

Private Function RotR(ByVal x As Long, ByVal n As Long) As Long
    RotR = ShR(x, n) Or ShL(x, 32 - n)
End Function

Private Function BigS0(ByVal x As Long) As Long
    BigS0 = RotR(x, 2) Xor RotR(x, 13) Xor RotR(x, 22)
End Function

Private Function BigS1(ByVal x As Long) As Long
    BigS1 = RotR(x, 6) Xor RotR(x, 11) Xor RotR(x, 25)
End Function

Private Function SmallS0(ByVal x As Long) As Long
    SmallS0 = RotR(x, 7) Xor RotR(x, 18) Xor ShR(x, 3)
End Function

Private Function SmallS1(ByVal x As Long) As Long
    SmallS1 = RotR(x, 17) Xor RotR(x, 19) Xor ShR(x, 10)
End Function
