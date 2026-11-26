Attribute VB_Name = "modCrypto"
Option Explicit
'==============================================================================
' modCrypto - Pure-VBA UTF-8 / Base64 / SHA-256 / HMAC-SHA256
'
' Why hand-rolled:
'   No external references, no .NET / COM dependency, no DLL. Works in 32-bit
'   and 64-bit Office on Windows, and compiles on Mac Office as well.
'
' IMPORTANT IMPLEMENTATION NOTE:
'   VBA's Long is a SIGNED 32-bit integer. Adding two "unsigned" 32-bit values
'   overflows and raises run-time error 6. This module therefore carries
'   unsigned values in a Double (exact for integers < 2^32) via ToU/FromU, and
'   performs right-shift / rotate-right with exact Double arithmetic.
'   For rotates the low n bits are taken with "u - Int(u / 2^n) * 2^n", so the
'   result never exceeds 2^32 and stays exact.
'
'   Algorithm correctness is covered by SelfTest() against published vectors.
'
' This file is intentionally pure ASCII: VBE imports .bas using the system ANSI
' code page, so non-ASCII comments would be mangled on some machines.
'
' Byte arrays are 0-based by convention, but every read uses a LBound offset.
'==============================================================================

Private Const M32 As Double = 4294967296#      ' 2^32

'------------------------------------------------------------------------------
' 32-bit unsigned helpers
'------------------------------------------------------------------------------
Private Function ToU(ByVal x As Long) As Double
    If x < 0 Then
        ToU = CDbl(x) + M32
    Else
        ToU = CDbl(x)
    End If
End Function

Private Function FromU(ByVal d As Double) As Long
    d = Int(d)
    Do While d >= M32
        d = d - M32
    Loop
    Do While d < 0#
        d = d + M32
    Loop
    If d >= 2147483648# Then d = d - M32
    FromU = CLng(d)
End Function

Private Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Add32 = FromU(ToU(a) + ToU(b))
End Function

Private Function RShift(ByVal x As Long, ByVal n As Long) As Long
    If n <= 0 Then
        RShift = x
    Else
        RShift = FromU(Int(ToU(x) / 2 ^ n))
    End If
End Function

' RoR(x, n) = (x >> n) Or ((x mod 2^n) << (32 - n))
Private Function RoR(ByVal x As Long, ByVal n As Long) As Long
    Dim u As Double, m As Double, low As Double
    If n <= 0 Then
        RoR = x
        Exit Function
    End If
    u = ToU(x)
    m = 2 ^ n
    low = u - Int(u / m) * m                  ' u mod 2^n
    RoR = FromU(Int(u / m) + low * (2 ^ (32 - n)))
End Function

'------------------------------------------------------------------------------
' Byte array helpers
'------------------------------------------------------------------------------
Private Function ArrLen(ByRef b() As Byte) As Long
    Dim n As Long
    On Error GoTo EmptyArr
    n = UBound(b) - LBound(b) + 1
    If n < 0 Then n = 0
    ArrLen = n
    Exit Function
EmptyArr:
    ArrLen = 0
End Function

Private Sub PutBE32(ByRef arr() As Byte, ByVal pos As Long, ByVal v As Double)
    arr(pos) = CLng(Int(v / 16777216#)) And &HFF&
    arr(pos + 1) = CLng(Int(v / 65536#)) And &HFF&
    arr(pos + 2) = CLng(Int(v / 256#)) And &HFF&
    arr(pos + 3) = CLng(v - Int(v / 256#) * 256#) And &HFF&
End Sub

'------------------------------------------------------------------------------
' UTF-8 encoding
'   Empty string is NOT supported: VBA cannot build a zero-length array, so
'   Utf8Encode("") returns a single &H00 byte. Callers must reject empty input.
'------------------------------------------------------------------------------
Public Function Utf8Encode(ByVal s As String) As Byte()
    Dim n As Long, i As Long, c As Long, lo As Long, p As Long
    Dim buf() As Byte

    n = Len(s)
    If n = 0 Then
        ReDim buf(0 To 0)
        buf(0) = 0
        Utf8Encode = buf
        Exit Function
    End If

    ReDim buf(0 To n * 4 - 1)
    p = 0
    i = 1
    Do While i <= n
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        i = i + 1

        ' surrogate pair (characters outside the BMP)
        If c >= &HD800& And c <= &HDBFF& And i <= n Then
            lo = AscW(Mid$(s, i, 1))
            If lo < 0 Then lo = lo + 65536
            If lo >= &HDC00& And lo <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (lo - &HDC00&)
                i = i + 1
            End If
        End If

        Select Case c
            Case Is < &H80&
                buf(p) = c
                p = p + 1
            Case Is < &H800&
                buf(p) = &HC0& Or (c \ &H40&)
                buf(p + 1) = &H80& Or (c And &H3F&)
                p = p + 2
            Case Is < &H10000
                buf(p) = &HE0& Or (c \ &H1000&)
                buf(p + 1) = &H80& Or ((c \ &H40&) And &H3F&)
                buf(p + 2) = &H80& Or (c And &H3F&)
                p = p + 3
            Case Else
                buf(p) = &HF0& Or (c \ &H40000)
                buf(p + 1) = &H80& Or ((c \ &H1000&) And &H3F&)
                buf(p + 2) = &H80& Or ((c \ &H40&) And &H3F&)
                buf(p + 3) = &H80& Or (c And &H3F&)
                p = p + 4
        End Select
    Loop

    If p = 0 Then p = 1
    ReDim Preserve buf(0 To p - 1)
    Utf8Encode = buf
End Function

'------------------------------------------------------------------------------
' Base64 / Base64Url encoding
'------------------------------------------------------------------------------
Public Function Base64Encode(ByRef data() As Byte, Optional ByVal urlSafe As Boolean = False) As String
    Const TBL As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    Dim n As Long, i As Long, pos As Long, lb As Long
    Dim b1 As Long, b2 As Long, b3 As Long
    Dim buf As String

    n = ArrLen(data)
    If n = 0 Then
        Base64Encode = ""
        Exit Function
    End If

    lb = LBound(data)
    buf = String$(((n + 2) \ 3) * 4, " ")
    pos = 1
    For i = 0 To n - 1 Step 3
        b1 = data(lb + i)
        If i + 1 < n Then b2 = data(lb + i + 1) Else b2 = 0
        If i + 2 < n Then b3 = data(lb + i + 2) Else b3 = 0

        Mid$(buf, pos, 1) = Mid$(TBL, (b1 \ 4) + 1, 1)
        Mid$(buf, pos + 1, 1) = Mid$(TBL, ((b1 And 3) * 16 + (b2 \ 16)) + 1, 1)
        If i + 1 < n Then
            Mid$(buf, pos + 2, 1) = Mid$(TBL, ((b2 And 15) * 4 + (b3 \ 64)) + 1, 1)
        Else
            Mid$(buf, pos + 2, 1) = "="
        End If
        If i + 2 < n Then
            Mid$(buf, pos + 3, 1) = Mid$(TBL, (b3 And 63) + 1, 1)
        Else
            Mid$(buf, pos + 3, 1) = "="
        End If
        pos = pos + 4
    Next i

    If urlSafe Then
        buf = Replace(buf, "+", "-")
        buf = Replace(buf, "/", "_")
        buf = Replace(buf, "=", "")
    End If
    Base64Encode = buf
End Function

Public Function Base64UrlEncode(ByRef data() As Byte) As String
    Base64UrlEncode = Base64Encode(data, True)
End Function

'------------------------------------------------------------------------------
' SHA-256 (FIPS 180-4)
'------------------------------------------------------------------------------
Private mKReady As Boolean
Private mK(0 To 63) As Long

Private Sub InitK()
    If mKReady Then Exit Sub

    mK(0) = &H428A2F98: mK(1) = &H71374491: mK(2) = &HB5C0FBCF: mK(3) = &HE9B5DBA5
    mK(4) = &H3956C25B: mK(5) = &H59F111F1: mK(6) = &H923F82A4: mK(7) = &HAB1C5ED5
    mK(8) = &HD807AA98: mK(9) = &H12835B01: mK(10) = &H243185BE: mK(11) = &H550C7DC3
    mK(12) = &H72BE5D74: mK(13) = &H80DEB1FE: mK(14) = &H9BDC06A7: mK(15) = &HC19BF174
    mK(16) = &HE49B69C1: mK(17) = &HEFBE4786: mK(18) = &H0FC19DC6: mK(19) = &H240CA1CC
    mK(20) = &H2DE92C6F: mK(21) = &H4A7484AA: mK(22) = &H5CB0A9DC: mK(23) = &H76F988DA
    mK(24) = &H983E5152: mK(25) = &HA831C66D: mK(26) = &HB00327C8: mK(27) = &HBF597FC7
    mK(28) = &HC6E00BF3: mK(29) = &HD5A79147: mK(30) = &H06CA6351: mK(31) = &H14292967
    mK(32) = &H27B70A85: mK(33) = &H2E1B2138: mK(34) = &H4D2C6DFC: mK(35) = &H53380D13
    mK(36) = &H650A7354: mK(37) = &H766A0ABB: mK(38) = &H81C2C92E: mK(39) = &H92722C85
    mK(40) = &HA2BFE8A1: mK(41) = &HA81A664B: mK(42) = &HC24B8B70: mK(43) = &HC76C51A3
    mK(44) = &HD192E819: mK(45) = &HD6990624: mK(46) = &HF40E3585: mK(47) = &H106AA070
    mK(48) = &H19A4C116: mK(49) = &H1E376C08: mK(50) = &H2748774C: mK(51) = &H34B0BCB5
    mK(52) = &H391C0CB3: mK(53) = &H4ED8AA4A: mK(54) = &H5B9CCA4F: mK(55) = &H682E6FF3
    mK(56) = &H748F82EE: mK(57) = &H78A5636F: mK(58) = &H84C87814: mK(59) = &H8CC70208
    mK(60) = &H90BEFFFA: mK(61) = &HA4506CEB: mK(62) = &HBEF9A3F7: mK(63) = &HC67178F2

    mKReady = True
End Sub

Public Function Sha256(ByRef data() As Byte) As Byte()
    Dim n As Long, total As Long, blocks As Long
    Dim i As Long, j As Long, p As Long
    Dim pad() As Byte
    Dim H(0 To 7) As Long
    Dim W(0 To 63) As Long
    Dim a As Long, b As Long, c As Long, d As Long
    Dim e As Long, f As Long, g As Long, h As Long
    Dim t1 As Long, t2 As Long, s0 As Long, s1 As Long
    Dim bitHi As Double, bitLo As Double
    Dim out() As Byte
    Dim lb As Long

    InitK

    n = ArrLen(data)
    lb = 0
    If n > 0 Then lb = LBound(data)

    blocks = (n + 9 + 63) \ 64
    total = blocks * 64

    ReDim pad(0 To total - 1)
    For i = 0 To n - 1
        pad(i) = data(lb + i)
    Next i
    pad(n) = &H80

    ' message length in bits, 64-bit big-endian
    bitHi = Int(CDbl(n) * 8# / M32)
    bitLo = CDbl(n) * 8# - bitHi * M32
    PutBE32 pad, total - 8, bitHi
    PutBE32 pad, total - 4, bitLo

    H(0) = &H6A09E667: H(1) = &HBB67AE85: H(2) = &H3C6EF372: H(3) = &HA54FF53A
    H(4) = &H510E527F: H(5) = &H9B05688C: H(6) = &H1F83D9AB: H(7) = &H5BE0CD19

    For j = 0 To blocks - 1
        p = j * 64
        For i = 0 To 15
            W(i) = FromU(CDbl(pad(p + i * 4)) * 16777216# + _
                         CDbl(pad(p + i * 4 + 1)) * 65536# + _
                         CDbl(pad(p + i * 4 + 2)) * 256# + _
                         CDbl(pad(p + i * 4 + 3)))
        Next i

        For i = 16 To 63
            s0 = RoR(W(i - 15), 7) Xor RoR(W(i - 15), 18) Xor RShift(W(i - 15), 3)
            s1 = RoR(W(i - 2), 17) Xor RoR(W(i - 2), 19) Xor RShift(W(i - 2), 10)
            W(i) = Add32(Add32(Add32(W(i - 16), s0), W(i - 7)), s1)
        Next i

        a = H(0): b = H(1): c = H(2): d = H(3)
        e = H(4): f = H(5): g = H(6): h = H(7)

        For i = 0 To 63
            t1 = Add32(Add32(Add32(Add32(h, RoR(e, 6) Xor RoR(e, 11) Xor RoR(e, 25)), _
                                  (e And f) Xor ((Not e) And g)), mK(i)), W(i))
            t2 = Add32(RoR(a, 2) Xor RoR(a, 13) Xor RoR(a, 22), _
                       (a And b) Xor (a And c) Xor (b And c))
            h = g
            g = f
            f = e
            e = Add32(d, t1)
            d = c
            c = b
            b = a
            a = Add32(t1, t2)
        Next i

        H(0) = Add32(H(0), a): H(1) = Add32(H(1), b)
        H(2) = Add32(H(2), c): H(3) = Add32(H(3), d)
        H(4) = Add32(H(4), e): H(5) = Add32(H(5), f)
        H(6) = Add32(H(6), g): H(7) = Add32(H(7), h)
    Next j

    ReDim out(0 To 31)
    PutBE32 out, 0, ToU(H(0)): PutBE32 out, 4, ToU(H(1))
    PutBE32 out, 8, ToU(H(2)): PutBE32 out, 12, ToU(H(3))
    PutBE32 out, 16, ToU(H(4)): PutBE32 out, 20, ToU(H(5))
    PutBE32 out, 24, ToU(H(6)): PutBE32 out, 28, ToU(H(7))

    Sha256 = out
End Function

'------------------------------------------------------------------------------
' HMAC-SHA256 (RFC 2104)
'------------------------------------------------------------------------------
Private Function ConcatBytes(ByRef a() As Byte, ByRef b() As Byte) As Byte()
    Dim la As Long, lb As Long, i As Long
    Dim r() As Byte

    la = ArrLen(a)
    lb = ArrLen(b)
    If la + lb = 0 Then
        ReDim r(0 To 0)
        r(0) = 0
        ConcatBytes = r
        Exit Function
    End If

    ReDim r(0 To la + lb - 1)
    For i = 0 To la - 1
        r(i) = a(LBound(a) + i)
    Next i
    For i = 0 To lb - 1
        r(la + i) = b(LBound(b) + i)
    Next i
    ConcatBytes = r
End Function

Public Function HmacSha256(ByRef key() As Byte, ByRef msg() As Byte) As Byte()
    Dim k() As Byte, ipad() As Byte, opad() As Byte
    Dim inner() As Byte, tmp() As Byte
    Dim i As Long, kl As Long

    kl = ArrLen(key)
    If kl > 64 Then
        k = Sha256(key)
    Else
        ReDim k(0 To 63)
        For i = 0 To kl - 1
            k(i) = key(LBound(key) + i)
        Next i
    End If

    ReDim ipad(0 To 63)
    ReDim opad(0 To 63)
    For i = 0 To 63
        ipad(i) = k(i) Xor &H36
        opad(i) = k(i) Xor &H5C
    Next i

    ' keep every array in a variable: passing a function's array result
    ' straight into a ByRef array parameter is not portable across hosts
    tmp = ConcatBytes(ipad, msg)
    inner = Sha256(tmp)
    tmp = ConcatBytes(opad, inner)
    HmacSha256 = Sha256(tmp)
End Function

'------------------------------------------------------------------------------
' Debug helper
'------------------------------------------------------------------------------
Public Function HexOf(ByRef b() As Byte) As String
    Dim i As Long, s As String, lb As Long
    lb = LBound(b)
    For i = 0 To ArrLen(b) - 1
        s = s & Right$("0" & Hex$(b(lb + i)), 2)
    Next i
    HexOf = LCase$(s)
End Function

'------------------------------------------------------------------------------
' Test helpers (avoid nesting array-returning calls into ByRef parameters)
'------------------------------------------------------------------------------
Private Function ShaHexOfText(ByVal s As String) As String
    Dim b() As Byte, d() As Byte
    b = Utf8Encode(s)
    d = Sha256(b)
    ShaHexOfText = HexOf(d)
End Function

Private Function HmacHexOfText(ByVal key As String, ByVal msg As String) As String
    Dim kb() As Byte, mb() As Byte, d() As Byte
    kb = Utf8Encode(key)
    mb = Utf8Encode(msg)
    d = HmacSha256(kb, mb)
    HmacHexOfText = HexOf(d)
End Function

'------------------------------------------------------------------------------
' Self test against published vectors.
' Run: put the cursor in SelfTest, press F5. Result goes to the Immediate window.
'------------------------------------------------------------------------------
Public Function SelfTest() As String
    Dim r As String
    Dim okAll As Boolean
    Dim h As String, m As String, b64 As String
    Dim d() As Byte
    Dim emptyArr() As Byte
    Dim cn As String

    ' built with ChrW so this file stays pure ASCII
    cn = ChrW(&H4E2D) & ChrW(&H6587) & ChrW(&H6D4B) & ChrW(&H8BD5) & ChrW(&H26A1)

    okAll = True

    ' 1) short single-block input
    h = ShaHexOfText("abc")
    r = r & "SHA256(abc)" & vbCrLf & "  got: " & h & vbCrLf & _
        "  exp: ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad" & vbCrLf
    If h <> "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad" Then okAll = False

    ' 2) true empty input (padding edge case)
    d = Sha256(emptyArr)
    h = HexOf(d)
    r = r & "SHA256(empty)" & vbCrLf & "  got: " & h & vbCrLf & _
        "  exp: e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855" & vbCrLf
    If h <> "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855" Then okAll = False

    ' 3) exact 64-byte block boundary
    h = ShaHexOfText(String$(64, "a"))
    r = r & "SHA256(64 x a)" & vbCrLf & "  got: " & h & vbCrLf & _
        "  exp: ffe054fe7ae0cb6dc65c3af9b61d5209f439851db43d0ba5997337df154668eb" & vbCrLf
    If h <> "ffe054fe7ae0cb6dc65c3af9b61d5209f439851db43d0ba5997337df154668eb" Then okAll = False

    ' 4) multi-byte UTF-8 (CJK + a 3-byte symbol)
    h = ShaHexOfText(cn)
    r = r & "SHA256(CJK test)" & vbCrLf & "  got: " & h & vbCrLf & _
        "  exp: 9de8899c7b9a41978e8bd85fb9c1f852be123a3b030420b9b84aa01b6875eb28" & vbCrLf
    If h <> "9de8899c7b9a41978e8bd85fb9c1f852be123a3b030420b9b84aa01b6875eb28" Then okAll = False

    ' 5) surrogate pair -> 4-byte UTF-8 (U+1F600)
    h = ShaHexOfText(ChrW(&HD83D) & ChrW(&HDE00))
    r = r & "SHA256(emoji U+1F600)" & vbCrLf & "  got: " & h & vbCrLf & _
        "  exp: f0443a342c5ef54783a111b51ba56c938e474c32324d90c3a60c9c8e3a37e2d9" & vbCrLf
    If h <> "f0443a342c5ef54783a111b51ba56c938e474c32324d90c3a60c9c8e3a37e2d9" Then okAll = False

    ' 6) HMAC-SHA256
    m = HmacHexOfText("key", "The quick brown fox jumps over the lazy dog")
    r = r & "HMAC-SHA256(key, fox)" & vbCrLf & "  got: " & m & vbCrLf & _
        "  exp: f7bc83f430538424b13298e6aa6fb143ef4d59a14946175997479dbc2d1a3cd8" & vbCrLf
    If m <> "f7bc83f430538424b13298e6aa6fb143ef4d59a14946175997479dbc2d1a3cd8" Then okAll = False

    ' 7) HMAC key longer than the 64-byte block (must be hashed first)
    m = HmacHexOfText(String$(100, "k"), "abc")
    r = r & "HMAC-SHA256(100-byte key)" & vbCrLf & "  got: " & m & vbCrLf & _
        "  exp: b58b2b694fdba0dd76da3ebe99174f728d327560f36ece224e90867972479922" & vbCrLf
    If m <> "b58b2b694fdba0dd76da3ebe99174f728d327560f36ece224e90867972479922" Then okAll = False

    ' 8) Base64 of multi-byte UTF-8
    d = Utf8Encode(ChrW(&H4E2D) & ChrW(&H6587) & ChrW(&H6D4B) & ChrW(&H8BD5))
    b64 = Base64Encode(d, False)
    r = r & "Base64(CJK)" & vbCrLf & "  got: " & b64 & vbCrLf & "  exp: 5Lit5paH5rWL6K+V" & vbCrLf
    If b64 <> "5Lit5paH5rWL6K+V" Then okAll = False

    If okAll Then
        SelfTest = r & vbCrLf & "== ALL PASS =="
    Else
        SelfTest = r & vbCrLf & "== FAILED, check the items above =="
    End If
End Function

Public Sub RunSelfTest()
    Dim s As String
    s = SelfTest()
    Debug.Print s
    MsgBox s, IIf(InStr(s, "ALL PASS") > 0, vbInformation, vbCritical), "modCrypto SelfTest"
End Sub
