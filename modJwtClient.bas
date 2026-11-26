Attribute VB_Name = "modJwtClient"
Option Explicit
'==============================================================================
' modJwtClient - build an HS256 JWT and POST the Base64 payload to an endpoint.
'
' Requires: modCrypto (Utf8Encode / Base64Encode / Base64UrlEncode / Sha256 /
'           HmacSha256)
'
' Platform: Windows Office only. The HTTP layer relies on MSXML2.ServerXMLHTTP
'           (or WinHttp) and the timestamp uses kernel32!GetSystemTime; neither
'           exists in Mac Office. See README for details.
'
' This file is pure ASCII on purpose (VBE imports .bas with the ANSI code page).
'==============================================================================

'------------------------------------------------------------------------------
' CONFIG - replace the placeholders before running anything for real
'------------------------------------------------------------------------------
Public Const CFG_ENDPOINT As String = "https://example.com/"      ' TODO: real URL, must be https
Public Const CFG_AUTH_HEADER As String = "Authorization"          ' header that carries the JWT
Public Const CFG_AUTH_SCHEME As String = "Bearer"                 ' "Bearer " + JWT
Public Const CFG_JWT_ISSUER As String = "excel-vba-client"        ' TODO: your issuer id
Public Const CFG_JWT_SUBJECT As String = "user-0001"              ' TODO: your subject id
Public Const CFG_JWT_AUDIENCE As String = ""                      ' optional, empty = omit "aud"
Public Const CFG_JWT_TTL_SECONDS As Long = 300                    ' token lifetime

Public Const CFG_TIMEOUT_RESOLVE_MS As Long = 10000
Public Const CFG_TIMEOUT_CONNECT_MS As Long = 10000
Public Const CFG_TIMEOUT_SEND_MS As Long = 10000
Public Const CFG_TIMEOUT_RECEIVE_MS As Long = 30000

Public Const CFG_MAX_INPUT_CHARS As Long = 30000                  ' Forms.TextBox caps out around 32K

'------------------------------------------------------------------------------
' UTC timestamp (iat / exp)
'------------------------------------------------------------------------------
#If VBA7 Then
Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type
Private Declare PtrSafe Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As SYSTEMTIME)
#Else
Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type
Private Declare Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As SYSTEMTIME)
#End If

' Seconds since the Unix epoch, based on UTC (not local time).
Public Function UnixNowUtc() As Double
    Dim st As SYSTEMTIME
    Dim d As Date
    GetSystemTime st
    d = DateSerial(st.wYear, st.wMonth, st.wDay) + _
        TimeSerial(st.wHour, st.wMinute, st.wSecond)
    ' Date is a Double in days; avoids the Long overflow of DateDiff after 2038
    UnixNowUtc = Int((CDbl(d) - CDbl(#1/1/1970#)) * 86400# + 0.5)
End Function

'------------------------------------------------------------------------------
' JSON / text helpers
'------------------------------------------------------------------------------
Public Function JsonEscape(ByVal s As String) As String
    Dim i As Long, code As Long, sb As String
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code < 0 Then code = code + 65536
        Select Case code
            Case 34: sb = sb & "\"""
            Case 92: sb = sb & "\\"
            Case 8: sb = sb & "\b"
            Case 9: sb = sb & "\t"
            Case 10: sb = sb & "\n"
            Case 12: sb = sb & "\f"
            Case 13: sb = sb & "\r"
            Case Is < 32: sb = sb & "\u" & Right$("000" & Hex$(code), 4)
            Case Else: sb = sb & Mid$(s, i, 1)
        End Select
    Next i
    JsonEscape = sb
End Function

Private Function Truncate(ByVal s As String, ByVal n As Long) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    If Len(s) > n Then
        Truncate = Left$(s, n) & "..."
    Else
        Truncate = s
    End If
End Function

'------------------------------------------------------------------------------
' JWT (HS256)
'   header  = {"alg":"HS256","typ":"JWT"}
'   payload = claims JSON
'   key     = UTF-8 bytes of the password the user typed
'------------------------------------------------------------------------------
Public Function MakeJwt(ByVal claimsJson As String, ByVal password As String) As String
    Const HDR As String = "{""alg"":""HS256"",""typ"":""JWT""}"
    Dim signingInput As String
    Dim hb() As Byte, pb() As Byte, kb() As Byte, sb() As Byte, sig() As Byte

    hb = Utf8Encode(HDR)
    pb = Utf8Encode(claimsJson)
    signingInput = Base64UrlEncode(hb) & "." & Base64UrlEncode(pb)

    kb = Utf8Encode(password)
    sb = Utf8Encode(signingInput)
    sig = HmacSha256(kb, sb)

    MakeJwt = signingInput & "." & Base64UrlEncode(sig)
End Function

' Build the request body. Kept separate so callers can log / inspect it.
Public Function BuildBody(ByVal plainText As String, ByVal ts As Double) As String
    Dim b64 As String
    Dim ub() As Byte

    ub = Utf8Encode(plainText)
    b64 = Base64Encode(ub, False)

    BuildBody = "{" & _
        """sender"":""" & JsonEscape(CFG_JWT_SUBJECT) & """," & _
        """encoding"":""base64""," & _
        """ts"":" & Format$(Fix(ts), "0") & "," & _
        """data"":""" & b64 & """" & _
        "}"
End Function

' Build the JWT claims. bodyHash binds the token to the exact request body.
Public Function BuildClaims(ByVal ts As Double, ByVal bodyHash As String) As String
    Dim c As String
    c = "{"
    c = c & """iss"":""" & JsonEscape(CFG_JWT_ISSUER) & ""","
    c = c & """sub"":""" & JsonEscape(CFG_JWT_SUBJECT) & ""","
    If Len(CFG_JWT_AUDIENCE) > 0 Then
        c = c & """aud"":""" & JsonEscape(CFG_JWT_AUDIENCE) & ""","
    End If
    c = c & """iat"":" & Format$(Fix(ts), "0") & ","
    c = c & """exp"":" & Format$(Fix(ts + CFG_JWT_TTL_SECONDS), "0") & ","
    c = c & """body_sha256"":""" & bodyHash & """"
    c = c & "}"
    BuildClaims = c
End Function

'------------------------------------------------------------------------------
' HTTP POST
'------------------------------------------------------------------------------
Private Function CreateHttp() As Object
    Dim h As Object
    On Error Resume Next
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If h Is Nothing Then Set h = CreateObject("MSXML2.ServerXMLHTTP")
    If h Is Nothing Then Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    On Error GoTo 0
    Set CreateHttp = h
End Function

Private Function HttpErrHint(ByVal n As Long) As String
    Select Case n
        Case -2147012894: HttpErrHint = "timeout"                       ' 0x80072EE2
        Case -2147012889: HttpErrHint = "host name not resolved"        ' 0x80072EE7
        Case -2147012867: HttpErrHint = "cannot connect"                ' 0x80072EFD
        Case -2147012721: HttpErrHint = "TLS / secure channel error"    ' 0x80072F8F
        Case -2147012851: HttpErrHint = "invalid CA / certificate"      ' 0x80072F0D
        Case -2146697211: HttpErrHint = "cannot reach server"           ' 0x800C0005
        Case -2146697208: HttpErrHint = "download failed"               ' 0x800C0008
        Case Else: HttpErrHint = "unclassified transport error"
    End Select
End Function

' Returns True when the round trip completed (any HTTP status).
' HTTP 4xx/5xx are NOT transport errors - check statusCode.
Private Function HttpPostJson(ByVal url As String, ByVal jwt As String, ByVal bodyJson As String, _
                              ByRef statusCode As Long, ByRef respText As String, _
                              ByRef errMsg As String) As Boolean
    Dim http As Object
    Dim body() As Byte

    statusCode = 0
    respText = ""
    errMsg = ""
    On Error GoTo EH

    Set http = CreateHttp()
    If http Is Nothing Then
        errMsg = "no HTTP component available (MSXML2.ServerXMLHTTP / WinHttp)"
        Exit Function
    End If

    ' setTimeouts exists on ServerXMLHTTP and WinHttpRequest with the same
    ' 4-argument layout; ignore failures on other implementations.
    On Error Resume Next
    http.setTimeouts CFG_TIMEOUT_RESOLVE_MS, CFG_TIMEOUT_CONNECT_MS, _
                     CFG_TIMEOUT_SEND_MS, CFG_TIMEOUT_RECEIVE_MS
    On Error GoTo EH

    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader CFG_AUTH_HEADER, CFG_AUTH_SCHEME & " " & jwt

    body = Utf8Encode(bodyJson)          ' send raw UTF-8 bytes, no re-encoding
    http.send body

    statusCode = http.status
    respText = http.responseText
    HttpPostJson = True
    Exit Function

EH:
    errMsg = "err " & Err.Number & " (" & HttpErrHint(Err.Number) & "): " & Err.Description
End Function

'------------------------------------------------------------------------------
' Main entry - called by the userform
'   plainText : TextBox1 content
'   password  : HMAC key material, typed by the user, never persisted
'   detail    : human readable outcome, returned to the caller for the MsgBox
'------------------------------------------------------------------------------
Public Function SendPayload(ByVal plainText As String, ByVal password As String, _
                            ByRef detail As String) As Boolean
    Dim ts As Double
    Dim bodyJson As String
    Dim bodyHash As String
    Dim claims As String
    Dim jwt As String
    Dim statusCode As Long
    Dim respText As String
    Dim errMsg As String
    Dim bb() As Byte, hh() As Byte

    detail = ""

    ' ---- input validation -------------------------------------------------
    If Len(Trim$(plainText)) = 0 Then
        detail = "input text is empty"
        Exit Function
    End If
    If Len(plainText) > CFG_MAX_INPUT_CHARS Then
        detail = "input too long: " & Len(plainText) & " chars, limit " & CFG_MAX_INPUT_CHARS
        Exit Function
    End If
    If Len(password) = 0 Then
        detail = "password is empty"
        Exit Function
    End If
    If InStr(1, CFG_ENDPOINT, "https://", vbTextCompare) <> 1 Then
        detail = "CFG_ENDPOINT must start with https:// (current: " & CFG_ENDPOINT & ")"
        Exit Function
    End If

    ' ---- 1. build the body: plaintext -> UTF-8 -> Base64 -> JSON ----------
    ts = UnixNowUtc()
    bodyJson = BuildBody(plainText, ts)

    ' ---- 2. JWT: claims bind the exact body via body_sha256 ---------------
    bb = Utf8Encode(bodyJson)
    hh = Sha256(bb)
    bodyHash = Base64UrlEncode(hh)
    claims = BuildClaims(ts, bodyHash)
    jwt = MakeJwt(claims, password)

    ' ---- 3. POST ----------------------------------------------------------
    If Not HttpPostJson(CFG_ENDPOINT, jwt, bodyJson, statusCode, respText, errMsg) Then
        detail = "transport failed: " & errMsg
        Exit Function
    End If

    ' ---- 4. result --------------------------------------------------------
    detail = "HTTP " & statusCode & vbCrLf & "response: " & Truncate(respText, 400)

    If statusCode >= 200 And statusCode <= 299 Then
        SendPayload = True
    ElseIf statusCode = 401 Or statusCode = 403 Then
        detail = detail & vbCrLf & "(signature rejected - check password and server algorithm)"
    ElseIf statusCode >= 500 Then
        detail = detail & vbCrLf & "(server side error)"
    End If
End Function

'------------------------------------------------------------------------------
' RunSend - the single entry point every host module calls.
'
' Keeping the whole interaction here means the click handler can live in a
' UserForm, a worksheet module, or a standard module (for a Form Control
' button) without duplicating logic - and a "cannot run the macro" error can
' only ever come from the one-line handler, never from this code.
'
' Call it as:   RunSend TextBox1.Text
'------------------------------------------------------------------------------
Public Sub RunSend(ByVal raw As String)
    Dim pwd As String
    Dim detail As String
    Dim v As String
    Dim ok As Boolean

    On Error GoTo EH

    '---- 1. guard the input ----------------------------------------------
    If Len(Trim$(raw)) = 0 Then
        MsgBox "The input is empty. Type something to send first.", _
               vbExclamation, "Nothing to send"
        Exit Sub
    End If

    '---- 2. ask for the password (HMAC key) ------------------------------
    v = InputBox("Enter the password used to sign the JWT." & vbCrLf & vbCrLf & _
                 "Note: this input box does not mask what you type. " & _
                 "Make sure nobody is looking over your shoulder.", _
                 "JWT signing password")
    If StrPtr(v) = 0 Then Exit Sub              ' user pressed Cancel
    pwd = v
    If Len(pwd) = 0 Then
        MsgBox "The password cannot be empty.", vbExclamation, "Nothing to sign with"
        Exit Sub
    End If

    '---- 3. encode + sign + POST -----------------------------------------
    Application.Cursor = xlWait
    ok = SendPayload(raw, pwd, detail)
    Application.Cursor = xlDefault

    '---- 4. report the outcome -------------------------------------------
    If ok Then
        MsgBox "Sent successfully." & vbCrLf & vbCrLf & detail, _
               vbInformation, "Success"
    Else
        MsgBox "Send failed." & vbCrLf & vbCrLf & detail, _
               vbCritical, "Failure"
    End If

    ' Overwrite the in-memory copy (best effort only: VBA cannot truly erase
    ' a BSTR once it exists)
    pwd = String$(Len(pwd), "*")
    Exit Sub

EH:
    Application.Cursor = xlDefault
    MsgBox "Unexpected error:" & vbCrLf & vbCrLf & _
           "Error " & Err.Number & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

'------------------------------------------------------------------------------
' Debug helper: dump what would be sent, without sending it.
' Wrong password is a normal cause of 401 - compare the token here first.
'------------------------------------------------------------------------------
Public Sub DebugBuildOnly()
    Dim ts As Double, bodyJson As String, jwt As String
    Dim bh As String
    Dim bb() As Byte, hh() As Byte

    ts = UnixNowUtc()
    bodyJson = BuildBody("hello", ts)
    bb = Utf8Encode(bodyJson)
    hh = Sha256(bb)
    bh = Base64UrlEncode(hh)
    jwt = MakeJwt(BuildClaims(ts, bh), "test-password")

    Debug.Print "--- body ---"
    Debug.Print bodyJson
    Debug.Print "--- jwt ---"
    Debug.Print jwt
End Sub
