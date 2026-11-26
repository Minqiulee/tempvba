# Excel VBA: TextBox1 -> Base64 -> JWT -> HTTP POST

On `Button3_Click`: read the plaintext in `TextBox1`, UTF-8 + Base64 it, prompt for a password, sign an HS256 JWT with that password, POST a JSON body carrying the Base64 data to `https://example.com/` with the JWT in the `Authorization` header, then report success or failure.

## Files

| File | Purpose | How to install |
|---|---|---|
| `modCrypto.bas` | UTF-8 / Base64 / SHA-256 / HMAC-SHA256, pure VBA, zero dependencies | VBE -> File -> Import File |
| `modJwtClient.bas` | Config, JWT assembly, HTTP POST, main flow | VBE -> File -> Import File |
| `frmUpload_Button3.txt` | UserForm event code | **Copy/paste** into the `frmUpload` code window |

> The `.bas` files are deliberately pure ASCII: VBE imports `.bas` using the system ANSI code page, so non-ASCII comments get mangled on some machines. All user-facing text lives in the `.txt` and in this file.
> If you paste a `.bas` by hand instead of importing it, **delete the first line (`Attribute VB_Name = ...`)** or it will not compile.

## Five steps

1. In VBE, `File -> Import File`, import `modCrypto.bas` then `modJwtClient.bas`.
2. Open `frmUpload`, replace the contents of its code window with everything in `frmUpload_Button3.txt`.
3. Confirm the controls are named `TextBox1` and `Button3`, and that `TextBox1.MultiLine = True`.
4. Put the cursor inside `modCrypto.SelfTest` and press F5. The Immediate window must print `== ALL PASS ==`. **If this fails, nothing else matters.**
5. Edit the config block at the top of `modJwtClient` (table below), then click Button3 for real.

## Config (top of `modJwtClient`)

| Constant | Meaning |
|---|---|
| `CFG_ENDPOINT` | Target URL, **must start with `https://`** or the flow aborts |
| `CFG_AUTH_HEADER` / `CFG_AUTH_SCHEME` | Defaults to `Authorization: Bearer <jwt>` |
| `CFG_JWT_ISSUER` / `CFG_JWT_SUBJECT` | `iss` / `sub` claims, used by the server for authorization |
| `CFG_JWT_AUDIENCE` | Leave empty to omit `aud` |
| `CFG_JWT_TTL_SECONDS` | Token lifetime, 300s by default |
| `CFG_TIMEOUT_*` | Resolve / connect / send / receive timeouts in ms |
| `CFG_MAX_INPUT_CHARS` | Input cap, 30000 (Forms.TextBox tops out around 32K) |

## What actually goes over the wire

Request headers:

```
POST / HTTP/1.1
Content-Type: application/json; charset=utf-8
Authorization: Bearer eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.<claims>.<sig>
```

Request body (`data` is the plaintext after UTF-8 then Base64, so it is pure ASCII and immune to encoding problems):

```json
{"sender":"user-0001","encoding":"base64","ts":1795000000,"data":"5L2g5aW977yM5LiW55WM"}
```

JWT payload (`body_sha256` is the SHA-256 of that exact body, base64url without padding):

```json
{"iss":"excel-vba-client","sub":"user-0001","iat":1795000000,"exp":1795000300,"body_sha256":"..."}
```

Signature: `HMACSHA256(base64url(header) + "." + base64url(payload), key)`, output base64url, padding stripped. Header is fixed at `{"alg":"HS256","typ":"JWT"}`.

Server side must: verify the signature with the same password/key, check `exp` / `iat` / `iss`, and **recompute the SHA-256 of the received body and compare it to `body_sha256`**. Skip that last step and the JWT protects only itself, not the data.

## Three things you must know

**1. Base64 is not encryption.** This moves plaintext around in a different shape. Your only real protection is HTTPS. For ID numbers, phone numbers, salary data and the like, "Base64 + JWT" is equivalent to sending it in the clear. Encrypt client-side with an RSA-OAEP public key, or do not send it at all.

**2. Using the user's password directly as the HMAC key is not standard practice.** Passwords are low-entropy and reused, and a shared symmetric key means every client holds the same signing key: one leak compromises everything. The proper design is a server-issued `client_secret`, or OAuth2 client credentials, with the password only unlocking a locally stored key (which introduces its own problem). This implementation uses the password because that is what was asked for, but it is a compromise, not a design.

**3. `InputBox` does not mask input.** The password sits on screen in plain text, which is a shoulder-surfing hole. A masked form is provided at the end of this file.

Also worth stating plainly: the macro is unsigned, the workbook can be forwarded to anyone, and anyone who receives it can read this logic and the hard-coded `sub`/`iss`. Client-side signing keys are only appropriate for low-value, revocable scenarios.

## Optional: masked password form

Create a UserForm named `frmPwd` with `TextBox1` (`PasswordChar = "*"`), `Button1` (OK) and `Button2` (Cancel):

```vba
Public Password As String

Private Sub Button1_Click()
    If Len(TextBox1.Text) = 0 Then Exit Sub
    Password = TextBox1.Text
    Me.Hide
End Sub

Private Sub Button2_Click()
    Password = ""
    Me.Hide
End Sub
```

Then replace the `InputBox` block in `frmUpload` with:

```vba
Dim f As frmPwd
Set f = New frmPwd
f.Show vbModal
pwd = f.Password
Unload f
If Len(pwd) = 0 Then Exit Sub
```

## Troubleshooting

| Symptom | Cause |
|---|---|
| `run-time error 424: Object required` | An object is used before it exists. Most common: `Screen.MousePointer`, which is a VB6/Access object that Excel and Word do not have. Handled here by `SetBusy`. If the debugger points elsewhere, an object variable is being used without `Set` |
| "User-defined type not defined" at compile | A module was not imported, or a function was lost when pasting |
| Syntax error on line 1 | You pasted the `Attribute VB_Name` line; delete it |
| `transport failed: err -2147012889` | DNS failure: wrong host, no internet, missing proxy |
| `err -2147012894` | Timeout: slow network or stalled server, raise `CFG_TIMEOUT_RECEIVE_MS` |
| `err -2147012721` / `-2147012851` | TLS/certificate problem: self-signed cert, incomplete chain, stale root store |
| `HTTP 401` | Signature rejected: password mismatch, or the server does not expect HS256 / did not strip base64url padding |
| `HTTP 400` | Body shape or field names do not match the server contract |
| `HTTP 200` but the server says the data is garbage | Server decoded the Base64 as Latin-1 instead of UTF-8 |
| CJK text arrives as question marks | Something bypassed `Utf8Encode` and fell back to ANSI |
| "no HTTP component available" | MSXML/WinHttp missing (very rare), check Windows components |

## Debugging

- `modJwtClient.DebugBuildOnly`: prints the body and the JWT to the Immediate window (Ctrl+G) without sending anything. Paste the token into jwt.io to confirm the signature.
- `modCrypto.SelfTest`: 8 assertions against published vectors (empty input, 64-byte block boundary, CJK, emoji surrogate pair, long-key HMAC). Re-run it after touching any crypto code.

## Platform limits

Windows Office only. HTTP goes through `MSXML2.ServerXMLHTTP` (falling back to `WinHttp.WinHttpRequest`) and the UTC timestamp uses `kernel32!GetSystemTime`; neither exists in Mac Office. Posting from Mac VBA requires shelling out to `curl`, which is an entirely different design.
