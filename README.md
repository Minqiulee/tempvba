# Excel VBA：读取 TextBox1 → Base64 → 生成 JWT → HTTP POST

Button3 点击后：读 `TextBox1` 明文 → UTF-8 + Base64 → 弹窗输入密码，用密码作 HMAC-SHA256 密钥签一个 JWT → 把 Base64 数据放进 JSON body，JWT 放 `Authorization` 头 → POST 到 `https://example.com/` → 成功/失败弹窗。

## 文件清单

| 文件 | 用途 | 落地方式 |
|---|---|---|
| `modCrypto.bas` | UTF-8 / Base64 / SHA-256 / HMAC-SHA256，纯 VBA 无依赖 | VBE → 文件 → 导入文件 |
| `modJwtClient.bas` | 配置项、JWT 组装、HTTP POST、主流程 | VBE → 文件 → 导入文件 |
| `frmUpload_Button3.txt` | 窗体事件代码 | **复制粘贴**到 `frmUpload` 代码窗口 |

> `.bas` 有意全部用 ASCII 编写：VBE 导入 `.bas` 时按系统 ANSI 代码页解码，UTF-8 中文注释在部分机器上会变成乱码。中文文案放在粘贴用的 `.txt` 和本文件里。
> 若你选择手工粘贴 `.bas` 内容而不是导入，**先删掉第一行 `Attribute VB_Name = ...`**，否则编译报错。

## 五步落地

1. VBE 里 `文件 → 导入文件`，依次导入 `modCrypto.bas`、`modJwtClient.bas`。
2. 打开 `frmUpload`，把 `frmUpload_Button3.txt` 全部内容粘贴进代码窗口（替换原有内容）。
3. 确认窗体上控件名是 `TextBox1` 和 `Button3`，且 `TextBox1.MultiLine = True`。
4. 光标放进 `modCrypto.SelfTest` 按 F5，立即窗口应输出 `== ALL PASS ==`。**这一步不过，后面全是白费。**
5. 改 `modJwtClient` 顶部配置（见下表），再点 Button3 实测。

## 配置项（modJwtClient 顶部）

| 常量 | 说明 |
|---|---|
| `CFG_ENDPOINT` | 目标地址，**必须 https://**，否则主流程直接拒绝 |
| `CFG_AUTH_HEADER` / `CFG_AUTH_SCHEME` | 默认 `Authorization: Bearer <jwt>` |
| `CFG_JWT_ISSUER` / `CFG_JWT_SUBJECT` | 令牌里的 `iss` / `sub`，服务端可据此鉴权 |
| `CFG_JWT_AUDIENCE` | 留空则不下发 `aud` |
| `CFG_JWT_TTL_SECONDS` | 有效期，默认 300 秒 |
| `CFG_TIMEOUT_*` | 解析/连接/发送/接收超时（毫秒） |
| `CFG_MAX_INPUT_CHARS` | 输入长度上限，默认 30000（Forms.TextBox 约 32K 封顶） |

## 实际发出去的东西

请求头：

```
POST / HTTP/1.1
Content-Type: application/json; charset=utf-8
Authorization: Bearer eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.<claims>.<sig>
```

请求体（`data` 是明文经 UTF-8 后的 Base64，纯 ASCII，不受编码问题影响）：

```json
{"sender":"user-0001","encoding":"base64","ts":1795000000,"data":"5L2g5aW977yM5LiW55WM"}
```

JWT payload（`body_sha256` 是上面整个 body 的 SHA-256，base64url 无填充）：

```json
{"iss":"excel-vba-client","sub":"user-0001","iat":1795000000,"exp":1795000300,"body_sha256":"..."}
```

签名：`HMACSHA256(base64url(header) + "." + base64url(payload), key) → base64url 去填充`，header 固定 `{"alg":"HS256","typ":"JWT"}`。

服务端要做的就是：验签（同一密码/密钥）→ 校验 `exp` / `iat` / `iss` → **重算 body 的 SHA-256 并与 `body_sha256` 比对**，不一致说明 body 被改过。这一步不做，JWT 只保护了它自己不保护数据。

## 三个必须知道的问题

**1. Base64 不是加密。** 这段代码只是把明文换个形式搬运，全程唯一的安全保障是 HTTPS。如果内容是身份证号、手机号、薪酬这类敏感数据，光靠"Base64 + JWT"等于裸奔，正确做法是客户端用服务端公钥加密（RSA-OAEP）或干脆不传明文。

**2. 拿用户密码直接当 HMAC 密钥，是不规范的做法。** 密码熵低、可能被复用，共享密钥意味着所有客户端都持有同一把签名钥匙，一处泄露全线失守。规范做法是服务端签发 client_secret（或走 OAuth2 client credentials），密码只用来解锁本地保存的密钥——而本地保存密钥又有新问题。这里按你的要求用密码，但要知道这是妥协，不是设计。

**3. `InputBox` 不回显掩码。** 明文显示在屏幕上就是个肩窥漏洞。需要掩码就加一个窗体（见文末）。

另外：宏本身无签名、工作簿随便传阅，任何拿到文件的人都能反编译出这套逻辑和写死的 `sub`/`iss`。客户端持有签名密钥这条路，从架构上就只适合"低价值、可撤销"的场景。

## 可选：掩码密码输入框

新建 UserForm 命名 `frmPwd`，放 `TextBox1`（`PasswordChar = "*"`）、`Button1`（确定）、`Button2`（取消），代码：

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

`frmUpload` 里把 InputBox 那段换成：

```vba
Dim f As frmPwd
Set f = New frmPwd
f.Show vbModal
pwd = f.Password
Unload f
If Len(pwd) = 0 Then Exit Sub
```

## 故障对照

| 现象 | 原因 |
|---|---|
| 编译报"用户定义类型未定义" | 模块没导入全，或手工粘贴时漏了函数 |
| 编译报第一行语法错误 | 手工粘贴了 `Attribute VB_Name` 行，删掉即可 |
| 失败提示 `transport failed: err -2147012889` | 域名解析不了：地址写错、无外网、代理未配 |
| `err -2147012894` | 超时：网络慢或服务端卡住，调大 `CFG_TIMEOUT_RECEIVE_MS` |
| `err -2147012721` / `-2147012851` | TLS/证书问题：自签证书、证书链不全、系统根证书过旧 |
| `HTTP 401` | 服务端验签失败：密码不一致，或服务端用的不是 HS256/未去 base64url 填充 |
| `HTTP 400` | body 结构或字段名跟服务端约定不一致 |
| `HTTP 200` 但服务端说数据是乱码 | 服务端按 Latin-1 解了 Base64，应按 UTF-8 解码 |
| 中文变问号 | 说明没走 `Utf8Encode`，退回了 ANSI 编码 |
| 弹出"no HTTP component available" | 系统缺 MSXML/WinHttp（极罕见），检查 Windows 组件 |

## 调试手段

- `modJwtClient.DebugBuildOnly`：只打印 body 和 JWT，不发请求（立即窗口 Ctrl+G 查看），可用 jwt.io 贴进去验证签名是否正确。
- `modCrypto.SelfTest`：8 项对照标准向量（含空输入、64 字节块边界、CJK、emoji 代理对、长密钥 HMAC）。改过任何加密代码后必须重跑。

## 平台限制

只支持 **Windows 版 Office**。HTTP 走 `MSXML2.ServerXMLHTTP`（回退 `WinHttp.WinHttpRequest`），UTC 时间戳走 `kernel32!GetSystemTime`——Mac Office 两样都没有。Mac 上发 POST 只能借 `curl` 走 shell，思路完全不同，需要另写一套。
