#requires -version 5.1
<#
  ClipBridge - 局域网剪贴板桥（Windows 端）
  纯系统自带组件，无需安装任何软件。

  用法:
    双击 Clipboard.bat（就是本文件夹里的那个 bat）
    Clipboard.bat 9000            指定端口（默认 8848）
    powershell -NoProfile -ExecutionPolicy Bypass -STA -File clipbridge.ps1

  换到另一台电脑:
    把整个 ClipBridge 文件夹（clipbridge.ps1 + bat）拷过去，双击 bat 即可。
    要求 Windows 10 / 11（需 PowerShell 5.1 自带的 Get-Clipboard）。
    新电脑的固定地址会变成 <该电脑的计算机名>.local，页面顶部会显示设备名以便区分。

  对外接口（同一局域网内可访问）:
    GET  /            浏览器界面（文本 / 图片两个标签页）
    GET  /get         返回 Windows 当前剪贴板文本
    POST /set         请求体写入 Windows 剪贴板
    GET  /set?text=...   同上，便于快捷指令调用
    GET  /getimage    返回 Windows 剪贴板里的图片（PNG）
    POST /setimage    请求体为图片 Base64（或 JSON {"image":"..."}），写入剪贴板
#>

param(
    [int]$Port = 8848
)

$ErrorActionPreference = 'SilentlyContinue'

try {
    $null = Add-Type -AssemblyName System.Windows.Forms
    $null = Add-Type -AssemblyName System.Drawing
} catch { }

# ---------- 工具函数 ----------
function Get-LanIPs {
    Get-NetIPAddress -AddressFamily IPv4 |
        Where-Object {
            $_.IPAddress -notlike '127.*' -and
            $_.IPAddress -notlike '169.254.*' -and
            $_.AddressState -eq 'Preferred'
        } |
        Select-Object IPAddress, InterfaceAlias,
            @{ Name = 'IsWifi'; Expression = { $_.InterfaceAlias -match 'Wi-?Fi|WLAN|无线' } } |
        Sort-Object -Property @{ Expression = { $_.IsWifi }; Descending = $true }, IPAddress
}

function Get-WifiInfo {
    $info = [ordered]@{ SSID = $null; Category = $null }
    try {
        $profiles = @(Get-NetConnectionProfile | Where-Object { $_.IPv4Connectivity -ne 'Disconnected' })
        $wifi = $profiles | Where-Object { $_.InterfaceAlias -match 'Wi-?Fi|WLAN|无线' } | Select-Object -First 1
        if ($wifi) {
            $info.SSID = $wifi.Name
            $info.Category = [string]$wifi.NetworkCategory
        } elseif ($profiles.Count -gt 0) {
            $info.Category = [string]$profiles[0].NetworkCategory
        }
    } catch { }
    return $info
}

function Send-Response {
    param($Stream, [string]$Status, [string]$ContentType, [string]$Content)
    $body = [System.Text.Encoding]::UTF8.GetBytes($Content)
    $head = "HTTP/1.1 $Status`r`nContent-Type: $ContentType`r`nContent-Length: $($body.Length)`r`nCache-Control: no-store`r`nConnection: close`r`nAccess-Control-Allow-Origin: *`r`n`r`n"
    $hb = [System.Text.Encoding]::ASCII.GetBytes($head)
    $Stream.Write($hb, 0, $hb.Length)
    $Stream.Write($body, 0, $body.Length)
    $Stream.Flush()
}

function Send-BinaryResponse {
    param($Stream, [string]$ContentType, [byte[]]$Bytes)
    $head = "HTTP/1.1 200 OK`r`nContent-Type: $ContentType`r`nContent-Length: $($Bytes.Length)`r`nCache-Control: no-store`r`nConnection: close`r`nAccess-Control-Allow-Origin: *`r`n`r`n"
    $hb = [System.Text.Encoding]::ASCII.GetBytes($head)
    $Stream.Write($hb, 0, $hb.Length)
    $Stream.Write($Bytes, 0, $Bytes.Length)
    $Stream.Flush()
}

function Get-QueryParam {
    param([string]$Query, [string]$Name)
    if ([string]::IsNullOrEmpty($Query)) { return $null }
    foreach ($pair in $Query -split '&') {
        $kv = $pair -split '=', 2
        if ($kv[0] -eq $Name) {
            $v = ''
            if ($kv.Length -gt 1) { $v = $kv[1].Replace('+', ' ') }
            return [System.Uri]::UnescapeDataString($v)
        }
    }
    return $null
}

function Get-ClipText {
    for ($i = 0; $i -lt 3; $i++) {
        try {
            $t = Get-Clipboard -Raw -Format Text
            if (-not [string]::IsNullOrEmpty($t)) { return [string]$t }
        } catch { }
        Start-Sleep -Milliseconds 60
    }
    return ''
}

function Set-ClipText {
    param([string]$Text)
    try {
        if ([string]::IsNullOrEmpty($Text)) {
            if (-not ('System.Windows.Forms.Clipboard' -as [type])) {
                $null = Add-Type -AssemblyName System.Windows.Forms
            }
            [System.Windows.Forms.Clipboard]::Clear()
            return $true
        }
        Set-Clipboard -Value $Text
        return $true
    } catch { return $false }
}

function Set-ClipImageFromBase64 {
    param([string]$Base64)
    try {
        $b64 = $Base64.Trim()
        if ($b64.StartsWith('data:') -and $b64.IndexOf(',') -gt 0) {
            $b64 = $b64.Substring($b64.IndexOf(',') + 1)
        }
        $bytes = [Convert]::FromBase64String($b64)
        $ms = [System.IO.MemoryStream]::new($bytes)
        $img = [System.Drawing.Image]::FromStream($ms)
        [System.Windows.Forms.Clipboard]::SetImage($img)
        $img.Dispose()
        $ms.Dispose()
        return $true
    } catch { return $false }
}

function Get-ClipImageBytes {
    try {
        $img = [System.Windows.Forms.Clipboard]::GetImage()
        if ($null -eq $img) { return $null }
        $ms = [System.IO.MemoryStream]::new()
        $img.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $img.Dispose()
        $bytes = $ms.ToArray()
        $ms.Dispose()
        return $bytes
    } catch { return $null }
}

# ---------- 浏览器界面 ----------
$html = @'
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="default">
<meta name="apple-mobile-web-app-title" content="剪贴板">
<title>剪贴板桥</title>
<style>
  :root { color-scheme: light; }
  [hidden] { display: none !important; }
  * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
  body {
    margin: 0; padding: 16px 14px 28px;
    font-family: -apple-system, "PingFang SC", "Microsoft YaHei", sans-serif;
    background: #f5f6f8; color: #1c1e21;
  }
  h1 { font-size: 17px; margin: 0 0 4px; font-weight: 600; }
  .sub { font-size: 12px; color: #8a8f99; margin-bottom: 14px; }
  .dev {
    display: inline-block; padding: 2px 8px; border-radius: 6px;
    background: #eaf1ff; color: #2d6cf6; font-weight: 600;
    font-family: ui-monospace, Menlo, Consolas, monospace; font-size: 12px;
  }
  textarea {
    width: 100%; min-height: 44vh; padding: 14px; font-size: 16px; line-height: 1.5;
    border: 1px solid #e2e4e8; border-radius: 14px; background: #fff; color: #1c1e21;
    resize: vertical; outline: none; font-family: inherit;
  }
  textarea:focus { border-color: #4a7dff; box-shadow: 0 0 0 3px rgba(74,125,255,.12); }
  .row { display: flex; gap: 10px; margin-top: 12px; }
  button {
    flex: 1; padding: 14px 8px; font-size: 15px; font-weight: 600; border: 0;
    border-radius: 12px; background: #fff; color: #1c1e21; border: 1px solid #e2e4e8;
  }
  button.primary { background: #4a7dff; color: #fff; border-color: #4a7dff; }
  button:active { opacity: .7; }
  .hint { margin-top: 14px; font-size: 12px; color: #8a8f99; line-height: 1.7; }
  .tabs { display: flex; gap: 8px; margin-bottom: 12px; }
  .tab {
    flex: 1; padding: 10px 8px; font-size: 14px; border-radius: 10px;
    background: #e9ebef; color: #6a707b; border: 0;
  }
  .tab.active { background: #fff; color: #1c1e21; box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  #imgWrap {
    min-height: 42vh; border: 1px solid #e2e4e8; border-radius: 14px;
    background: #fff; display: flex; align-items: center; justify-content: center;
    overflow: hidden; padding: 10px;
  }
  #preview { max-width: 100%; max-height: 60vh; display: none; border-radius: 8px; }
  #imgEmpty { color: #a3a8b0; font-size: 13px; text-align: center; }
  #pasteZone {
    margin-top: 12px; min-height: 54px; padding: 14px; font-size: 13px;
    border: 1px dashed #c8ccd3; border-radius: 12px; background: #fff;
    color: #8a8f99; outline: none;
  }
  #toast {
    position: fixed; left: 50%; bottom: 34px; transform: translateX(-50%) translateY(10px);
    background: rgba(28,30,33,.92); color: #fff; font-size: 13px; padding: 9px 16px;
    border-radius: 20px; opacity: 0; transition: .2s; pointer-events: none;
  }
  #toast.show { opacity: 1; transform: translateX(-50%) translateY(0); }
  #setup { margin-top: 16px; font-size: 12px; color: #8a8f99; }
  #setup summary { cursor: pointer; padding: 8px 0; color: #4a7dff; }
  .setup-body {
    background: #fff; border: 1px solid #e2e4e8; border-radius: 12px;
    padding: 12px; line-height: 1.75; color: #4a505b;
  }
  .setup-body code {
    background: #f1f3f7; padding: 1px 5px; border-radius: 4px;
    font-family: ui-monospace, Menlo, Consolas, monospace; font-size: 12px;
  }
  .setup-body label { display: block; margin: 10px 0; color: #1c1e21; }
  .setup-body input {
    width: 100%; margin-top: 4px; padding: 9px; font-size: 15px;
    border: 1px solid #e2e4e8; border-radius: 8px; font-family: inherit;
  }
  .setup-body button { margin-top: 4px; padding: 11px; font-size: 14px; }
</style>
</head>
<body>
  <h1>剪贴板桥</h1>
  <div class="sub">电脑：<span class="dev">{{DEVICE}}</span> · 局域网直连</div>

  <div class="tabs">
    <button id="tabText" class="tab active" onclick="showTab('text')">文本</button>
    <button id="tabImg" class="tab" onclick="showTab('img')">图片</button>
  </div>

  <div id="panelText">
    <textarea id="ta" placeholder="在这里输入或粘贴内容…"></textarea>

    <div class="row">
      <button class="primary" onclick="pasteAndSend()">粘贴并发送</button>
      <button onclick="send()">发送到电脑</button>
    </div>
    <div class="row">
      <button onclick="pull()">取电脑剪贴板</button>
      <button onclick="copyOut()">复制框内文字</button>
    </div>
    <div class="row">
      <button onclick="clearBox()">清空框内文字</button>
    </div>

    <div class="hint">
      「粘贴并发送」读取手机剪贴板，一步送到电脑，电脑上 Ctrl+V 即可。<br>
      iPhone 上首次使用需按下方「一键粘贴设置」建一个快捷指令（系统不允许 HTTP 网页直接读剪贴板）。<br>
      「发送到电脑」发送框里已编辑的内容；「取电脑剪贴板」把电脑刚复制的内容拉回来。
    </div>
  </div>

  <div id="panelImg" hidden>
    <div id="imgWrap">
      <img id="preview" alt="预览">
      <div id="imgEmpty">电脑剪贴板里还没有图片</div>
    </div>

    <div class="row">
      <button class="primary" onclick="pasteImage()">粘贴图片</button>
      <button onclick="pullImg()">取电脑图片</button>
    </div>
    <div class="row">
      <button onclick="document.getElementById('fileInput').click()">从相册选图发过去</button>
    </div>
    <input type="file" id="fileInput" accept="image/*" hidden>
    <div id="pasteZone" contenteditable="true">点这里，然后粘贴图片（长按 → 粘贴）</div>

    <div class="hint">
      「粘贴图片」读取手机剪贴板里的图片直接送到电脑（需按下方说明建图片快捷指令）。<br>
      iPhone：长按上方预览图 →「拷贝」，就能粘到微信、备忘录等。<br>
      电脑：点「取电脑图片」把电脑刚复制的截图拉过来；发过去后 Ctrl+V 即可粘贴。
    </div>
  </div>

  <details id="setup">
    <summary>一键粘贴设置（iPhone 首次使用点开）</summary>
    <div class="setup-body">
      <p>本页是 HTTP 网页，iOS 不允许网页直接读剪贴板。点「粘贴并发送」时，页面会调用系统自带的「快捷指令」，并把剪贴板内容自动传进去，全程只需点一下按钮。</p>
      <p><b>文本快捷指令</b>（名称填下面第一个框）：<br>
        新建快捷指令 → 添加「获取 URL 内容」→ 地址 <code>http://<span class="host">HOST</span>/set</code> → 方法 POST → 请求体选 JSON → 加字段 <code>text</code>，值选「快捷指令输入」。</p>
      <p><b>图片快捷指令</b>（第二个框）：<br>
        新建快捷指令 →「获取剪贴板」→「Base64 编码」→「获取 URL 内容」→ 地址 <code>http://<span class="host">HOST</span>/setimage</code> → 方法 POST → 请求体选 JSON → 加字段 <code>image</code>，值为编码结果。<br>
        可选：末尾加「打开 URL」<code>http://<span class="host">HOST</span>/?pasted=1</code>，完成后自动回到本页并回显内容。</p>
      <label>文本快捷指令名称<input id="cfgText" type="text"></label>
      <label>图片快捷指令名称<input id="cfgImg" type="text"></label>
      <button onclick="saveCfg()">保存名称</button>
    </div>
  </details>

  <div id="toast"></div>

<script>
  var ta = document.getElementById('ta');
  var toastEl = document.getElementById('toast');
  var timer = null;

  function toast(msg) {
    toastEl.textContent = msg;
    toastEl.classList.add('show');
    clearTimeout(timer);
    timer = setTimeout(function () { toastEl.classList.remove('show'); }, 1600);
  }

  function send() {
    var body = ta.value;
    if (!body) { toast('框里没有内容'); return; }
    fetch('/set', { method: 'POST', body: body })
      .then(function (r) { if (!r.ok) throw 0; toast('已发送到电脑剪贴板'); })
      .catch(function () { toast('发送失败，检查是否同一 Wi-Fi'); });
  }

  function pull() {
    fetch('/get', { cache: 'no-store' })
      .then(function (r) { return r.text(); })
      .then(function (t) {
        if (!t) { toast('电脑剪贴板是空的'); return; }
        ta.value = t;
        ta.focus();
        ta.setSelectionRange(0, t.length);
        toast('已取回，长按可拷贝');
      })
      .catch(function () { toast('获取失败'); });
  }

  function copyOut() {
    var t = ta.value;
    if (!t) { toast('框里没有内容'); return; }
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(t).then(function () { toast('已复制'); });
      return;
    }
    ta.focus();
    ta.setSelectionRange(0, t.length);
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
    toast(ok ? '已复制' : '请长按选中后点拷贝');
  }

  function clearBox() { ta.value = ''; ta.focus(); }

  function showTab(which) {
    var isText = (which === 'text');
    document.getElementById('panelText').hidden = !isText;
    document.getElementById('panelImg').hidden = isText;
    document.getElementById('tabText').classList.toggle('active', isText);
    document.getElementById('tabImg').classList.toggle('active', !isText);
  }

  function pullImg() {
    var img = document.getElementById('preview');
    fetch('/getimage?t=' + Date.now(), { cache: 'no-store' })
      .then(function (r) { if (!r.ok) throw 0; return r.blob(); })
      .then(function (b) {
        if (img.src && img.src.indexOf('blob:') === 0) { URL.revokeObjectURL(img.src); }
        img.src = URL.createObjectURL(b);
        img.style.display = 'block';
        document.getElementById('imgEmpty').style.display = 'none';
        toast('已取回，长按图片可拷贝');
      })
      .catch(function () { toast('电脑剪贴板里没有图片'); });
  }

  function sendImageFile(file) {
    if (!file) return;
    var fr = new FileReader();
    fr.onload = function () {
      var b64 = String(fr.result).split(',')[1];
      fetch('/setimage', { method: 'POST', body: b64 })
        .then(function (r) { if (!r.ok) throw 0; toast('已写入电脑剪贴板'); })
        .catch(function () { toast('发送失败，检查是否同一 Wi-Fi'); });
    };
    fr.readAsDataURL(file);
  }

  document.getElementById('fileInput').addEventListener('change', function (e) {
    if (e.target.files && e.target.files[0]) { sendImageFile(e.target.files[0]); }
  });

  document.getElementById('pasteZone').addEventListener('paste', function (e) {
    var items = e.clipboardData && e.clipboardData.items;
    if (!items) return;
    for (var i = 0; i < items.length; i++) {
      if (items[i].type.indexOf('image') === 0) {
        e.preventDefault();
        sendImageFile(items[i].getAsFile());
        return;
      }
    }
    toast('剪贴板里没有图片');
  });

  // ---- 一键粘贴 ----
  var CFG_KEY = 'clipbridge.shortcuts';
  var cfg = { text: 'ClipBridge发送', image: 'ClipBridge发图' };
  try {
    var saved = JSON.parse(localStorage.getItem(CFG_KEY) || 'null');
    if (saved && saved.text) { cfg.text = saved.text; }
    if (saved && saved.image) { cfg.image = saved.image; }
  } catch (e) { }

  var hostSpans = document.getElementsByClassName('host');
  for (var h = 0; h < hostSpans.length; h++) { hostSpans[h].textContent = location.host; }
  document.getElementById('cfgText').value = cfg.text;
  document.getElementById('cfgImg').value = cfg.image;

  function isIOS() {
    return /iP(hone|ad|od)/.test(navigator.userAgent) ||
      (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  }

  function runShortcut(name) {
    location.href = 'shortcuts://run-shortcut?name=' + encodeURIComponent(name) + '&input=clipboard';
  }

  function saveCfg() {
    cfg.text = document.getElementById('cfgText').value.trim() || 'ClipBridge发送';
    cfg.image = document.getElementById('cfgImg').value.trim() || 'ClipBridge发图';
    document.getElementById('cfgText').value = cfg.text;
    document.getElementById('cfgImg').value = cfg.image;
    try { localStorage.setItem(CFG_KEY, JSON.stringify(cfg)); } catch (e) { }
    toast('快捷指令名称已保存');
  }

  function pasteAndSend() {
    if (navigator.clipboard && window.isSecureContext && navigator.clipboard.readText) {
      navigator.clipboard.readText().then(function (t) {
        if (!t) { toast('手机剪贴板是空的'); return; }
        ta.value = t;
        send();
      }).catch(function () { toast('读取被拒绝，请用快捷指令方式'); });
      return;
    }
    if (isIOS()) {
      toast('正在交给快捷指令…');
      setTimeout(function () { runShortcut(cfg.text); }, 350);
      return;
    }
    ta.focus();
    ta.setSelectionRange(0, ta.value.length);
    toast('此浏览器不能自动读取，请按 Ctrl+V 粘贴');
  }

  function pasteImage() {
    if (navigator.clipboard && window.isSecureContext && navigator.clipboard.read) {
      navigator.clipboard.read().then(function (items) {
        for (var i = 0; i < items.length; i++) {
          var types = items[i].types || [];
          for (var j = 0; j < types.length; j++) {
            if (types[j].indexOf('image') === 0) { return items[i].getType(types[j]); }
          }
        }
        return null;
      }).then(function (blob) {
        if (!blob) { toast('手机剪贴板里没有图片'); return; }
        sendImageFile(blob);
      }).catch(function () { toast('读取图片失败，请用快捷指令方式'); });
      return;
    }
    if (isIOS()) {
      toast('正在交给快捷指令…');
      setTimeout(function () { runShortcut(cfg.image); }, 350);
      return;
    }
    document.getElementById('pasteZone').focus();
    toast('请在虚线框内按 Ctrl+V 粘贴');
  }

  if (location.search.indexOf('pasted=1') >= 0) {
    setTimeout(function () { pull(); }, 300);
  }
</script>
</body>
</html>
'@

# ---------- 启动 ----------
$deviceName = $env:COMPUTERNAME
$htmlOut = $html.Replace('{{DEVICE}}', $deviceName)

$ips = Get-LanIPs
$wifi = Get-WifiInfo

# mDNS 固定名：<计算机名>.local，不随 IP 变化
$mdnsName = ($env:COMPUTERNAME + '.local').ToLower()
$nameIsAscii = $env:COMPUTERNAME -match '^[A-Za-z0-9\-]+$'
$mdnsOk = $false
try {
    $resolved = [System.Net.Dns]::GetHostAddresses($mdnsName)
    if ($resolved -and $resolved.Count -gt 0) { $mdnsOk = $true }
} catch { }
if (-not $nameIsAscii) { $mdnsOk = $false }

$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Any, $Port)
try {
    $listener.Start()
} catch {
    Write-Host ""
    Write-Host "  端口 $Port 被占用了，先把上一个窗口关掉再试。" -ForegroundColor Yellow
    Write-Host ""
    Read-Host "  按回车退出"
    exit 1
}

try { $Host.UI.RawUI.WindowTitle = ("ClipBridge  -  http://{0}:{1}" -f $mdnsName, $Port) } catch { }

Write-Host ""
Write-Host "  ClipBridge 已启动，监听端口 $Port" -ForegroundColor Green
Write-Host ""
if ($wifi.SSID) {
    Write-Host "  手机请连接同一个 Wi-Fi：$($wifi.SSID)" -ForegroundColor Cyan
} else {
    Write-Host "  手机和电脑请连接同一个 Wi-Fi / 同一台路由器" -ForegroundColor Cyan
}
Write-Host ""

if ($mdnsOk) {
    Write-Host "  ★ 固定地址（不随 IP 变化，收藏这个）：" -ForegroundColor Cyan
    Write-Host ("     http://{0}:{1}" -f $mdnsName, $Port) -ForegroundColor Green
    Write-Host ""
    Write-Host "  备用地址（上面的打不开时用）：" -ForegroundColor DarkGray
} else {
    Write-Host "  在 iPhone 的 Safari 里打开下面任意一个地址：" -ForegroundColor Cyan
    if (-not $nameIsAscii) {
        Write-Host "  （计算机名含中文或空格，固定地址不可靠，建议把电脑名改成英文）" -ForegroundColor Yellow
    }
}
if ($ips) {
    foreach ($ip in $ips) {
        $tag = ''
        if ($ip.IsWifi) { $tag = '   ← 手机连这个' }
        Write-Host ("     http://{0}:{1}{2}" -f $ip.IPAddress, $Port, $tag) -ForegroundColor White
        Write-Host ("       网卡：{0}" -f $ip.InterfaceAlias) -ForegroundColor DarkGray
    }
} else {
    Write-Host "    没探测到局域网 IP，请用 ipconfig 自己看一下" -ForegroundColor Yellow
}
Write-Host ""

if ($wifi.Category -eq 'Public') {
    Write-Host "  注意：这个 Wi-Fi 被 Windows 识别为「公用网络」，防火墙默认会拦截手机访问。" -ForegroundColor Yellow
    Write-Host "        打开 设置 > 网络和 Internet > Wi-Fi > 当前网络，改成「专用网络」。" -ForegroundColor Yellow
    Write-Host ""
}

Write-Host "  第一次运行时 Windows 可能弹出防火墙提示，勾选「专用网络」并允许。" -ForegroundColor DarkGray
Write-Host "  固定地址依赖 mDNS，公司/酒店网络若禁多播就打不开，改用上面的 IP 地址。" -ForegroundColor DarkGray
Write-Host "  页面上有「文本 / 图片」两个标签，图片可直接读写剪贴板。" -ForegroundColor DarkGray
Write-Host "  关掉这个窗口即停止服务。" -ForegroundColor DarkGray
Write-Host ""

while ($true) {
    $client = $listener.AcceptTcpClient()
    try {
        $stream = $client.GetStream()
        $stream.ReadTimeout = 5000

        # 读请求头
        $head = New-Object System.Collections.Generic.List[byte]
        $state = 0
        $max = 0
        while ($max -lt 65536) {
            $b = $stream.ReadByte()
            if ($b -lt 0) { break }
            $head.Add([byte]$b)
            $max++
            $ch = [char]$b
            if ($state -eq 0 -and $ch -eq "`r") { $state = 1 }
            elseif ($state -eq 1 -and $ch -eq "`n") { $state = 2 }
            elseif ($state -eq 2 -and $ch -eq "`r") { $state = 3 }
            elseif ($state -eq 3 -and $ch -eq "`n") { break }
            else { $state = 0 }
        }

        $headerText = [System.Text.Encoding]::ASCII.GetString($head.ToArray())
        $lines = $headerText -split "`r`n"
        $requestLine = $lines[0]
        $segs = $requestLine -split ' '
        $method = $segs[0]
        $target = $segs[1]
        if (-not $target) { $target = '/' }
        $path = ($target -split '\?')[0]
        $query = ''
        if ($target.Contains('?')) { $query = $target.Substring($target.IndexOf('?') + 1) }

        $contentLength = 0
        foreach ($l in $lines) {
            if ($l -match '(?i)^content-length:\s*(\d+)') { $contentLength = [int]$matches[1] }
        }

        $body = ''
        if ($contentLength -gt 0) {
            $buf = New-Object byte[] $contentLength
            $read = 0
            while ($read -lt $contentLength) {
                $n = $stream.Read($buf, $read, $contentLength - $read)
                if ($n -le 0) { break }
                $read += $n
            }
            $body = [System.Text.Encoding]::UTF8.GetString($buf, 0, $read)
        }

        switch -Regex ($path) {
            '^/$' {
                if ($method -eq 'GET') {
                    Send-Response $stream '200 OK' 'text/html; charset=utf-8' $htmlOut
                } else {
                    Send-Response $stream '405 Method Not Allowed' 'text/plain; charset=utf-8' 'no'
                }
            }
            '^/get$' {
                $t = Get-ClipText
                Send-Response $stream '200 OK' 'text/plain; charset=utf-8' $t
            }
            '^/set$' {
                $text = $null
                if ($method -eq 'POST') {
                    $payload = $body
                    if ($payload -match '^\s*\{') {
                        try {
                            $obj = $payload | ConvertFrom-Json
                            if ($null -ne $obj.text) { $payload = [string]$obj.text }
                        } catch { }
                    }
                    $text = $payload
                } elseif ($method -eq 'GET') {
                    $text = Get-QueryParam $query 'text'
                }
                if ($null -ne $text) {
                    $okSet = Set-ClipText $text
                    if ($okSet) {
                        Send-Response $stream '200 OK' 'text/plain; charset=utf-8' 'ok'
                    } else {
                        Send-Response $stream '500 Internal Server Error' 'text/plain; charset=utf-8' 'clipboard busy'
                    }
                } else {
                    Send-Response $stream '405 Method Not Allowed' 'text/plain; charset=utf-8' 'no'
                }
            }
            '^/getimage$' {
                if ($method -eq 'GET') {
                    $bytes = Get-ClipImageBytes
                    if ($null -ne $bytes -and $bytes.Length -gt 0) {
                        Send-BinaryResponse $stream 'image/png' $bytes
                    } else {
                        Send-Response $stream '404 Not Found' 'text/plain; charset=utf-8' 'no image'
                    }
                } else {
                    Send-Response $stream '405 Method Not Allowed' 'text/plain; charset=utf-8' 'no'
                }
            }
            '^/setimage$' {
                if ($method -eq 'POST') {
                    $payload = $body
                    if ($payload -match '^\s*\{') {
                        try {
                            $obj = $payload | ConvertFrom-Json
                            if ($null -ne $obj.image) { $payload = [string]$obj.image }
                        } catch { }
                    }
                    $okImg = Set-ClipImageFromBase64 $payload
                    if ($okImg) {
                        Send-Response $stream '200 OK' 'text/plain; charset=utf-8' 'ok'
                    } else {
                        Send-Response $stream '500 Internal Server Error' 'text/plain; charset=utf-8' 'invalid image'
                    }
                } else {
                    Send-Response $stream '405 Method Not Allowed' 'text/plain; charset=utf-8' 'no'
                }
            }
            '^/icon\.ico$' {
                Send-Response $stream '404 Not Found' 'text/plain; charset=utf-8' ''
            }
            default {
                Send-Response $stream '404 Not Found' 'text/plain; charset=utf-8' 'not found'
            }
        }
    } catch {
        # 单次请求失败不影响整体服务
    } finally {
        if ($client) { $client.Close() }
    }
}
