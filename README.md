# PPT 视频生成器

这是一个本地网页版 MVP，用来把带逐页演讲稿的 PPTX 分析成视频生成任务。

- 上传 PPTX
- 从每页备注区提取演讲稿
- 为每页生成字幕 cue 和估算时长
- 生成逐页预览
- 优先调用 Azure Neural TTS，其次调用 Edge Neural TTS，最后尝试 Windows SAPI
- 使用项目内 FFmpeg 合成 MP4

## 运行

```powershell
powershell -ExecutionPolicy Bypass -File .\start.ps1
```

后台启动：

```powershell
.\start-background.cmd
```

打开：

```text
http://127.0.0.1:8000
```

局域网访问：

```powershell
.\start-lan.cmd
```

然后在同一 Wi-Fi/局域网的其他设备上打开：

```text
http://这台电脑的局域网IP:8000
```

## 自然语音配置

推荐配置 Azure Neural TTS：

```powershell
$env:AZURE_SPEECH_KEY="你的 Speech Key"
$env:AZURE_SPEECH_REGION="eastasia"
$env:AZURE_SPEECH_VOICE="zh-CN-XiaoxiaoNeural"
```

未配置 Azure 时，应用会尝试 Edge Neural TTS，默认语音为：

```powershell
$env:EDGE_TTS_VOICE="zh-CN-XiaoxiaoNeural"
```

如果网络不可访问 Edge TTS，应用最后会尝试 Windows 本机 SAPI 语音：

```powershell
$env:SAPI_VOICE_NAME="Microsoft Huihui"
```

## 系统依赖

FFmpeg 已通过 `imageio-ffmpeg` 安装到项目 `vendor` 目录，后端会自动识别。

如果要使用真实 PPT 页面导出，仍建议安装 LibreOffice 或启用可交互的 PowerPoint 自动化。安装后可手动指定：

```powershell
$env:SOFFICE_PATH="C:\Program Files\LibreOffice\program\soffice.exe"
```

## 精准匹配策略

生产环境推荐使用以下链路：

1. 用 PowerPoint COM 或 LibreOffice 将真实 PPT 页面逐页导出为 PNG。
2. 逐页调用高质量 TTS，拿到每页音频的真实时长。
3. 根据音频时长回填字幕 cue；如果 TTS 服务支持 word boundary，则使用词级时间戳。
4. 用 FFmpeg 按 slide image + audio + subtitle timeline 合成 MP4。

当前 MVP 会检测依赖。没有 LibreOffice/PowerPoint 自动化时，页面预览使用 PPTX XML 的简化渲染；但音频、字幕时间轴和 MP4 合成管线已经可用。
