# 纽贝维 PPT 视频动效

根据 `/Users/liruifeng/WorkBuddy/2026-05-19-task-13/final/videos/video_brief.md` 制作。

## 文件

- `index.html`：四个 16:9 Canvas 动效场景播放器。
- `renders/`：录制输出目录，包含 WebM 视频与 PNG poster。

## 场景

- `VID01`：肠道菌群建立过程，10 秒循环。
- `VID02`：护活工艺流程，20 秒。
- `VID03`：产品使用生活场景，20 秒。
- `VID04`：结尾情感收束，25 秒。

## 预览

直接用浏览器打开 `index.html`，或启动本地静态服务后访问。

```bash
python3 -m http.server 4173
```

页面底部有两个导出按钮：

- `导出当前 WebM`：按当前选中的 VID 场景实时录制完整时长。
- `导出封面 PNG`：导出当前 VID 的 poster 帧。

## 嵌入 PPT

优先使用 `renders/*.webm` 作为动态素材，`renders/*-poster.png` 作为视频封面或静态兜底图。
