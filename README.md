# PPTXMediaExporter

## 项目说明

这是一个 Windows 桌面工具，用于从 `.pptx` 文件中导出原始嵌入图片、视频和音频。

- 仅支持 `.pptx`
- 不依赖 PowerPoint
- 不使用 COM
- 通过解析 PPTX 内部 ZIP、slide XML、rels 和 media 实现
- 只导出被 slide 实际引用的图片、视频和音频
- 基于 SHA-256 自动去重
- 支持只导出某一类媒体

## 命名规则

导出文件名格式为：

```text
slide<页码>_<媒体前缀><序号>.<扩展名>
```

其中：

- 图片前缀为 `img`
- 视频前缀为 `vid`
- 音频前缀为 `aud`
- `slide` 和媒体序号位数均按实际数量自动决定

## 输出结构

默认导出到：

```text
<pptx同级目录>\<文件名>_exported_media
```

其中媒体会分开存放：

```text
<文件名>_exported_media/
  images/
  videos/
  audio/
```

## CLI 过滤

```powershell
python launcher_cli.py "D:\demo\sample.pptx" --kind all
python launcher_cli.py "D:\demo\sample.pptx" --kind image
python launcher_cli.py "D:\demo\sample.pptx" --kind video
python launcher_cli.py "D:\demo\sample.pptx" --kind audio
```

## 右键菜单

安装后右键 `.pptx` 文件会出现父菜单：

```text
Export PPTX Media
```

其下包含四个子项：

- All
- Images
- Videos
- Audio

安装：

```powershell
install.bat
```

卸载：

```powershell
uninstall.bat
```

如果原始安装包已经删除，仍然可以直接运行：

```powershell
%LocalAppData%\PPTXMediaExporter\uninstall.bat
```

Windows 11 下可能显示在“显示更多选项”里。
