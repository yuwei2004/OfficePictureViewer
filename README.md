<div align="center">

# OfficePictureViewer

**双击 Word 文档中的图片，立即查看它的原始分辨率**

[![Release](https://img.shields.io/github/v/release/yuwei2004/OfficePictureViewer?style=flat-square&label=%E6%9C%80%E6%96%B0%E7%89%88&color=blue)](https://github.com/yuwei2004/OfficePictureViewer/releases/latest)
[![Build](https://img.shields.io/github/actions/workflow/status/yuwei2004/OfficePictureViewer/ci.yml?style=flat-square&label=%E6%9E%84%E5%BB%BA&color=brightgreen)](https://github.com/yuwei2004/OfficePictureViewer/actions/workflows/ci.yml)
[![License](https://img.shields.io/github/license/yuwei2004/OfficePictureViewer?style=flat-square&label=%E5%8D%8F%E8%AE%AE&color=orange)](LICENSE)
[![Platform](https://img.shields.io/badge/%E5%B9%B3%E5%8F%B0-Windows%20Word-blueviolet?style=flat-square)](#%E7%B3%BB%E7%BB%9F%E8%A6%81%E6%B1%82)
[![.NET](https://img.shields.io/badge/.NET-4.8-purple?style=flat-square)](#%E7%B3%BB%E7%BB%9F%E8%A6%81%E6%B1%82)

[下载最新版](https://github.com/yuwei2004/OfficePictureViewer/releases/latest) · [安装说明](#安装无需管理员) · [常见问题](#常见问题)

---

</div>

一款 **Word 桌面版**图片原分辨率查看插件（COM 加载项）。

**双击文档中的图片，立即弹出该图的原始图像**——直接读取文档内嵌的原始 PNG/JPG/GIF/BMP 字节，而不是 Word 重渲染的画面。放大到 100% 看到的是和原图完全一致的像素；原始字节不可用（文档未保存、链接图片等）时自动回退为 3× EMF 高清渲染，信息面板会标注"渲染回退"。

## ✨ 特性

### 极简交互

- **唯一入口 = 双击图片**。无功能区按钮、无右键菜单、无配置项——装完即用，不改变 Word 的任何操作习惯
- 纯单图架构：只读取双击的那一张图，文档里其余图片**一个字节都不碰**。几百张图的超大文档同样毫秒级打开，零后台占用

### 原图保真

- 直读 `.docx` 包内 `word/media` 的原始图片字节，**零转码、零重采样**
- 一键复制到剪贴板（原图字节直写文件引用）、保存到本地、"用系统看图器打开"——三条路径都不经过任何图像格式转换
- GIF 动画完整播放；信息面板显示格式、像素尺寸、文件大小与来源通道

### 舒适的查看体验

- **Ctrl+滚轮**：以鼠标位置为锚点缩放（5%~1200%），放大看细节不漂移
- **双击图片**：适应窗口 ↔ 100% 像素对齐一键切换
- **按住左键拖动**：自由平移
- **旋转**：90° 步进旋转（信息面板记录角度）
- **F11 全屏**：全屏/窗口化偏好自动记忆
- 窗口在鼠标所在显示器居中弹出；已开着时再次双击直接换图，不重复开窗

### ⌨️ 快捷键（查看器内）

| 快捷键 | 功能 |
|---|---|
| Ctrl + 滚轮 | 以鼠标位置为锚点缩放 |
| 双击图片 | 适应窗口 ↔ 100% 切换 |
| 按住左键拖动 | 平移图片 |
| Ctrl+C | 复制当前图（原图字节零转码） |
| Ctrl+S | 保存当前图 |
| Ctrl+E | 导出当前图 |
| Enter | 用系统看图器打开 |
| F11 | 全屏 / 窗口化切换（偏好自动记忆） |
| Esc | 全屏时先退出全屏；窗口化时关闭查看器 |

## 📥 安装（无需管理员）

1. **先关闭所有 Word 窗口**（部署目录下的 DLL 正被 Word 加载时无法覆盖）
2. 下载 [最新版 Release](https://github.com/yuwei2004/OfficePictureViewer/releases/latest) 中的 `OfficePictureViewer.zip`，解压到任意目录
3. 打开 **Windows PowerShell**（开始菜单搜索），执行（路径换成你的解压目录）：

```powershell
powershell -ExecutionPolicy Bypass -File "C:\解压目录\install.ps1"
```

> 💡 中文版 Windows 默认执行策略会拦截未签名脚本，直接运行 `.\install.ps1` 会报"未对文件进行数字签名"，必须带 `-ExecutionPolicy Bypass`。

4. 重启 Word 生效

安装脚本只写入当前用户的注册表（HKCU）与 `%LOCALAPPDATA%\OfficePictureViewer` 部署目录，全程不需要管理员权限。脚本自带自愈能力：旧文件只读或权限损坏时会自动修复后覆盖。

## 🗑 卸载（无需管理员）

1. 先关闭所有 Word 窗口
2. 运行（路径换成你的解压目录）：

```powershell
powershell -ExecutionPolicy Bypass -File "C:\解压目录\uninstall.ps1"
```

脚本自动清理：Word 加载项注册、COM 注册、部署目录（含损坏文件自愈）。

**临时停用**（不删文件）：Word → 文件 → 选项 → 加载项 → 底部"管理"选 **COM 加载项** → 转到 → 取消勾选 OfficePictureViewer。

## 🖥 系统要求

| 项目 | 要求 |
|---|---|
| 操作系统 | Windows 10 / 11 |
| 运行时 | .NET Framework 4.8（系统自带） |
| Office | 桌面版 Word（Microsoft 365 或 2016+；不支持 Office Online / Mac 版 / Excel / PowerPoint） |
| 文档格式 | `.docx` 直读原始字节；旧格式 `.doc` 自动走高清渲染回退 |

## ⚙️ 工作原理

- **提取**：双击命中的图片经 Word 对象模型定位后，从已保存的 `.docx` 包内按关系链直读 `word/media` 中的原始字节；文档未保存时回退为 EMF 矢量 3 倍渲染，并自动裁掉 EMF 画布四周的空白边缘（部分图片的画布远大于实际内容）
- **架构**：COM 加载项（IDTExtensibility2）+ WPF 查看器；Office PIA 类型全部嵌入程序集（NoPIA），运行时不依赖任何 Office 互操作程序集，对 Office 安装形态免疫
- **部署**：单主程序集 + OpenXml 依赖，HKCU 注册，无 VSTO 运行时、无签名证书依赖

## ❓ 常见问题

- **双击无反应**：查看日志 `%LOCALAPPDATA%\OfficePictureViewer\log.txt`。插件随 Word 常开、无开关
- **Word 提示"加载项出现问题"**：重新运行 install.ps1（会自动清除 Office 的禁用记录）
- **信息面板显示"渲染回退"**：说明该图的原始字节不可直读（文档未保存为 .docx、图片是链接引用等），此时显示的是 3× 高清渲染而非原始字节——画质依然远超 Word 自带的放大
- **渲染回退图有黑边/白边**：已自动裁剪 EMF 画布空白，只保留实际内容；若内容本身含大片白色区域则不裁（仅裁画布四周）

## 🛠 开发

```bash
dotnet build src/OfficePictureViewer/OfficePictureViewer.csproj
```

需要 .NET SDK（目标 net48）。CI 在 push 到 main 时自动构建并发布 Release；推送 `v*` tag 同样触发发版。

## 📄 License

MIT
