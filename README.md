# OfficePictureViewer v2.0

[![Build and Release](https://github.com/yuwei2004/OfficePictureViewer/actions/workflows/ci.yml/badge.svg)](https://github.com/yuwei2004/OfficePictureViewer/actions/workflows/ci.yml)

Office 桌面版图片原分辨率查看插件（COM 加载项架构）。Word / Excel / PowerPoint 三端支持：
双击（或快捷键）查看文档内嵌图片的**原始字节**——不是重渲染的画面。

## 与 v1.x（theyangfan/WordPictureViewer）的关系

v1.x 是优秀的开创者，但存在三个硬伤，v2.0 从架构上全部解决：

| 问题 | v1.x | v2.0 |
|---|---|---|
| 图像来源 | `EnhMetaFileBits`（Word 重渲染，放大仍糊） | OpenXML 直读 `word/media` 原始字节 |
| 部署 | VSTO + ClickOnce，签名证书过期即死（2025-05 后全部人装不上） | COM 加载项 + 注册表注册，无签名依赖 |
| 构建 | 必须装完整 VS + Office 工作负载 | GitHub Actions 免费云构建，开箱即编 |
| 范围 | 仅 Word | Word + Excel + PowerPoint |

## 功能

- 双击图片弹出独立查看窗口，显示嵌入的原始 PNG/JPG/GIF 字节
- 缩放锚点跟随鼠标、100% / 适应窗口一键切换、双击切换、平移、旋转
- GIF 动画播放、多显示器正确居中、单实例复用窗口
- 全屏 / 窗口化可配置并记忆（回应上游 issue #5）
- 上一张 / 下一张文档内导航、一键复制、批量导出、图片信息面板
- 保存 / "用系统看图器打开"零转码（v1.x 曾把 PNG 转 JPEG 再打开）

## 快捷键

| 宿主 | 触发方式 |
|---|---|
| Word | 双击图片 |
| Excel | 双击图片 |
| PowerPoint | 选中图片后按 `Ctrl+Shift+V`（PPT 无双击事件，官方限制） |

Esc 关闭预览窗口。

## 安装

下载 Release 中的 `OfficePictureViewer.zip`，解压后以普通用户身份运行 `install.ps1`（写入 HKCU，无需管理员），重启 Office 生效。卸载运行 `uninstall.ps1`。

## 开发

```bash
dotnet build src/OfficePictureViewer/OfficePictureViewer.csproj
```

CI 在 push 到 main 时自动构建、签名、发 Release。

## License

MIT（继承上游协议）
