# 简排 JianPai

**上传者** [@qinxiu830](https://github.com/qinxiu830)  
**主要维护者** [@qinxiu830](https://github.com/qinxiu830)

简排是一款在 Windows 本地运行的 Word 文档排版工具。当前版本为 1.8 导出修复版。

## 快速使用

1. 下载 [JianPai.exe](./JianPai.exe)，双击运行，拖入已保存的普通 DOCX 文件。
2. 查看识别出的标题、正文、图表及题注，按需批量调整层级和样式。
3. 需要时生成目录、设置页码，再点击“导出副本”。程序会校验输出并在同一目录保存一份原稿备份。

目录自动刷新需要本机 Microsoft Word。也可在 Word 或 WPS 中手动更新整个目录。详见[使用说明](./说明.txt)。

## 从源码构建

在装有 .NET Framework 4.8 的 Windows 上运行 build.cmd，生成 JianPai.exe。All.cs 包含 DOCX 处理逻辑，UI.cs 和 Main.xaml 定义界面，rules.xml 保存排版参数。
