# 先图后字 · Image First PPT

给一个主题，先设计画面，再把文字放回 PowerPoint。以「海」为例，同一个主题可以做成冲浪海报、水墨诗集、深海科普或儿童绘本。

![四种海洋主题演示](preview.jpg)

## 在 Codex 中使用

下载本仓库 ZIP，解压后将包含 SKILL.md 的文件夹命名为 image-first-ppt，放入用户主目录下的 .codex/skills/。打开新会话，在支持图像生成的环境中输入以下请求。

> $image-first-ppt 给小学生做一份关于鲸鱼的演示。用明黄色剪纸画，三个问题各用一张独立的纸签承载，文字可修改。

## 分层设计

- 底图负责光影、色彩和构图，给文字留位置。
- 中间层可用单独生成的透明纸签、展签等承载观点。
- 上层使用原生文字。纸签可以整组移动，也可以单独改字。

## 可选的本地排版脚本

需要 Python 3.10+。在本目录运行以下命令，清单格式见 [SKILL.md](SKILL.md)。

```sh
python -m pip install -r requirements.txt
python scripts/build.py slides.json output.pptx
```

脚本使用已有素材，不会单独调用生图服务。用相同的 group 字段标记连续图层即可成组。跨设备展示请检查字体替换。预览为 AI 生成插画与排版示例。
