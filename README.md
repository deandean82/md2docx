# md-docx 双向转换

Word(.docx)与 Markdown(.md)互相转换工具

- **docx → md**(`docx_to_md.py`):基于 [mammoth](https://github.com/mwilliamson/python-mammoth),图片抽到 `images/` 文件夹
- **md → docx**(`md_to_docx.py`):基于 [pandoc](https://pandoc.org)(经 pypandoc 调用),排版标准由 `style.toml` 定义,**不需要模板 docx**

## 环境要求

- Python >= 3.11(用到标准库 `tomllib`)

```bash
pip install -r requirements.txt
```

`pypandoc-binary` 自带 pandoc 可执行程序,无需单独安装 pandoc。

## 用法

```bash
# Word 转 Markdown:生成 文档.md + images/ 图片文件夹
python docx_to_md.py -s 文档.docx

# Markdown 转 Word:按 style.toml 标准排版
python md_to_docx.py -s 文档.md

# 可选参数
python md_to_docx.py -s 文档.md -o 输出.docx     # 指定输出文件
python md_to_docx.py -s 文档.md -c 其他标准.toml  # 临时换一份配置
python md_to_docx.py -s 文档.md -t 模板.docx     # 用现成 docx 当格式模板(高级)
```

## 排版标准(style.toml)

md → docx 的全部格式来自 `style.toml`:文件缺失时用内置默认;文件里只写需要修改的键,其余自动用默认。

| 元素 | 默认规范 |
|---|---|
| 文档大标题 | 宋体三号(16pt)、居中、加粗 |
| 一级标题 | 宋体 16pt 加粗,自动编号(1、2、3…),段前 17pt / 段后 16.5pt / 2.4 倍行距,标题前空一行 |
| 二级 / 三级标题 | 宋体 15pt / 14pt 加粗 |
| 正文 | Consolas + 宋体 10.5pt |
| 代码块 | Consolas 7.5pt |
| 页面 | A4,上下边距 25.4mm,左右 31.75mm |

## 转换约定(固定行为)

- **标题约定(统一)**:`#` = 文档大标题,`##` = 一级标题,`###` / `####` = 二、三级标题
- **docx → md**:Word 大标题转成 `#`,Word 一/二/三级标题转成 `##` / `###` / `####`
- **md → docx**:自动识别两种写法——只有一个 `#` 且在最前(或没有 `#`)按上述约定;旧格式(多个 `#` 章节标题)同样兼容,按一级标题处理
- **标题编号**:一级标题编号由模板自动生成,md 里手写的 `1.` 之类编号自动剥掉;二、三级标题无自动编号
- **大标题识别**:`#` 行,或旧格式 md 里第一段"整段加粗的正文段落",自动套用大标题格式(宋体三号居中加粗)
- **图片路径**:md 里的图片相对路径按 md 文件所在目录解析,在任何目录下运行命令都可以
- **加粗标记**:docx → md 统一输出 `**…**`(mammoth 默认的 `__` 在中文标点后紧跟字母时无法闭合,已替换)
- **代码高亮**:代码块默认统一黑色;`style.toml` 里 `[code] highlight = true` 可开启 pandoc 语法高亮配色

## 已知限制

- docx → md → docx **不可能完全保真**:居中、特殊字号等 markdown 表达不了的格式,会按 `style.toml` 标准重新排版
- 代码块内容中如出现连续双下划线 `__`,会被加粗归一化误改(当前此类文档不含代码块,不受影响)

## 文件说明

```
docx_to_md.py     Word → Markdown
md_to_docx.py     Markdown → Word
gui.py            图形界面(调用上述两个脚本)
style.toml        排版标准(md → docx)
requirements.txt  依赖清单
```

## 打包

`python -m nuitka --follow-imports --standalone --onefile --enable-plugin=tk-inter --windows-icon-from-ico=icon.png --windows-console-mode=disable gui.py`