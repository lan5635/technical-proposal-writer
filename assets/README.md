# assets

本环境无 pandoc，故不依赖二进制 `reference.docx` 模板：
所有中文公文样式（字体体系 / 段落间距 / 页面与配色 / 表格规范）由
`scripts/build_docx.py` 顶部 `SPEC` 以 python-docx 代码方式直接施加，单一事实源、便于审改。

若日后安装 pandoc 并想走参考模板路线，可用 `build_docx.py` 生成一份空文档作为
`--reference-doc`，但默认与推荐路径仍是脚本直渲。
