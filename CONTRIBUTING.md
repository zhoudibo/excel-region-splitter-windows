# 贡献指南

感谢参与 Excel 地区拆分工具。

## 提交问题

请说明：

- Windows、Excel 或 WPS 版本；
- Sheet 的表头结构和期望拆分规则；
- 是否包含合并单元格、图片、图表或工作簿保护；
- `%TEMP%\Excel地区拆分工具.log` 中经过脱敏的错误内容。

请勿上传包含姓名、客户、医院、销售额等真实业务数据的工作簿。建议制作匿名化的最小复现文件。

## 开发流程

```powershell
py -3.12 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python -m unittest discover -s tests -v
python main.py
```

Pull Request 应包含问题说明、改动范围和验证方法。

