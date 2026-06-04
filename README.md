# 网络故障日报自动化工具

自动读取麦客CRM导出的故障数据，追加到故障报表汇总Excel中，自动更新月度统计。

## 功能
- 自动扫描并匹配源文件和报表文件
- 解析麦客导出数据，按字段映射追加到报表 Sheet1
- 自动去重检测
- 数据校验（负数检测）
- 自动更新 Sheet2 月度汇总
- 旧报表自动归档
- 运行日志记录

## 使用方法
1. 从麦客CRM导出数据 → 保存到 `E:\`
2. **关闭所有 Excel 文件**
3. 双击 `日报自动化工具.exe`
4. 看到 `[成功] 报表生成成功！` 后回车退出

详细说明请阅读 `使用说明书.txt`

## 配置文件
编辑 `config.json` 可自定义路径和匹配规则：
```json
{
    "source_dir": "E:\\",
    "report_dir": "E:\\",
    "archive_dir": "E:\\历史报表\\",
    "source_pattern": "网络故障收集表-*-表单反馈导出_*.xlsx",
    "report_pattern": "故障报表汇总*.xlsx",
    "log_file": "运行日志.txt"
}
```

## 打包为 EXE
```bash
pip install pyinstaller openpyxl
pyinstaller --onefile --name "日报自动化工具" --console main.py
```

## 运行环境
- Windows 10/11
- Python 3.12+ (仅开发需要，exe 可直接运行)
- openpyxl (仅开发需要)
