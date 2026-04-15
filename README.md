# 绩效考核表自动填写工具

从 CSV 绩效数据自动生成个人绩效考核表 Excel 文件。

## 使用方法

双击 `绩效考核表填写工具` 启动，浏览器会自动打开操作界面：

1. **上传 CSV** — 将绩效数据 CSV 文件拖入页面
2. **选择月份** — 自动识别可用年月，选择需要生成的月份
3. **生成下载** — 点击生成，自动下载 ZIP 压缩包（每人一份 Excel）

### macOS 安全提示

首次打开如果提示"无法打开"：
- **右键点击** → 选择「打开」→ 再点「打开」

## CSV 文件格式要求

CSV 需包含以下列：考核月份、人员、部门、职位、总完成度、考核项1~7、占比1~7、要求1~7 等。

## 从源码运行

```bash
pip3 install openpyxl
python3 web_form.py
```

## 打包

```bash
pip3 install pyinstaller
python3 -m PyInstaller --onefile --name "绩效考核表填写工具" \
  --hidden-import openpyxl web_form.py
```
