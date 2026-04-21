# 绩效考核表填写工具

从 CSV 绩效数据批量生成人员绩效考核表。

当前仓库包含三套可用形态：

- `web_form.py`
  Python 本地 Web UI 版，启动后在浏览器中使用。
- `build_exe.sh`
  macOS `.app` 和兼容版 `.command` 分发包打包脚本。
- `chrome_extension/`
  Chrome 本地扩展版，也是当前最稳定、最容易分发的版本。

## 当前推荐

优先使用 Chrome 扩展版。

原因：

- 不依赖 macOS 可执行文件签名
- Apple 芯片和 Intel Mac 都能用
- 完全本地处理 CSV，不走服务器
- 给同事分发最简单

## 目录说明

- `chrome_extension/`
  Chrome 扩展源码
- `build_chrome_extension.sh`
  打包 Chrome 扩展压缩包
- `verify_chrome_extension.py`
  校验 Chrome 扩展压缩包结构
- `web_form.py`
  Python Web UI 版
- `performance_form.py`
  早期桌面版逻辑
- `build_exe.sh`
  打包 macOS `.app` 和兼容版压缩包
- `verify_package.py`
  校验 macOS 分发包结构
- `release/`
  已生成的分发压缩包

## Chrome 扩展版使用

方式一：作为 Chrome 扩展加载

1. 解压仓库中的 Chrome 扩展包，或直接使用 `chrome_extension/` 目录
2. 打开 `chrome://extensions`
3. 打开右上角“开发者模式”
4. 点击“加载已解压的扩展程序”
5. 选择 `chrome_extension/`

方式二：直接打开网页

1. 用 Chrome 打开 `chrome_extension/popup.html`
2. 上传 CSV
3. 选择月份
4. 下载生成的 ZIP

## 打包

打包 Chrome 扩展：

```bash
bash build_chrome_extension.sh
python3 verify_chrome_extension.py
```

打包 macOS 版本：

```bash
bash build_exe.sh
python3 verify_package.py
```

## 分发文件

当前仓库中的 `release/` 目录包含：

- Chrome 扩展压缩包
- macOS 普通版压缩包
- macOS 兼容版压缩包

如果只是给同事使用，优先发 Chrome 扩展压缩包。
