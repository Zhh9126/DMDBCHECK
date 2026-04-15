
# DM Health Checker — 达梦数据库健康检查工具

[![Python Version](https://img.shields.io/badge/python-3.6+-blue.svg)](https://www.python.org/downloads/)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

达梦数据库健康检查工具是一个自动化运维脚本，用于对达梦数据库（DM8/DM7）进行远程巡检。它通过 SSH 连接到达梦数据库服务器，执行一系列检查（存储、内存、CPU、网络、进程、日志、备份、监视器状态等），并生成专业的 Word 和 Excel 报告。支持**单库快速检查**和**批量巡检**两种模式。


## ✨ 特性

- ✅ **全面的检查项目**  
  存储使用率、内存使用率、主机运行时长、CPU 负载、网络连接数、监听端口、进程状态、错误日志、备份文件、达梦监视器状态（`show`、`tip`、`show open info`）。

- 🔐 **密码安全保护**  
  - SSH 密码在存储和传输时自动加密（基于机器特征派生的密钥）。  
  - Excel 模板中的密码字段加密存储，模板不可跨机器直接使用，防止泄露。

- 📊 **多种报告格式**  
  支持生成 **Word**（`.docx`）和 **Excel**（`.xlsx`）报告，内容结构化，便于归档和分享。

- ⚡ **批量并发巡检**  
  基于 Excel 模板批量配置多套数据库，支持并发执行，自动生成汇总报告（TXT/Word/Excel）和各数据库的详细报告。

- 🧩 **灵活配置**  
  可自定义存储目录、日志目录、备份目录，适配不同环境的路径。

- 📜 **许可证管理**  
  内置试用模式，正式使用需导入合法许可证（通过 `license_manager` 模块）。

## 系统要求

- **Python 3.6+**
- **目标主机**：达梦数据库服务器，开启 SSH，且 SSH 用户具有执行以下命令的权限：  
  `df`, `free`, `uptime`, `ps`, `ss`, `find`, `dmmonitor`
- **达梦数据库**：已安装并配置监视器（`monitor.ini` 文件）

## 安装

### 1. 克隆仓库

```bash
git clone https://github.com/Zhh9126/DMDBCHECK.git
```

### 2. 安装依赖

```bash
pip install paramiko cryptography python-docx openpyxl
```

> 可选：如果使用许可证管理，请将 `license_manager.py` 放置在相同目录。

### 3. 运行

```bash
python dm_checker.py
```

## 快速开始

### 单数据库检查

1. 运行 `python dm_checker.py`，选择 `1`。
2. 按提示输入数据库信息（主机、SSH 端口、用户名、密码、监视器配置文件路径等）。
3. 工具自动测试 SSH 连接，然后执行全部检查。
4. 选择报告格式（Word / Excel / 两者），报告保存在 `dm_reports/` 目录。

### 批量巡检

#### 生成 Excel 模板

在主菜单选择 `2` → `1`，生成一个 Excel 模板文件（默认保存在 `dm_inspection_templates/`）。

#### 填写模板

打开模板，填写每一行数据库信息。关键列说明：

| 列名             | 必填 | 说明 |
|------------------|------|------|
| 名称             | 是   | 数据库标识 |
| 主机IP           | 是   | SSH 地址 |
| SSH用户名        | 是   | 如 `root`、`dmdba` |
| SSH密码          | 是   | 明文填写，保存时自动加密 |
| 监视器配置文件   | 是   | 如 `/dm/dbms/bin/monitor.ini` |
| 存储目录         | 否   | 自定义数据目录（用于存储检查），留空则自动探测 `/dm`、`/dm7` 等 |
| 日志目录         | 否   | 默认 `/dm/dbms/log` |
| 备份目录         | 否   | 默认 `/dm/bak` |
| 启用检查         | 否   | `是` / `否` |
| 优先级           | 否   | 数字越小越优先 |

其他列（运维单位、运维人员等）用于报告展示，可按需填写。

#### 执行批量巡检

1. 主菜单选择 `2` → `4`。
2. 选择刚才填好的模板文件。
3. 设置并发数（建议 2~3，避免压力过大）。
4. 等待执行完成，报告生成在 `dm_batch_reports/巡检报告_时间戳/` 目录。

## 报告内容

### Word 报告
- 基本信息表（主机、SSH 用户、监视器配置、运维信息等）
- 每项检查的详细表格（存储、内存、CPU、网络、进程、日志、备份）
- 监视器巡检结果（`tip` 状态、`show` 关键信息）
- `show open info` 完整输出（按 PROD / BACK 实例分开）

### Excel 报告
- 概览工作表：所有检查项状态
- 基本信息工作表
- 每个检查项独立工作表（便于筛选和分析）
- `show open info` 以纯文本形式保留

## 安全说明

- **密码加密**：加密密钥基于运行本工具的机器特征（主机名、操作系统版本）通过 PBKDF2 派生。因此，**模板文件不可在其他机器上直接使用**（解密会失败），这防止了模板文件泄露带来的风险。
- **报告脱敏**：生成的报告不会包含明文密码，敏感字段显示为 `***加密***`。
- **日志安全**：日志文件（`/tmp/dm_checker.log`）不记录明文密码。

> ⚠️ 建议定期更换 SSH 密码，并妥善保管模板文件。

## 常见问题

### 1. SSH 连接失败
- 检查主机 IP、端口、用户名、密码是否正确。
- 确认目标主机 SSH 服务运行且防火墙允许连接。

### 2. `dmmonitor` 命令未找到
- 确保达梦数据库已安装，且 `dmmonitor` 在 `/dm/dbms/bin/` 目录下。
- 在模板中填写正确的监视器配置文件路径（`monitor.ini`）。

### 3. 监视器命令超时
- 可能监视器配置有误或集群状态异常。手动登录主机执行 `dmmonitor monitor.ini` 测试。

### 4. 批量巡检部分数据库失败
- 查看失败数据库的详细报告（如果有）或检查日志 `/tmp/dm_checker.log`。
- 常见原因：SSH 权限不足、目录不存在、监视器配置错误。

### 5. 报告生成失败
- 确认已安装 `python-docx` 和 `openpyxl`：`pip install python-docx openpyxl`

## 自定义与扩展

- **修改默认值**：在 `dm_checker.py` 中搜索“中国移动”、“陈松坡”等默认文本，替换为你自己的默认值。
- **增加检查项**：在 `DMMonitorChecker` 类的 `run_all_checks` 方法中添加新的检查函数，并实现对应方法。
- **更换加密方式**：修改 `PasswordEncryptor` 类中的密钥派生逻辑。

## 贡献指南

欢迎提交 Issue 和 Pull Request。

1. Fork 本仓库
2. 创建你的特性分支 (`git checkout -b feature/amazing-feature`)
3. 提交你的修改 (`git commit -m 'Add some amazing feature'`)
4. 推送到分支 (`git push origin feature/amazing-feature`)
5. 打开一个 Pull Request

## 许可证

本项目采用 **MIT 许可证**。详见 [LICENSE](LICENSE) 文件。

> 注意：本工具附带的 `license_manager.py`（如果提供）可能使用不同的许可证，请参考其内部说明。

## 致谢

- 达梦数据库有限公司（DM Database）
- Paramiko、Cryptography、python-docx、openpyxl 等开源库

## 联系方式

- 项目维护者：zhouhuanhuan

---

**免责声明**：本工具仅供辅助运维使用，检查结果仅供参考，请结合专业数据库管理知识进行最终决策。
```

## 额外建议（针对开源发布）

1. **移除硬编码的内部信息**  
   在 `dm_checker.py` 中，将以下默认值改为可配置或更通用的值：
   - `operation_unit` 默认 `"中国移动"` → 可改为 `""` 或 `"Your Company"`
   - `operator` 默认 `"陈松坡"` → 改为 `""` 或 `"Admin"`
   或者通过配置文件/环境变量读取。

2. **添加 `LICENSE` 文件**  
   在仓库根目录创建 `LICENSE` 文件，内容为 MIT 许可证模板。

3. **添加 `.gitignore`**  
   忽略 `dm_reports/`、`dm_batch_reports/`、`dm_inspection_templates/`、`__pycache__/`、`*.log`、`*.pyc` 等。

4. **创建 `requirements.txt`**  
   ```text
   paramiko>=2.0.0
   cryptography>=3.0
   python-docx>=0.8.10
   openpyxl>=3.0.0
   ```

5. **编写简单的使用教程**（可选）  
   可以在 README 中增加一个 GIF 演示，或提供一个 `examples/` 目录存放示例模板和报告样例。

6. **声明许可证管理模块的独立性**  
   如果 `license_manager.py` 不是开源部分，请在 README 中说明用户需要自行获取，并提供接口说明。

按照以上建议修改后，你的项目就可以安全、专业地发布到 GitHub 了。
