# Excel 表格多条件筛选求和工具

对 CSV / Excel 表格按表头多条件筛选行，对指定数值列求和。支持命令行与 Web 界面。

**支持格式**：`.csv`、`.xlsx`、`.xls`

- 数值输出保留 **5 位小数**
- Web 版支持自选 CSV / Excel 文件上传，临时文件存放在系统 `%TEMP%` 目录，空闲后自动清理

## 环境要求

- [Anaconda](https://www.anaconda.com/) 或 [Miniconda](https://docs.conda.io/en/latest/miniconda.html)
- Windows / macOS / Linux 均可

## 创建 Conda 环境

在项目目录下打开终端（PowerShell 或 CMD），执行：

```powershell
# 进入项目目录（请改成你的实际路径）
cd "D:\github\excel_dynamic_calculate"

# 根据 environment.yml 创建环境（环境名：excel-sum）
conda env create -f environment.yml
```

若环境已存在、需要更新依赖：

```powershell
conda env update -f environment.yml --prune
```

## 激活与退出环境

```powershell
# 激活
conda activate excel-sum

# 退出
conda deactivate
```

## 使用方式

以下命令均需在 **已激活 `excel-sum` 环境** 且位于 **项目目录** 下执行。

### 方式一：Web 界面（推荐）

```powershell
conda activate excel-sum
python web_app.py
```

浏览器会自动打开 `http://127.0.0.1:8765`。

| 功能 | 说明 |
|------|------|
| 选择文件 | 从本机选择/追加 CSV 或 Excel（xlsx/xls）表格 |
| 筛选条件 | 表头列、值均为输入；左侧复选框控制是否启用 |
| 清空条件 | 一键清空所有筛选行 |
| 统计结果 | 点击金额/说明/表格行可复制；支持复制完整报告 |

上传文件保存在系统临时目录，例如：

```
%TEMP%\excel_sum_web\excel_sum_xxxxx\
```

默认 **空闲 2 小时** 后自动删除；可在启动前设置（单位：秒）：

```powershell
$env:EXCEL_SUM_TEMP_TTL = "3600"
python web_app.py
```

### 方式二：命令行

```powershell
conda activate excel-sum

# 查看表头（支持 csv / xlsx / xls）
python sum_bill.py -i "你的表格.xlsx" --list-headers

# 单列筛选：部门 = 销售部，对「金额」列求和
python sum_bill.py -i "你的表格.csv" -f 部门 -v 销售部 -s 金额

# 多列同时筛选（且关系）
python sum_bill.py -i "*.xlsx" ^
  -F 地区=华东 ^
  -F 类别=办公用品 ^
  -F 状态=已完成 ^
  -s 金额 --breakdown
```

#### 命令行参数说明

| 参数 | 说明 |
|------|------|
| `-i` | CSV / Excel 文件路径或 glob，可多个 |
| `-F 列名=值` | 筛选条件，可多次；多列之间为「且」 |
| `-f` / `-v` | 单列筛选（`-v` 可多个值，为「或」） |
| `-s` | 要求和的数值列表头 |
| `--breakdown` | 按文件输出小计 |
| `--list-headers` | 仅列出表头 |

## 项目文件

| 文件 | 说明 |
|------|------|
| `sum_bill.py` | 命令行统计脚本 |
| `web_app.py` | Web 服务 |
| `templates/index.html` | Web 页面 |
| `environment.yml` | Conda 环境定义 |
| `requirements.txt` | pip 依赖（已由 conda 环境安装） |

## 删除 Conda 环境

不再需要时可执行：

```powershell
conda deactivate
conda env remove -n excel-sum
```

## 常见问题

**Q: `conda env create` 很慢？**  
可改用国内镜像源，或先 `conda create -n excel-sum python=3.11` 再 `pip install -r requirements.txt`。

**Q: 端口 8765 被占用？**  
修改 `web_app.py` 末尾 `main()` 中的 `port` 值。

**Q: 表头列名输入不完整？**  
程序支持模糊匹配，例如输入 `金额` 可匹配 `金额(元)`。
