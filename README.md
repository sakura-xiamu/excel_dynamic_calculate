# 腾讯云账单筛选求和工具

按 CSV / Excel 账单表头多条件筛选，对指定数值列求和。支持命令行与 Web 界面。

**支持格式**：`.csv`、`.xlsx`、`.xls`

- 金额输出保留 **5 位小数**
- Web 版支持自选 CSV 文件上传，临时文件存放在系统 `%TEMP%` 目录，空闲后自动清理

## 环境要求

- [Anaconda](https://www.anaconda.com/) 或 [Miniconda](https://docs.conda.io/en/latest/miniconda.html)
- Windows / macOS / Linux 均可

## 创建 Conda 环境

在项目目录下打开终端（PowerShell 或 CMD），执行：

```powershell
# 进入项目目录（请改成你的实际路径）
cd "C:\Users\yang\Downloads\L3-明细账单-100009930228-202507-202512-按计费周期-4ea3de6e37c84c"

# 根据 environment.yml 创建环境（环境名：bill-sum）
conda env create -f environment.yml
```

若环境已存在、需要更新依赖：

```powershell
conda env update -f environment.yml --prune
```

## 激活与退出环境

```powershell
# 激活
conda activate bill-sum

# 退出
conda deactivate
```

## 使用方式

以下命令均需在 **已激活 `bill-sum` 环境** 且位于 **项目目录** 下执行。

### 方式一：Web 界面（推荐）

```powershell
conda activate bill-sum
python web_app.py
```

浏览器会自动打开 `http://127.0.0.1:8765`。

| 功能 | 说明 |
|------|------|
| 选择文件 | 从本机选择/追加 CSV 或 Excel（xlsx/xls）账单 |
| 筛选条件 | 表头列、值均为输入；左侧复选框控制是否启用 |
| 清空条件 | 一键清空所有筛选行 |
| 统计结果 | 点击金额/说明/表格行可复制；支持复制完整报告 |

上传文件保存在系统临时目录，例如：

```
%TEMP%\bill_sum_web\bill_sum_xxxxx\
```

默认 **空闲 2 小时** 后自动删除；可在启动前设置（单位：秒）：

```powershell
$env:BILL_SUM_TEMP_TTL = "3600"
python web_app.py
```

### 方式二：命令行

```powershell
conda activate bill-sum

# 查看表头（支持 csv / xlsx / xls）
python sum_bill.py -i "你的账单.xlsx" --list-headers

# 单列筛选：产品名称 = 人脸识别，对「现金支付(元)」求和
python sum_bill.py -i "你的账单.csv" -f 产品名称 -v 人脸识别 -s "现金支付(元)"

# 多列同时筛选（且关系）
python sum_bill.py -i "*.csv" ^
  -F 产品名称=实时音视频 ^
  -F 子产品名称=录制 ^
  -F 组件名称=录制-标清 ^
  -s "现金支付(元)" --breakdown
```

#### 命令行参数说明

| 参数 | 说明 |
|------|------|
| `-i` | CSV 文件路径或 glob，可多个 |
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
conda env remove -n bill-sum
```

## 常见问题

**Q: `conda env create` 很慢？**  
可改用国内镜像源，或先 `conda create -n bill-sum python=3.11` 再 `pip install -r requirements.txt`。

**Q: 端口 8765 被占用？**  
修改 `web_app.py` 末尾 `main()` 中的 `port` 值。

**Q: 表头列名输入不完整？**  
程序支持模糊匹配，例如输入 `现金支付` 可匹配 `现金支付(元)`。
