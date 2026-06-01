# 12306 铁路电子客票 OFD 处理工具

出差报销的痛点，一键解决。

从 [铁路12306](https://www.12306.cn) 下载的电子发票是 **OFD 格式的 ZIP 包**，每个包里混着 PDF 垃圾文件，文件名还全是流水号——根本分不清哪个票对应哪趟车。

这个 PowerShell 脚本自动完成全流程：

```
12306 下载的一堆 ZIP 包
    ↓ 解压
    ↓ 删 PDF 垃圾
    ↓ 解析 OFD 内部 XBRL 数据
    ↓ 提取乘车日期 + 出发站 + 到达站
    ↓ 自动重命名
2026-05-25-三门峡南-洛阳龙门.ofd
2026-05-27-三门峡南-郑州东.ofd
2026-05-28-郑州东-郑州西.ofd
```

## 快速使用

```powershell
# 1. 把 12306 下载的 ZIP 包放到一个文件夹（比如桌面「火车票」）

# 2. 运行脚本
.\Process-12306Ticket.ps1 -InputPath "C:\Users\你\Desktop\火车票"

# 3. 在 "C:\Users\你\Desktop\火车票\Processed" 里拿到重命名好的 OFD 文件
```

### 参数

| 参数 | 说明 | 默认值 |
|------|------|--------|
| `-InputPath` | 存放 12306 下载 ZIP 包的目录 | 当前目录 |
| `-OutputDir` | 处理后的 OFD 输出目录 | `InputPath\Processed` |

示例：

```powershell
# 指定输入输出
.\Process-12306Ticket.ps1 -InputPath "D:\Downloads\火车票" -OutputDir "D:\报销单据\2026-05"
```

## 系统要求

- Windows 7+ / Windows Server 2012+
- PowerShell 5.0+（Windows 预装，无需额外安装）

## 输出示例

```
══════════════════════════════════════════
  12306 铁路电子客票 OFD 处理器
══════════════════════════════════════════

📂 输入目录 : C:\Users\Administrator\Desktop\火车票
📂 输出目录 : C:\Users\Administrator\Desktop\火车票\Processed

📦 找到 3 个 ZIP 包

─── 处理: 26419139059000045946.zip ───
  🗑️ 删除了 1 个 PDF 垃圾文件
  📄 发现 1 个 OFD 文件
  🔍 解析: ...\26419139059000045946.ofd
    🚉 出发: 三门峡南  到达: 洛阳龙门
    📅 乘车日期: 2026-05-25
    ✅ → 2026-05-25-三门峡南-洛阳龙门.ofd

─── 处理: 26419139059000045947.zip ───
  ...
```

## 踩坑记录

这个脚本看起来简单，但实际踩了 **6 个坑** 才跑通：

### 1. PowerShell ExtractToDirectory 参数陷阱

`[ZipFile]::ExtractToDirectory(src, dest, $true)` 的第三个参数**不是覆盖开关**，而是 `Encoding` 类型参数。

```
错误：无法将"True"转换为"System.Text.Encoding"
```

**正确做法**：用 `ExtractToFile(entry, path, $true)` 逐个条目提取。

### 2. XML 命名空间前缀

XBRL 数据中车站标签带 `rai:` 前缀：

```xml
<rai:DepartureStation>三门峡南</rai:DepartureStation>
```

直接匹配 `<DepartureStation>` 什么都拿不到。

**正确做法**：正则包含命名空间：`<rai:DepartureStation[^>]*>(.*?)</rai:DepartureStation>`

### 3. 乘车日期 ≠ 开票日期

XBRL 中的 `rai:DateOfIssue` 是**开票日期**（你申请发票那天），不是**乘车日期**（你坐车那天）。

乘车日期藏在 `Doc_0/Pages/Page_0/Content.xml` 的 TextCode 里：

```xml
<ofd:TextCode>2026年05月27日</ofd:TextCode>
```

### 4. SSH 编码逃逸（远程执行时）

如果通过 SSH 在远程 Windows 上执行内联 PowerShell 命令，`$`、引号、花括号等特殊字符会被 bash 吃掉。

**正确做法**：SCP 传脚本文件到远程，再执行文件，不要用内联命令。

### 5. PowerShell 输出编码

PowerShell 的 `>` 重定向默认输出 GBK 编码，中文文件名会乱码。

**脚本内解决**：内部处理使用 .NET 的 `StreamReader` 指定 UTF-8 编码读取 XML。

### 6. XBRL 空值处理

部分字段可能标记为 `xsi:nil="true"`，提取后是空字符串，需要检查。

**正确做法**：提取值后做 null/空字符串检查，跳过不完整数据。

## OFD 文件结构

```
*.ofd (实际是 ZIP 包)
├── OFD.xml
├── Doc_0/
│   ├── Document.xml
│   ├── DocumentRes.xml
│   ├── PublicRes.xml
│   ├── Pages/
│   │   └── Page_0/
│   │       └── Content.xml      ← 乘车日期在这里
│   ├── Attachs/
│   │   ├── Attachments.xml
│   │   └── rai_issuer_*.xml     ← 车站信息在这里
│   ├── Res/
│   │   └── image_*.png          ← 发票底图
│   ├── Signs/
│   │   └── ...
│   └── Tpls/
│       └── Tpl_0/
│           └── Content.xml      ← 模板页面（注意不是这个）
```

## License

MIT
