# 企业微信添加统计工具

这个工具用于把每天 ERP 导出的订单详情表、尘封 SCRM 导出的全部已添加表，自动汇总到企业微信添加统计表里。

## 最简单用法

双击：

```text
start_gui.bat
```

打开界面后依次选择：

1. 订单详情表：ERP 当天导出的订单明细。
2. 全部已添加表：尘封 SCRM 导出的全部已添加联系人。
3. 统计模板表：成都&重庆企业微信添加统计。

然后点击“生成统计表”。

生成后的 Excel 默认保存在 `outputs` 文件夹，不会覆盖原文件。默认生成“上级版”，不会新增任何 sheet，只更新原统计表中的日期、应添加数量、实际添加、添加率、合格数、合格率。

## 第一次运行依赖

电脑需要安装 Python 3.10 或更高版本。

项目已经内置了 Excel 处理依赖，正常情况下不需要单独安装 `openpyxl`。

如果某台电脑仍提示缺依赖，可以先双击：

```text
install_dependencies.bat
```

依赖清单在：

```text
requirements.txt
```

当前只需要：

```text
openpyxl
```

如果双击 `start_gui.bat` 没反应，可以双击：

```text
start_gui_debug.bat
```

这个版本会显示错误信息，方便排查。

## 发给完全不会装 Python 的同事

你可以先在自己电脑上双击：

```text
build_exe.bat
```

打包完成后，把这个文件发给别人：

```text
dist\企业微信添加统计工具.exe
```

对方双击 exe 就能打开界面。

## 统计口径

- 统计归属：始终按 ERP 订单表里的“取车操作人”统计，不按 SCRM 的“跟进人”或“创建人”归属。
- 应添加数量：订单先过滤，再统计。历史已添加客户、取车地址命中排除关键词、员工本人订单不计入应添加。
- 历史已添加客户：SCRM“获取联系人时间”早于统计日期 00:00 的客户。
- 实际添加：只统计 SCRM“获取联系人时间”为统计日期当天的新增记录，历史客户不算当天完成。
- 匹配优先级：联系人名称/好友备注精确匹配，其次联系人名称/好友备注包含客户姓名，最后才使用“同取车操作人 + 当天新增”的疑似匹配。
- 疑似匹配：默认只作为内部核对信息，不计入上级版“实际添加”和“合格数”。只有命令行传入 `--count-suspicious` 时才计入。
- 合格数：实际添加且 SCRM 电话是有效 11 位中国手机号，格式为 `^1[3-9]\d{9}$`。
- 统计表回填：只按“门店 + 员工姓名”精确回填，不按员工姓名跨门店兜底。

取车地址排除关键词可在 `wechat_add_stats.py` 里的 `EXCLUDED_PICKUP_ADDRESS_KEYWORDS` 配置，也可命令行传入：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --exclude-pickup-address-keyword "关键词"
```

## 输出内容

默认生成上级版：

- 不新增列。
- 不删除列。
- 不修改表头。
- 不修改 sheet 名。
- 不改变合计行、门店行、员工行结构。
- 不改变原有排版、字体、颜色、合并单元格、列宽。

内部核对版需要命令行使用 `--report-mode internal`，会新增：

- `统计汇总`：按门店和取车操作人汇总后的数字。
- `匹配明细`：每一笔订单是否计入、为什么排除、是否匹配当天新增、是否疑似匹配、SCRM 获取联系人时间、跟进人、创建人、手机号是否合格。
- `异常检查`：订单过滤、匹配、手机号、SCRM 时间异常等统计。

## 命令行用法

如果不使用界面，也可以在项目文件夹运行：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx"
```

指定输出文件：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --output "今日统计.xlsx"
```

指定要更新的 sheet：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --sheet "1日"
```

生成内部核对版：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --report-mode internal
```

指定统计日期：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --date 2026-06-30
```

疑似匹配也计入实际添加：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --count-suspicious
```

读取配置文件：

```powershell
python .\wechat_add_stats.py --orders "订单详情.xlsx" --added "全部已添加.xlsx" --template "企业微信添加统计.xlsx" --config "wechat_add_config.xlsx"
```
