# 样本清单

样本为本项目自制。表中人造数据、公式、图表和纯色 PNG、JPEG 均为测试用途，可随项目复制用于回归。没有真实业务数据或第三方文档。生成和独立核对 Excel 样本所用的工具不随项目分发；运行库与常规回归无需安装这些工具。

## CSV 正样本

`t01-utf-8-sig.csv` 和 `t01-gb18030.csv` 来自同一段手工指定引号及 CRLF 的文本，分别以 UTF-8 BOM 和 GB18030 编码。共 7 条记录，字段数依次为 3、3、3、0、1、4、3。第三条含字段内 CRLF。期望值独立列在 `tests/support.py` 的 `T01` 中。请勿让编辑器或版本控制自动转换换行或编码。

## Excel 样本

XLS 和 XLSX 用于读写、保留、格式转换及异常保护测试。BIFF 偏移均从 OLE `Workbook` 流的第 0 字节算起，指向记录头。

| 文件 | 来源与已核对内容 | 用途 |
| --- | --- | --- |
| `sst.xls` | Spreadsheet::WriteExcel 2.40 创建。工作表“长文本”的 A1 为 `测试中文长字符串` 重复 900 次，共 7,200 个汉字；A2 为文本 `00123`。`SST` 偏移 1143、载荷 8215 字节；`CONTINUE` 偏移 9362、载荷 6205 字节，首字节 `01`。 | M3 解析跨记录宽字符；修改另一格后 A1 逐字一致。 |
| `xls-rows.xls` | xlwt 1.3.0 创建。“原始”和“第二张”两表，第二张为活动表，A1:C1 合并。包含宋体、调色板色、日期、百分比、布尔值、前导零、隐藏列和手工设置的行高。`Workbook` 长度恰为 4,096 字节。 | 验证普通 FAT、MULRK、MULBLANK、BOOLERR、数值、字体保留编号和跨格式样式。 |
| `xls-mini.xls` | 以 xlwt 生成自制的两表报价样本，再由 LibreOffice Calc 24.2.7.2 另存为 Excel 97–2003 文件。`Workbook` 仅 2,813 字节，另有四条 OLE 属性流。 | 验证 MiniFAT、跨两扇区目录、默认列宽、同格式保留和由小流变为普通流。 |
| `xls-rich.xls` | xlwt 1.3.0 创建，A1 的“抬头大字加粗!”分三段指定字体；A3 有 8,100 个 `a` 和两段不同字体的文本。 | 验证富文本分段、字符串表续接和修改其他单元格时的格式保留。 |
| `shared-images.xls` | Spreadsheet::WriteExcel 2.40 创建基础文件。按 [MS-XLS] 将 B1、B2 编成同一共享公式区域，保留缓存 240、160。A1=120、A2=80，分别乘 2。`Formula` 偏移 1803、1875，`ShrFmla` 偏移 1834。两张自制 24×18 PNG 位于 D2、F3。`MSODRAWINGGROUP` 偏移 1141，两个 `MSODRAWING` 位于 1906、2116，对应 `OBJ` 位于 2074、2204。 | M4 验证公式组、锚点、资源提取；无法更新依赖时拒绝局部改写。 |
| `extensions-chart.xlsx` | XlsxWriter 3.3.7 生成。“汇总”表 B2:B3 为 120、80，B4 是 `=SUM(B2:B3)`，指定缓存 200。`xl/worksheets/sheet1.xml` 含 `mc:Ignorable`、`x14ac`、`x14` 数据条与 `extLst`，经绘图关系引用 `xl/charts/chart1.xml`。 | M2 检查未知扩展、图表部件和关系可保留性，无法证明安全时拒绝编辑。 |
| `template.xlsx` | XlsxWriter 3.3.7 生成两表模板，含共享字符串、富文本、内置与自定义格式、定义名称 `amounts`、公式和两幅自制图片。PNG 24×18、JPEG 18×24。 | 模板编辑、图片提取与锚点、结构引用、共享样式、日期和字节级资源核对。 |
| `ex01-calc.xlsx` | liteexcel 按 EX-01 建表，固定第一行行高 24 磅，LibreOffice Calc 24.2.7.2 打开、重算后另存。明细 B4 缓存 200，D2 为 PNG，第二张表为“说明”。 | 外部缓存、原始部件保留、单表 CSV 投影及失效缓存保护。 |

样本创建后使用 olefile 0.47 定位旧版工作簿流；以 xlrd 2.0.2 与 python-calamine 0.12.0 交叉核对 XLS。共享公式和图像记录另做字节检查。外部打开、重算和格式转换过程见[验收记录](../../docs/verification.md)。

构造共享公式时参照 Microsoft [MS-XLS] 修订版 12.2 的 [2.4.127 Formula](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/8e3c6978-6c9f-4915-a826-07613204b244)、[2.4.260 ShrFmla](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/984826cc-8bb7-412b-9907-7bbb9b08b4ad)、[2.5.198.58 PtgExp](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/f9aa266f-f1e9-4341-a232-e9f7ec94b8f1) 与 [2.5.198.118 SharedParsedFormula](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/458bbec0-cd89-4a5d-bf64-576c64896ff0)。

## SHA-256

```text
18d2e277811702a8f176482cbcb3ed11e1fd7ef363c805d10196d3e6cb1fc049  t01-utf-8-sig.csv
302dbff5385c46bb2da7616f22c1a3a98c9133f89d46d1c0c88a7e6a9221db07  t01-gb18030.csv
11bee0e2bf05e9c34344787f92ec944c042b62cfa7ac5dd39b9e1e1190b93fcc  sst.xls
c2d106cda1b61d70b99504358c6e2483cab3ca55890e18b1e6edec9b8f34008c  xls-rows.xls
edaa1178bf580baecb405c02963c279aca4f6afa57a81850d45e9d180c4ce7bd  xls-mini.xls
a19428012eeb971c85c252630ec8a1f8acee9cb03955f7df57557478254aca55  xls-rich.xls
e6f44d2386ba7c490ffff06d0484213a184d223d08d39b661125c99ef6953e56  shared-images.xls
6a366a51d5d25f2d3bc33005227a9bda749d294031a4cadf30c476efa4d252a9  extensions-chart.xlsx
3b44286220fe8b55756a325e7fe69704217f0c96feefaada73d85e1acabc2f0b  template.xlsx
edb5aa95b0a2b40e3bdff7eb1bacff95a6057daf452a56b2ff44b70aa2872482  ex01-calc.xlsx
```
