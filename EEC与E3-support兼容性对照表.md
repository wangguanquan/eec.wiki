eec支持xlsx格式读取/写入，eec-e3-support支持xls格式读取，后者依赖前者，但是两个工具经常不在一起发版，版本可能存在不兼容的情况。

下面列出两者相互兼容的映射表

<table>
<thead>
<tr><th>eec</th><th style="width:160px">更新说明</th><th>eec-e3-support</th></tr>
</thead>
<tbody>
<tr><td>0.5.7</td><td>2023-02-17
- 修复读取font-size时因为浮点数造成异常
- 修复auto-size重置列宽时抛Buffer异常
- 新增 #setRowHeight, #setHeaderRowHeight 方法设置行高
</td><td rowspan="2">0.5.6</td></tr>
<tr><td>0.5.6</td><td>2023-01-07
- 读取文件时支持指定表头，对于多行表头尤为有效
- 提供Row#toMap方法将行数据转为LinkedHashMap(#294)
- 提供Row#isBlank方法用于判断所有单元格的值是否为空(#314)
- 读取文件转时支持自定义HeaderRow
- 读文件时支持获取单元格样式
- 修复部分BUG(#308, #320, #323)
</td></tr>
<tr><td>0.5.5</td><td>2022-11-07
- Row转对象时如果出异常将提示具体的行和列信息(#284)
- 导出结束后删除zip包(#296)
- 修复部分BUG(#297,#298)
</td><td rowspan="2">0.5.4</td></tr>
<tr><td>0.5.4</td><td>2022-08-28
- 支持显示/隐藏网络线
- 支持显示/隐藏指定列
- 字体增加"删除线"样式
- Comment增加width和height两属性，用于调整批注大小
- BIFF8Sheet支持reset重置流用于反复读取
- 修复部分BUG(#282,#285)
</td></tr>
<tr><td>0.5.3</td><td>2022-07-25
- 修复导出时日期少6天的问题(#269)
- 支持多个ExcelColumn注解，可以实现多行表头(#210)
- 微调表格样式使其更突出内容
- 优化自动计算列宽的算法使其更精准
- 修复部分BUG(#264,#265)
</td><td rowspan=4>0.5.0</td></tr>
<tr><td>0.5.2</td><td>2022-07-16
- (严重)修复大量单元格字节超过1k时导致SST索引读取死循环问题(#258)
- StatementSheet&ResultSetSheet添加StyleProcessor实现整行样式调整(#235)
- 修复部分BUG(#257, #260)
</td></tr>
<tr><td>0.5.1</td><td>2022-07-10
- 提升对非标准Office OpenXML生成的excel读取兼容性(#245, #247)
- 提升读取Excel时Row转Java对象的兼容性(#254)
- 修复部分BUG(#249, #252)
</td></tr>
<tr><td>0.5.0</td><td>2022-05-22
- 增加StyleDesign用于样式处理（单元格或者整行样式处理）
- 增加FreezePanes用于冻结网格
- 修改部分BUG(#227,#232,#238,#243)
- 读取文件支持自定义注解转对象(#237)
</td></tr>
<tr><td>0.4.14</td><td>2021-12-19
- 提高对Numbers转xlsx的兼容性
- 值转换从原来的int类型扩大为Object
- 增加@RowNum注解，用于注入行号
- 修改ListSheet.EntryColumn的访问权限，方便实现更多高级特性
- 支持单列数字无表头导出，现在可以简单的导出`List<String>`数据
- 修复已知BUG(#197,#202，#205,#219)
- 将com.google.common包重命名为org.ttzero.excel.common解决内嵌引起的包冲突(#200)
</td><td rowspan="2">0.4.13</td></tr>
<tr><td>0.4.13</td><td>2021-08-09
- 支持xls获取图片
- `@ExcelColumn`注解增加`colIndex`属性，用于指定列顺序(#188)
- 读取文件时`Worksheet#getIndex()`返回Sheet在文件中的下标而非id，并取消按id排序(#193)
- 修复部分BUG(#182,#190)
</td></tr>
<tr><td>0.4.12.1</td><td>2021-05-20
- Hotfix：HeaderStyle注解设置某列cell颜色会影响所有表头样式
</td><td rowspan="3">0.4.11</td></tr>
<tr><td>0.4.12</td><td>2021-05-18
- 增加获取图片功能(#168)
- 支持row()方法转对象(#175)
- 读取文件默认使用包装类而非基本类型，为了方便处理Null类型(#177)
- 增加`@HeaderStyle`注解自定义头部样式，本次仅引入颜色的定制，后续将提供更丰富的样式支持
</td></tr>
<tr><td>0.4.11</td><td>2021-03-28
- 修复导出时删除特殊字符的问题
- 增加wrapText属性控制单元格自动换行
- 增加forceExport属性来强制没有@ExcelColumn注解的属性
- 兼容非标准化BOF记录解析
- 优化short-sector解析
- 极大提升读取xls兼容性(兼容某些版本所有数据都写在short-sector中的处理；提升大文件CONTINUE块解析的容错性；提升某些版本没有short-sector的容错性)
- 增加对EXTSST的解析
</td></tr>
<tr><td>0.4.10</td><td>2021-01-07
- 增加兼容性（Office for Mac）
- 修复部分BUG(#147,#148,#159,#161)
</td><td>0.4.10</td></tr>
<tr><td>0.4.9</td><td>2020-11-15
- 修复读取文件时的BUG(#146)
- 增加读取高版本Office导出的xls文件格式的兼容性
</td><td>0.4.9</td></tr>
<tr><td>0.4.8</td><td>2020-10-09
- ExcelColumn注解增加format属性来支持自定义单元格格式化
- 为减少数据泄露风险，现在对象属性必须明确指定ExcelColumn注解才会被导出
</td><td rowspan="3">0.4.6</td></tr>
<tr><td>0.4.7</td><td>2020-08-14
- 安全更新，修复dom4j小于2.1.3版本可能启用XXE攻击。
- ExcelColumn注解增加comment属性，允许在Excel列头添加“批注”功能
- 修复一些已知BUG
</td></tr>
<tr><td>0.4.6</td><td>2020-04-20
- 优化SharedStringTable
- 支持读取Excel97~2003文件(需要依懒eec-e3-support)
- 修复一些已知BUG
</td></tr>
</tbody>
</table>