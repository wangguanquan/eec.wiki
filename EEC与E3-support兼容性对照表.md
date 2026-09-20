eec支持xlsx格式读取/写入，eec-e3-support支持xls格式读取，后者依赖前者，但是两个工具经常不在一起发版，版本可能存在不兼容的情况。

下面列出两者相互兼容的映射表

<table>
<thead>
<tr><th>eec</th><th>更新说明</th><th>eec-e3-support</th></tr>
</thead>
<tbody>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.30">0.5.30</a></td><td>2026-09-16<br/>
- 增加单个Sheet页超4G的支持(#478)<br/>
- 修复静态共享可变对象导致的线程安全问题(#479)<br/>
- 修复文件超过2G导出内容有概率不完整的问题<br/>
- 修复读科学计数法的检测问题
</td><td rowspan="6">0.5.25</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.29">0.5.29</a></td><td>2026-07-03<br/>
- 修复静态共享可变对象导致的线程安全问题(#375,#473)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.28">0.5.28</a></td><td>2026-04-26<br/>
- 修复FullSheet部分情况下读取公式时出现越界问题(#470)<br/>
- 提供更丰富方法修改表头样式
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.27">0.5.27</a></td><td>2025-10-28<br/>
- 支持级联下拉框(#444)<br/>
- 修复Validation内容超过255时打开文件异常的问题<br/>
- TemplateSheet支持复制Validation
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.26">0.5.26</a></td><td>2025-09-29<br/>
- 支持PUSH模式主动<a href="1-导出Excel#分批写数据">分批写数据</a>（目前只有继承于ListSheet的类支持）<br/>
- 修复指定表头行之前有空行时会自动跳过空行取第一个非空行做为表头的问题(#456)<br/>
- 优化Row#lastColumnIndex计算逻辑，调整后将不再自动对齐(#454)<br/>
- 删除CalcSheet和MergeSheet
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.25">0.5.25</a></td><td>2025-09-09<br/>
- 读取文件时增加单引号转义处理(#438)<br/>
- 除除获取系统用户名做为默认创建人的逻辑以避免信息泄漏<br/>
- 支持使用setStartCoordinate来指定表格的输出起始坐标<br/>
- 修复自动分页后globalStyleIndex全局样式丢失问题(#442)<br/>
- 修复TemplateSheet列表只有2行数据且表格下方有合并单元格时造成样式混乱的问题(#450)<br/>
- 修复某些情况因单元格未重置长度导致超出下标的单元格被输出的问题<br/>
- 修复某些情况下CSV读取行结束判断问题导致两行合并为一行的问题<br/>
- 修复某些情况下无法读取公式的问题
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.24">0.5.24</a></td><td>2025-06-04<br/>
- 修复某种情况下读取文件抛OOM异常(#435)
</td><td rowspan="3">0.5.22</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.23">0.5.23</a></td><td>2025-05-06<br/>
- 修复读取图片时某些特殊设置造成读取异常<br/>
- 修复某些情况下读取共享字符串异常<br/>
- 修复指定自定义表头且指定headerRow为1时不跳过表头行的问题<br/>
- 修复Dimension#toReferer方法计算结束坐标错误<br/>
- 模板工作表新增useOriginalSheetName方法使导出的文件保持源Sheet名<br/>
- Dimension#of方法新增特性，冒号后面无坐标时表示列尾
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.22">0.5.22</a></td><td>2025-02-23<br/>
- 开放性能模式提升导出速度，<a href="1-导出Excel#性能模式">参考性能模式</a><br/>
- 支持读取批注，xls暂不支持(#418)<br/>
- 支持跨工作表引用Validation(#420)<br/>
- 优化读取图片，过滤隐藏、重复节点(#414)<br/>
- 模板工作表增加默认日期格式化
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.21">0.5.21</a></td><td>2024-12-24<br/>
- 提升Excel转CSV时对时间类型的兼容性(#409)<br/>
- Excel转CSV时保持Excel中的空行位置<br/>
- 提升添加批注的便利性并开放批注的字体属性<br/>
- 模板导出支持File和Buffer图片类型<br/>
- 修复CSVSheet默认分割符设置为0x0的过失问题<br/>
- 修复导出批注数量超过57344时抛异常的BUG(#404)<br/>
- Converter方法增强，入参由String改为Row和Cell方便扩展(#405)
</td><td rowspan="3">0.5.19</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.20">0.5.20</a></td><td>2024-11-13<br/>
- 新增SimpleSheet简单工作表，简化导出的数据格式<br/>
- CSVSheetWriter新增分隔符delimiter属性<br/>
- 提升OpenJDK8-21的兼容性
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.19">0.5.19</a></td><td>2024-09-22<br/>
- 支持增加自定义属性<br/>
- 支持设置“只读”标识，设置只读后打开Excel后无法编辑<br/>
- 删除部分已标记为过时的方法
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.18">0.5.18</a></td><td>2024-08-13<br/>
- 增加CSVSheet的兼容性, Excel转CSV支持保存BOM<br/>
- 增加ResultSetSheet的类型兼容性<br/>
- ListMapSheet支持泛型<br/>
- 删除I18N相关代码降低复杂度<br/>
- 精简BloomFilter降低复杂度，精简后仅支持String类型
</td><td rowspan="4">0.5.15</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.17">0.5.17</a></td><td>2024-07-18<br/>
- 修复部分情况下Row#toMap抛下标越界问题(#380)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.16">0.5.16</a></td><td>2024-06-29<br/>
- 输入转换Converter#reversion增加数据类型提升扩展性(#376)， [兼容问题参考](./版本兼容性升级指引)<br/>
- 修复读取自定义theme颜色会出现偏差的问题
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.15">0.5.15</a></td><td>2024-05-21<br/>
- 修复onProgress出现越界问题<br/>
- 修复data-supplier计算offset出现偏差使得导出数据缺失的问题<br/>
- 删除部分已标记为过时的方法
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.14">0.5.14</a></td><td>2024-04-22<br/>
- 新增数据验证Validation<br/>
- 新增超链接注解Hyperlink<br/>
- 新增模板工作表TemplateSheet<br/>
- 新增TypeCastException用于Row转对象时如果出现类型转换异常时携带行列等信息<br/>
- ListSheet新增data-supplier减化分片开发难度<br/>
- 新增zoomScale扩展属性支持设置工作表缩放比例<br/>
- 修复读取双色填充样式时抛异常
</td><td>0.5.14</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.13">0.5.13</a></td><td>2024-02-20<br/>
- logback安全更新<br/>
- 新增全属性工作表FullSheet以读取更多属性，它集合了MergeSheet和CalcSheet的功能<br/>
- 新增扩展属性AutoFilter用于添加列筛选功能<br/>
- 修复继承自ListSheet的工作表初始无法获取对象类型导致单元格空白的问题<br/>
- 修复部分场景下边框颜色无法设置的问题<br/>
- 修复部分Excel的indexed颜色与标准有所不同导致获取颜色不正确的问题<br/>
- 修复部分场景读取Excel发生IndexOutOfBound异常<br/>
- 修复HeaderStyle注解设置样式时，字段样式被全局样式替换的问题
</td><td>0.5.13</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.12">0.5.12</a></td><td>2023-11-26<br/>
- 移除watch改用slf4j输出日志<br/>
- 新增进度窗口`onProgress`<br/>
- 优化自适应列宽算法使其支持更多字体和大小<br/>
- 数据转换器功能增强，ExcelColumn增加converter属性以支持导出/导入时双向数据转换(#362)<br/>
- 支持读取xlsx格式wps的内嵌图片(#363)<br/>
- <b>部分类的注释改为中文，后续会将全部注释改为中文</b>
</td><td>0.5.12</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.11">0.5.11</a></td><td>2023-10-08<br/>
- 优化ExcelReader性能<br/>
- 增加`setHeaderColumnReadOption`方法提高ExcelReader丰富性<br/>
- 修复读取16进制转义字符时出现乱码问题<br/>
- 修复非法UTF8字符导致写文件异常<br/>
- 无数据且能获取表头信息时正常写表头(#361)<br/>
- 屏蔽JDK17以上版本使用ExcelReader抛异常的问题
</td><td>0.5.11</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.10">0.5.10</a></td><td>2023-08-20<br/>
- 修复单元格长度过长导致内容错位的异常(#354)<br/>
- 支持导出图片
</td><td>0.5.10</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.9">0.5.9</a></td><td>2023-05-10<br/>
- 修复dom4j默认构造器容易造成XXE安全漏洞<br/>
- v0.5.x 升级到 v0.5.9<br/>
- v0.4.x 升级到 v0.4.15
</td><td rowspan="2">0.5.8</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.8">0.5.8</a></td><td>2023-04-08<br/>
- 删除部分已标记为过时的方法和类，兼容处理请查看[wiki升级指引]<br/>
- 重命名xxOddFill为xxZebraLine<br/>
- 修复自动分页后打开文件弹出警告<br/>
- 取消默认斑马线，增加XMLZebraLineCellValueAndStyle自定义斑马线<br/>
- 表头背景从666699调整为E9EAEC，斑马线颜色从EFF5EB调整为E9EAEC<br/>
- 单个Column可以指定auto-size属性(#337)<br/>
- 提供入口自定义处理未知的数据类型<br/>
- 导出数据支持指定起始行号(#345)<br/>
- 修复xls解析RK Value丢失精度问题<br/>
- 修复部分已知BUG(#334, #342, #346)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.7">0.5.7</a></td><td>2023-02-17<br/>
- 修复读取font-size时因为浮点数造成异常<br/>
- 修复auto-size重置列宽时抛Buffer异常<br/>
- 新增 #setRowHeight, #setHeaderRowHeight 方法设置行高
</td><td rowspan="2">0.5.6</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.6">0.5.6</a></td><td>2023-01-07<br/>
- 读取文件时支持指定表头，对于多行表头尤为有效<br/>
- 提供Row#toMap方法将行数据转为LinkedHashMap(#294)<br/>
- 提供Row#isBlank方法用于判断所有单元格的值是否为空(#314)<br/>
- 读取文件转时支持自定义HeaderRow<br/>
- 读文件时支持获取单元格样式<br/>
- 修复部分BUG(#308, #320, #323)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.5">0.5.5</a></td><td>2022-11-07<br/>
- Row转对象时如果出异常将提示具体的行和列信息(#284)<br/>
- 导出结束后删除zip包(#296)<br/>
- 修复部分BUG(#297,#298)<br/>
</td><td rowspan="2">0.5.4</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.4">0.5.4</a></td><td>2022-08-28<br/>
- 支持显示/隐藏网络线<br/>
- 支持显示/隐藏指定列<br/>
- 字体增加"删除线"样式<br/>
- Comment增加width和height两属性，用于调整批注大小<br/>
- BIFF8Sheet支持reset重置流用于反复读取<br/>
- 修复部分BUG(#282,#285)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.3">0.5.3</a></td><td>2022-07-25<br/>
- 修复导出时日期少6天的问题(#269)<br/>
- 支持多个ExcelColumn注解，可以实现多行表头(#210)<br/>
- 微调表格样式使其更突出内容<br/>
- 优化自动计算列宽的算法使其更精准<br/>
- 修复部分BUG(#264,#265)
</td><td rowspan=4>0.5.0</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.2">0.5.2</a></td><td>2022-07-16<br/>
- (严重)修复单元格字节超过1k时导致SST索引读取死循环问题(#258)<br/>
- StatementSheet&ResultSetSheet添加StyleProcessor<br/>&nbsp;&nbsp;&nbsp;&nbsp;实现整行样式调整(#235)<br/>
- 修复部分BUG(#257, #260)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.1">0.5.1</a></td><td>2022-07-10<br/>
- 提升对非标准Office OpenXML生成的excel读取兼容性(#245, #247)<br/>
- 提升读取Excel时Row转Java对象的兼容性(#254)<br/>
- 修复部分BUG(#249, #252)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.5.0">0.5.0</a></td><td>2022-05-22<br/>
- 增加StyleDesign用于样式处理（单元格或者整行样式处理）<br/>
- 增加FreezePanes用于冻结网格<br/>
- 修改部分BUG(#227,#232,#238,#243)<br/>
- 读取文件支持自定义注解转对象(#237)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.14">0.4.14</a></td><td>2021-12-19<br/>
- 提高对Numbers转xlsx的兼容性<br/>
- 值转换从原来的int类型扩大为Object<br/>
- 增加@RowNum注解，用于注入行号<br/>
- 修改ListSheet.EntryColumn的访问权限，方便实现更多高级特性<br/>
- 支持单列数字无表头导出，现在可以简单的导出`List<String>`数据<br/>
- 修复已知BUG(#197,#202，#205,#219)<br/>
- 将com.google.common包重命名为<br/>&nbsp;&nbsp;&nbsp;&nbsp;org.ttzero.excel.common解决内嵌引起的包冲突(#200)
</td><td rowspan="2">0.4.13</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.13">0.4.13</a></td><td>2021-08-09<br/>
- 支持xls获取图片<br/>
- `@ExcelColumn`注解增加`colIndex`属性，用于指定列顺序(#188)<br/>
- 读取文件时`Worksheet#getIndex()`返回Sheet在文件中的下标而非id(#193)<br/>
- 修复部分BUG(#182,#190)
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.12.1">0.4.12.1</a></td><td>2021-05-20<br/>
- Hotfix：HeaderStyle注解设置某列cell颜色会影响所有表头样式
</td><td rowspan="3">0.4.11</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.12">0.4.12</a></td><td>2021-05-18<br/>
- 增加获取图片功能(#168)<br/>
- 支持row()方法转对象(#175)<br/>
- 读取文件默认使用包装类而非基本类型，为了方便处理Null类型(#177)<br/>
- 增加`@HeaderStyle`注解自定义头部样式
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.11">0.4.11</a></td><td>2021-03-28<br/>
- 修复导出时删除特殊字符的问题<br/>
- 增加wrapText属性控制单元格自动换行<br/>
- 增加forceExport属性来强制没有@ExcelColumn注解的属性<br/>
- 兼容非标准化BOF记录解析<br/>
- 优化short-sector解析<br/>
- 极大提升读取xls兼容性<br/>
- 增加对EXTSST的解析
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.10">0.4.10</a></td><td>2021-01-07<br/>
- 增加兼容性（Office for Mac）<br/>
- 修复部分BUG(#147,#148,#159,#161)
</td><td>0.4.10</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.9">0.4.9</a></td><td>2020-11-15<br/>
- 修复读取文件时的BUG(#146)<br/>
- 增加读取高版本Office导出的xls文件格式的兼容性
</td><td>0.4.9</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.8">0.4.8</a></td><td>2020-10-09<br/>
- ExcelColumn注解增加format属性来支持自定义单元格格式化<br/>
- 为减少数据泄露风险，现在对象属性必须明确指定<br/>&nbsp;&nbsp;&nbsp;&nbsp;ExcelColumn注解才会被导出
</td><td rowspan="3">0.4.6</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.7">0.4.7</a></td><td>2020-08-14<br/>
- 安全更新，修复dom4j小于2.1.3版本可能启用XXE攻击。<br/>
- ExcelColumn注解增加comment属性，允许在Excel列头添加“批注”功能<br/>
- 修复一些已知BUG
</td></tr>
<tr><td><a href="https://github.com/wangguanquan/eec/releases/tag/v0.4.4">0.4.6</a></td><td>2020-04-20<br/>
- 优化SharedStringTable<br/>
- 支持读取Excel97~2003文件(需要依懒eec-e3-support)<br/>
- 修复一些已知BUG
</td></tr>
</tbody>
</table>