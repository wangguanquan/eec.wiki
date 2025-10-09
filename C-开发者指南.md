本文是EEC项目相关的介绍，适合有扩展需求的开发者阅读。

### 许可协议
EEC遵循`Apache License 2.0`开源软件许可协议，你可以免费商用、修改、复制和分发本作品或衍生作品，但需要保留原始许可证，详细内容可以搜索Apache2.0协议查看

### 命名规则
原则上类名与xlsx的xml关联且名称相同，例如`Workbook`类对应workbook.xml，`Sheet`对应sheet.xml，`SharedString`对应sharedStrings.xml，`Styles`对应styles.xml，`Relationship`则与具体的实体搭配使用保存引用，如workbook.xml.rels则表示workbook的引用

### 项目结构
为了简化项目复杂度，EEC的读和写分两套独立设计，如Sheet和Row均有两套代码，一套用于Write一套用于Read，独立设计后代码逻辑更单一且可独立优化

当前代码结构：
- annotation # 注解
- drawing    # 图片相关
- entity     # 导出相关
  - csv      # CSV输出格式
  - e7       # xlsx输出格式
  - style    # 样式相关
- hash       # Google BloomFilter简化版，主要用在共享字符串查找
- manager    # 通用类、常量类
- processor  # 转换器(样式转换和值转换)
- reader     # 读功能相关
- util       # 工具类(压缩、日期等工具类)
- validation # 数据验证

xlsx中的x代表xml它格式本质是一堆由xml组成的zip包，感兴趣可以直接解压`unzip abc.xlsx -d abc`查看具体文件结构。其中sheet.xml保存工作表内容，sharedStrings.xml保存共享字符串，，对于这两个文件EEC都是直接使用基础的io流处理，其它的小文件则使用dom4j处理。

### 数据源和输出协议
EEC导出过程中数据源和输出协议是两个重要概念，数据源负责采集数据，输出协议决定数据的输出格式，两者搭配使用。

`SimpleSheet`, `ListSheet`，`ListMapSheet`，`TemplateSheet`，`StatementSheet`，`ResultSetSheet`，`CSVSheet`和`EmptySheet`几种内置的Worksheet，从它们的命名可以看出这几种工作表从不同的数据源取数，经过`ICellValueAndStyle`将数据转换为统一结构和样式并写入`RowBlock`行块中，行块写满后由不同的输出协议`IWorksheetWriter`导出不同格式的文件。

RowBlock是由连续的行组成的行块，它是一个共享的缓冲区，用法同Java中的Buffer一样，可以减少刷盘次数，默认由32个连续行组成一个RowBlock。

![输出协议](./images/example/IO.jpg)

### 导出流程
导出的过程就是按规则生成各种xml然后再压缩为zip格式，下图描述的是导出时序图展示了EEC导出的重要类和方法以及触发时机

![导出时序](./images/example/write_flow.jpg)

