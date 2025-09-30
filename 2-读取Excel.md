### 像TXT文件一样读Excel

使用EEC读取Excel和读取文本文件一样简单，其设计思路和`Files.lines(Path)`一样，EEC使用`ExcelReader#read`静态方法读文件，其内部采用流式操作，当使用某一行数据时才会真正读入内存，所以即使是GB级别的Excel文件也只占用少量内存。

我们可以写一段简单示例来比较读TXT文件和Excel的区别

```java
// 读取TXT文件
@Test public void testReadText() {
    try (Stream<String> line = Files.lines(Paths.get("F:/excel/1.txt"))) {
        // 按行读取并打印
        line.forEach(System.out::println);
    } catch (IOException ex) {
        ex.printStackTrace();
    }
}
// 读取Excel
@Test public void testReadExcel() {
    try (ExcelReader reader = ExcelReader.read(Paths.get("F:/excel/1.xlsx"))) {
        // 按行读取第1个Sheet并打印
        reader.sheet(0).rows().forEach(System.out::println);
    } catch (IOException ex) {
        ex.printStackTrace();
    }
}
```

可以看到，两段代码几乎一致，并且功能也一样，都是按行读取数据并输出。

大多数场景都需要将行数据转为对象然后进行其它逻辑，典型的处理流程可能如下图

```
+------+     +--------+       +--------+      +---------+
| 读取  | ->  | 过滤器1 |  ->   | 过滤器2 |  ->  | 逻辑处理 |
+------+     +--------+       +--------+      +---------+
```

像这种场景使用EEC将非常贴合，因为ExcelReader提供了标准的Stream流，第一层是`Stream<Sheet>`，第二层是`Stream<Row>`，流处理的最大特点就是将大任务拆分成几个小任务。

我们假定一个场景，实现一个提供文件上传功能，该功能允许用户上传商品数据，程序读取文件后进行内容检查（我可不希望上传一些违规的内容污染服务器），最后将检查通过的商品通过商品中台进行商品上架。

这样的经典场景可以使用如下代码实现
```java
// 假定已将文件写到某台服务器或OSS服务器
try (ExcelReader reader = ExcelReader.read(Paths.get("F:/excel/goods.xlsx"))) {
    reader.sheet(0).dataRows()
// 将行数据转为Goods对象
        .map(row -> row.too(Goods.class))

    // 本地的一些检查，检查一些必填项
    .filter(this::validateGoods)

// 合规检查，检查文本或者图片是否违规
        .filter(g -> redLineDetectService.checkText(g.getGoodsName()) && redLineDetectService.checkImage(g.getImage()))

    // 调用商品中台上架
    .forEach(goodsService::publish);
} catch (IOException ex) {
    ex.printStackTrace();
}
```

上面示例展示了一个完整的从读取到过滤到逻辑处理场景，其中的`sheet(0)`表示读取第一个Sheet页，`dataRows()`会读取第一个非空行做为表头解析。

### 批量处理行逻辑

上面的场景示例展现了简明的流处理，但one-by-one上架可能会拖慢系统速度，此时就有批量处理场景，但是标准的流仅提供单行数据，应该如何改进呢？

呃。。。与其说是改进不如说是退化，`Sheet`接口提供iterator和dataIterator两种迭代器，可以使用迭代器收集数据，代码如下：

```java
try (ExcelReader reader = ExcelReader.read(Paths.get("F:/excel/goods.xlsx"))) {
    List<Goods> batch = new ArrayList<>(100);
    for (Iterator<Row> ite = reader.sheet(0).dataIterator(); ite.hasNext(); ) {
        // 行数据转对象
        batch.add(ite.next().to(Goods.class));
        // 满100条批量上架
        if (batch.size() >= 100) {
            goodsService.batchPublish(batch);
            batch.clear();
        }
    }
    // 上架剩余商品
    if (!batch.isEmpty()) {
        goodsService.batchPublish(batch);
    }
} catch (IOException ex) {
    ex.printStackTrace();
}
```

你无需担心OOM，因为Iterator依然是按需加载数据，内存消耗与Stream相当。

### 获取文件包含多少行

EEC并不提供获取总行数的方法（有一个被标记为过时的`Sheet#getSize`方法目前仍然可以使用），推荐使用`Sheet#getDimension`方法替换，该方法会返回一个`Dimension`对象包含`firstRow` `lastRow` `firstColumn` `lastColumn`4个属性，细心的你一定发现了这4个属性将定位整个文档的有效范围。
取有效数据行数可以通过计算`dimension.lastRow - dimension.firstRow + 1`得到。

对于标准的Office Open XML来说该范围值被写到了各worksheet的头部，大致像这样`<dimension ref="A1:F10"/>`，所以标准的Excel可以快速获得。
但是并非所有工具都采用Office标准，比如POI导出的文件就不会写此属性，读取这类文件EEC做如下处理：将指针指向文件末尾，然后读取最后一个单元格的范围，将此范围做为有效数据范围，这有可能导致列范围不准确的问题。

总的来说获取文件范围的时间复杂度趋近于O(1)，需要注意的是**此属性并非可信任**的，最好不要在代码中使用此值做强检验

v0.5.11开始并不会解压原始文件，所以无法用上面的方法将指针移到文件末尾以快速获取最后一个单元格范围，调用`Sheet#getDimension`方法将从头开始匹配单元格范围所以此方法将消耗更多的时间

### 反复读取

Sheet提供`reset`方法，该方法会重置位置到文件头，从而起到反复读取效果，该方法并不会二次解压文件也不会清除SharedString和文件范围等基础信息，所以理论上会比第一次快。看上去像是一个很2的功能，但是某些情况依然有用，比如大文件需要检查某个列是否出现重复值，检查完后再逻辑处理，
因为文件太大我们无法将数据一次读到内存再检查重复和逻辑处理，此时我们就可以使用reset做两次读文件操作

```java
try (ExcelReader reader = ExcelReader.read(Paths.get("F:/excel/large-goods.xlsx"))) {
    Sheet sheet = reader.sheet(0);
    Dimension dimension = sheet.getDimension();
    // 这里没有+1，因为表头占一行
    int maxRow = dimension.lastRow - dimension.firstRow;
    long count = sheet.dataRows().map(row -> row.getString("商品编码")).distinct().count(); // <- 使用distinct去除重复商品编码
    // 如果去重后的结果小于原始结果说明有重复
    if (count < maxRow) {
        throw new IllegalArgumentException("包含重复商品编码");
    }
    
    // 重置
    sheet.reset();
    
    // 和上面的例子一样处理逻辑即可
    sheet.dataRows().map(row -> row.to(Goods.class)).forEach(goodsService::publish);
} catch (IOException ex) {
    ex.printStackTrace();
}
```

### 指定表头位置

从v0.5.6开始EEC支持指定表头你可以通过`Sheet#header(fromRowNum, toRowNum)`来指定表头的位置，如上面实例中第7行为表头，则可以使用

```java
List<Goods> list = reader.sheet(0).reset()
     .header(7) // 指定第7行为表头
     .rows().map(row -> row.to(Goods.class)).collect(Collectors.toList());
```

对于多行表头的读取可以参照 [多行表头转对象](./如何设置多行表头)

### JDBC式读取

除了上面使用`row#to`或者`rot#too`方式将行数据直接转对象外，我们还可以使用类似于JDBC方式更原始的获取单元格的值，这种更底层的方式在复杂环境中尤为有效，比如多行表头或者非表格读取

```java
List<O> list = reader.sheet(0).rows().map(row -> {
    // ... 其它解析
    O o = new O();
    o.total = row.getInt(0);       // 获取总计
    o.formula = row.getFormula(0); // 获取计算总计的公式
    return o;
}).collect(Collectors.toList());

```

### 行转Map

v0.5.6 Row提供toMap方法将行数据转为字典类型，为保证列顺序实际返回类型为LinkedHashMap，如果使用`Sheet#dataRows`或`Sheet#header`指定表头则字典的Key为表头文本，Value为表头对应的列值，
如果未指定表头那将以列索引做为Key，与导出指定的colIndex一样索引从0开始。对于多行表头字典Key将以`行1:行2:行n`的格式进行拼接，横向合并的单元格将自动将值复制到每一列，而纵向合并的单元格则不会复制

关于单元格类型的特殊说明：行数据转对象时会根据对象定义进行一次类型转换，将单元格的值转为对象定义中的类型，但是转为字典时却不会有这一步 逻辑，类型是根据excel中的值进行粗粒度转换，例如数字类型如果带有日期格式化则会返回一个Timestamp类型， 所以最终的数据类型可能与预期有所不同

有如下Excel文件
![](./images/multiheader/multi-header2.jpg)

使用toMap方法示例

不指定表头行将列索引将做为Key

```java
reader.sheet(0).asFullSheet().copyOnMerged()
    .rows().map(org.ttzero.excel.reader.Row::toMap).forEach(System.out::println);

// 控制台输出
{0=姓名, 1=性别, 2=证书, 3=证书, 4=证书, 5=年龄, 6=教育, 7=教育}
{0=姓名, 1=性别, 2=编号, 3=类型, 4=等级, 5=年龄, 6=教育1, 7=教育2}
{0=暗月月, 1=男, 2=1, 3=数学, 4=3, 5=30, 6=教育a, 7=教育b}
{0=暗月月, 1=男, 2=2, 3=语文, 4=1, 5=30, 6=教育a, 7=教育c}
{0=暗月月, 1=男, 2=3, 3=历史, 4=1, 5=30, 6=教育b, 7=教育c}
{0=张三, 1=女, 2=1, 3=英语, 4=1, 5=20, 6=教育d, 7=教育d}
{0=张三, 1=女, 2=5, 3=物理, 4=7, 5=20, 6=教育x, 7=教育x}
{0=李四, 1=男, 2=2, 3=语文, 4=1, 5=24, 6=教育c, 7=教育a}
{0=李四, 1=男, 2=3, 3=历史, 4=1, 5=24, 6=教育b, 7=教育c}
{0=王五, 1=男, 2=1, 3=高数, 4=2, 5=28, 6=教育c, 7=教育a}
{0=王五, 1=男, 2=2, 3=JAvA, 4=3, 5=28, 6=教育b, 7=教育c}
```

指表头时以表头行做为Key

```java
reader.sheet(0).header(1, 2).rows().map(org.ttzero.excel.reader.Row::toMap).forEach(System.out::println);

// 控制台输出
                              注意此处 ↓ 拼接"证书:类型"做为表头
{姓名=暗月月, 性别=男, 证书:编号=1, 证书:类型=数学, 证书:等级=3, 年龄=30, 教育:教育1=教育a, 教育:教育2=教育b}
{姓名=, 性别=, 证书:编号=2, 证书:类型=语文, 证书:等级=1, 年龄=, 教育:教育1=教育a, 教育:教育2=教育c} // <- 注意此行
{姓名=, 性别=, 证书:编号=3, 证书:类型=历史, 证书:等级=1, 年龄=, 教育:教育1=教育b, 教育:教育2=教育c} // <- 注意此行
{姓名=张三, 性别=女, 证书:编号=1, 证书:类型=英语, 证书:等级=1, 年龄=20, 教育:教育1=教育d, 教育:教育2=教育d}
{姓名=, 性别=, 证书:编号=5, 证书:类型=物理, 证书:等级=7, 年龄=, 教育:教育1=教育x, 教育:教育2=教育x}
{姓名=李四, 性别=男, 证书:编号=2, 证书:类型=语文, 证书:等级=1, 年龄=24, 教育:教育1=教育c, 教育:教育2=教育a}
{姓名=, 性别=, 证书:编号=3, 证书:类型=历史, 证书:等级=1, 年龄=, 教育:教育1=教育b, 教育:教育2=教育c}
{姓名=王五, 性别=男, 证书:编号=1, 证书:类型=高数, 证书:等级=2, 年龄=28, 教育:教育1=教育c, 教育:教育2=教育a}
{姓名=, 性别=, 证书:编号=2, 证书:类型=JAvA, 证书:等级=3, 年龄=, 教育:教育1=教育b, 教育:教育2=教育c}
```

上面的输出可以看到除表头外所有合并的单元格只有第1个单元格有值其它单元格均为NULL，若要使合并单元格的其它合并项也有值可以将Sheet转为MergedSheet即可。

```java
reader.sheet(0).asFullSheet().copyOnMerged() // <- 转为FullSheet并复制合并单元格
    .header(1, 2).rows().map(org.ttzero.excel.reader.Row::toMap).forEach(System.out::println);

// 控制台输出
{姓名=暗月月, 性别=男, 证书:编号=1, 证书:类型=数学, 证书:等级=3, 年龄=30, 教育:教育1=教育a, 教育:教育2=教育b}
{姓名=暗月月, 性别=男, 证书:编号=2, 证书:类型=语文, 证书:等级=1, 年龄=30, 教育:教育1=教育a, 教育:教育2=教育c} // <- 注意此行
{姓名=暗月月, 性别=男, 证书:编号=3, 证书:类型=历史, 证书:等级=1, 年龄=30, 教育:教育1=教育b, 教育:教育2=教育c} // <- 注意此行
{姓名=张三, 性别=女, 证书:编号=1, 证书:类型=英语, 证书:等级=1, 年龄=20, 教育:教育1=教育d, 教育:教育2=教育d}
{姓名=张三, 性别=女, 证书:编号=5, 证书:类型=物理, 证书:等级=7, 年龄=20, 教育:教育1=教育x, 教育:教育2=教育x}
{姓名=李四, 性别=男, 证书:编号=2, 证书:类型=语文, 证书:等级=1, 年龄=24, 教育:教育1=教育c, 教育:教育2=教育a}
{姓名=李四, 性别=男, 证书:编号=3, 证书:类型=历史, 证书:等级=1, 年龄=24, 教育:教育1=教育b, 教育:教育2=教育c}
{姓名=王五, 性别=男, 证书:编号=1, 证书:类型=高数, 证书:等级=2, 年龄=28, 教育:教育1=教育c, 教育:教育2=教育a}
{姓名=王五, 性别=男, 证书:编号=2, 证书:类型=JAvA, 证书:等级=3, 年龄=28, 教育:教育1=教育b, 教育:教育2=教育c}
```

### isEmpty与isBlank的区别

v0.5.6提供了新的空单元格判断方法`Row#isBlank`，该方法与原有的`Row#isEmpty`的区别在于`isEmpty`的判断逻辑是只要包含值和样式（格式化/边框/填充/字体/对齐等）的任何一样都会判定为`否`，而`isBlank`仅判断单元格的值、值、值，只要单元格无值则判定为`是`

效果如下图所示，单元格仅有背景颜色时`isEmpty`返回False，`isBlank`返回True

![isBlank](./images/others/blank_empty.png)

### 读取行号

你可以使用`Row#getRowNum`方法或者使用`@RowNum`注解来获取原始文件行号，与你打开Excel所见一样此行号从1开始

### 额外属性

v0.5.11支持指定额外属性以丰富Row转对象时的列匹配，目前支持的属性有`Force Import`(无ExcelColumn注解强制匹配), `Ignore Case `(忽略大小写)和`Camel Case`(下划线转驼峰)三种属性，*属性间可以自由组合*

```java
reader.sheet(0)
    .forceImport()             // <- 没有ExcelColumn注解的列使用field name匹配
    .headerColumnIgnoreCase()  // <- 忽略大小写匹配
    .headerColumnToCamelCase() // <- 下划线转驼峰匹配
    .dataRows().map(row -> row.to(U.class))
    .collect(Collectors.toList());
```

### Sheet和FullSheet的区别
`FullSheet`是`Sheet`的一个补充，`Sheet`支持读取单元格的值和样式满足基本的读数需求，`FullSheet`支持读取如合并、筛选等额外信息，如果有合并单元格并且使用`copyOnMerged`复制单元格的信息性能会有所下降，除此之外两个工作表并无太大差别

### xlsx和xls格式

POI处理xls消耗内存极大，往往读几MB的文件就需要上百MB内存，使用EEC则不会有这个问题，读取xls依然按需加载所以EEC读取xls只需要极小的内存，极限测试约**1G**的100万行xls文件，使用POI需要约**5G**内存，而EEC仅需要**7MB**内存。
EEC统一了两种格式的API，换句话说你不需要关心该文件是xls还是xlsx，读取时EEC根据文件头来判断格式，然后选择使用何种方式解析文件。

EEC和POI进行了极限内存测试，也就是跑完测试不抛异常时的最小内存，结果如下。

描述 | 1w/6.9M | 5w/35M | 10w/71M | 50w/487M | 100w/978M
----|---------:|------:|--------:|---------:|----------:
EEC | 3M | 3M | 3M | 5M | 7M
POI | 50M | 220M | 440M | 2400M | 5000M

从上图可以看出随着文件逐渐增大POI所需内存也逐渐增大，读取文件所需的内存甚至远远超过文件本身的大小，而EEC读文件所需内存一直比较平稳且远低于POI，基本可以在10MB下完成大文件读取。