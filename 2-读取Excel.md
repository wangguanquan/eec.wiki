### 像TXT文件一样读Excel

使用EEC读取Excel和读取文本文件一样简单，其设计思路和`Files.lines(Path)`一样，EEC使用`ExcelReader#read`静态方法读文件，其内部采用流式操作，当使用某一行数据时才会真正读入内存，所以即使是GB级别的Excel文件也只占用少量内存。

我们可以写一段简单示例来比较读TXT文件和Excel的区别

```java
// 读取TXT文件
@Test public void testReadText() {
    try (Stream<String> line = Files.lines(Paths.get("./1.txt"))) {
        // 按行读取并打印
        line.forEach(System.out::println);
    } catch (IOException ex) {
        ex.printStackTrace();
    }
}
// 读取Excel
@Test public void testReadExcel() {
    try (ExcelReader reader = ExcelReader.read(Paths.get("./1.xlsx"))) {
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
+------+     +-------+      +--------+      +---------+
| 读取 | ->  | 过滤器1 |  ->  | 过滤器2 |  ->  | 逻辑处理 |
+------+     +-------+      +--------+      +---------+
```

像这种场景使用EEC将非常贴合，因为ExcelReader提供了标准的Stream流，第一层是`Stream<Sheet>`，第二层是`Stream<Row>`，流处理的最大特点就是将大任务拆分成几个小任务。

我们假定一个场景，实现一个提供文件上传功能，该功能允许用户上传商品数据，程序读取文件后进行内容检查（我可不希望上传一些违规的内容污染服务器），最后将检查通过的商品通过商品中台进行商品上架。

这样的经典场景可以使用如下代码实现
```java
// 假定已将文件写到某台服务器或OSS服务器
try (ExcelReader reader = ExcelReader.read(Paths.get("./goods.xlsx"))) {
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
try (ExcelReader reader = ExcelReader.read(Paths.get("./goods.xlsx"))) {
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

总的来说获取文件范围的时间复杂度趋近于O(1)，需要注意的是此属性并非可信任的，最好不要在代码中使用此值做强检验

v0.5.11开始并不会解压原始文件，所以无法用上面的方法将指针移到文件末尾以快速获取最后一个单元格范围，调用`Sheet#getDimension`方法将从头开始匹配单元格范围所以此方法将消耗更多的时间

### 反复读取

Sheet提供`reset`方法，该方法会重置位置到文件头，从而起到反复读取效果，该方法并不会二次解压文件也不会清除SharedString和文件范围等基础信息，所以理论上会比第一次快。看上去像是一个很2的功能，但是某些情况依然有用，比如大文件需要检查某个列是否出现重复值，检查完后再逻辑处理，
因为文件太大，我们无法将数据一次读到内存再检查重复和逻辑处理，此时我们就可以使用reset做两次读文件操作

```java
try (ExcelReader reader = ExcelReader.read(Paths.get("./large-goods.xlsx"))) {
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

### 无表头/多表头转对象

除了根据表头字段与ExcelColumn映射外EEC也支持通过colIndex(列下标)映射，colIndex从0开始

假如有如下没有表头的列表我们可以使用以下3步来处理

![simple excel no header](./images/reader/simple%20excel%20nohead.png)

- 第一步，定义一个Java Bean使用colIndex映射，对于特殊处理的字段我们也可以定义一个额外的方法并加上ExcelColumn注解来解决类型转换异常情况，就像下面对价格处理一样

```java
public static class Goods {
    private BigDecimal price;
    @ExcelColumn(colIndex = 1)
    private String buyNo;
    @ExcelColumn(colIndex = 4)
    private Double weight;
    @ExcelColumn(colIndex = 5)
    private String brandName;
    @ExcelColumn(colIndex = 2)
    private String productName;
    @ExcelColumn(colIndex = 0)
    private String goodsNo;
    @RowNum
    private Integer rowNum;

    // 特殊处理，兼容一些类型转换异常的情况
    @ExcelColumn(colIndex = 3)
    public void setPriceString(String price) {
        if (StringUtil.isNotEmpty(price)) {
            try {
                this.price = new BigDecimal(price);
            } catch (NumberFormatException e) {
                // Ignore
            }
        }
    }

    @Override
    public String toString() {
        return "rowNum: " + rowNum + " => goodsNo: " + goodsNo + ", buyNo: " + buyNo + ", price: " + price + ", weight: " + weight + ", brand: " + brandName + ", productName: " + productName;
    }
}
```

- 第二步，使用`Sheet#bind`方法绑定Java Bean

`reader.sheet(0).bind(Goods.class)`bind方法会预处理文件的第一行，预处理后指针并不会移动到第二行所以使用row方法后并不会跳过首行

- 第三步，使用`row#get`或者`row#geet`方法将行数据转为绑定的对象

`List<Goods> list = reader.sheet(0).bind(Goods.class).rows().map(row -> (Goods) row.get()).collect(Collectors.toList());`

get和geet的区别是前者会单独实例化对象而后者是内存共享的，适用于不同的场景，前者可以收集为List或者Array，后者适用于流式处理更省内存更快速度

通过以上三步处理我们就可以读取无表头数据，当然它的适用范围远非无表头这么简单，比如从第n行开始才为列表数据我们也可以使用这种方式，只需要加一个filter即可

如下文件从第8开始才为列表数据

![simple excel no header](./images/reader/simple%20excel%20with%20head.png)

我们可以使用filter过滤掉前7行数据

`List<Goods> list = reader.sheet(0).bind(Goods.class).rows().filter(row -> row.getRowNum() > 7).map(row -> (Goods) row.get()).collect(Collectors.toList());`

打印如下

```
rowNum: 8 => goodsNo: U000001, buyNo: 2Z91JHMR, price: 0.03, weight: 0.07, brand: TEYASI, productName: 手机充电头
rowNum: 9 => goodsNo: U000002, buyNo: 2Z91JHMR, price: 0.08, weight: 0.07, brand: TEYASI, productName: 手机充电头
```

如果有更复杂的场景，比如非列表数据时以上的所有方法将不再生效，那么使用更为原始的JDBC方式将是一种选择

### 指定表头位置

从v0.5.6开始EEC支持指定表头你可以通过`Sheet#header(fromRowNum, toRowNum)`来指定表头的位置，如上面实例中第7行为表头，则可以使用

```java
List<Goods> list = reader.sheet(0).reset()
     .header(7) // 指定第7行为表头
     .rows().map(row -> row.to(Goods.class)).collect(Collectors.toList());
```

对于多行表头的读取可以参照 [多行表头转对象](./如何设置多行表头)

### JDBC方式读取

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

### Row#toMap行数据转Map

v0.5.6Row提供toMap方法将行数据转为Map，此方法将行数据转换为LinkedHashMap以保证列顺序，Key为表头 Value为Cell值，对于多表头Key将以`A1:A2:A3`形式拼接而成

### isEmpty与isBlank的区别

v0.5.6提供了新的空单元格判断方法`Row#isBlank`，该方法与原有的`Row#isEmpty`的区别在于`isEmpty`的判断逻辑是只要包含值和样式（格式化/边框/填充/字体/对齐等）的任何一样都会判定为`是`，而`isBlank`仅判断单元格的值、值、值，只要单元格无值则判定为`是`

效果如下图所示

![isBlank](./images/others/blank_empty.png)

### 读取行号

你可以使用`Row#getRowNum`方法或者使用`@RowNum`注解来获取原始文件行号，与你打开Excel所见一样此行号从1开始

### xlsx和xls格式

大家应该对POI读取xls和xlsx两种格式需要两套API并不陌生吧，POI处理xls消耗内存极大，往往读几MB的文件就需要上百MB内存。
EEC统一了两种格式的API，换句话说你不需要关心该文件是xls还是xlsx，读取时EEC根据文件头来判断格式，然后选择使用何种方式解析文件。EEC读取xls消耗极小的内存，极限测试约**1G**的100万行xls文件，使用Easyexcel需要约**5G**内存，而EEC仅需要**7MB**内存。

我分别对EEC和Easyexcel进行了极限内存测试，也就是跑完测试不抛异常时的最小内存，结果如下。

描述 | 1w/6.9M | 5w/35M | 10w/71M | 50w/487M | 100w/978M
----|---------:|------:|--------:|---------:|----------:
EEC | 3M | 3M | 3M | 5M | 7M
Easyexcel | 50M | 220M | 440M | 2400M | 5000M

从上图可以看出随着文件逐渐增大easyexcel所需内存也逐渐增大，读取文件所需的内存甚至远远超过文件本身的大小，而EEC读文件所需内存一直比较平稳且远低于easyexcel，基本可以在10MB下完成大文件读取。

更详细的测试报告[点击此处飘过去](https://www.ttzero.org/excel/2020/04/20/eec-vs-easyexcel-3.html#%E6%9E%81%E9%99%90%E5%86%85%E5%AD%98%E6%B5%8B%E8%AF%95)