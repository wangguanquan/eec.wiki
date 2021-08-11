下面会介绍如何使用EEC来写excel文件,EEC目前支持`ListSheet`，`ListMapSheet`，`StatementSheet`，`ResultSetSheet`和`EmptySheet`几种内置的Worksheet，如果不能满足需求你也可以继承已有的Worksheet来扩展，最常见的就是对于大数据量写入时的分片处理，这个在后面会讲到，目前还是从最简单的ListSheet出发。

### 如何将数据导出到excel

数据导出应该是开发过程中比较常见的功能，就是这种简单功能如果使用Apache POI来开发可不是一件轻松的活，幸好EEC已经为我们做了大量的封装，使我们可以做到开箱即用，下面代码展示如何开发简单的对象数组导出功能

```
/**
 * 导出学生信息
 */
public void exportStudent(List<Student> students) throws IOException {
    new Workbook().addSheet(new ListSheet<>(students)).writeTo(Paths.get("e:/excel"));
}
```

*为了数据安全*，EEC默认只会导出标记有`@ExcelColumn`的属性，如果Student对象里未标记`@ExcelColumn`那上面代码与`EmptySheet`等效。如果是做web开发则可以将writeTo切换输出到Response的Outputstream中，如下代码

```
/**
 * 直接将excell输出到流
 */
@GetMapping("/download")
public void download(HttpServletResponse response) throws IOException {
    String fileName = java.net.URLEncoder.encode("新建文件.xlsx", "UTF-8");
    response.setHeader(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + fileName + "\"; filename*=utf-8''" + fileName);
    // 查询数据
    List<Student> students = studentService.list();

    new Workbook().addSheet(new ListSheet<>(students)).writeTo(response.getOutputStream());
}

当然也可以强制导致，只需要调用`forceExport`方法就可以导出所有字段（标记了`@IgnroeExport`注解除外）
```


查看更多 [高级特性](./高级特性)