---
name: EasyExcel图片导出设计
description: 基于EasyExcel模板填充+WriteHandler实现合并单元格多张图片网格导出
type: design
---

# EasyExcel 图片导出功能设计

## 1. 背景与目标

### 1.1 背景
- 项目使用 Java 17 + Spring Boot 开发
- Excel导出使用EasyExcel框架，采用模板填充方式
- 普通字段通过占位符`{field}`填充，正常工作
- 图片不支持直接占位符导出，需要扩展实现

### 1.2 目标
- 在不破坏现有模板填充逻辑的基础上，简单实现图片导出
- 支持合并单元格中放置多张图片
- 图片按网格自动排列，不堆叠
- 保持图片原始比例缩放

## 2. 需求规格

### 2.1 功能需求
- 支持模板中标记图片占位位置
- 支持单单元格/合并单元格内多张图片导出
- 图片自动按网格布局排列
- 图片保持原始比例缩放居中
- 图片来源：本地文件路径

### 2.2 布局规则
| 图片数量 | 行列布局 |
|---------|---------|
| 1       | 1×1     |
| 2       | 1×2     |
| 3       | 2×2     |
| 4       | 2×2     |
| 5~6     | 2×3     |
| 7~9     | 3×3     |
| n       | ceil(sqrt(n)) × ceil(sqrt(n)) |

## 3. 架构设计

### 3.1 整体流程
```
模板填充流程:
1. 加载Excel模板文件
2. EasyExcel.fill() 填充普通字段占位符
3. ImageWriteHandler 后置处理：
   - 扫描识别图片占位标记 {.images:key}
   - 从数据Map获取图片路径列表
   - 计算网格布局行列数
   - 计算每个网格的尺寸和位置
   - 按比例缩放并插入图片
4. 输出最终Excel文件
```

### 3.2 核心组件

#### ImageWriteHandler
- 继承 `SheetWriteHandler`
- 职责：识别图片占位、计算布局、插入图片
- 构造函数传入填充数据Map用于获取图片列表

## 4. 关键实现细节

### 4.1 占位符约定
- 模板中标记格式：`{.images:fieldName}`
- 示例：`{.images:productImages}`
- 对应数据：`List<String> productImages` 存储本地文件路径

### 4.2 图片定位算法
使用POI `ClientAnchor` 精确控制位置：
- `col1, row1`: 起始单元格坐标
- `col2, row2`: 结束单元格坐标（合并单元格范围）
- `dx1, dy1`: 起始偏移量（单位：1/256字符宽度，1/128行高度）
- `dx2, dy2`: 结束偏移量

网格内坐标计算：
```
网格宽度 = 合并单元格宽度 ÷ 列数
网格高度 = 合并单元格高度 ÷ 行数
图片按比例缩放后居中放置
```

### 4.3 边界处理
- 空图片列表：清除占位文本，单元格留空
- 图片不存在：跳过并记录日志
- 超出最大数量（如9张）：截断并提示
- 图片缩放：保持宽高比，不拉伸变形

## 5. 使用示例

```java
// 1. 准备数据
Map<String, Object> data = new HashMap<>();
data.put("productName", "iPhone 15");
data.put("productImages", Arrays.asList(
    "images/iphone15-1.jpg",
    "images/iphone15-2.jpg",
    "images/iphone15-3.jpg"
));

// 2. 导出
try (InputStream template = new FileInputStream("template.xlsx")) {
    EasyExcel.write(response.getOutputStream())
        .withTemplate(template)
        .registerWriteHandler(new ImageWriteHandler(data))
        .sheet()
        .doFill(data);
}
```

## 6. 依赖
- Spring Boot 3.x
- EasyExcel 4.0.x
- Apache POI 5.x（EasyExcel自带）
