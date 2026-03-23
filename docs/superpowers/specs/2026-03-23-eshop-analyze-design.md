# 电商数据分析工具 - 设计文档

**日期:** 2026-03-23
**项目:** eshop-analyze
**类型:** 个人数据分析工具

## 概述

基于 Alibaba 产品 Excel 文件的纯前端数据分析工具，支持多维度数据分析和可视化。

## 目标用户

- 个人使用，用于电商选品和数据分析

## 功能范围

### 核心功能
1. Excel 文件上传/拖拽导入
2. 五个维度的数据分析：价格、销量、分类、供应商、关键词
3. 数据可视化仪表盘
4. 产品列表筛选和排序
5. 分析结果导出

### 非功能需求
- 纯前端实现，无需后端
- 响应式设计，支持桌面端
- 浅色/深色模式跟随系统

## 架构设计

### 整体布局

```
┌─────────────────────────────────────┐
│  顶部导航栏                          │
│  标题 | 上传按钮 | 导出按钮 | 主题切换 │
├─────────────────────────────────────┤
│  上传区域（初始显示，上传后隐藏）     │
│  拖拽框 / 上传按钮                   │
├─────────────────────────────────────┤
│  数据分析区域（上传后显示）          │
│  ┌───────────────────────────────┐  │
│  │ 仪表盘（统计卡片 + 图表）      │  │
│  ├───────────────────────────────┤  │
│  │ 筛选工具栏                     │  │
│  ├───────────────────────────────┤  │
│  │ 分析维度 Tabs                 │  │
│  ├───────────────────────────────┤  │
│  │ 数据展示区（图表 + 列表）      │  │
│  └───────────────────────────────┘  │
└─────────────────────────────────────┘
```

### 核心组件

| 组件 | 文件 | 职责 |
|------|------|------|
| UploadZone | `components/UploadZone.vue` | 拖拽/点击上传 Excel，文件解析 |
| Dashboard | `components/Dashboard.vue` | 统计卡片展示 |
| ChartContainer | `components/ChartContainer.vue` | 封装 ECharts |
| FilterBar | `components/FilterBar.vue` | 搜索、筛选器 |
| AnalysisTabs | `components/AnalysisTabs.vue` | 5个维度的 Tab 切换 |
| ProductList | `components/ProductList.vue` | 产品数据表格 |
| ExportButton | `components/ExportButton.vue` | 导出功能 |

## 数据结构

### 产品数据

```typescript
interface Product {
  id: string
  title: string          // 产品标题
  price: number          // 价格 (CNY)
  sales: number          // 销量（近30天）
  category: string       // 分类
  supplier: string       // 供应商名称
  supplierUrl: string    // 供应商链接
  imageUrl?: string      // 产品图片（可选）
  minOrderQuantity?: number  // 最小起订量（可选）
  rating?: number        // 评分 0-5（可选）
}
```

### 分析数据

```typescript
// 价格区间桶
interface PriceBucket {
  range: string          // 如 "0-100", "100-500"
  min: number
  max: number
  count: number
}

// 分类统计
interface CategoryStat {
  category: string
  count: number
  avgPrice: number
  totalSales: number
}

// 供应商统计
interface SupplierStat {
  supplier: string
  productCount: number
  avgPrice: number
  totalSales: number
}

// 关键词统计
interface KeywordStat {
  keyword: string
  count: number
  avgPrice: number
}

// 完整分析数据
interface AnalysisData {
  products: Product[]
  stats: {
    total: number
    avgPrice: number
    totalSales: number
    priceRange: [number, number]  // [min, max]
  }
  priceDistribution: PriceBucket[]
  categoryStats: CategoryStat[]
  supplierStats: SupplierStat[]
  topKeywords: KeywordStat[]
}
```

## 数据处理流程

```
Excel 文件 → SheetJS 解析 → 原始数据数组
                  ↓
              数据清洗（空值、格式转换）
                  ↓
              关键词提取（分词统计）
                  ↓
              聚合计算（各维度统计）
                  ↓
           ┌──────┴──────┐
           ↓             ↓
      Dashboard      AnalysisTabs
           ↓             ↓
      图表展示      ProductList
```

## 依赖库

| 库 | 用途 |
|----|------|
| xlsx | Excel 文件解析 |
| echarts | 数据可视化 |
| vue-echarts | Vue 3 的 ECharts 封装 |

## 数据验证规则

| 字段 | 验证规则 | 错误提示 |
|------|---------|---------|
| price | 数字，0-1000000 | "价格必须在0-1000000之间" |
| sales | 整数，≥0 | "销量不能为负数" |
| category | 非空字符串，≤100字符 | "分类不能为空" |
| title | 非空字符串，≤500字符 | "产品标题不能为空" |
| rating | 数字，0-5 | "评分必须在0-5之间" |

**数据清洗规则：**
- 价格字段去除货币符号和千分位符
- 空值字段设为默认值（数字为0，字符串为"-"）
- 跳过关键字段缺失的行并记录

## 性能要求

| 指标 | 要求 |
|------|------|
| 最大文件大小 | 50MB |
| 图表渲染时间 | <1s |
| 列表分页大小 | 50条/页 |
| 筛选响应时间 | <500ms |
| 关键词提取 | 使用简单分词，避免复杂NLP |

**优化措施：**
- 虚拟滚动处理大列表
- 图表懒加载
- 防抖处理筛选输入

## 安全考虑

- 输出时转义HTML，防止XSS
- 文件大小限制防止内存溢出
- 仅读取Excel数据，不执行宏
- 本地处理，数据不上传服务器

## 错误处理

| 场景 | 处理 |
|------|------|
| 非 Excel 文件 | 提示"请上传 .xlsx 或 .xls 文件" |
| 文件为空 | 提示"文件中没有数据" |
| 格式异常 | 提示具体缺少的字段 |
| 文件超50MB | 提示"文件过大，请上传50MB以内的文件" |
| 解析失败 | 提示"文件解析失败，请检查文件格式" |
| 解析中 | 显示进度条 |
| 渲染中 | 显示骨架屏 |

## 图表配置

| 维度 | 图表类型 | 交互功能 |
|------|---------|---------|
| 价格分布 | 柱状图 | tooltip显示区间详情 |
| 销量趋势 | 折线图 | dataZoom缩放 |
| 分类占比 | 饼图 | 高亮展开 |
| 供应商排行 | 条形图 | 点击筛选 |
| 关键词云 | 词云图 | hover显示统计 |
| 价格-销量相关性 | 散点图 | tooltip显示产品信息 |

**通用配置：**
- 响应式宽度，高度400px
- 深色/浅色主题自动适配
- 导出PNG图片功能

## 组件生命周期

| 组件 | 挂载时 | 卸载时 |
|------|-------|-------|
| UploadZone | 初始化拖拽事件 | 移除事件监听器 |
| Dashboard | 计算统计数据 | 清空图表实例 |
| ChartContainer | 创建ECharts实例 | dispose()释放内存 |
| ProductList | 初始化分页 | 清空列表数据 |

**上传新文件时：**
- 清空旧数据和图表实例
- 重置所有筛选状态
- 显示加载状态

## 导出配置

| 配置项 | 值 |
|-------|---|
| CSV分隔符 | 逗号(,) |
| 文件名格式 | `products_YYYY-MM-DD_HH-mm-ss.xlsx` |
| 编码 | UTF-8 with BOM |
| 最大导出行数 | 10000条（超过则提示分批导出） |
| 包含列 | 所有显示列 + 筛选条件摘要 |

## 分析维度详情

### 1. 价格分析
- 价格区间分布（直方图）
- 平均价格、中位数
- 价格最高/最低产品排行

### 2. 销量分析
- 销量分布图
- 热销产品 TOP 10
- 销量与价格相关性散点图

### 3. 分类分析
- 各分类产品数量（饼图）
- 各分类平均价格对比
- 分类销量占比

### 4. 供应商分析
- 供应商产品数量排行
- 供应商平均价格对比
- 优质供应商识别（高销量+合理价格）

### 5. 关键词分析
- 标题关键词提取与统计
- 热门关键词 TOP 20
- 关键词与价格/销量关联

**关键词提取算法：**
- 按空格、逗号等常见分隔符分词
- 过滤常见停用词（的、了、是、with、for等）
- 统计词频，取TOP 20
- 计算每个关键词对应产品的平均价格

## 导出功能

- 支持导出当前筛选后的产品列表
- 格式：CSV 或 Excel
- 包含当前分析维度结果

## 技术栈

- Vue 3 + TypeScript
- Vitesse-lite 模板
- UnoCSS
- ECharts
- SheetJS (xlsx)
