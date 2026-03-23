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
  price: number          // 价格
  sales: number          // 销量
  category: string       // 分类
  supplier: string       // 供应商名称
  supplierUrl: string    // 供应商链接
  keywords: string[]     // 提取的关键词
}
```

### 分析数据

```typescript
interface AnalysisData {
  products: Product[]
  stats: {
    total: number
    avgPrice: number
    totalSales: number
    priceRange: [number, number]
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

## 错误处理

| 场景 | 处理 |
|------|------|
| 非 Excel 文件 | 提示"请上传 .xlsx 或 .xls 文件" |
| 文件为空 | 提示"文件中没有数据" |
| 格式异常 | 提示具体缺少的字段 |
| 解析中 | 显示进度条 |
| 渲染中 | 显示骨架屏 |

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
