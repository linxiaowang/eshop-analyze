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

### Excel 字段映射

| Excel 列名 | 字段名 | 类型 | 必填 | 说明 |
|-----------|-------|------|------|------|
| 供应商名称 | supplierName | string | ✓ | 供应商名称 |
| 产品名称 | productName | string | ✓ | 产品标题 |
| 产品分类 | category | string | ✓ | 产品分类 |
| 功率 | power | string | | 功率规格 |
| 频率 | frequency | string | | 频率范围 |
| 价格 | price | string | ✓ | 如 "US$10", "US$150-220" |
| MOQ | moq | string | | 如 "最低起订量：1 piece" |
| 已售 | sales | string | | 如 "已售9件" 或空 |
| 产品URL | productUrl | string | ✓ | 产品链接 |
| 供应商URL | supplierUrl | string | ✓ | 供应商链接 |
| 来源 | source | string | | 数据来源 |
| 描述 | description | string | | 产品描述 |
| 评分 | rating | string | | 如 "4.7/5.0(423)" |

### 产品数据（解析后）

```typescript
interface Product {
  id: string              // 由产品URL生成或索引
  productName: string     // 产品名称
  category: string        // 产品分类
  priceMin: number        // 最低价格（USD）
  priceMax: number        // 最高价格（USD，若为单价格则与min相同）
  priceAvg: number        // 平均价格
  sales: number           // 销量（0表示未显示）
  supplierName: string    // 供应商名称
  supplierUrl: string     // 供应商链接
  productUrl: string      // 产品链接
  power?: string          // 功率规格
  frequency?: string      // 频率范围
  moq?: number            // 最小起订量
  rating?: number         // 评分 0-5
  ratingCount?: number    // 评分数
  source?: string         // 来源
  description?: string    // 描述
}
```

### 分析数据

```typescript
// 价格区间桶
interface PriceBucket {
  range: string          // 如 "$0-100", "$100-500"
  min: number
  max: number
  count: number
}

// 分类统计
interface CategoryStat {
  category: string
  count: number
  avgPrice: number       // 平均价格（使用priceAvg）
  totalSales: number
}

// 供应商统计
interface SupplierStat {
  supplierName: string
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
    avgPrice: number       // 全局平均价格
    totalSales: number
    priceRange: [number, number]  // [min, max] 使用最低价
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
              字段映射（Excel列 → 产品字段）
                  ↓
              数据解析（价格、销量、评分等）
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

## 数据解析规则

### 价格解析
| 原始格式 | 解析结果 |
|---------|---------|
| `US$10` | priceMin=10, priceMax=10, priceAvg=10 |
| `US$150-220` | priceMin=150, priceMax=220, priceAvg=185 |
| `US$3,266.67-3,550.73` | priceMin=3266.67, priceMax=3550.73, priceAvg=3408.7 |

**解析步骤：**
1. 移除 `US$` 前缀
2. 移除千分位逗号
3. 检测是否有 `-` 分隔符
4. 若有范围，取 min/max；否则两者相等
5. priceAvg = (min + max) / 2

### 销量解析
| 原始格式 | 解析结果 |
|---------|---------|
| `已售9件` | sales=9 |
| `已售100+件` | sales=100 |
| 空值 | sales=0 |

**解析步骤：**
1. 提取数字部分（使用正则 `\d+`）
2. 若无匹配，返回 0

### 评分解析
| 原始格式 | 解析结果 |
|---------|---------|
| `4.7/5.0(423)` | rating=4.7, ratingCount=423 |
| `5.0/5.0(1)` | rating=5.0, ratingCount=1 |
| 空值 | rating=undefined |

**解析步骤：**
1. 使用正则 `(\d+\.?\d*)/5\.0\((\d+)\)` 匹配
2. 第一组为评分，第二组为评分数

### MOQ 解析
| 原始格式 | 解析结果 |
|---------|---------|
| `最低起订量：1 piece` | moq=1 |
| `最低起订量：2 pieces` | moq=2 |
| 空值 | moq=undefined |

**解析步骤：**
1. 提取数字部分（使用正则 `\d+`）

## 依赖库

| 库 | 用途 |
|----|------|
| xlsx | Excel 文件解析 |
| echarts | 数据可视化 |
| vue-echarts | Vue 3 的 ECharts 封装 |

## 数据验证规则

| 字段 | 验证规则 | 错误提示 |
|------|---------|---------|
| productName | 非空字符串，≤500字符 | "产品名称不能为空" |
| priceMin | 数字，0-1000000 | "价格必须在0-1000000之间" |
| priceMax | 数字，≥priceMin | "最高价不能低于最低价" |
| sales | 整数，≥0 | "销量不能为负数" |
| category | 非空字符串，≤100字符 | "分类不能为空" |
| rating | 数字，0-5 | "评分必须在0-5之间" |

**数据清洗规则：**
- 价格为 USD，移除 `US$` 前缀和千分位逗号
- 空值字段设为默认值（数字为0，字符串为"-"）
- 跳过必填字段缺失的行（productName、category、price）并记录警告

**必需字段：** productName, category, price, productUrl, supplierUrl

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
- 产品名称包含中文和英文混合
- 中文按字符/词语分割（2-4字连续片段）
- 英文按空格分词
- 过滤常见停用词（的、了、是、with、for、and、RF、MHz、GHz等无意义词）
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
