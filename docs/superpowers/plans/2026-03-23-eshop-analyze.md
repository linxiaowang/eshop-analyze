# 电商数据分析工具实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 构建一个纯前端的电商数据分析工具，支持上传 Alibaba 产品 Excel 文件并进行多维度数据分析和可视化。

**架构:** 单页应用，数据在浏览器本地处理。使用 Vue 3 Composition API，ECharts 进行可视化，xlsx 库解析 Excel。组件按职责划分：数据解析、仪表盘、筛选、列表、导出各自独立。

**Tech Stack:** Vue 3, TypeScript, Vite, UnoCSS, ECharts, vue-echarts, xlsx (SheetJS)

---

## 文件结构

```
src/
├── types/
│   └── product.ts              # Product, AnalysisData 等类型定义
├── utils/
│   ├── parser.ts               # Excel 数据解析器
│   ├── analyzer.ts             # 数据分析聚合器
│   ├── exporter.ts             # 导出功能
│   └── keywords.ts             # 关键词提取
├── composables/
│   └── useAnalysis.ts          # 分析数据状态管理
├── components/
│   ├── UploadZone.vue          # 上传区域
│   ├── Dashboard.vue           # 统计仪表盘
│   ├── StatCard.vue            # 统计卡片
│   ├── ChartContainer.vue      # ECharts 封装
│   ├── FilterBar.vue           # 筛选工具栏
│   ├── AnalysisTabs.vue        # 分析维度切换
│   ├── ProductList.vue         # 产品列表
│   └── ExportButton.vue        # 导出按钮
└── pages/
    └── index.vue               # 主页面（修改）
```

---

## Task 1: 安装依赖

**Files:**
- Modify: `package.json`

- [ ] **Step 1: 安装 xlsx, echarts, vue-echarts**

```bash
pnpm add xlsx echarts vue-echarts
```

Expected: 依赖添加成功，package.json 更新

- [ ] **Step 2: 验证安装**

```bash
pnpm ls xlsx echarts vue-echarts
```

Expected: 显示已安装的版本

- [ ] **Step 3: Commit**

```bash
git add package.json pnpm-lock.yaml
git commit -m "chore: install xlsx, echarts, vue-echarts"
```

---

## Task 2: 定义类型

**Files:**
- Create: `src/types/product.ts`

- [ ] **Step 1: 创建类型定义文件**

```typescript
// Excel 原始行数据结构（索引访问）
interface ExcelRow {
  [key: string]: any
}

// 产品数据（解析后）
export interface Product {
  id: string
  productName: string
  category: string
  priceMin: number
  priceMax: number
  priceAvg: number
  sales: number
  supplierName: string
  supplierUrl: string
  productUrl: string
  power?: string
  frequency?: string
  moq?: number
  rating?: number
  ratingCount?: number
  source?: string
  description?: string
}

// 价格区间桶
export interface PriceBucket {
  range: string
  min: number
  max: number
  count: number
}

// 分类统计
export interface CategoryStat {
  category: string
  count: number
  avgPrice: number
  totalSales: number
}

// 供应商统计
export interface SupplierStat {
  supplierName: string
  productCount: number
  avgPrice: number
  totalSales: number
}

// 关键词统计
export interface KeywordStat {
  keyword: string
  count: number
  avgPrice: number
}

// 统计概览
export interface Stats {
  total: number
  avgPrice: number
  totalSales: number
  priceRange: [number, number]
}

// 完整分析数据
export interface AnalysisData {
  products: Product[]
  stats: Stats
  priceDistribution: PriceBucket[]
  categoryStats: CategoryStat[]
  supplierStats: SupplierStat[]
  topKeywords: KeywordStat[]
}

// 筛选条件
export interface FilterOptions {
  search: string
  categories: string[]
  priceRange: [number, number] | null
  suppliers: string[]
  minSales: number | null
}

// 分析维度类型
export type AnalysisTab = 'price' | 'sales' | 'category' | 'supplier' | 'keywords'
```

- [ ] **Step 2: Commit**

```bash
git add src/types/product.ts
git commit -m "feat: define product and analysis types"
```

---

## Task 3: 实现数据解析器

**Files:**
- Create: `src/utils/parser.ts`

- [ ] **Step 1: 创建解析器工具函数**

```typescript
import type { Product } from '~/types/product'

// Excel 列名映射
const COLUMN_MAP = {
  '供应商名称': 'supplierName',
  '产品名称': 'productName',
  '产品分类': 'category',
  '功率': 'power',
  '频率': 'frequency',
  '价格': 'price',
  'MOQ': 'moq',
  '已售': 'sales',
  '产品URL': 'productUrl',
  '供应商URL': 'supplierUrl',
  '来源': 'source',
  '描述': 'description',
  '评分': 'rating',
}

// 价格解析：US$10 或 US$150-220 或 US$3,266.67-3,550.73
function parsePrice(priceStr: string | undefined): { min: number; max: number; avg: number } | null {
  if (!priceStr) return null

  const cleaned = priceStr.replace(/US\$/g, '').replace(/,/g, '').trim()
  const match = cleaned.match(/^([\d,]+\.?\d*)\s*(-\s*([\d,]+\.?\d*))?$/)

  if (!match) return null

  const min = parseFloat(match[1])
  const max = match[3] ? parseFloat(match[3]) : min

  if (isNaN(min) || isNaN(max)) return null

  return {
    min,
    max: max >= min ? max : min,
    avg: (min + (max >= min ? max : min)) / 2,
  }
}

// 销量解析：已售9件 或 已售100+件
function parseSales(salesStr: string | undefined): number {
  if (!salesStr) return 0
  const match = salesStr.match(/\d+/)
  return match ? parseInt(match[0], 10) : 0
}

// 评分解析：4.7/5.0(423)
function parseRating(ratingStr: string | undefined): { rating: number; count: number } | undefined {
  if (!ratingStr) return undefined
  const match = ratingStr.match(/(\d+\.?\d*)\/5\.0\((\d+)\)/)
  if (!match) return undefined
  return {
    rating: parseFloat(match[1]),
    count: parseInt(match[2], 10),
  }
}

// MOQ 解析：最低起订量：1 piece
function parseMoq(moqStr: string | undefined): number | undefined {
  if (!moqStr) return undefined
  const match = moqStr.match(/\d+/)
  return match ? parseInt(match[0], 10) : undefined
}

// 从产品 URL 生成 ID
function generateId(url: string, index: number): string {
  try {
    const urlObj = new URL(url)
    const match = urlObj.pathname.match(/\/(\d+)\.html/)
    return match ? match[1] : `product-${index}`
  }
  catch {
    return `product-${index}`
  }
}

// 解析单行数据
export function parseRow(row: Record<string, any>, index: number): Product | null {
  // 获取必填字段
  const productName = row['产品名称']
  const category = row['产品分类']
  const priceStr = row['价格']
  const productUrl = row['产品URL']
  const supplierUrl = row['供应商URL']

  // 验证必填字段
  if (!productName || !category || !priceStr || !productUrl || !supplierUrl) {
    return null
  }

  // 解析价格
  const price = parsePrice(priceStr)
  if (!price) return null

  // 解析评分
  const rating = parseRating(row['评分'])

  // 构建产品对象
  return {
    id: generateId(productUrl, index),
    productName: String(productName),
    category: String(category),
    priceMin: price.min,
    priceMax: price.max,
    priceAvg: price.avg,
    sales: parseSales(row['已售']),
    supplierName: String(row['供应商名称'] || '-'),
    supplierUrl: String(supplierUrl),
    productUrl: String(productUrl),
    power: row['功率'] ? String(row['功率']) : undefined,
    frequency: row['频率'] ? String(row['频率']) : undefined,
    moq: parseMoq(row['MOQ']),
    rating: rating?.rating,
    ratingCount: rating?.count,
    source: row['来源'] ? String(row['来源']) : undefined,
    description: row['描述'] ? String(row['描述']) : undefined,
  }
}

// 解析 Excel 数据
export function parseExcelData(rows: Record<string, any>[]): { products: Product[]; errors: number } {
  const products: Product[] = []
  let errors = 0

  for (let i = 0; i < rows.length; i++) {
    const product = parseRow(rows[i], i)
    if (product) {
      products.push(product)
    }
    else {
      errors++
    }
  }

  return { products, errors }
}

// 验证产品数据
export function validateProduct(product: Product): { valid: boolean; errors: string[] } {
  const errors: string[] = []

  if (!product.productName || product.productName.length > 500) {
    errors.push('产品名称不能为空且不超过500字符')
  }

  if (product.priceMin < 0 || product.priceMin > 1_000_000) {
    errors.push('价格必须在0-1000000之间')
  }

  if (product.priceMax < product.priceMin) {
    errors.push('最高价不能低于最低价')
  }

  if (product.sales < 0) {
    errors.push('销量不能为负数')
  }

  if (!product.category || product.category.length > 100) {
    errors.push('分类不能为空且不超过100字符')
  }

  if (product.rating !== undefined && (product.rating < 0 || product.rating > 5)) {
    errors.push('评分必须在0-5之间')
  }

  return { valid: errors.length === 0, errors }
}
```

- [ ] **Step 2: Commit**

```bash
git add src/utils/parser.ts
git commit -m "feat: implement Excel data parser"
```

---

## Task 4: 实现关键词提取器

**Files:**
- Create: `src/utils/keywords.ts`

- [ ] **Step 1: 创建关键词提取工具**

```typescript
import type { Product, KeywordStat } from '~/types/product'

// 停用词列表
const STOP_WORDS = new Set([
  // 中文停用词
  '的', '了', '是', '在', '和', '有', '我', '不', '人', '都', '一', '一个', '上', '也', '很', '到', '说', '要', '去', '你', '会', '着', '没有', '看', '好', '自己', '这',
  // 英文停用词
  'with', 'for', 'and', 'or', 'the', 'a', 'an', 'in', 'on', 'at', 'to', 'of', 'with',
  // 技术术语（在射频产品中无区分度）
  'RF', 'MHz', 'GHz', 'Hz', 'V', 'W', 'dB', 'module', 'system', 'unit',
])

// 从产品名称提取关键词
function extractKeywordsFromName(productName: string): string[] {
  const keywords: string[] = []

  // 英文单词（按空格和符号分割）
  const englishWords = productName.match(/[a-zA-Z]{2,}/g)
  if (englishWords) {
    for (const word of englishWords) {
      const w = word.toLowerCase()
      if (!STOP_WORDS.has(w) && w.length >= 2) {
        keywords.push(w)
      }
    }
  }

  // 中文片段（2-4字连续片段）
  const chineseChars = productName.match(/[\u4e00-\u9fa5]/g)
  if (chineseChars && chineseChars.length >= 2) {
    // 提取2-4字片段
    for (let len = 4; len >= 2; len--) {
      for (let i = 0; i <= chineseChars.length - len; i++) {
        const fragment = chineseChars.slice(i, i + len).join('')
        if (!STOP_WORDS.has(fragment)) {
          keywords.push(fragment)
        }
      }
    }
  }

  return keywords
}

// 统计关键词并关联价格
export function extractKeywords(products: Product[]): KeywordStat[] {
  const keywordMap = new Map<string, { count: number; totalPrice: number }>()

  for (const product of products) {
    const keywords = extractKeywordsFromName(product.productName)

    for (const keyword of keywords) {
      const existing = keywordMap.get(keyword)
      if (existing) {
        existing.count++
        existing.totalPrice += product.priceAvg
      }
      else {
        keywordMap.set(keyword, { count: 1, totalPrice: product.priceAvg })
      }
    }
  }

  // 转换为数组并计算平均价格
  const stats: KeywordStat[] = []
  for (const [keyword, data] of keywordMap.entries()) {
    if (data.count >= 2) { // 至少出现2次
      stats.push({
        keyword,
        count: data.count,
        avgPrice: data.totalPrice / data.count,
      })
    }
  }

  // 按出现次数降序排序，取 TOP 20
  return stats
    .sort((a, b) => b.count - a.count)
    .slice(0, 20)
}

// 停用词列表导出（供测试使用）
export { STOP_WORDS }
```

- [ ] **Step 2: Commit**

```bash
git add src/utils/keywords.ts
git commit -m "feat: implement keyword extraction"
```

---

## Task 5: 实现数据分析器

**Files:**
- Create: `src/utils/analyzer.ts`

- [ ] **Step 1: 创建数据分析工具**

```typescript
import type { Product, AnalysisData, PriceBucket, CategoryStat, SupplierStat } from '~/types/product'

// 计算价格分布区间
function calculatePriceDistribution(products: Product[], bucketCount = 20): PriceBucket[] {
  if (products.length === 0) return []

  // 找出价格范围
  const prices = products.map(p => p.priceMin)
  const minPrice = Math.min(...prices)
  const maxPrice = Math.max(...prices)

  // 计算区间大小
  const bucketSize = (maxPrice - minPrice) / bucketCount || 1

  // 初始化区间
  const buckets: PriceBucket[] = []
  for (let i = 0; i < bucketCount; i++) {
    const min = minPrice + i * bucketSize
    const max = min + bucketSize
    buckets.push({
      range: i === bucketCount - 1 ? `$${Math.round(min)}+` : `$${Math.round(min)}-$${Math.round(max)}`,
      min,
      max,
      count: 0,
    })
  }

  // 统计每个区间的产品数量
  for (const product of products) {
    const price = product.priceMin
    const bucketIndex = Math.min(Math.floor((price - minPrice) / bucketSize), bucketCount - 1)
    buckets[bucketIndex].count++
  }

  // 过滤空区间
  return buckets.filter(b => b.count > 0)
}

// 计算分类统计
function calculateCategoryStats(products: Product[]): CategoryStat[] {
  const categoryMap = new Map<string, { count: number; totalPrice: number; totalSales: number }>()

  for (const product of products) {
    const existing = categoryMap.get(product.category)
    if (existing) {
      existing.count++
      existing.totalPrice += product.priceAvg
      existing.totalSales += product.sales
    }
    else {
      categoryMap.set(product.category, {
        count: 1,
        totalPrice: product.priceAvg,
        totalSales: product.sales,
      })
    }
  }

  return Array.from(categoryMap.entries()).map(([category, data]) => ({
    category,
    count: data.count,
    avgPrice: data.totalPrice / data.count,
    totalSales: data.totalSales,
  })).sort((a, b) => b.count - a.count)
}

// 计算供应商统计
function calculateSupplierStats(products: Product[]): SupplierStat[] {
  const supplierMap = new Map<string, { count: number; totalPrice: number; totalSales: number }>()

  for (const product of products) {
    const existing = supplierMap.get(product.supplierName)
    if (existing) {
      existing.count++
      existing.totalPrice += product.priceAvg
      existing.totalSales += product.sales
    }
    else {
      supplierMap.set(product.supplierName, {
        count: 1,
        totalPrice: product.priceAvg,
        totalSales: product.sales,
      })
    }
  }

  return Array.from(supplierMap.entries()).map(([supplierName, data]) => ({
    supplierName,
    productCount: data.count,
    avgPrice: data.totalPrice / data.count,
    totalSales: data.totalSales,
  })).sort((a, b) => b.productCount - a.productCount)
}

// 计算全局统计
function calculateStats(products: Product[]): {
  if (products.length === 0) {
    return {
      total: 0,
      avgPrice: 0,
      totalSales: 0,
      priceRange: [0, 0] as [number, number],
    }
  }

  const prices = products.map(p => p.priceMin)
  const totalSales = products.reduce((sum, p) => sum + p.sales, 0)
  const avgPrice = products.reduce((sum, p) => sum + p.priceAvg, 0) / products.length

  return {
    total: products.length,
    avgPrice,
    totalSales,
    priceRange: [Math.min(...prices), Math.max(...prices)] as [number, number],
  }
}

// 分析产品数据
export function analyzeProducts(products: Product[]): AnalysisData {
  return {
    products,
    stats: calculateStats(products),
    priceDistribution: calculatePriceDistribution(products),
    categoryStats: calculateCategoryStats(products),
    supplierStats: calculateSupplierStats(products),
    topKeywords: [], // 由 keywords.ts 单独处理
  }
}

// 应用筛选条件
export function applyFilters(products: Product[], filters: {
  search?: string
  categories?: string[]
  suppliers?: string[]
  priceRange?: [number, number]
  minSales?: number
}): Product[] {
  return products.filter((product) => {
    // 搜索关键词
    if (filters.search) {
      const searchLower = filters.search.toLowerCase()
      const searchText = `${product.productName} ${product.supplierName} ${product.category}`.toLowerCase()
      if (!searchText.includes(searchLower)) {
        return false
      }
    }

    // 分类筛选
    if (filters.categories?.length && !filters.categories.includes(product.category)) {
      return false
    }

    // 供应商筛选
    if (filters.suppliers?.length && !filters.suppliers.includes(product.supplierName)) {
      return false
    }

    // 价格范围筛选
    if (filters.priceRange) {
      const [min, max] = filters.priceRange
      if (product.priceMin < min || product.priceMin > max) {
        return false
      }
    }

    // 销量筛选
    if (filters.minSales !== undefined && filters.minSales !== null && product.sales < filters.minSales) {
      return false
    }

    return true
  })
}

// 排序产品
export function sortProducts(products: Product[], sortBy: string, sortOrder: 'asc' | 'desc' = 'desc'): Product[] {
  return [...products].sort((a, b) => {
    let aVal: any
    let bVal: any

    switch (sortBy) {
      case 'price':
        aVal = a.priceAvg
        bVal = b.priceAvg
        break
      case 'sales':
        aVal = a.sales
        bVal = b.sales
        break
      case 'rating':
        aVal = a.rating ?? 0
        bVal = b.rating ?? 0
        break
      case 'moq':
        aVal = a.moq ?? 0
        bVal = b.moq ?? 0
        break
      default:
        return 0
    }

    if (sortOrder === 'asc') {
      return aVal > bVal ? 1 : aVal < bVal ? -1 : 0
    }
    else {
      return aVal < bVal ? 1 : aVal > bVal ? -1 : 0
    }
  })
}
```

- [ ] **Step 2: Commit**

```bash
git add src/utils/analyzer.ts
git commit -m "feat: implement data analyzer"
```

---

## Task 6: 实现导出功能

**Files:**
- Create: `src/utils/exporter.ts`

- [ ] **Step 1: 创建导出工具**

```typescript
import * as XLSX from 'xlsx'
import type { Product } from '~/types/product'

// 生成文件名
function generateFileName(): string {
  const now = new Date()
  const year = now.getFullYear()
  const month = String(now.getMonth() + 1).padStart(2, '0')
  const day = String(now.getDate()).padStart(2, '0')
  const hours = String(now.getHours()).padStart(2, '0')
  const minutes = String(now.getMinutes()).padStart(2, '0')
  const seconds = String(now.getSeconds()).padStart(2, '0')
  return `products_${year}-${month}-${day}_${hours}-${minutes}-${seconds}.xlsx`
}

// 导出产品列表为 Excel
export function exportToExcel(products: Product[], filterSummary?: string): void {
  // 准备数据
  const data = products.map(p => ({
    '产品名称': p.productName,
    '分类': p.category,
    '价格': `$${p.priceMin}${p.priceMax > p.priceMin ? `-$${p.priceMax}` : ''}`,
    '平均价格': `$${p.priceAvg.toFixed(2)}`,
    '销量': p.sales || '-',
    '供应商': p.supplierName,
    '评分': p.rating ? `${p.rating}/5.0${p.ratingCount ? `(${p.ratingCount})` : ''}` : '-',
    '功率': p.power || '-',
    '频率': p.frequency || '-',
    'MOQ': p.moq || '-',
    '产品链接': p.productUrl,
    '供应商链接': p.supplierUrl,
  }))

  // 添加筛选条件摘要（如果有）
  if (filterSummary) {
    data.unshift({
      '筛选条件': filterSummary,
      '': '',
    })
  }

  // 创建工作表
  const worksheet = XLSX.utils.json_to_sheet(data)

  // 设置列宽
  worksheet['!cols'] = [
    { wch: 40 }, // 产品名称
    { wch: 15 }, // 分类
    { wch: 15 }, // 价格
    { wch: 12 }, // 平均价格
    { wch: 8 },  // 销量
    { wch: 30 }, // 供应商
    { wch: 12 }, // 评分
    { wch: 12 }, // 功率
    { wch: 12 }, // 频率
    { wch: 8 },  // MOQ
    { wch: 50 }, // 产品链接
    { wch: 50 }, // 供应商链接
  ]

  // 创建工作簿
  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Products')

  // 导出文件
  XLSX.writeFile(workbook, generateFileName())
}

// 导出为 CSV
export function exportToCSV(products: Product[]): void {
  // 准备数据
  const data = products.map(p => ({
    'Product Name': p.productName,
    'Category': p.category,
    'Price Min': p.priceMin,
    'Price Max': p.priceMax,
    'Price Avg': p.priceAvg,
    'Sales': p.sales,
    'Supplier': p.supplierName,
    'Rating': p.rating ?? '',
    'Power': p.power ?? '',
    'Frequency': p.frequency ?? '',
    'MOQ': p.moq ?? '',
    'Product URL': p.productUrl,
    'Supplier URL': p.supplierUrl,
  }))

  // 创建工作表
  const worksheet = XLSX.utils.json_to_sheet(data)

  // 创建工作簿
  const workbook = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Products')

  // 生成文件名
  const now = new Date()
  const timestamp = now.toISOString().replace(/[:.]/g, '-').slice(0, -5)
  const filename = `products_${timestamp}.csv`

  // 导出文件
  XLSX.writeFile(workbook, filename, { bookType: 'csv' })
}
```

- [ ] **Step 2: Commit**

```bash
git add src/utils/exporter.ts
git commit -m "feat: implement export functionality"
```

---

## Task 7: 创建状态管理 Composable

**Files:**
- Create: `src/composables/useAnalysis.ts`

- [ ] **Step 1: 创建分析状态管理**

```typescript
import { ref, computed } from 'vue'
import type { Ref } from 'vue'
import type { Product, AnalysisData, FilterOptions, AnalysisTab } from '~/types/product'
import * as XLSX from 'xlsx'
import { parseExcelData } from '~/utils/parser'
import { analyzeProducts, applyFilters, sortProducts } from '~/utils/analyzer'
import { extractKeywords } from '~/utils/keywords'

export function useAnalysis() {
  // 原始产品数据
  const rawProducts: Ref<Product[]> = ref([])

  // 分析数据
  const analysisData: Ref<AnalysisData | null> = ref(null)

  // 加载状态
  const isLoading: Ref<boolean> = ref(false)

  // 错误信息
  const error: Ref<string | null> = ref(null)

  // 筛选条件
  const filters: Ref<FilterOptions> = ref({
    search: '',
    categories: [],
    priceRange: null,
    suppliers: [],
    minSales: null,
  })

  // 排序
  const sortBy: Ref<string> = ref('sales')
  const sortOrder: Ref<'asc' | 'desc'> = ref('desc')

  // 当前激活的分析维度
  const activeTab: Ref<AnalysisTab> = ref('price')

  // 可用分类列表
  const availableCategories = computed(() => {
    if (!analysisData.value) return []
    return analysisData.value.categoryStats.map(c => c.category)
  })

  // 可用供应商列表
  const availableSuppliers = computed(() => {
    if (!analysisData.value) return []
    return analysisData.value.supplierStats.map(s => s.supplierName)
  })

  // 筛选后的产品
  const filteredProducts = computed(() => {
    if (!rawProducts.value.length) return []
    return applyFilters(rawProducts.value, filters.value)
  })

  // 排序后的产品
  const sortedProducts = computed(() => {
    return sortProducts(filteredProducts.value, sortBy.value, sortOrder.value)
  })

  // 解析 Excel 数据
  async function parseExcel(file: File): Promise<{ success: boolean; errors?: number; message?: string }> {
    isLoading.value = true
    error.value = null

    try {
      // 读取文件
      const arrayBuffer = await file.arrayBuffer()
      const workbook = XLSX.read(arrayBuffer, { type: 'array' })

      // 获取第一个工作表
      const firstSheetName = workbook.SheetNames[0]
      const worksheet = workbook.Sheets[firstSheetName]

      // 解析为 JSON
      const rows: any[] = XLSX.utils.sheet_to_json(worksheet)

      if (!rows.length) {
        error.value = '文件中没有数据'
        return { success: false, message: error.value }
      }

      // 解析产品数据
      const result = parseExcelData(rows)

      if (result.products.length === 0) {
        error.value = '未能解析出有效产品数据，请检查文件格式'
        return { success: false, message: error.value }
      }

      // 保存原始数据
      rawProducts.value = result.products

      // 分析数据
      const analyzed = analyzeProducts(result.products)
      analyzed.topKeywords = extractKeywords(result.products)
      analysisData.value = analyzed

      // 重置筛选条件
      resetFilters()

      isLoading.value = false
      return { success: true, errors: result.errors }
    }
    catch (e) {
      isLoading.value = false
      error.value = `文件解析失败: ${e instanceof Error ? e.message : '未知错误'}`
      return { success: false, message: error.value }
    }
  }

  // 重置筛选条件
  function resetFilters() {
    filters.value = {
      search: '',
      categories: [],
      priceRange: null,
      suppliers: [],
      minSales: null,
    }
    sortBy.value = 'sales'
    sortOrder.value = 'desc'
  }

  // 清空数据
  function clearData() {
    rawProducts.value = []
    analysisData.value = null
    error.value = null
    resetFilters()
  }

  return {
    // 状态
    rawProducts,
    analysisData,
    isLoading,
    error,
    filters,
    sortBy,
    sortOrder,
    activeTab,
    // 计算属性
    availableCategories,
    availableSuppliers,
    filteredProducts,
    sortedProducts,
    // 方法
    parseExcel,
    resetFilters,
    clearData,
  }
}
```

- [ ] **Step 2: Commit**

```bash
git add src/composables/useAnalysis.ts
git add src/utils/index.ts
git commit -m "feat: implement analysis state management"
```

---

## Task 8: 创建统计卡片组件

**Files:**
- Create: `src/components/StatCard.vue`

- [ ] **Step 1: 创建统计卡片组件**

```vue
<script setup lang="ts">
interface Props {
  title: string
  value: string | number
  unit?: string
  icon?: string
  trend?: number // 正数上升，负数下降
}

const props = withDefaults(defineProps<Props>(), {
  unit: '',
  icon: '',
})
</script>

<template>
  <div class="stat-card">
    <div v-if="icon" class="stat-icon" :class="icon" />
    <div class="stat-content">
      <div class="stat-title">{{ title }}</div>
      <div class="stat-value">
        {{ value }}
        <span v-if="unit" class="stat-unit">{{ unit }}</span>
      </div>
      <div v-if="trend !== undefined" class="stat-trend" :class="trend >= 0 ? 'trend-up' : 'trend-down'">
        <div v-if="trend >= 0" i-carbon-arrow-up class="trend-icon" />
        <div v-else i-carbon-arrow-down class="trend-icon" />
        {{ Math.abs(trend) }}%
      </div>
    </div>
  </div>
</template>

<style scoped>
.stat-card {
  position: relative;
  display: flex;
  align-items: center;
  gap: 1rem;
  padding: 1.25rem;
  background: var(--cd-card-bg);
  border: 1px solid var(--cd-border);
  border-radius: 0.75rem;
  transition: border-color 0.2s;
}

.stat-card:hover {
  border-color: var(--cd-primary);
}

.stat-icon {
  width: 3rem;
  height: 3rem;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 1.5rem;
  color: var(--cd-primary);
  background: var(--cd-primary-soft);
  border-radius: 0.75rem;
}

.stat-content {
  flex: 1;
}

.stat-title {
  font-size: 0.875rem;
  color: var(--cd-text-soft);
  margin-bottom: 0.25rem;
}

.stat-value {
  font-size: 1.75rem;
  font-weight: 700;
  color: var(--cd-text);
  line-height: 1.2;
}

.stat-unit {
  font-size: 1rem;
  font-weight: 400;
  color: var(--cd-text-soft);
  margin-left: 0.25rem;
}

.stat-trend {
  display: flex;
  align-items: center;
  gap: 0.25rem;
  font-size: 0.75rem;
  margin-top: 0.25rem;
}

.trend-up {
  color: var(--cd-success);
}

.trend-down {
  color: var(--cd-error);
}

.trend-icon {
  font-size: 1rem;
}

html.dark .stat-card {
  background: #1a1a1a;
  border-color: #333;
}

html.dark .stat-value {
  color: #e5e5e5;
}

html.dark .stat-title {
  color: #a3a3a3;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/StatCard.vue
git commit -m "feat: add StatCard component"
```

---

## Task 9: 创建上传区域组件

**Files:**
- Create: `src/components/UploadZone.vue`

- [ ] **Step 1: 创建上传区域组件**

```vue
<script setup lang="ts">
import { ref } from 'vue'

interface Emits {
  (e: 'file-selected', file: File): void
}

const emit = defineEmits<Emits>()

const isDragging = ref(false)
const fileInput = ref<HTMLInputElement>()

function handleDragOver(e: DragEvent) {
  e.preventDefault()
  isDragging.value = true
}

function handleDragLeave(e: DragEvent) {
  e.preventDefault()
  isDragging.value = false
}

function handleDrop(e: DragEvent) {
  e.preventDefault()
  isDragging.value = false

  const files = e.dataTransfer?.files
  if (files && files.length > 0) {
    validateAndEmit(files[0])
  }
}

function handleFileSelect() {
  const files = fileInput.value?.files
  if (files && files.length > 0) {
    validateAndEmit(files[0])
  }
}

function validateAndEmit(file: File) {
  // 检查文件类型
  const validTypes = [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/vnd.ms-excel',
  ]
  const isExcel = file.name.endsWith('.xlsx') || file.name.endsWith('.xls')

  if (!isExcel) {
    alert('请上传 .xlsx 或 .xls 格式的 Excel 文件')
    return
  }

  // 检查文件大小 (50MB)
  const maxSize = 50 * 1024 * 1024
  if (file.size > maxSize) {
    alert('文件过大，请上传 50MB 以内的文件')
    return
  }

  emit('file-selected', file)
}

function triggerFileInput() {
  fileInput.value?.click()
}
</script>

<template>
  <div
    class="upload-zone"
    :class="{ 'is-dragging': isDragging }"
    @dragover="handleDragOver"
    @dragleave="handleDragLeave"
    @drop="handleDrop"
  >
    <div class="upload-content">
      <div class="upload-icon">
        <div i-carbon-document-upload />
      </div>
      <div class="upload-title">
        拖拽 Excel 文件到这里，或点击上传
      </div>
      <div class="upload-hint">
        支持 .xlsx 或 .xls 格式，最大 50MB
      </div>
      <button class="upload-btn" @click="triggerFileInput">
        选择文件
      </button>
      <input
        ref="fileInput"
        type="file"
        accept=".xlsx,.xls"
        class="hidden"
        @change="handleFileSelect"
      >
    </div>
  </div>
</template>

<style scoped>
.upload-zone {
  border: 2px dashed var(--cd-border);
  border-radius: 1rem;
  padding: 3rem 2rem;
  text-align: center;
  transition: all 0.2s;
  background: var(--cd-card-bg);
}

.upload-zone.is-dragging {
  border-color: var(--cd-primary);
  background: var(--cd-primary-soft);
}

.upload-content {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 1rem;
}

.upload-icon {
  font-size: 4rem;
  color: var(--cd-text-soft);
}

.upload-title {
  font-size: 1.125rem;
  font-weight: 500;
  color: var(--cd-text);
}

.upload-hint {
  font-size: 0.875rem;
  color: var(--cd-text-soft);
}

.upload-btn {
  padding: 0.75rem 2rem;
  background: var(--cd-primary);
  color: white;
  border: none;
  border-radius: 0.5rem;
  font-size: 0.875rem;
  font-weight: 500;
  cursor: pointer;
  transition: background 0.2s;
}

.upload-btn:hover {
  background: var(--cd-primary-dark);
}

.hidden {
  display: none;
}

html.dark .upload-zone {
  background: #1a1a1a;
  border-color: #333;
}

html.dark .upload-zone.is-dragging {
  background: rgba(59, 130, 246, 0.1);
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/UploadZone.vue
git commit -m "feat: add UploadZone component"
```

---

## Task 10: 创建图表容器组件

**Files:**
- Create: `src/components/ChartContainer.vue`

- [ ] **Step 1: 创建图表容器组件**

```vue
<script setup lang="ts">
import { ref, watch, onMounted, onUnmounted, computed } from 'vue'
import VChart from 'vue-echarts'
import { use } from 'echarts/core'
import {
  CanvasRenderer,
} from 'echarts/renderers'
import {
  BarChart,
  LineChart,
  PieChart,
  ScatterChart,
} from 'echarts/charts'
import {
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent,
  DataZoomComponent,
} from 'echarts/components'
import type { EChartOption } from 'echarts'
import { isDark } from '~/composables/dark'

// 注册必需的组件
use([
  CanvasRenderer,
  BarChart,
  LineChart,
  PieChart,
  ScatterChart,
  TitleComponent,
  TooltipComponent,
  LegendComponent,
  GridComponent,
  DataZoomComponent,
])

interface Props {
  option: EChartOption
  loading?: boolean
}

const props = withDefaults(defineProps<Props>(), {
  loading: false,
})

const chartRef = ref<InstanceType<typeof VChart>>()
const isDarkMode = isDark()

// 深色/浅色主题配置
const theme = computed(() => ({
  backgroundColor: 'transparent',
  textStyle: {
    color: isDarkMode.value ? '#e5e5e5' : '#171717',
  },
  title: {
    textStyle: {
      color: isDarkMode.value ? '#e5e5e5' : '#171717',
    },
  },
  legend: {
    textStyle: {
      color: isDarkMode.value ? '#a3a3a3' : '#737373',
    },
  },
  tooltip: {
    backgroundColor: isDarkMode.value ? '#262626' : '#ffffff',
    borderColor: isDarkMode.value ? '#404040' : '#e5e5e5',
    textStyle: {
      color: isDarkMode.value ? '#e5e5e5' : '#171717',
    },
  },
  grid: {
    left: '3%',
    right: '4%',
    bottom: '3%',
    containLabel: true,
  },
}))

// 监听主题变化
watch(isDarkMode, () => {
  chartRef.value?.getEchartsInstance()?.setOption({
    ...props.option,
    backgroundColor: 'transparent',
  })
})

onMounted(() => {
  // 确保图表正确渲染
  chartRef.value?.getEchartsInstance()?.resize()
})

onUnmounted(() => {
  chartRef.value?.getEchartsInstance()?.dispose()
})
</script>

<template>
  <div class="chart-container">
    <VChart
      ref="chartRef"
      :option="option"
      :theme="theme"
      :loading="loading"
      :init-options="{ renderer: 'canvas' }"
      :autoresize="true"
      class="chart"
    />
  </div>
</template>

<style scoped>
.chart-container {
  width: 100%;
  height: 400px;
}

.chart {
  width: 100%;
  height: 100%;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/ChartContainer.vue
git commit -m "feat: add ChartContainer component"
```

---

## Task 11: 创建仪表盘组件

**Files:**
- Create: `src/components/Dashboard.vue`

- [ ] **Step 1: 创建仪表盘组件**

```vue
<script setup lang="ts">
import { computed } from 'vue'
import StatCard from './StatCard.vue'
import type { AnalysisData } from '~/types/product'

interface Props {
  data: AnalysisData | null
}

const props = defineProps<Props>()

// 统计卡片数据
const stats = computed(() => {
  if (!props.data) return []

  const { stats } = props.data

  return [
    {
      title: '产品总数',
      value: stats.total.toLocaleString(),
      icon: 'i-carbon-shopping-bag',
    },
    {
      title: '平均价格',
      value: stats.avgPrice.toFixed(2),
      unit: 'US$',
      icon: 'i-carbon-currency-dollar',
    },
    {
      title: '总销量',
      value: stats.totalSales.toLocaleString(),
      icon: 'i-carbon-trending-up',
    },
    {
      title: '价格区间',
      value: `${stats.priceRange[0].toFixed(0)} - ${stats.priceRange[1].toFixed(0)}`,
      unit: 'US$',
      icon: 'i-carbon-chart-line',
    },
  ]
})
</script>

<template>
  <div v-if="data" class="dashboard">
    <div class="dashboard-stats">
      <StatCard
        v-for="(stat, index) in stats"
        :key="index"
        :title="stat.title"
        :value="stat.value"
        :unit="stat.unit"
        :icon="stat.icon"
      />
    </div>
  </div>
  <div v-else class="dashboard-placeholder">
    <div class="placeholder-text">上传 Excel 文件开始分析</div>
  </div>
</template>

<style scoped>
.dashboard {
  display: flex;
  flex-direction: column;
  gap: 1.5rem;
}

.dashboard-stats {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 1rem;
}

.dashboard-placeholder {
  padding: 3rem;
  text-align: center;
  background: var(--cd-card-bg);
  border: 1px dashed var(--cd-border);
  border-radius: 0.75rem;
}

.placeholder-text {
  font-size: 1rem;
  color: var(--cd-text-soft);
}

@media (max-width: 1024px) {
  .dashboard-stats {
    grid-template-columns: repeat(2, 1fr);
  }
}

@media (max-width: 640px) {
  .dashboard-stats {
    grid-template-columns: 1fr;
  }
}

html.dark .dashboard-placeholder {
  background: #1a1a1a;
  border-color: #333;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/Dashboard.vue
git commit -m "feat: add Dashboard component"
```

---

## Task 12: 创建筛选工具栏组件

**Files:**
- Create: `src/components/FilterBar.vue`

- [ ] **Step 1: 创建筛选工具栏组件**

```vue
<script setup lang="ts">
import { ref, computed, watch } from 'vue'
import { useDebounceFn } from '@vueuse/core'

interface FilterOption {
  value: string
  label: string
}

interface Props {
  availableCategories: FilterOption[]
  availableSuppliers: FilterOption[]
  priceRange: [number, number]
}

interface Emits {
  (e: 'update:search', value: string): void
  (e: 'update:categories', value: string[]): void
  (e: 'update:suppliers', value: string[]): void
  (e: 'update:priceRange', value: [number, number] | null): void
  (e: 'update:minSales', value: number | null): void
  (e: 'reset'): void
}

const props = defineProps<Props>()
const emit = defineEmits<Emits>()

const searchInput = ref('')
const selectedCategories = ref<string[]>([])
const selectedSuppliers = ref<string[]>([])
const priceMin = ref<number>()
const priceMax = ref<number>()
const minSales = ref<number>()

// 监听价格范围变化
watch(() => props.priceRange, ([min, max]) => {
  priceMin.value = min
  priceMax.value = max
}, { immediate: true })

// 应用筛选
function applyPriceRange() {
  if (priceMin.value !== undefined && priceMax.value !== undefined) {
    emit('update:priceRange', [priceMin.value, priceMax.value])
  }
  else {
    emit('update:priceRange', null)
  }
}

// 重置筛选
function resetFilters() {
  searchInput.value = ''
  selectedCategories.value = []
  selectedSuppliers.value = []
  minSales.value = undefined
  priceMin.value = props.priceRange[0]
  priceMax.value = props.priceRange[1]
  emit('update:priceRange', null)
  emit('reset')
}

// 防抖搜索 (300ms延迟，符合性能要求)
const debouncedSearch = useDebounceFn(() => {
  emit('update:search', searchInput.value)
}, 300)

function handleSearchInput() {
  debouncedSearch()
}
</script>

<template>
  <div class="filter-bar">
    <div class="filter-row">
      <!-- 搜索框 -->
      <div class="filter-item filter-item-grow">
        <label class="filter-label">搜索</label>
        <input
          v-model="searchInput"
          type="text"
          placeholder="产品名称、供应商、分类..."
          class="filter-input"
          @input="handleSearchInput"
        >
      </div>

      <!-- 销量筛选 -->
      <div class="filter-item">
        <label class="filter-label">最低销量</label>
        <input
          v-model.number="minSales"
          type="number"
          placeholder="0"
          min="0"
          class="filter-input"
          @change="emit('update:minSales', minSales ?? null)"
        >
      </div>

      <!-- 重置按钮 -->
      <button class="filter-reset" @click="resetFilters">
        <div i-carbon-reset class="reset-icon" />
        重置
      </button>
    </div>

    <div class="filter-row">
      <!-- 分类筛选 -->
      <div class="filter-item filter-item-grow">
        <label class="filter-label">分类</label>
        <select
          v-model="selectedCategories"
          multiple
          class="filter-select"
          @change="emit('update:categories', selectedCategories)"
        >
          <option v-for="cat in availableCategories" :key="cat.value" :value="cat.value">
            {{ cat.label }}
          </option>
        </select>
        <div class="filter-hint">按住 Ctrl/Cmd 多选</div>
      </div>

      <!-- 价格范围 -->
      <div class="filter-item filter-item-price">
        <label class="filter-label">价格区间 (US$)</label>
        <div class="price-range-inputs">
          <input
            v-model.number="priceMin"
            type="number"
            class="filter-input"
            @change="applyPriceRange"
          >
          <span class="price-separator">-</span>
          <input
            v-model.number="priceMax"
            type="number"
            class="filter-input"
            @change="applyPriceRange"
          >
        </div>
      </div>

      <!-- 供应商筛选 -->
      <div class="filter-item filter-item-grow">
        <label class="filter-label">供应商</label>
        <select
          v-model="selectedSuppliers"
          multiple
          class="filter-select"
          @change="emit('update:suppliers', selectedSuppliers)"
        >
          <option v-for="sup in availableSuppliers" :key="sup.value" :value="sup.value">
            {{ sup.label }}
          </option>
        </select>
        <div class="filter-hint">按住 Ctrl/Cmd 多选</div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.filter-bar {
  display: flex;
  flex-direction: column;
  gap: 1rem;
  padding: 1rem;
  background: var(--cd-card-bg);
  border: 1px solid var(--cd-border);
  border-radius: 0.75rem;
}

.filter-row {
  display: flex;
  gap: 1rem;
  align-items: flex-end;
  flex-wrap: wrap;
}

.filter-item {
  display: flex;
  flex-direction: column;
  gap: 0.5rem;
}

.filter-item-grow {
  flex: 1;
  min-width: 200px;
}

.filter-item-price {
  min-width: 180px;
}

.filter-label {
  font-size: 0.75rem;
  font-weight: 500;
  color: var(--cd-text-soft);
  text-transform: uppercase;
  letter-spacing: 0.05em;
}

.filter-input,
.filter-select {
  padding: 0.5rem 0.75rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  font-size: 0.875rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  transition: border-color 0.2s;
}

.filter-input:focus,
.filter-select:focus {
  outline: none;
  border-color: var(--cd-primary);
}

.filter-select {
  min-height: 80px;
}

.filter-hint {
  font-size: 0.75rem;
  color: var(--cd-text-soft);
}

.price-range-inputs {
  display: flex;
  align-items: center;
  gap: 0.5rem;
}

.price-separator {
  color: var(--cd-text-soft);
}

.filter-reset {
  display: flex;
  align-items: center;
  gap: 0.5rem;
  padding: 0.5rem 1rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  font-size: 0.875rem;
  color: var(--cd-text);
  background: var(--cd-bg);
  cursor: pointer;
  transition: all 0.2s;
}

.filter-reset:hover {
  border-color: var(--cd-primary);
  color: var(--cd-primary);
}

.reset-icon {
  font-size: 1rem;
}

html.dark .filter-bar {
  background: #1a1a1a;
  border-color: #333;
}

html.dark .filter-input,
html.dark .filter-select,
html.dark .filter-reset {
  background: #262626;
  border-color: #404040;
  color: #e5e5e5;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/FilterBar.vue
git commit -m "feat: add FilterBar component"
```

---

## Task 13: 创建分析标签页组件

**Files:**
- Create: `src/components/AnalysisTabs.vue`

- [ ] **Step 1: 创建分析标签页组件**

```vue
<script setup lang="ts">
import { ref, computed, watch } from 'vue'
import ChartContainer from './ChartContainer.vue'
import type { AnalysisData, AnalysisTab } from '~/types/product'

interface Props {
  data: AnalysisData | null
}

interface Emits {
  (e: 'update:activeTab', value: AnalysisTab): void
}

const props = defineProps<Props>()
const emit = defineEmits<Emits>()

const activeTab = ref<AnalysisTab>('price')

// 同步 activeTab
watch(activeTab, (val) => {
  emit('update:activeTab', val)
})

const tabs: { key: AnalysisTab; label: string; icon: string }[] = [
  { key: 'price', label: '价格分析', icon: 'i-carbon-currency-dollar' },
  { key: 'sales', label: '销量分析', icon: 'i-carbon-trending-up' },
  { key: 'category', label: '分类分析', icon: 'i-carbon-category' },
  { key: 'supplier', label: '供应商分析', icon: 'i-carbon-store' },
  { key: 'keywords', label: '关键词分析', icon: 'i-carbon-tag' },
]

// 价格分析图表配置
const priceChartOption = computed(() => {
  if (!props.data) return {}

  const { priceDistribution } = props.data

  return {
    title: {
      text: '价格分布',
      left: 'center',
    },
    tooltip: {
      trigger: 'axis',
      formatter: (params: any) => {
        const p = params[0]
        return `${p.name}<br/>产品数: ${p.value}`
      },
    },
    xAxis: {
      type: 'category',
      data: priceDistribution.map(d => d.range),
      axisLabel: {
        rotate: 45,
      },
    },
    yAxis: {
      type: 'value',
      name: '产品数',
    },
    series: [{
      data: priceDistribution.map(d => d.count),
      type: 'bar',
      itemStyle: {
        color: '#3b82f6',
      },
    }],
    grid: {
      bottom: 80,
    },
  }
})

// 销量分析图表配置
const salesChartOption = computed(() => {
  if (!props.data) return {}

  const products = [...props.data.products]
    .sort((a, b) => b.sales - a.sales)
    .slice(0, 10)

  return {
    title: {
      text: '热销产品 TOP 10',
      left: 'center',
    },
    tooltip: {
      trigger: 'axis',
      axisPointer: {
        type: 'shadow',
      },
      formatter: (params: any) => {
        const p = params[0]
        const product = products[p.dataIndex]
        return `${product.productName}<br/>销量: ${p.value}<br/>价格: $${product.priceAvg.toFixed(2)}`
      },
    },
    xAxis: {
      type: 'value',
      name: '销量',
    },
    yAxis: {
      type: 'category',
      data: products.map(p => p.productName.length > 20
        ? p.productName.slice(0, 20) + '...'
        : p.productName),
    },
    series: [{
      data: products.map(p => p.sales),
      type: 'bar',
      itemStyle: {
        color: '#10b981',
      },
    }],
    grid: {
      left: 150,
    },
  }
})

// 分类分析图表配置
const categoryChartOption = computed(() => {
  if (!props.data) return {}

  const { categoryStats } = props.data

  return {
    title: {
      text: '分类占比',
      left: 'center',
    },
    tooltip: {
      trigger: 'item',
      formatter: '{b}: {c} ({d}%)',
    },
    legend: {
      orient: 'vertical',
      right: 20,
      top: 'center',
    },
    series: [{
      type: 'pie',
      radius: ['40%', '70%'],
      center: ['40%', '50%'],
      data: categoryStats.map(c => ({
        value: c.count,
        name: c.category,
      })),
      emphasis: {
        itemStyle: {
          shadowBlur: 10,
          shadowOffsetX: 0,
          shadowColor: 'rgba(0, 0, 0, 0.5)',
        },
      },
    }],
  }
})

// 供应商分析图表配置
const supplierChartOption = computed(() => {
  if (!props.data) return {}

  const { supplierStats } = props.data
  const topSuppliers = supplierStats.slice(0, 10)

  return {
    title: {
      text: '供应商产品数量 TOP 10',
      left: 'center',
    },
    tooltip: {
      trigger: 'axis',
      formatter: (params: any) => {
        const p = params[0]
        const s = topSuppliers[p.dataIndex]
        return `${s.supplierName}<br/>产品数: ${p.value}<br/>平均价格: $${s.avgPrice.toFixed(2)}`
      },
    },
    xAxis: {
      type: 'value',
      name: '产品数',
    },
    yAxis: {
      type: 'category',
      data: topSuppliers.map(s => s.supplierName),
    },
    series: [{
      data: topSuppliers.map(s => s.productCount),
      type: 'bar',
      itemStyle: {
        color: '#8b5cf6',
      },
    }],
    grid: {
      left: 150,
    },
  }
})

// 关键词分析图表配置
const keywordsChartOption = computed(() => {
  if (!props.data) return {}

  const { topKeywords } = props.data

  return {
    title: {
      text: '热门关键词 TOP 20',
      left: 'center',
    },
    tooltip: {
      trigger: 'axis',
      formatter: (params: any) => {
        const p = params[0]
        const k = topKeywords[p.dataIndex]
        return `${k.keyword}<br/>出现次数: ${p.value}<br/>平均价格: $${k.avgPrice.toFixed(2)}`
      },
    },
    xAxis: {
      type: 'value',
      name: '出现次数',
    },
    yAxis: {
      type: 'category',
      data: topKeywords.map(k => k.keyword),
    },
    series: [{
      data: topKeywords.map(k => k.count),
      type: 'bar',
      itemStyle: {
        color: '#f59e0b',
      },
    }],
    grid: {
      left: 100,
    },
  }
})

// 当前图表配置
const currentChartOption = computed(() => {
  switch (activeTab.value) {
    case 'price':
      return priceChartOption.value
    case 'sales':
      return salesChartOption.value
    case 'category':
      return categoryChartOption.value
    case 'supplier':
      return supplierChartOption.value
    case 'keywords':
      return keywordsChartOption.value
    default:
      return {}
  }
})
</script>

<template>
  <div class="analysis-tabs">
    <!-- 标签页头部 -->
    <div class="tabs-header">
      <button
        v-for="tab in tabs"
        :key="tab.key"
        class="tab-button"
        :class="{ 'is-active': activeTab === tab.key }"
        @click="activeTab = tab.key"
      >
        <div :class="tab.icon" class="tab-icon" />
        {{ tab.label }}
      </button>
    </div>

    <!-- 图表内容 -->
    <div class="tabs-content">
      <ChartContainer v-if="data" :option="currentChartOption" />
      <div v-else class="tabs-placeholder">
        上传数据后查看分析图表
      </div>
    </div>
  </div>
</template>

<style scoped>
.analysis-tabs {
  display: flex;
  flex-direction: column;
  background: var(--cd-card-bg);
  border: 1px solid var(--cd-border);
  border-radius: 0.75rem;
  overflow: hidden;
}

.tabs-header {
  display: flex;
  border-bottom: 1px solid var(--cd-border);
  background: var(--cd-bg-soft);
}

.tab-button {
  display: flex;
  align-items: center;
  gap: 0.5rem;
  padding: 0.75rem 1.25rem;
  border: none;
  background: transparent;
  color: var(--cd-text-soft);
  font-size: 0.875rem;
  font-weight: 500;
  cursor: pointer;
  transition: all 0.2s;
  border-bottom: 2px solid transparent;
}

.tab-button:hover {
  color: var(--cd-text);
  background: var(--cd-bg);
}

.tab-button.is-active {
  color: var(--cd-primary);
  border-bottom-color: var(--cd-primary);
}

.tab-icon {
  font-size: 1rem;
}

.tabs-content {
  padding: 1.5rem;
}

.tabs-placeholder {
  display: flex;
  align-items: center;
  justify-content: center;
  height: 400px;
  color: var(--cd-text-soft);
}

html.dark .analysis-tabs {
  background: #1a1a1a;
  border-color: #333;
}

html.dark .tabs-header {
  background: #262626;
  border-color: #404040;
}

html.dark .tab-button:hover {
  background: #333;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/AnalysisTabs.vue
git commit -m "feat: add AnalysisTabs component"
```

---

## Task 14: 创建产品列表组件

**Files:**
- Create: `src/components/ProductList.vue`

- [ ] **Step 1: 创建产品列表组件**

```vue
<script setup lang="ts">
import { ref, computed } from 'vue'
import type { Product } from '~/types/product'

interface Props {
  products: Product[]
  loading?: boolean
}

interface Emits {
  (e: 'update:sortBy', value: string): void
  (e: 'update:sortOrder', value: 'asc' | 'desc'): void
}

const props = withDefaults(defineProps<Props>(), {
  loading: false,
})

const emit = defineEmits<Emits>()

const currentPage = ref(1)
const pageSize = 50
const sortBy = ref('sales')
const sortOrder = ref<'asc' | 'desc'>('desc')

// 排序选项
const sortOptions = [
  { value: 'sales', label: '销量' },
  { value: 'price', label: '价格' },
  { value: 'rating', label: '评分' },
  { value: 'moq', label: 'MOQ' },
]

// 分页后的产品
const paginatedProducts = computed(() => {
  const start = (currentPage.value - 1) * pageSize
  const end = start + pageSize
  return props.products.slice(start, end)
})

// 总页数
const totalPages = computed(() => {
  return Math.ceil(props.products.length / pageSize)
})

// 切换排序
function handleSort(value: string) {
  sortBy.value = value
  emit('update:sortBy', value)
  currentPage.value = 1
}

// 切换排序顺序
function toggleSortOrder() {
  sortOrder.value = sortOrder.value === 'desc' ? 'asc' : 'desc'
  emit('update:sortOrder', sortOrder.value)
}

// 翻页
function goToPage(page: number) {
  if (page >= 1 && page <= totalPages.value) {
    currentPage.value = page
  }
}

// 格式化价格
function formatPrice(product: Product): string {
  if (product.priceMin === product.priceMax) {
    return `$${product.priceMin}`
  }
  return `$${product.priceMin} - $${product.priceMax}`
}
</script>

<template>
  <div class="product-list">
    <!-- 列表头部 -->
    <div class="list-header">
      <div class="list-title">
        产品列表
        <span class="list-count">({{ products.length }})</span>
      </div>

      <div class="list-controls">
        <select v-model="sortBy" class="sort-select" @change="handleSort(sortBy)">
          <option v-for="opt in sortOptions" :key="opt.value" :value="opt.value">
            按{{ opt.label }}排序
          </option>
        </select>

        <button class="sort-order-btn" @click="toggleSortOrder">
          <div :class="sortOrder === 'desc' ? 'i-carbon-arrow-down' : 'i-carbon-arrow-up'" />
        </button>
      </div>
    </div>

    <!-- 表格 -->
    <div class="list-table-wrapper">
      <table class="list-table">
        <thead>
          <tr>
            <th>产品名称</th>
            <th>分类</th>
            <th>价格</th>
            <th>销量</th>
            <th>供应商</th>
            <th>评分</th>
          </tr>
        </thead>
        <tbody>
          <tr v-if="products.length === 0">
            <td colspan="6" class="empty-state">
              {{ loading ? '加载中...' : '暂无数据' }}
            </td>
          </tr>
          <tr v-for="product in paginatedProducts" :key="product.id" class="table-row">
            <td class="cell-name">
              <a :href="product.productUrl" target="_blank" rel="noopener" class="product-link">
                {{ product.productName }}
              </a>
              <div v-if="product.power || product.frequency" class="product-specs">
                {{ product.power }} {{ product.frequency }}
              </div>
            </td>
            <td>{{ product.category }}</td>
            <td>{{ formatPrice(product) }}</td>
            <td>{{ product.sales || '-' }}</td>
            <td>
              <a :href="product.supplierUrl" target="_blank" rel="noopener" class="supplier-link">
                {{ product.supplierName }}
              </a>
            </td>
            <td>
              <span v-if="product.rating" class="rating">
                <span class="rating-value">{{ product.rating.toFixed(1) }}</span>
                <span v-if="product.ratingCount" class="rating-count">({{ product.ratingCount }})</span>
              </span>
              <span v-else>-</span>
            </td>
          </tr>
        </tbody>
      </table>
    </div>

    <!-- 分页 -->
    <div v-if="totalPages > 1" class="list-pagination">
      <button
        class="pagination-btn"
        :disabled="currentPage === 1"
        @click="goToPage(currentPage - 1)"
      >
        上一页
      </button>

      <div class="pagination-pages">
        <button
          v-for="page in Math.min(totalPages, 7)"
          :key="page"
          class="pagination-page"
          :class="{ 'is-active': page === currentPage }"
          @click="goToPage(page)"
        >
          {{ page }}
        </button>
        <span v-if="totalPages > 7" class="pagination-ellipsis">...</span>
      </div>

      <button
        class="pagination-btn"
        :disabled="currentPage === totalPages"
        @click="goToPage(currentPage + 1)"
      >
        下一页
      </button>

      <div class="pagination-info">
        第 {{ currentPage }} / {{ totalPages }} 页
      </div>
    </div>
  </div>
</template>

<style scoped>
.product-list {
  background: var(--cd-card-bg);
  border: 1px solid var(--cd-border);
  border-radius: 0.75rem;
  overflow: hidden;
}

.list-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 1rem 1.25rem;
  border-bottom: 1px solid var(--cd-border);
}

.list-title {
  font-size: 1rem;
  font-weight: 600;
  color: var(--cd-text);
}

.list-count {
  font-weight: 400;
  color: var(--cd-text-soft);
}

.list-controls {
  display: flex;
  gap: 0.5rem;
  align-items: center;
}

.sort-select {
  padding: 0.5rem 0.75rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  font-size: 0.875rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  cursor: pointer;
}

.sort-order-btn {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 2rem;
  height: 2rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  cursor: pointer;
  transition: all 0.2s;
}

.sort-order-btn:hover {
  border-color: var(--cd-primary);
  color: var(--cd-primary);
}

.list-table-wrapper {
  overflow-x: auto;
}

.list-table {
  width: 100%;
  border-collapse: collapse;
}

.list-table th {
  padding: 0.75rem 1.25rem;
  text-align: left;
  font-size: 0.75rem;
  font-weight: 600;
  text-transform: uppercase;
  color: var(--cd-text-soft);
  background: var(--cd-bg-soft);
  border-bottom: 1px solid var(--cd-border);
  white-space: nowrap;
}

.table-row {
  border-bottom: 1px solid var(--cd-border);
  transition: background 0.15s;
}

.table-row:hover {
  background: var(--cd-bg-soft);
}

.list-table td {
  padding: 0.875rem 1.25rem;
  font-size: 0.875rem;
  color: var(--cd-text);
}

.cell-name {
  max-width: 300px;
}

.product-link {
  color: var(--cd-primary);
  text-decoration: none;
  font-weight: 500;
  display: block;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.product-link:hover {
  text-decoration: underline;
}

.product-specs {
  font-size: 0.75rem;
  color: var(--cd-text-soft);
  margin-top: 0.25rem;
}

.supplier-link {
  color: var(--cd-text);
  text-decoration: none;
  display: block;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  max-width: 150px;
}

.supplier-link:hover {
  color: var(--cd-primary);
}

.rating {
  display: flex;
  align-items: center;
  gap: 0.25rem;
}

.rating-value {
  font-weight: 500;
  color: #f59e0b;
}

.rating-count {
  font-size: 0.75rem;
  color: var(--cd-text-soft);
}

.empty-state {
  text-align: center;
  padding: 3rem;
  color: var(--cd-text-soft);
}

.list-pagination {
  display: flex;
  align-items: center;
  gap: 0.5rem;
  padding: 1rem 1.25rem;
  border-top: 1px solid var(--cd-border);
}

.pagination-btn {
  padding: 0.5rem 0.75rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  font-size: 0.875rem;
  cursor: pointer;
  transition: all 0.2s;
}

.pagination-btn:hover:not(:disabled) {
  border-color: var(--cd-primary);
  color: var(--cd-primary);
}

.pagination-btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

.pagination-pages {
  display: flex;
  gap: 0.25rem;
}

.pagination-page {
  min-width: 2rem;
  height: 2rem;
  border: none;
  border-radius: 0.5rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  font-size: 0.875rem;
  cursor: pointer;
  transition: all 0.2s;
}

.pagination-page:hover {
  background: var(--cd-bg-soft);
}

.pagination-page.is-active {
  background: var(--cd-primary);
  color: white;
}

.pagination-ellipsis {
  display: flex;
  align-items: center;
  color: var(--cd-text-soft);
}

.pagination-info {
  margin-left: auto;
  font-size: 0.875rem;
  color: var(--cd-text-soft);
}

html.dark .product-list {
  background: #1a1a1a;
  border-color: #333;
}

html.dark .list-table th {
  background: #262626;
  border-color: #404040;
}

html.dark .table-row {
  border-color: #333;
}

html.dark .table-row:hover {
  background: #262626;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/ProductList.vue
git commit -m "feat: add ProductList component"
```

---

## Task 15: 创建导出按钮组件

**Files:**
- Create: `src/components/ExportButton.vue`

- [ ] **Step 1: 创建导出按钮组件**

```vue
<script setup lang="ts">
import { ref } from 'vue'
import { exportToExcel } from '~/utils/exporter'
import type { Product } from '~/types/product'

interface Props {
  products: Product[]
  disabled?: boolean
}

const props = withDefaults(defineProps<Props>(), {
  disabled: false,
})

const isExporting = ref(false)

async function handleExport() {
  if (isExporting.value || props.disabled) return

  isExporting.value = true
  try {
    exportToExcel(props.products)
  }
  catch (e) {
    console.error('Export failed:', e)
    alert('导出失败，请重试')
  }
  finally {
    isExporting.value = false
  }
}
</script>

<template>
  <button
    class="export-btn"
    :disabled="disabled || isExporting"
    @click="handleExport"
  >
    <div v-if="!isExporting" i-carbon-download class="export-icon" />
    <div v-else i-carbon-circle-notch class="export-icon is-spinning" />
    {{ isExporting ? '导出中...' : '导出数据' }}
  </button>
</template>

<style scoped>
.export-btn {
  display: flex;
  align-items: center;
  gap: 0.5rem;
  padding: 0.625rem 1.25rem;
  background: var(--cd-primary);
  color: white;
  border: none;
  border-radius: 0.5rem;
  font-size: 0.875rem;
  font-weight: 500;
  cursor: pointer;
  transition: all 0.2s;
}

.export-btn:hover:not(:disabled) {
  background: var(--cd-primary-dark);
}

.export-btn:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

.export-icon {
  font-size: 1rem;
}

.is-spinning {
  animation: spin 1s linear infinite;
}

@keyframes spin {
  from {
    transform: rotate(0deg);
  }
  to {
    transform: rotate(360deg);
  }
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/components/ExportButton.vue
git commit -m "feat: add ExportButton component"
```

---

## Task 16: 更新主页面

**Files:**
- Modify: `src/pages/index.vue`

- [ ] **Step 1: 替换主页内容**

```vue
<script setup lang="ts">
import { watch } from 'vue'
import { useAnalysis } from '~/composables/useAnalysis'
import UploadZone from '~/components/UploadZone.vue'
import Dashboard from '~/components/Dashboard.vue'
import FilterBar from '~/components/FilterBar.vue'
import AnalysisTabs from '~/components/AnalysisTabs.vue'
import ProductList from '~/components/ProductList.vue'
import ExportButton from '~/components/ExportButton.vue'

const {
  analysisData,
  isLoading,
  error,
  filters,
  availableCategories,
  availableSuppliers,
  sortedProducts,
  parseExcel,
  clearData,
} = useAnalysis()

// 处理文件上传
async function handleFileSelected(file: File) {
  clearData()
  const result = await parseExcel(file)

  if (!result.success) {
    alert(result.message || '文件解析失败')
  }
  else if (result.errors && result.errors > 0) {
    console.log(`跳过 ${result.errors} 条无效数据`)
  }
}

// 更新筛选条件
function updateFilter(key: keyof typeof filters.value, value: any) {
  ;(filters.value as any)[key] = value
}

// 重置数据
function handleReset() {
  if (confirm('确定要清空所有数据吗？')) {
    clearData()
  }
}
</script>

<template>
  <div class="page-container">
    <!-- 顶部导航 -->
    <header class="page-header">
      <h1 class="page-title">
        <div i-carbon-chart-line-multi title="E-Shop Analytics" class="title-icon" />
        电商数据分析工具
      </h1>
      <div class="header-actions">
        <ExportButton
          v-if="analysisData"
          :products="sortedProducts"
        />
        <button
          v-if="analysisData"
          class="reset-btn"
          @click="handleReset"
        >
          <div i-carbon-trash-can class="reset-icon" />
          清空数据
        </button>
      </div>
    </header>

    <!-- 错误提示 -->
    <div v-if="error" class="error-banner">
      <div i-carbon-warning-alt class="error-icon" />
      {{ error }}
      <button class="error-close" @click="error = null">
        <div i-carbon-close />
      </button>
    </div>

    <!-- 上传区域 -->
    <div v-if="!analysisData && !isLoading" class="upload-section">
      <UploadZone @file-selected="handleFileSelected" />
    </div>

    <!-- 加载状态 -->
    <div v-if="isLoading" class="loading-state">
      <div i-carbon-circle-notch is-spinning class="loading-icon" />
      <p>正在解析数据，请稍候...</p>
    </div>

    <!-- 分析区域 -->
    <div v-if="analysisData" class="analysis-section">
      <!-- 仪表盘 -->
      <Dashboard :data="analysisData" />

      <!-- 筛选工具栏 -->
      <FilterBar
        :available-categories="availableCategories.map(c => ({ value: c, label: c }))"
        :available-suppliers="availableSuppliers.map(s => ({ value: s, label: s }))"
        :price-range="analysisData.stats.priceRange"
        @update:search="v => updateFilter('search', v)"
        @update:categories="v => updateFilter('categories', v)"
        @update:suppliers="v => updateFilter('suppliers', v)"
        @update:priceRange="v => updateFilter('priceRange', v)"
        @update:minSales="v => updateFilter('minSales', v)"
        @reset="() => updateFilter('search', '')"
      />

      <!-- 分析标签页 -->
      <AnalysisTabs :data="analysisData" />

      <!-- 产品列表 -->
      <ProductList :products="sortedProducts" />
    </div>
  </div>
</template>

<style scoped>
.page-container {
  max-width: 1400px;
  margin: 0 auto;
  padding: 2rem;
  display: flex;
  flex-direction: column;
  gap: 1.5rem;
}

.page-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.page-title {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  font-size: 1.5rem;
  font-weight: 700;
  color: var(--cd-text);
}

.title-icon {
  font-size: 2rem;
  color: var(--cd-primary);
}

.header-actions {
  display: flex;
  gap: 0.75rem;
}

.reset-btn {
  display: flex;
  align-items: center;
  gap: 0.5rem;
  padding: 0.625rem 1.25rem;
  border: 1px solid var(--cd-border);
  border-radius: 0.5rem;
  background: var(--cd-bg);
  color: var(--cd-text);
  font-size: 0.875rem;
  font-weight: 500;
  cursor: pointer;
  transition: all 0.2s;
}

.reset-btn:hover {
  border-color: var(--cd-error);
  color: var(--cd-error);
}

.reset-icon {
  font-size: 1rem;
}

.error-banner {
  display: flex;
  align-items: center;
  gap: 0.75rem;
  padding: 1rem 1.25rem;
  background: #fee2e2;
  border: 1px solid #fecaca;
  border-radius: 0.75rem;
  color: #991b1b;
}

.error-icon {
  font-size: 1.25rem;
  flex-shrink: 0;
}

.error-close {
  margin-left: auto;
  padding: 0.25rem;
  background: transparent;
  border: none;
  color: inherit;
  cursor: pointer;
  opacity: 0.7;
  transition: opacity 0.2s;
}

.error-close:hover {
  opacity: 1;
}

.upload-section {
  padding: 2rem 0;
}

.loading-state {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 1rem;
  padding: 4rem;
  color: var(--cd-text-soft);
}

.loading-icon {
  font-size: 3rem;
  color: var(--cd-primary);
}

.is-spinning {
  animation: spin 1s linear infinite;
}

@keyframes spin {
  from {
    transform: rotate(0deg);
  }
  to {
    transform: rotate(360deg);
  }
}

.analysis-section {
  display: flex;
  flex-direction: column;
  gap: 1.5rem;
}

html.dark .page-title {
  color: #e5e5e5;
}

html.dark .reset-btn {
  background: #262626;
  border-color: #404040;
  color: #a3a3a3;
}

html.dark .error-banner {
  background: #450a0a;
  border-color: #7f1d1d;
  color: #fca5a5;
}
</style>
```

- [ ] **Step 2: Commit**

```bash
git add src/pages/index.vue
git commit -m "feat: implement main analysis page"
```

---

## Task 17: 添加 CSS 变量和全局样式

**Files:**
- Modify: `src/styles/main.css`

- [ ] **Step 1: 添加 CSS 变量**

在现有样式文件中添加（或追加）：

```css
:root {
  /* Primary color */
  --cd-primary: #3b82f6;
  --cd-primary-dark: #2563eb;
  --cd-primary-soft: rgba(59, 130, 246, 0.1);

  /* Text colors */
  --cd-text: #171717;
  --cd-text-soft: #737373;

  /* Backgrounds */
  --cd-bg: #fafafa;
  --cd-bg-soft: #f5f5f5;
  --cd-card-bg: #ffffff;

  /* Borders */
  --cd-border: #e5e5e5;

  /* Status colors */
  --cd-success: #10b981;
  --cd-error: #ef4444;
  --cd-warning: #f59e0b;
}

html.dark {
  --cd-text: #e5e5e5;
  --cd-text-soft: #a3a3a3;

  --cd-bg: #171717;
  --cd-bg-soft: #262626;
  --cd-card-bg: #1a1a1a;

  --cd-border: #404040;

  --cd-primary-soft: rgba(59, 130, 246, 0.2);
}
```

- [ ] **Step 2: Commit**

```bash
git add src/styles/main.css
git commit -m "style: add CSS variables for theming"
```

---

## Task 18: 添加工具导出

**Files:**
- Create: `src/utils/index.ts`

- [ ] **Step 1: 创建工具导出文件**

```typescript
export * from './parser'
export * from './analyzer'
export * from './keywords'
export * from './exporter'
```

- [ ] **Step 2: Commit**

```bash
git add src/utils/index.ts
git commit -m "chore: add utils index barrel export"
```

---

## Task 19: 类型声明增强

**Files:**
- Modify: `src/env.d.ts` or create `src/shims.d.ts`

- [ ] **Step 1: 添加 XLSX 类型声明**

```typescript
declare module 'xlsx' {
  export interface WorkBook {
    SheetNames: string[]
    Sheets: { [key: string]: WorkSheet }
  }

  export interface WorkSheet {
    [key: string]: any
  }

  export function read(data: ArrayBuffer, opts?: any): WorkBook
  export function utils: {
    sheet_to_json<T = any>(sheet: WorkSheet): T[]
    json_to_sheet(data: any[]): WorkSheet
    book_new(): WorkBook
    book_append_sheet(wb: WorkBook, ws: WorkSheet, name: string): void
  }
  export function writeFile(wb: WorkBook, filename: string, opts?: any): void
}
```

- [ ] **Step 2: Commit**

```bash
git add src/env.d.ts src/shims.d.ts
git commit -m "types: add XLSX module declarations"
```

---

## Task 20: 最终验证和测试

**Files:**
- Test: 手动测试整个应用

- [ ] **Step 1: 启动开发服务器**

```bash
pnpm dev
```

- [ ] **Step 2: 验证功能清单**

依次验证以下功能：
1. 访问首页，看到上传区域
2. 拖拽或选择 `alibaba_products_2026-03-23T10-39-06.xlsx` 文件
3. 数据解析成功，显示仪表盘统计卡片
4. 筛选工具栏正常工作（搜索、分类、价格区间）
5. 分析标签页切换正常，图表正确显示
6. 产品列表正常显示，分页工作正常
7. 排序功能正常
8. 导出功能正常
9. 深色/浅色模式切换正常
10. 清空数据功能正常

- [ ] **Step 3: 构建验证**

```bash
pnpm build
```

Expected: 构建成功，无错误

- [ ] **Step 4: 类型检查**

```bash
pnpm typecheck
```

Expected: 无类型错误

- [ ] **Step 5: 最终 Commit（如有调整）**

```bash
git add .
git commit -m "chore: final adjustments and fixes"
```

---

## 完成标志

当所有任务完成后，你应该拥有一个功能完整的电商数据分析工具：

- ✅ Excel 文件上传和解析
- ✅ 五个维度的数据分析和可视化
- ✅ 产品列表筛选和排序
- ✅ 数据导出功能
- ✅ 深色/浅色模式支持
- ✅ 响应式设计
