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

// Excel 原始行数据结构（索引访问）
export interface ExcelRow {
  [key: string]: any
}
