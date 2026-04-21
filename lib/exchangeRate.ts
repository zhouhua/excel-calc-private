/**
 * 汇率工具模块
 * 从 x-rates.com 获取 USD → THB 月平均汇率
 * 支持整年数据缓存，减少请求次数
 */

interface YearlyRatesCache {
  year: number
  rates: Record<number, number> // { 1: 35.14, 2: 34.56, ... }
  cached_at: string // ISO timestamp
}

const CACHE_KEY_PREFIX = 'usd_thb_rates_'
const CACHE_TTL = 24 * 60 * 60 * 1000 // 24小时

/**
 * 获取上月年月
 */
function getLastMonthPeriod(): { year: number; month: number; period: string } {
  const now = new Date()
  const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1)
  const year = lastMonth.getFullYear()
  const month = lastMonth.getMonth() + 1 // 0-indexed
  const period = `${year}-${String(month).padStart(2, '0')}`

  return { year, month, period }
}

/**
 * 从 Next.js API 路由获取整年汇率
 */
async function fetchYearlyRatesFromAPI(year: number): Promise<Record<number, number>> {
  const url = `/api/exchange-rate?year=${year}`

  try {
    const response = await fetch(url)
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`)
    }

    const data = await response.json()

    if (data.error) {
      throw new Error(data.error)
    }

    const rates = data.rates
    if (!rates || typeof rates !== 'object') {
      throw new Error('汇率数据格式无效')
    }

    return rates
  } catch (error) {
    console.error('获取汇率失败:', error)
    throw error
  }
}

/**
 * 从 LocalStorage 读取整年缓存
 */
function getCachedYearlyRates(year: number): YearlyRatesCache | null {
  try {
    const cacheKey = `${CACHE_KEY_PREFIX}${year}`
    const cached = localStorage.getItem(cacheKey)
    if (!cached) return null

    const data = JSON.parse(cached) as YearlyRatesCache

    // 验证数据结构
    if (
      typeof data.year !== 'number' ||
      typeof data.rates !== 'object' ||
      typeof data.cached_at !== 'string'
    ) {
      return null
    }

    // 检查缓存是否过期
    const age = Date.now() - new Date(data.cached_at).getTime()
    if (age > CACHE_TTL) {
      localStorage.removeItem(cacheKey)
      return null
    }

    return data
  } catch (error) {
    console.error('读取缓存失败:', error)
    return null
  }
}

/**
 * 写入 LocalStorage 缓存
 */
function setCachedYearlyRates(year: number, rates: Record<number, number>): void {
  try {
    const cacheKey = `${CACHE_KEY_PREFIX}${year}`
    const cache: YearlyRatesCache = {
      year,
      rates,
      cached_at: new Date().toISOString()
    }
    localStorage.setItem(cacheKey, JSON.stringify(cache))
  } catch (error) {
    console.error('写入缓存失败:', error)
    // 静默失败，不影响主流程
  }
}

/**
 * 获取指定月份的汇率（带缓存优化）
 *
 * 策略:
 * 1. 检查本地是否有该年份的缓存
 * 2. 有缓存且未过期：直接返回对应月份汇率
 * 3. 无缓存或已过期：请求 API 获取整年数据并缓存
 * 4. API 失败时尝试使用过期缓存
 *
 * @param customPeriod 可选的自定义月份，格式 "YYYY-MM"，默认为上个月
 */
export async function getExchangeRate(customPeriod?: string): Promise<{
  rate: number
  cached: boolean
  period: string
  cached_at: string
}> {
  let year: number, month: number, period: string

  if (customPeriod) {
    const [y, m] = customPeriod.split('-').map(Number)
    year = y
    month = m
    period = customPeriod
  } else {
    const lastMonth = getLastMonthPeriod()
    year = lastMonth.year
    month = lastMonth.month
    period = lastMonth.period
  }

  // 1. 检查本地缓存
  const cached = getCachedYearlyRates(year)
  if (cached && cached.rates[month]) {
    return {
      rate: cached.rates[month],
      cached: true,
      period,
      cached_at: cached.cached_at
    }
  }

  // 2. 从 API 获取整年数据
  try {
    const rates = await fetchYearlyRatesFromAPI(year)

    // 更新缓存
    setCachedYearlyRates(year, rates)

    const rate = rates[month]
    if (!rate) {
      throw new Error(`${period} 月份汇率数据不存在`)
    }

    return {
      rate,
      cached: false,
      period,
      cached_at: new Date().toISOString()
    }
  } catch (apiError) {
    console.warn('API 获取失败，尝试使用过期缓存:', apiError)

    // 3. 降级到过期缓存（如果存在）
    try {
      const cacheKey = `${CACHE_KEY_PREFIX}${year}`
      const expiredCache = localStorage.getItem(cacheKey)
      if (expiredCache) {
        const data = JSON.parse(expiredCache) as YearlyRatesCache
        if (data.rates && data.rates[month]) {
          return {
            rate: data.rates[month],
            cached: true,
            period,
            cached_at: data.cached_at
          }
        }
      }
    } catch (cacheError) {
      console.error('读取过期缓存失败:', cacheError)
    }

    // 4. 无可用数据
    throw new Error('无法获取汇率数据，且无可用缓存')
  }
}

/**
 * 获取默认月份（上个月）
 */
export function getDefaultPeriod(): string {
  return getLastMonthPeriod().period
}
