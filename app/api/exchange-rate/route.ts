import { NextRequest, NextResponse } from 'next/server'

// 服务端内存缓存
const cache = new Map<string, { rates: Record<number, number>; timestamp: string }>()
const CACHE_TTL = 24 * 60 * 60 * 1000 // 24小时

export async function GET(request: NextRequest) {
  const searchParams = request.nextUrl.searchParams
  const year = searchParams.get('year')

  if (!year) {
    return NextResponse.json(
      { error: 'Missing year parameter' },
      { status: 400 }
    )
  }

  const yearNum = parseInt(year)
  const cacheKey = `USD-THB-${year}`

  // 检查缓存
  const cached = cache.get(cacheKey)
  if (cached) {
    const age = Date.now() - new Date(cached.timestamp).getTime()
    if (age < CACHE_TTL) {
      return NextResponse.json({
        year: yearNum,
        rates: cached.rates,
        source: 'x-rates.com',
        cached: true,
        timestamp: cached.timestamp,
      })
    }
  }

  try {
    // 从 x-rates.com 获取整年月平均汇率
    const url = `https://www.x-rates.com/average/?from=USD&to=THB&amount=1&year=${year}`

    const response = await fetch(url, {
      headers: {
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36',
      },
    })

    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`)
    }

    const html = await response.text()

    // 月份名称到数字的映射
    const monthMap: Record<string, number> = {
      Jan: 1, Feb: 2, Mar: 3, Apr: 4, May: 5, Jun: 6,
      Jul: 7, Aug: 8, Sep: 9, Oct: 10, Nov: 11, Dec: 12
    }

    // 解析所有月份的汇率数据
    // 格式: <li><span class="avgMonth">Dec</span> <span class="avgRate">34.156479</span>
    const regex = /<span class="avgMonth">(\w+)<\/span>\s*<span class="avgRate">([\d.]+)<\/span>/g
    const rates: Record<number, number> = {}
    let match

    while ((match = regex.exec(html)) !== null) {
      const monthName = match[1]
      const rate = parseFloat(match[2])
      const monthNum = monthMap[monthName]

      if (monthNum && !isNaN(rate) && rate > 0) {
        rates[monthNum] = rate
      }
    }

    if (Object.keys(rates).length === 0) {
      return NextResponse.json(
        { error: `No exchange rate data found for year ${year}` },
        { status: 404 }
      )
    }

    const timestamp = new Date().toISOString()

    // 更新缓存
    cache.set(cacheKey, { rates, timestamp })

    return NextResponse.json({
      year: yearNum,
      rates,
      source: 'x-rates.com',
      cached: false,
      timestamp,
    })
  } catch (error) {
    console.error('Exchange rate fetch error:', error)
    return NextResponse.json(
      { error: error instanceof Error ? error.message : 'Unknown error' },
      { status: 500 }
    )
  }
}
