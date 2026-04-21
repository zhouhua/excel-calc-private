'use client'

import { useState, useEffect, useCallback, useRef } from 'react'
import * as XLSX from 'xlsx'
import { motion, AnimatePresence } from 'framer-motion'
import { ExcelUploader } from '@/components/ExcelUploader'
import { Input } from '@/components/ui/input'
import { Card, CardContent, CardTitle } from '@/components/ui/card'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { AlertCircle, Calculator, Table2, TrendingUp } from 'lucide-react'
import { getExchangeRate, getDefaultPeriod } from '@/lib/exchangeRate'

interface CalculationResult {
  rowNumber: number
  rowData: Record<string, unknown>
  cumulativeSum: number
}

// Helper functions
function generateMonthOptions(): Array<{ value: string; label: string }> {
  const options: Array<{ value: string; label: string }> = []
  const now = new Date()

  for (let i = 1; i <= 12; i++) {
    const date = new Date(now.getFullYear(), now.getMonth() - i)
    const value = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`
    const label = `${date.getFullYear()}年${date.getMonth() + 1}月`
    options.push({ value, label })
  }

  return options
}

const monthOptions = generateMonthOptions()

export default function Home() {
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null)
  const [selectedSheet, setSelectedSheet] = useState<string>('')
  const [sheetData, setSheetData] = useState<unknown[][]>([])
  const [columns, setColumns] = useState<string[]>([])
  const [selectedColumn, setSelectedColumn] = useState<string>('')

  // 计算参数
  const [baseValue, setBaseValue] = useState<string>('')
  const [coefficient, setCoefficient] = useState<string>('1.2')
  const [selectedPeriod, setSelectedPeriod] = useState<string>(getDefaultPeriod())
  const [exchangeRate, setExchangeRate] = useState<string>('')
  const [threshold, setThreshold] = useState<string>('')

  const [result, setResult] = useState<CalculationResult | null>(null)
  const [error, setError] = useState<string>('')
  const [rateInfo, setRateInfo] = useState<{ period: string; cached: boolean } | null>(null)

  // 防抖计时器
  const calculateTimerRef = useRef<NodeJS.Timeout | null>(null)

  const handleWorkbookLoaded = useCallback((wb: XLSX.WorkBook) => {
    setWorkbook(wb)
    setResult(null)
    setError('')

    // 自动选择第一个工作表
    if (wb.SheetNames.length > 0) {
      const firstSheet = wb.SheetNames[0]
      setSelectedSheet(firstSheet)

      const worksheet = wb.Sheets[firstSheet]
      const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as unknown[][]

      if (data.length === 0) {
        setError('工作表为空')
        setSheetData([])
        setColumns([])
        setSelectedColumn('')
        return
      }

      setSheetData(data)
      const headerRow = data[0] as string[]
      setColumns(headerRow.map((col, idx) => col?.toString() || `列${idx + 1}`))
      setSelectedColumn('')
    }
  }, [])

  const handleSheetSelect = (sheetName: string) => {
    if (!workbook) return

    setSelectedSheet(sheetName)
    setSelectedColumn('')
    setResult(null)
    setError('')

    const worksheet = workbook.Sheets[sheetName]
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as unknown[][]

    if (data.length === 0) {
      setError('工作表为空')
      setSheetData([])
      setColumns([])
      return
    }

    setSheetData(data)
    const headerRow = data[0] as string[]
    setColumns(headerRow.map((col, idx) => col?.toString() || `列${idx + 1}`))
  }

  // 自动计算阈值
  useEffect(() => {
    const base = parseFloat(baseValue)
    const coef = parseFloat(coefficient)
    const rate = parseFloat(exchangeRate)

    if (!isNaN(base) && base > 0 && !isNaN(coef) && coef > 0 && !isNaN(rate) && rate > 0) {
      const calculated = base * coef * rate
      setThreshold(calculated.toFixed(2))
    }
  }, [baseValue, coefficient, exchangeRate])

  // 加载汇率（初始化和月份变化时）
  useEffect(() => {
    getExchangeRate(selectedPeriod)
      .then((info) => {
        setExchangeRate(info.rate.toString())
        setRateInfo({ period: info.period, cached: info.cached })
      })
      .catch((err) => {
        console.error('获取汇率失败:', err)
        setError('获取汇率失败，请手动输入')
      })
  }, [selectedPeriod])

  // 实时计算（带防抖）
  const performCalculation = useCallback(() => {
    setError('')
    setResult(null)

    if (!selectedColumn) {
      return
    }

    const thresholdValue = parseFloat(threshold)
    if (isNaN(thresholdValue) || thresholdValue <= 0) {
      return
    }

    const columnIndex = columns.indexOf(selectedColumn)
    if (columnIndex === -1) {
      setError('选择的列不存在')
      return
    }

    let cumulativeSum = 0
    for (let i = 1; i < sheetData.length; i++) {
      const row = sheetData[i]
      const cellValue = parseFloat(String(row[columnIndex] || 0))

      if (isNaN(cellValue)) {
        continue
      }

      cumulativeSum += cellValue

      if (cumulativeSum > thresholdValue) {
        const rowData: Record<string, unknown> = {}
        columns.forEach((col, idx) => {
          rowData[col] = row[idx]
        })

        setResult({
          rowNumber: i + 1,
          rowData,
          cumulativeSum
        })
        return
      }
    }

    setError(`所有行累加后的值为 ${cumulativeSum.toFixed(2)}，未超过阈值 ${thresholdValue.toFixed(2)}`)
  }, [selectedColumn, threshold, columns, sheetData])

  // 监听变化，触发实时计算（防抖 500ms）
  useEffect(() => {
    if (calculateTimerRef.current) {
      clearTimeout(calculateTimerRef.current)
    }

    if (selectedColumn && parseFloat(threshold) > 0) {
      calculateTimerRef.current = setTimeout(() => {
        performCalculation()
      }, 500)
    }

    return () => {
      if (calculateTimerRef.current) {
        clearTimeout(calculateTimerRef.current)
      }
    }
  }, [selectedColumn, threshold, performCalculation])

  // 生成月份选项（最近12个月）
  const generateMonthOptions = () => {
    const options = []
    const now = new Date()
    for (let i = 1; i <= 12; i++) {
      const date = new Date(now.getFullYear(), now.getMonth() - i, 1)
      const year = date.getFullYear()
      const month = date.getMonth() + 1
      const period = `${year}-${String(month).padStart(2, '0')}`
      const label = `${year}年${month}月`
      options.push({ value: period, label })
    }
    return options
  }

  const monthOptions = generateMonthOptions()

  return (
    <div className="min-h-screen bg-gradient-to-br from-emerald-50 via-white to-teal-50 p-4">
      <div className="max-w-3xl mx-auto space-y-4">
        {/* Header */}
        <motion.div
          initial={{ opacity: 0, y: -20 }}
          animate={{ opacity: 1, y: 0 }}
          className="text-center py-4"
        >
          <div className="inline-flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-emerald-500 to-teal-600 flex items-center justify-center">
              <Calculator className="w-5 h-5 text-white" />
            </div>
            <h1 className="text-3xl font-bold bg-gradient-to-r from-emerald-600 to-teal-600 bg-clip-text text-transparent">
              Excel 累加计算器
            </h1>
          </div>
        </motion.div>

        {/* Form Card */}
        <motion.div
          initial={{ opacity: 0, scale: 0.95 }}
          animate={{ opacity: 1, scale: 1 }}
          transition={{ delay: 0.1 }}
        >
          <Card className="shadow-lg border-0">
            <CardContent className="p-4 space-y-3">
              {/* Step 1: Upload */}
              <motion.div className="flex items-center gap-3">
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">1</div>
                  <span className="text-sm font-medium text-gray-700">上传文件</span>
                </div>
                <div className="flex-1">
                  <ExcelUploader onWorkbookLoaded={handleWorkbookLoaded} />
                </div>
              </motion.div>

              {/* Step 2: Select Sheet */}
              <motion.div className="flex items-center gap-3">
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">2</div>
                  <span className="text-sm font-medium text-gray-700">工作表</span>
                </div>
                <div className="flex-1">
                  <Select value={selectedSheet} onValueChange={handleSheetSelect} disabled={!workbook}>
                    <SelectTrigger className="h-10">
                      <SelectValue placeholder={workbook ? "选择工作表" : "请先上传文件"} />
                    </SelectTrigger>
                    <SelectContent>
                      {workbook?.SheetNames.map((name) => (
                        <SelectItem key={name} value={name}>
                          <div className="flex items-center gap-2">
                            <Table2 className="w-4 h-4 text-emerald-600" />
                            {name}
                          </div>
                        </SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>
              </motion.div>

              {/* Step 3: Select Column */}
              <motion.div className="flex items-center gap-3">
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">3</div>
                  <span className="text-sm font-medium text-gray-700">计算列</span>
                </div>
                <div className="flex-1">
                  <Select value={selectedColumn} onValueChange={setSelectedColumn} disabled={!selectedSheet}>
                    <SelectTrigger className="h-10">
                      <SelectValue placeholder="选择列" />
                    </SelectTrigger>
                    <SelectContent>
                      {columns.map((col) => (
                        <SelectItem key={col} value={col}>{col}</SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>
              </motion.div>

              {/* Step 4: Calculation Parameters */}
              <motion.div className="space-y-3 pt-2">
                <div className="text-sm font-semibold text-gray-700 mb-2">阈值计算</div>

                {/* Base Value (USD) */}
                <div className="grid grid-cols-3 gap-2 items-center">
                  <label className="text-sm text-gray-600">基准值 (USD)</label>
                  <Input
                    type="number"
                    value={baseValue}
                    onChange={(e) => setBaseValue(e.target.value)}
                    placeholder="输入基准值"
                    className="col-span-2"
                  />
                </div>

                {/* Coefficient */}
                <div className="grid grid-cols-3 gap-2 items-center">
                  <label className="text-sm text-gray-600">系数</label>
                  <Input
                    type="number"
                    value={coefficient}
                    onChange={(e) => setCoefficient(e.target.value)}
                    className="col-span-2"
                  />
                </div>

                {/* Month Selector */}
                <div className="grid grid-cols-3 gap-2 items-center">
                  <label className="text-sm text-gray-600">汇率月份</label>
                  <Select value={selectedPeriod} onValueChange={setSelectedPeriod}>
                    <SelectTrigger className="col-span-2 h-10">
                      <SelectValue />
                    </SelectTrigger>
                    <SelectContent>
                      {monthOptions.map((opt) => (
                        <SelectItem key={opt.value} value={opt.value}>
                          {opt.label}
                        </SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>

                {/* Exchange Rate */}
                <div className="grid grid-cols-3 gap-2 items-center">
                  <label className="text-sm text-gray-600">
                    汇率 (USD→THB)
                    {rateInfo && (
                      <span className="block text-xs text-gray-400">
                        {rateInfo.cached ? '(缓存)' : '(最新)'}
                      </span>
                    )}
                  </label>
                  <Input
                    type="number"
                    value={exchangeRate}
                    onChange={(e) => setExchangeRate(e.target.value)}
                    placeholder="35.00"
                    className="col-span-2"
                  />
                </div>

                {/* Calculated Threshold (Editable) */}
                <div className="grid grid-cols-3 gap-2 items-center">
                  <label className="text-sm font-semibold text-emerald-700">阈值 (THB)</label>
                  <Input
                    type="number"
                    value={threshold}
                    onChange={(e) => setThreshold(e.target.value)}
                    placeholder="自动计算"
                    className="col-span-2 font-semibold border-emerald-300"
                  />
                </div>
              </motion.div>
            </CardContent>
          </Card>
        </motion.div>

        {/* Error Alert */}
        <AnimatePresence>
          {error && (
            <motion.div
              initial={{ opacity: 0, y: -10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
            >
              <Alert variant="destructive" className="shadow-md">
                <AlertCircle className="h-4 w-4" />
                <AlertDescription>{error}</AlertDescription>
              </Alert>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Result Card */}
        <AnimatePresence>
          {result && (
            <motion.div
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 20 }}
            >
              <Card className="shadow-lg border-2 border-emerald-500">
                <div className="bg-gradient-to-r from-emerald-500 to-teal-600 p-3">
                  <CardTitle className="text-lg text-white flex items-center gap-2">
                    <TrendingUp className="w-5 h-5" />
                    计算结果
                  </CardTitle>
                </div>

                <CardContent className="p-4 space-y-4">
                  <div className="grid grid-cols-2 gap-3">
                    <motion.div
                      className="bg-gradient-to-br from-emerald-50 to-teal-50 p-4 rounded-lg border border-emerald-200"
                      initial={{ scale: 0.9, opacity: 0 }}
                      animate={{ scale: 1, opacity: 1 }}
                    >
                      <p className="text-xs font-medium text-emerald-700 mb-1">目标行号</p>
                      <p className="text-2xl font-bold text-emerald-600">第 {result.rowNumber} 行</p>
                    </motion.div>
                    <motion.div
                      className="bg-gradient-to-br from-teal-50 to-emerald-50 p-4 rounded-lg border border-teal-200"
                      initial={{ scale: 0.9, opacity: 0 }}
                      animate={{ scale: 1, opacity: 1 }}
                    >
                      <p className="text-xs font-medium text-teal-700 mb-1">累加值</p>
                      <p className="text-2xl font-bold text-teal-600">{result.cumulativeSum.toFixed(2)}</p>
                    </motion.div>
                  </div>

                  <motion.div className="space-y-2">
                    <p className="text-xs font-semibold text-gray-600 uppercase tracking-wide">该行数据</p>
                    <div className="bg-gray-50 rounded-lg p-3 space-y-1 border border-gray-200 max-h-60 overflow-y-auto">
                      {Object.entries(result.rowData).map(([key, value]) => (
                        <div key={key} className="flex justify-between items-center py-1.5 border-b border-gray-200 last:border-0">
                          <span className="font-medium text-gray-700 text-sm">{key}</span>
                          <span className="text-gray-900 font-mono text-sm">{String(value)}</span>
                        </div>
                      ))}
                    </div>
                  </motion.div>
                </CardContent>
              </Card>
            </motion.div>
          )}
        </AnimatePresence>
      </div>
    </div>
  )
}
