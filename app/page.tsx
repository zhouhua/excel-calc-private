'use client'

import { useState } from 'react'
import * as XLSX from 'xlsx'
import { motion, AnimatePresence } from 'framer-motion'
import { ExcelUploader } from '@/components/ExcelUploader'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Card, CardContent, CardTitle } from '@/components/ui/card'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { AlertCircle, Calculator, Table2, TrendingUp } from 'lucide-react'

interface CalculationResult {
  rowNumber: number
  rowData: Record<string, unknown>
  cumulativeSum: number
}

export default function Home() {
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null)
  const [selectedSheet, setSelectedSheet] = useState<string>('')
  const [sheetData, setSheetData] = useState<unknown[][]>([])
  const [columns, setColumns] = useState<string[]>([])
  const [selectedColumn, setSelectedColumn] = useState<string>('')
  const [threshold, setThreshold] = useState<string>('')
  const [result, setResult] = useState<CalculationResult | null>(null)
  const [error, setError] = useState<string>('')

  const handleWorkbookLoaded = (wb: XLSX.WorkBook) => {
    setWorkbook(wb)
    setSelectedSheet('')
    setSheetData([])
    setColumns([])
    setSelectedColumn('')
    setResult(null)
    setError('')
  }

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

  const handleCalculate = () => {
    setError('')
    setResult(null)

    if (!selectedColumn) {
      setError('请选择列')
      return
    }

    const thresholdValue = parseFloat(threshold)
    if (isNaN(thresholdValue)) {
      setError('请输入有效的阈值')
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

    setError(`所有行累加后的值为 ${cumulativeSum.toFixed(2)}，未超过阈值 ${thresholdValue}`)
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-emerald-50 via-white to-teal-50 p-4">
      <div className="max-w-3xl mx-auto space-y-4">
        {/* Compact Header */}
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

        {/* Compact Form Card */}
        <motion.div
          initial={{ opacity: 0, scale: 0.95 }}
          animate={{ opacity: 1, scale: 1 }}
          transition={{ delay: 0.1 }}
        >
          <Card className="shadow-lg border-0">
            <CardContent className="p-4 space-y-3">
              {/* Step 1: Upload - Inline */}
              <motion.div
                className="flex items-center gap-3"
                whileHover={{ x: 2 }}
                transition={{ type: "spring", stiffness: 300 }}
              >
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">1</div>
                  <span className="text-sm font-medium text-gray-700">上传文件</span>
                </div>
                <div className="flex-1">
                  <ExcelUploader onWorkbookLoaded={handleWorkbookLoaded} />
                </div>
              </motion.div>

              {/* Step 2: Select Sheet - Inline */}
              <motion.div
                className="flex items-center gap-3"
                initial={{ opacity: 0.5 }}
                animate={{ opacity: workbook ? 1 : 0.5 }}
                whileHover={workbook ? { x: 2 } : {}}
                transition={{ type: "spring", stiffness: 300 }}
              >
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">2</div>
                  <span className="text-sm font-medium text-gray-700">工作表</span>
                </div>
                <div className="flex-1">
                  <Select
                    value={selectedSheet}
                    onValueChange={handleSheetSelect}
                    disabled={!workbook}
                  >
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

              {/* Step 3: Select Column - Inline */}
              <motion.div
                className="flex items-center gap-3"
                initial={{ opacity: 0.5 }}
                animate={{ opacity: selectedSheet ? 1 : 0.5 }}
                whileHover={selectedSheet ? { x: 2 } : {}}
                transition={{ type: "spring", stiffness: 300 }}
              >
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">3</div>
                  <span className="text-sm font-medium text-gray-700">计算列</span>
                </div>
                <div className="flex-1">
                  <Select
                    value={selectedColumn}
                    onValueChange={setSelectedColumn}
                    disabled={!selectedSheet || columns.length === 0}
                  >
                    <SelectTrigger className="h-10">
                      <SelectValue placeholder={selectedSheet ? "选择列" : "请先选择工作表"} />
                    </SelectTrigger>
                    <SelectContent>
                      {columns.map((col) => (
                        <SelectItem key={col} value={col}>
                          {col}
                        </SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>
              </motion.div>

              {/* Step 4: Threshold - Inline */}
              <motion.div
                className="flex items-center gap-3"
                initial={{ opacity: 0.5 }}
                animate={{ opacity: selectedColumn ? 1 : 0.5 }}
                whileHover={selectedColumn ? { x: 2 } : {}}
                transition={{ type: "spring", stiffness: 300 }}
              >
                <div className="flex items-center gap-2 min-w-[100px]">
                  <div className="w-5 h-5 rounded-full bg-emerald-500 text-white flex items-center justify-center text-xs font-bold">4</div>
                  <span className="text-sm font-medium text-gray-700">阈值</span>
                </div>
                <div className="flex-1">
                  <Input
                    type="number"
                    placeholder={selectedColumn ? "输入阈值" : "请先选择列"}
                    value={threshold}
                    onChange={(e) => setThreshold(e.target.value)}
                    disabled={!selectedColumn}
                    className="h-10"
                  />
                </div>
              </motion.div>

              {/* Calculate Button */}
              <motion.div
                whileHover={{ scale: 1.02 }}
                whileTap={{ scale: 0.98 }}
              >
                <Button
                  onClick={handleCalculate}
                  disabled={!selectedColumn || !threshold}
                  className="w-full h-11 font-semibold shadow-md hover:shadow-lg transition-all"
                >
                  <TrendingUp className="w-4 h-4 mr-2" />
                  开始计算
                </Button>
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
              transition={{ duration: 0.2 }}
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
              transition={{ duration: 0.3 }}
            >
              <Card className="shadow-lg border-2 border-emerald-500">
                <div className="bg-gradient-to-r from-emerald-500 to-teal-600 p-3">
                  <CardTitle className="text-lg text-white flex items-center gap-2">
                    <TrendingUp className="w-5 h-5" />
                    计算结果
                  </CardTitle>
                </div>

                <CardContent className="p-4 space-y-4">
                  {/* Key Metrics */}
                  <div className="grid grid-cols-2 gap-3">
                    <motion.div
                      className="bg-gradient-to-br from-emerald-50 to-teal-50 p-4 rounded-lg border border-emerald-200"
                      initial={{ scale: 0.9, opacity: 0 }}
                      animate={{ scale: 1, opacity: 1 }}
                      transition={{ delay: 0.1 }}
                    >
                      <p className="text-xs font-medium text-emerald-700 mb-1">目标行号</p>
                      <p className="text-2xl font-bold text-emerald-600">第 {result.rowNumber} 行</p>
                    </motion.div>
                    <motion.div
                      className="bg-gradient-to-br from-teal-50 to-emerald-50 p-4 rounded-lg border border-teal-200"
                      initial={{ scale: 0.9, opacity: 0 }}
                      animate={{ scale: 1, opacity: 1 }}
                      transition={{ delay: 0.2 }}
                    >
                      <p className="text-xs font-medium text-teal-700 mb-1">累加值</p>
                      <p className="text-2xl font-bold text-teal-600">{result.cumulativeSum.toFixed(2)}</p>
                    </motion.div>
                  </div>

                  {/* Row Data */}
                  <motion.div
                    className="space-y-2"
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    transition={{ delay: 0.3 }}
                  >
                    <p className="text-xs font-semibold text-gray-600 uppercase tracking-wide">该行数据</p>
                    <div className="bg-gray-50 rounded-lg p-3 space-y-1 border border-gray-200 max-h-60 overflow-y-auto">
                      {Object.entries(result.rowData).map(([key, value], index) => (
                        <motion.div
                          key={key}
                          className="flex justify-between items-center py-1.5 border-b border-gray-200 last:border-0"
                          initial={{ opacity: 0, x: -10 }}
                          animate={{ opacity: 1, x: 0 }}
                          transition={{ delay: 0.3 + index * 0.05 }}
                        >
                          <span className="font-medium text-gray-700 text-sm">{key}</span>
                          <span className="text-gray-900 font-mono text-sm">{String(value)}</span>
                        </motion.div>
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
