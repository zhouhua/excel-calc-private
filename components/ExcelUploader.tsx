'use client'

import { useState, useRef } from 'react'
import * as XLSX from 'xlsx'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Alert, AlertDescription, AlertTitle } from '@/components/ui/alert'
import { AlertCircle, Upload } from 'lucide-react'

interface ExcelUploaderProps {
  onWorkbookLoaded?: (workbook: XLSX.WorkBook) => void
}

export function ExcelUploader({ onWorkbookLoaded }: ExcelUploaderProps) {
  const [error, setError] = useState<string | null>(null)
  const [fileName, setFileName] = useState<string>('')
  const fileInputRef = useRef<HTMLInputElement>(null)

  const validateFileType = (file: File): boolean => {
    const validTypes = [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/vnd.ms-excel'
    ]
    const validExtensions = ['.xlsx', '.xls']
    const fileExtension = file.name.toLowerCase().slice(file.name.lastIndexOf('.'))

    return validTypes.includes(file.type) || validExtensions.includes(fileExtension)
  }

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return

    setError(null)
    setFileName(file.name)

    if (!validateFileType(file)) {
      setError('文件格式不正确，请上传 .xlsx 或 .xls 文件')
      return
    }

    const reader = new FileReader()

    reader.onload = (e) => {
      try {
        const data = e.target?.result
        if (!data) {
          setError('文件读取失败')
          return
        }

        const workbook = XLSX.read(data, { type: 'binary' })
        const sheetNames = workbook.SheetNames

        if (sheetNames.length === 0) {
          setError('Excel 文件中没有找到工作表')
          return
        }

        onWorkbookLoaded?.(workbook)
      } catch (err) {
        setError(`解析 Excel 文件失败: ${err instanceof Error ? err.message : '未知错误'}`)
      }
    }

    reader.onerror = () => {
      setError('文件读取失败，请重试')
    }

    reader.readAsBinaryString(file)
  }

  const handleUploadClick = () => {
    fileInputRef.current?.click()
  }

  return (
    <div className="w-full max-w-md space-y-4">
      <div className="flex items-center gap-2">
        <Input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls"
          onChange={handleFileChange}
          className="hidden"
        />
        <Button onClick={handleUploadClick} className="flex items-center gap-2">
          <Upload className="h-4 w-4" />
          选择 Excel 文件
        </Button>
        {fileName && (
          <span className="text-sm text-muted-foreground truncate">
            {fileName}
          </span>
        )}
      </div>

      {error && (
        <Alert variant="destructive">
          <AlertCircle className="h-4 w-4" />
          <AlertTitle>错误</AlertTitle>
          <AlertDescription>{error}</AlertDescription>
        </Alert>
      )}
    </div>
  )
}
