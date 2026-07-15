'use client'

import { useState, useCallback, useRef } from 'react'
import PizZip from 'pizzip'
import Docxtemplater from 'docxtemplater'
import * as XLSX from 'xlsx'

function formatLabel(tag: string): string {
  return tag.replace(/_/g, ' ').replace(/\b\w/g, (c) => c.toUpperCase())
}

function renderDocx(
  templateBuffer: ArrayBuffer,
  data: Record<string, string>
): ArrayBuffer {
  const zip = new PizZip(templateBuffer)
  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: '{{', end: '}}' },
  })
  doc.render(data)
  return doc.getZip().generate({ type: 'arraybuffer' }) as ArrayBuffer
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  document.body.appendChild(a)
  a.click()
  document.body.removeChild(a)
  URL.revokeObjectURL(url)
}

export default function Home() {
  const [fileBuffer, setFileBuffer] = useState<ArrayBuffer | null>(null)
  const [fileName, setFileName] = useState('')
  const [tags, setTags] = useState<string[]>([])
  const [values, setValues] = useState<Record<string, string>>({})
  const [loading, setLoading] = useState(false)
  const [step, setStep] = useState<'upload' | 'form'>('upload')
  const [error, setError] = useState('')
  const [dragOver, setDragOver] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const excelInputRef = useRef<HTMLInputElement>(null)
  const [mode, setMode] = useState<'manual' | 'bulk'>('manual')
  const [bulkData, setBulkData] = useState<Record<string, string>[]>([])
  const [excelFileName, setExcelFileName] = useState('')

  const extractTags = useCallback((buffer: ArrayBuffer): string[] => {
    const zip = new PizZip(buffer)
    const xmlFiles = zip.file(/word\/.*\.xml/)
    let allText = ''
    xmlFiles.forEach((f) => {
      allText += f.asText()
    })
    const found = [...allText.matchAll(/\{\{(\w+)\}\}/g)].map((m) => m[1])
    return [...new Set(found)]
  }, [])

  const processFile = useCallback(
    async (file: File) => {
      if (!file.name.endsWith('.docx')) {
        setError('Hanya file .docx yang didukung')
        return
      }
      setLoading(true)
      setError('')

      try {
        const buffer = await file.arrayBuffer()
        const found = extractTags(buffer)

        if (found.length === 0) {
          throw new Error(
            'Tidak ditemukan template variable ({{...}}) dalam file'
          )
        }

        setFileBuffer(buffer)
        setFileName(file.name)
        setTags(found)
        setBulkData([])
        setExcelFileName('')
        setMode('manual')
        const initial: Record<string, string> = {}
        found.forEach((tag) => {
          initial[tag] = ''
        })
        setValues(initial)
        setStep('form')
      } catch (err) {
        setError(err instanceof Error ? err.message : 'Gagal membaca file')
      } finally {
        setLoading(false)
      }
    },
    [extractTags]
  )

  const handleDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault()
      setDragOver(false)
      const file = e.dataTransfer.files[0]
      if (file) processFile(file)
    },
    [processFile]
  )

  const handleFileSelect = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0]
      if (file) processFile(file)
    },
    [processFile]
  )

  const handleDownloadSingle = useCallback(async () => {
    if (!fileBuffer) return
    setLoading(true)
    setError('')

    try {
      const buf = renderDocx(fileBuffer, values)
      const blob = new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      })
      downloadBlob(blob, fileName.replace('.docx', '-terisi.docx'))
    } catch (err) {
      if (
        err instanceof Error &&
        'properties' in err &&
        err.name === 'TemplateError'
      ) {
        const multiErr = err as Error & {
          properties?: { errors?: Array<{ message: string }> }
        }
        if (multiErr.properties?.errors) {
          const details = multiErr.properties.errors
            .map((e) => e.message)
            .join('; ')
          setError(`Gagal generate file: ${details}`)
        } else {
          setError(`Gagal generate file: ${err.message}`)
        }
      } else {
        setError(err instanceof Error ? err.message : 'Gagal generate file')
      }
    } finally {
      setLoading(false)
    }
  }, [fileBuffer, values, fileName])

  const handleDownloadTemplate = useCallback(() => {
    if (tags.length === 0) return
    const ws = XLSX.utils.aoa_to_sheet([tags])
    ws['!cols'] = tags.map(() => ({ wch: 20 }))
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Data')
    XLSX.writeFile(wb, 'template-parameter.xlsx')
  }, [tags])

  const handleExcelUpload = useCallback(
    async (file: File) => {
      if (
        !file.name.endsWith('.xlsx') &&
        !file.name.endsWith('.xls') &&
        !file.name.endsWith('.csv')
      ) {
        setError('Hanya file .xlsx / .xls / .csv yang didukung')
        return
      }
      setLoading(true)
      setError('')

      try {
        const buffer = await file.arrayBuffer()
        const wb = XLSX.read(buffer, { type: 'array' })
        const ws = wb.Sheets[wb.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json<Record<string, string>>(ws, {
          defval: '',
        })

        if (rows.length === 0) {
          throw new Error('File Excel kosong')
        }

        const headerNames = Object.keys(rows[0])
        const missingTags = tags.filter((t) => !headerNames.includes(t))
        if (missingTags.length > 0) {
          throw new Error(
            `Kolom tidak ditemukan: ${missingTags.join(', ')}`
          )
        }

        const normalized = rows.map((row) => {
          const entry: Record<string, string> = {}
          tags.forEach((t) => {
            entry[t] = String(row[t] ?? '')
          })
          return entry
        })

        setBulkData(normalized)
        setExcelFileName(file.name)
      } catch (err) {
        setError(err instanceof Error ? err.message : 'Gagal membaca Excel')
      } finally {
        setLoading(false)
      }
    },
    [tags]
  )

  const handleBulkDownload = useCallback(async () => {
    if (!fileBuffer || bulkData.length === 0) return
    setLoading(true)
    setError('')

    try {
      const zip = new PizZip()

      for (let i = 0; i < bulkData.length; i++) {
        const row = bulkData[i]
        const buf = renderDocx(fileBuffer, row)
        const name =
          row[tags[0]] && row[tags[0]].trim()
              ? String(row[tags[0]]).replace(/[\\/:*?"<>|]/g, '_').slice(0, 50)
              : `output-${i + 1}`
        zip.file(`${name}.docx`, buf)
      }

      const zipBlob = zip.generate({ type: 'blob' })
      downloadBlob(zipBlob, fileName.replace('.docx', '-batch.zip'))
    } catch (err) {
      if (
        err instanceof Error &&
        'properties' in err &&
        err.name === 'TemplateError'
      ) {
        const multiErr = err as Error & {
          properties?: { errors?: Array<{ message: string }> }
        }
        if (multiErr.properties?.errors) {
          const details = multiErr.properties.errors
            .map((e) => e.message)
            .join('; ')
          setError(`Gagal generate: ${details}`)
        } else {
          setError(`Gagal generate: ${err.message}`)
        }
      } else {
        setError(err instanceof Error ? err.message : 'Gagal generate batch')
      }
    } finally {
      setLoading(false)
    }
  }, [fileBuffer, bulkData, tags, fileName])

  const handleReset = useCallback(() => {
    setFileBuffer(null)
    setFileName('')
    setTags([])
    setValues({})
    setBulkData([])
    setExcelFileName('')
    setStep('upload')
    setError('')
  }, [])

  const updateValue = useCallback(
    (tag: string, value: string) => {
      setValues((prev) => ({ ...prev, [tag]: value }))
    },
    []
  )

  if (step === 'form') {
    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
        <div className="mx-auto max-w-3xl px-4 py-12">
          <div className="rounded-2xl bg-white p-8 shadow-lg">
            <div className="mb-6 flex items-center justify-between">
              <div>
                <h1 className="text-2xl font-bold text-gray-900">
                  Isi Template
                </h1>
                <p className="mt-1 text-sm text-gray-500">{fileName}</p>
              </div>
              <button
                onClick={handleReset}
                className="rounded-lg px-4 py-2 text-sm font-medium text-gray-600 transition-colors hover:bg-gray-100"
              >
                Ganti File
              </button>
            </div>

            {error && (
              <div className="mb-4 rounded-lg bg-red-50 p-4 text-sm text-red-700">
                {error}
              </div>
            )}

            <div className="mb-6 flex gap-1 rounded-xl bg-gray-100 p-1">
              <button
                onClick={() => setMode('manual')}
                className={`flex-1 rounded-lg px-4 py-2.5 text-sm font-medium transition-colors ${
                  mode === 'manual'
                    ? 'bg-white text-gray-900 shadow-sm'
                    : 'text-gray-600 hover:text-gray-800'
                }`}
              >
                Isi Manual
              </button>
              <button
                onClick={() => setMode('bulk')}
                className={`flex-1 rounded-lg px-4 py-2.5 text-sm font-medium transition-colors ${
                  mode === 'bulk'
                    ? 'bg-white text-gray-900 shadow-sm'
                    : 'text-gray-600 hover:text-gray-800'
                }`}
              >
                Upload Excel (Bulk)
              </button>
            </div>

            {mode === 'manual' ? (
              <>
                <div className="space-y-5">
                  {tags.map((tag) => (
                    <div key={tag}>
                      <label className="mb-1.5 block text-sm font-medium text-gray-700">
                        {formatLabel(tag)}
                      </label>
                      <input
                        type="text"
                        value={values[tag]}
                        onChange={(e) => updateValue(tag, e.target.value)}
                        placeholder={`Masukkan ${formatLabel(tag)}`}
                        className="w-full rounded-lg border border-gray-300 px-4 py-2.5 text-gray-900 transition-colors placeholder:text-gray-400 focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-200"
                      />
                    </div>
                  ))}
                </div>

                <button
                  onClick={handleDownloadSingle}
                  disabled={loading}
                  className="mt-8 flex w-full items-center justify-center gap-2 rounded-lg bg-blue-600 px-6 py-3 font-semibold text-white transition-colors hover:bg-blue-700 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  {loading ? (
                    <>
                      <Spinner />
                      Memproses...
                    </>
                  ) : (
                    <>
                      <DownloadIcon />
                      Download DOCX
                    </>
                  )}
                </button>
              </>
            ) : (
              <>
                <div className="mb-6 rounded-lg border border-blue-200 bg-blue-50 p-5">
                  <h3 className="mb-2 font-semibold text-gray-900">
                    Langkah Bulk Upload
                  </h3>
                  <ol className="space-y-1.5 text-sm text-gray-700">
                    <li>1. Download template Excel</li>
                    <li>
                      2. Isi data di Excel (satu baris = satu file Word)
                    </li>
                    <li>3. Upload file Excel yang sudah diisi</li>
                    <li>4. Download hasil sebagai ZIP</li>
                  </ol>
                </div>

                <button
                  onClick={handleDownloadTemplate}
                  className="mb-6 flex w-full items-center justify-center gap-2 rounded-lg border-2 border-dashed border-green-400 px-6 py-3 font-medium text-green-700 transition-colors hover:bg-green-50"
                >
                  <DownloadIcon />
                  Download Template Excel
                </button>

                <div
                  onClick={() => excelInputRef.current?.click()}
                  className="mb-4 flex cursor-pointer items-center justify-center rounded-xl border-2 border-dashed border-gray-300 p-8 transition-colors hover:border-blue-400 hover:bg-blue-50/50"
                >
                  <input
                    ref={excelInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={(e) => {
                      const f = e.target.files?.[0]
                      if (f) handleExcelUpload(f)
                    }}
                  />
                  <div className="flex flex-col items-center gap-2 text-center">
                    <svg
                      className="h-8 w-8 text-gray-400"
                      fill="none"
                      stroke="currentColor"
                      viewBox="0 0 24 24"
                    >
                      <path
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        strokeWidth={1.5}
                        d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"
                      />
                    </svg>
                    <p className="text-sm text-gray-500">
                      {excelFileName
                        ? `File: ${excelFileName}`
                        : 'Klik untuk upload file Excel'}
                    </p>
                  </div>
                </div>

                {bulkData.length > 0 && (
                  <div className="mb-4 overflow-x-auto rounded-lg border border-gray-200">
                    <table className="w-full text-left text-sm">
                      <thead>
                        <tr className="border-b bg-gray-50">
                          <th className="px-4 py-2 font-medium text-gray-600">
                            #
                          </th>
                          {tags.map((t) => (
                            <th
                              key={t}
                              className="px-4 py-2 font-medium text-gray-600"
                            >
                              {formatLabel(t)}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {bulkData.slice(0, 10).map((row, i) => (
                          <tr
                            key={i}
                            className="border-b last:border-0 hover:bg-gray-50"
                          >
                            <td className="px-4 py-2 text-gray-400">
                              {i + 1}
                            </td>
                            {tags.map((t) => (
                              <td
                                key={t}
                                className="max-w-[160px] truncate px-4 py-2 text-gray-700"
                              >
                                {row[t]}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    {bulkData.length > 10 && (
                      <p className="p-3 text-center text-xs text-gray-400">
                        ...dan {bulkData.length - 10} baris lainnya
                      </p>
                    )}
                    <p className="border-t bg-gray-50 px-4 py-2 text-xs text-gray-500">
                      Total: {bulkData.length} data
                    </p>
                  </div>
                )}

                <button
                  onClick={handleBulkDownload}
                  disabled={loading || bulkData.length === 0}
                  className="flex w-full items-center justify-center gap-2 rounded-lg bg-green-600 px-6 py-3 font-semibold text-white transition-colors hover:bg-green-700 disabled:cursor-not-allowed disabled:opacity-50"
                >
                  {loading ? (
                    <>
                      <Spinner />
                      Memproses...
                    </>
                  ) : (
                    <>
                      <ZipIcon />
                      Download Semua (ZIP) — {bulkData.length} file
                    </>
                  )}
                </button>
              </>
            )}
          </div>
        </div>
      </div>
    )
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
      <div className="mx-auto max-w-2xl px-4 py-20">
        <div className="mb-8 text-center">
          <h1 className="text-3xl font-bold text-gray-900">
            Word Template Editor
          </h1>
          <p className="mt-2 text-gray-600">
            Upload file .docx yang mengandung{' '}
            <code className="rounded bg-gray-200 px-1.5 py-0.5 text-sm font-mono text-gray-800">
              {'{{nama}}'}
            </code>{' '}
            untuk diproses
          </p>
        </div>

        {error && (
          <div className="mb-4 rounded-lg bg-red-50 p-4 text-sm text-red-700">
            {error}
          </div>
        )}

        <div
          onDrop={handleDrop}
          onDragOver={(e) => {
            e.preventDefault()
            setDragOver(true)
          }}
          onDragLeave={() => setDragOver(false)}
          onClick={() => inputRef.current?.click()}
          className={`cursor-pointer rounded-2xl border-2 border-dashed p-16 text-center transition-all ${
            dragOver
              ? 'border-blue-500 bg-blue-50'
              : 'border-gray-300 bg-white hover:border-blue-400 hover:bg-blue-50/50'
          }`}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".docx"
            className="hidden"
            onChange={handleFileSelect}
          />

          {loading ? (
            <div className="flex flex-col items-center gap-3">
              <Spinner />
              <p className="text-gray-500">Membaca file...</p>
            </div>
          ) : (
            <div className="flex flex-col items-center gap-4">
              <div className="rounded-xl bg-blue-100 p-4">
                <svg
                  className="h-10 w-10 text-blue-600"
                  fill="none"
                  stroke="currentColor"
                  viewBox="0 0 24 24"
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={1.5}
                    d="M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2z"
                  />
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={1.5}
                    d="M12 3v6a1 1 0 001 1h6"
                  />
                </svg>
              </div>
              <div>
                <p className="text-lg font-medium text-gray-700">
                  Klik atau drag & drop file DOCX
                </p>
                <p className="mt-1 text-sm text-gray-400">
                  Hanya file .docx yang didukung
                </p>
              </div>
            </div>
          )}
        </div>

        <div className="mt-8 space-y-4">
          <div className="rounded-xl bg-white p-6 shadow-sm">
            <h2 className="mb-3 font-semibold text-gray-800">
              Cara Membuat Template Word
            </h2>
            <ol className="space-y-3 text-sm text-gray-600">
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">1.</span>
                <span>
                  Buat file Word (.docx) seperti biasa di Microsoft Word,
                  Google Docs, atau WPS
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">2.</span>
                <span>
                  Di bagian yang ingin diisi nanti, tulis{' '}
                  <code className="rounded bg-gray-100 px-1 font-mono text-xs">
                    {'{{nama}}'}
                  </code>{' '}
                  untuk parameter pertama,{' '}
                  <code className="rounded bg-gray-100 px-1 font-mono text-xs">
                    {'{{tanggal}}'}
                  </code>{' '}
                  untuk parameter kedua, dan seterusnya
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">3.</span>
                <span>
                  Gunakan huruf, angka, dan underscore ( _ ) untuk nama
                  parameter — contoh:{' '}
                  <code className="rounded bg-gray-100 px-1 font-mono text-xs">
                    {'{{nama_lengkap}}'}
                  </code>
                  ,{' '}
                  <code className="rounded bg-gray-100 px-1 font-mono text-xs">
                    {'{{nomor_surat}}'}
                  </code>
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">4.</span>
                <span>
                  Simpan file, lalu upload ke aplikasi ini untuk diisi
                  otomatis
                </span>
              </li>
            </ol>
            <a
              href="/sample-template.docx"
              download
              className="mt-4 flex items-center justify-center gap-2 rounded-lg border-2 border-dashed border-blue-400 px-4 py-3 text-sm font-medium text-blue-700 transition-colors hover:bg-blue-50"
            >
              <svg
                className="h-4 w-4"
                fill="none"
                stroke="currentColor"
                viewBox="0 0 24 24"
              >
                <path
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  strokeWidth={2}
                  d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"
                />
              </svg>
              Download Contoh Template DOCX
            </a>
          </div>

          <div className="rounded-xl bg-white p-6 shadow-sm">
            <h2 className="mb-3 font-semibold text-gray-800">
              Cara Penggunaan
            </h2>
            <ol className="space-y-2 text-sm text-gray-600">
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">1.</span>
                Upload file .docx template di atas
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">2.</span>
                Pilih mode Isi Manual atau Upload Excel (Bulk)
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">3.</span>
                Isi nilai parameter atau upload Excel
              </li>
              <li className="flex gap-2">
                <span className="font-medium text-blue-600">4.</span>
                Download hasilnya
              </li>
            </ol>
          </div>
        </div>
      </div>
    </div>
  )
}

function Spinner() {
  return (
    <svg
      className="h-5 w-5 animate-spin"
      viewBox="0 0 24 24"
      fill="none"
    >
      <circle
        className="opacity-25"
        cx="12"
        cy="12"
        r="10"
        stroke="currentColor"
        strokeWidth="4"
      />
      <path
        className="opacity-75"
        fill="currentColor"
        d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z"
      />
    </svg>
  )
}

function DownloadIcon() {
  return (
    <svg
      className="h-5 w-5"
      fill="none"
      stroke="currentColor"
      viewBox="0 0 24 24"
    >
      <path
        strokeLinecap="round"
        strokeLinejoin="round"
        strokeWidth={2}
        d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"
      />
    </svg>
  )
}

function ZipIcon() {
  return (
    <svg
      className="h-5 w-5"
      fill="none"
      stroke="currentColor"
      viewBox="0 0 24 24"
    >
      <path
        strokeLinecap="round"
        strokeLinejoin="round"
        strokeWidth={2}
        d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"
      />
    </svg>
  )
}
