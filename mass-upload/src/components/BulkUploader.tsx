import { useEffect, useMemo, useState } from 'react'
import type { ChangeEvent } from 'react'
import Papa from 'papaparse'
import * as XLSX from 'xlsx'

const PARTNERS = ['UNITEL', 'AFRICELL', 'MOVICEL'] as const
const VALID_PARTNERS = new Set<string>(PARTNERS)

type UploadRecord = {
  rowNumber: number
  beneficiary: string
  partner: string
  partnerValid: boolean
  issues: string[]
}

type RawRow = Array<string | number | null | undefined>

const normalizeCell = (value: RawRow[number]): string =>
  (value ?? '')
    .toString()
    .trim()

const stripDiacritics = (value: string): string =>
  value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')

const looksLikeHeader = (row: RawRow): boolean => {
  if (!row.length) return false
  const firstTwo = row.slice(0, 2).map((cell) => stripDiacritics(normalizeCell(cell)).toLowerCase())
  return firstTwo.some((cell) => cell.includes('benef') || cell.includes('parce'))
}

const toRecords = (rows: RawRow[]): UploadRecord[] => {
  const meaningfulRows = rows
    .map((row) => row.map(normalizeCell))
    .filter((row) => row.some((cell) => cell.length > 0))

  if (!meaningfulRows.length) {
    return []
  }

  const [firstRow, ...rest] = meaningfulRows
  const hasHeader = looksLikeHeader(firstRow)
  const dataRows = hasHeader ? rest : meaningfulRows
  const startingRowNumber = hasHeader ? 2 : 1

  return dataRows.map((row, index) => {
    const [rawBeneficiary = '', rawPartner = ''] = row
    const beneficiary = rawBeneficiary
    const partner = rawPartner.toUpperCase()
    const issues: string[] = []

    if (!beneficiary) {
      issues.push('Beneficiário ausente')
    }

    if (!rawPartner) {
      issues.push('Parceiro ausente')
    }

    const partnerValid = VALID_PARTNERS.has(partner)

    if (rawPartner && !partnerValid) {
      issues.push('Parceiro não suportado')
    }

    return {
      rowNumber: startingRowNumber + index,
      beneficiary,
      partner: partner || rawPartner,
      partnerValid,
      issues,
    }
  })
}

const parseCsv = (file: File): Promise<UploadRecord[]> =>
  new Promise((resolve, reject) => {
    Papa.parse<RawRow>(file, {
      skipEmptyLines: 'greedy',
      complete: (result: Papa.ParseResult<RawRow>) => resolve(toRecords(result.data)),
      error: (error: Error) => reject(error),
    })
  })

const parseSpreadsheet = async (file: File): Promise<UploadRecord[]> => {
  const arrayBuffer = await file.arrayBuffer()
  const workbook = XLSX.read(arrayBuffer, { type: 'array' })
  const [firstSheetName] = workbook.SheetNames

  if (!firstSheetName) {
    return []
  }

  const sheet = workbook.Sheets[firstSheetName]
  const rows = XLSX.utils.sheet_to_json<RawRow>(sheet, {
    header: 1,
    blankrows: false,
    defval: '',
  })

  return toRecords(rows)
}

const formatNumber = (value: string): string =>
  value.replace(/\D/g, '')

const PAGE_SIZE = 100

export const BulkUploader = () => {
  const [records, setRecords] = useState<UploadRecord[]>([])
  const [fileName, setFileName] = useState<string>('')
  const [errorMessage, setErrorMessage] = useState<string | null>(null)
  const [currentPage, setCurrentPage] = useState(1)

  const { total, invalid } = useMemo(
    () => ({
      total: records.length,
      invalid: records.filter((record) => record.issues.length > 0).length,
    }),
    [records],
  )

  const paginatedRecords = useMemo(() => {
    if (!records.length) {
      return []
    }

    const startIndex = (currentPage - 1) * PAGE_SIZE
    return records.slice(startIndex, startIndex + PAGE_SIZE)
  }, [records, currentPage])

  const totalPages = total ? Math.ceil(total / PAGE_SIZE) : 0
  const pageStart = total ? (currentPage - 1) * PAGE_SIZE + 1 : 0
  const pageEnd = total ? Math.min(currentPage * PAGE_SIZE, total) : 0

  useEffect(() => {
    setCurrentPage(1)
  }, [records])

  useEffect(() => {
    if (totalPages > 0 && currentPage > totalPages) {
      setCurrentPage(totalPages)
    }
  }, [currentPage, totalPages])

  const handleFileChange = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    event.target.value = ''

    if (!file) {
      return
    }

    setFileName(file.name)
    setErrorMessage(null)

    const extension = file.name.split('.').pop()?.toLowerCase()

    try {
      let parsed: UploadRecord[] = []

      if (extension === 'csv') {
        parsed = await parseCsv(file)
      } else if (extension === 'xlsx' || extension === 'xls') {
        parsed = await parseSpreadsheet(file)
      } else {
        throw new Error('Formato não suportado. Utilize arquivos CSV ou XLSX.')
      }

      setRecords(parsed)
    } catch (error) {
      setRecords([])

      const message =
        error instanceof Error ? error.message : 'Não foi possível ler o arquivo selecionado.'

      setErrorMessage(message)
    }
  }

  return (
    <div className="flex flex-col gap-6">
      <section className="rounded-2xl border border-slate-800 bg-slate-200/40 p-6 shadow-xl shadow-slate-950/20 backdrop-blur">
        <header className="mb-4 flex flex-col gap-2">
          <h1 className="text-2xl font-semibold text-red-500/70">Carregamento em Massa</h1>
          <p className="text-sm text-slate-800">
            Faça upload de um arquivo CSV ou XLSX com duas colunas: <strong>Beneficiário</strong>{' '}
            (coluna A) e <strong>Parceiro</strong> (coluna B). Parceiros permitidos: UNITEL,
            AFRICELL, MOVICEL.
          </p>
        </header>

        <label
          htmlFor="bulk-upload-input"
          className="group flex cursor-pointer flex-col items-center gap-3 rounded-xl border-2 border-dashed border-red-700 bg-red-700/40 px-6 py-10 text-center transition hover:border-amber-400/80 hover:bg-red-700/50"
        >
          <div className="rounded-full border border-red-500 bg-white px-3 py-1 text-xs uppercase tracking-wide text-red-500 transition group-hover:bg-red-500 group-hover:text-white">
            Selecionar arquivo
          </div>
          <div className="space-y-2">
            <p className="text-base font-medium text-slate-200">
              Arraste ou clique para enviar o seu arquivo
            </p>
            <p className="text-xs text-black">
              Formatos aceitos: <span className="font-medium text-amber-300">.csv</span>,{' '}
              <span className="font-medium text-amber-300">.xlsx</span>
            </p>
          </div>

          <input
            id="bulk-upload-input"
            type="file"
            accept=".csv,.xlsx,.xls"
            className="sr-only"
            onChange={handleFileChange}
          />
        </label>

        {fileName && (
          <p className="mt-4 text-xs text-slate-400">
            Arquivo selecionado:{' '}
            <span className="font-medium text-slate-200">
              {fileName}
            </span>
          </p>
        )}

        {errorMessage && (
          <p className="mt-4 rounded-lg border border-rose-500/40 bg-rose-500/10 px-4 py-3 text-sm text-rose-200">
            {errorMessage}
          </p>
        )}
      </section>

      {records.length > 0 && (
        <section className="rounded-2xl border border-slate-800/60 bg-slate-200/40 shadow-lg backdrop-blur">
          <header className="flex flex-col gap-2 border-b border-slate-400/60 px-6 py-5 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h2 className="text-lg font-semibold text-slate-700">Pré-visualização</h2>
              <p className="text-xs text-slate-600">
                {total} linhas carregadas
                {invalid > 0
                  ? ` • ${invalid} linha${invalid > 1 ? 's' : ''} com pendências`
                  : ' • Tudo pronto para envio'}
              </p>
            </div>
            <div className="flex gap-2 text-xs">
              <span className="rounded-full border border-amber-400/40 bg-amber-400/10 px-3 py-1 text-amber-500">
                Parceiros: {PARTNERS.join(', ')}
              </span>
            </div>
          </header>

          <div className="overflow-x-auto">
            <table className="min-w-full divide-y divide-slate-800 text-left text-sm">
              <thead className="bg-red-600/40 text-xs uppercase tracking-wide text-white">
                <tr>
                  <th scope="col" className="px-6 py-3">
                    Linha
                  </th>
                  <th scope="col" className="px-6 py-3">
                    Beneficiário
                  </th>
                  <th scope="col" className="px-6 py-3">
                    Parceiro
                  </th>
                  <th scope="col" className="px-6 py-3">
                    Observações
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800/60 bg-white/10">
                {paginatedRecords.map((record) => {
                  const rowIssues = record.issues.join(' • ')
                  const formattedBeneficiary = formatNumber(record.beneficiary)

                  return (
                    <tr
                      key={`${record.rowNumber}-${record.beneficiary}-${record.partner}`}
                      className={
                        record.issues.length
                          ? 'bg-rose-500/10 hover:bg-rose-500/20'
                          : 'hover:bg-slate-200/50'
                      }
                    >
                      <td className="whitespace-nowrap px-6 py-3 text-xs text-slate-900">
                        {record.rowNumber}
                      </td>
                      <td className="whitespace-nowrap px-6 py-3 font-medium text-slate-800">
                        {formattedBeneficiary || record.beneficiary || '—'}
                      </td>
                      <td className="whitespace-nowrap px-6 py-3">
                        <span
                          className={
                            record.partnerValid
                              ? 'rounded-full border border-amber-400/40 bg-amber-400/10 px-3 py-1 text-xs font-medium text-amber-400'
                              : 'rounded-full border border-rose-400/40 bg-rose-400/10 px-3 py-1 text-xs font-medium text-rose-200'
                          }
                        >
                          {record.partner || '—'}
                        </span>
                      </td>
                      <td className="px-6 py-3 text-xs text-slate-300">
                        {rowIssues || (
                          <span className="text-slate-700">Pronto para envio</span>
                        )}
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
          {total > PAGE_SIZE && (
            <footer className="flex flex-col gap-3 border-t border-slate-400/60 px-6 py-4 text-xs text-slate-600 sm:flex-row sm:items-center sm:justify-between">
              <span>
                Mostrando {pageStart}-{pageEnd} de {total}
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  className="rounded-full border border-slate-700/40 px-3 py-1 text-xs font-medium text-slate-700 transition hover:bg-slate-700 hover:text-white disabled:cursor-not-allowed disabled:border-slate-400/40 disabled:text-slate-400"
                  onClick={() => setCurrentPage((prev) => Math.max(1, prev - 1))}
                  disabled={currentPage === 1}
                >
                  Anterior
                </button>
                <div className="rounded-full border border-slate-700/20 bg-slate-700/10 px-3 py-1 text-xs font-medium text-slate-700">
                  Pagina {currentPage} de {totalPages}
                </div>
                <button
                  type="button"
                  className="rounded-full border border-slate-700/40 px-3 py-1 text-xs font-medium text-slate-700 transition hover:bg-slate-700 hover:text-white disabled:cursor-not-allowed disabled:border-slate-400/40 disabled:text-slate-400"
                  onClick={() => setCurrentPage((prev) => Math.min(totalPages, prev + 1))}
                  disabled={currentPage === totalPages}
                >
                  Proximo
                </button>
              </div>
            </footer>
          )}
        </section>
      )}
    </div>
  )
}

export default BulkUploader
