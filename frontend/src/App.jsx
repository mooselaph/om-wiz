import { useEffect, useRef, useState } from 'react'
import ExcelJS from 'exceljs'

const menuSections = [
  { label: 'Dashboard' },
  {
    label: 'Stocks Inventory',
    children: ['Daily Inventory', 'Overview'],
  },
  {
    label: 'Purchase Order',
    children: ['Create', 'Receive'],
  },
  { label: 'Database' },
  { label: 'User' },
]

const collaboratorOptions = ['Rommel', 'Remuel', 'Michael', 'John Lloyd']
const inventoryColumns = [
  'Particular',
  'Designation',
  'Category',
  'UOM',
  'Begin Count',
  'Trans In',
  'Total Available',
  'Spoilage',
  'Usage',
  'End Count',
]
const inventoryRowCount = 6
const computedColumns = ['Total Available', 'End Count']
const zeroDefaultColumns = ['Begin Count', 'Total Available', 'End Count']
const numericColumns = ['Begin Count', 'Trans In', 'Spoilage', 'Usage']
const blankWhenZeroColumns = ['Trans In', 'Spoilage', 'Usage']
const lockedColumns = ['Particular', 'Designation', 'Category', 'UOM']
const apiBaseUrl = import.meta.env.VITE_API_BASE_URL || 'http://localhost:4000'
const designationFilters = ['Kitchen', 'Bar', 'Dining & Maintenance']
const exportSheetDesignations = ['Kitchen', 'Bar', 'Dining & Maintenance']
const exportTemplatePath = '/daily-inventory-template.xlsx'
const exportCategoryOrderByDesignation = {
  Kitchen: [
    'Fruits & Vegetables',
    'Raw Meat & Seafood',
    'Online Purchase',
    'Chilled Items',
    'Dry Goods',
  ],
  Bar: [
    'Local Fruits and Vegetables',
    'Dry Goods',
    'Local Pouring',
    'Beer',
    'Mixer',
    'Premium',
    'Champanges & Wines',
  ],
  'Dining & Maintenance': ['Maintenance Supplies', 'Dining Supply'],
}
const exportColumns = [
  'Particular',
  'Category',
  'UOM',
  'Begin Count',
  'Trans In',
  'Total Available',
  'Spoilage',
  'Usage',
  'End Count',
]

const createInventoryRows = (rowCount = inventoryRowCount) =>
  Array.from({ length: rowCount }, () =>
    Object.fromEntries(inventoryColumns.map((column) => [column, ''])),
  )

const normalizeRows = (rows = []) => {
  const sourceRows = Array.isArray(rows) ? rows : []
  const normalizedRows = createInventoryRows(Math.max(inventoryRowCount, sourceRows.length))

  sourceRows.forEach((row, index) => {
    normalizedRows[index] = {
      ...normalizedRows[index],
      ...Object.fromEntries(inventoryColumns.map((column) => [column, row?.[column] ?? ''])),
    }
  })

  return normalizedRows
}

const getDateOffsetIso = (daysOffset) => {
  const date = new Date()
  date.setDate(date.getDate() + daysOffset)
  return date.toISOString().slice(0, 10)
}

const formatIsoDateLabel = (isoDate) => {
  if (!isoDate) {
    return ''
  }

  return new Date(`${isoDate}T00:00:00`).toLocaleDateString('en-US', {
    year: 'numeric',
    month: 'long',
    day: 'numeric',
  })
}

const gcd = (a, b) => {
  let first = Math.abs(a)
  let second = Math.abs(b)

  while (second !== 0) {
    const temp = second
    second = first % second
    first = temp
  }

  return first || 1
}

const toNumber = (value) => {
  const textValue = String(value).trim()

  if (!textValue) {
    return 0
  }

  const mixedFractionMatch = textValue.match(/^(\d+)\s+(\d+)\/(\d+)$/)
  if (mixedFractionMatch) {
    const whole = Number.parseFloat(mixedFractionMatch[1])
    const numerator = Number.parseFloat(mixedFractionMatch[2])
    const denominator = Number.parseFloat(mixedFractionMatch[3])
    if (denominator === 0) {
      return 0
    }
    return whole + numerator / denominator
  }

  const fractionMatch = textValue.match(/^(\d+)\/(\d+)$/)
  if (fractionMatch) {
    const numerator = Number.parseFloat(fractionMatch[1])
    const denominator = Number.parseFloat(fractionMatch[2])
    if (denominator === 0) {
      return 0
    }
    return numerator / denominator
  }

  const parsedValue = Number.parseFloat(value)
  return Number.isNaN(parsedValue) ? 0 : parsedValue
}

const formatToFraction = (value) => {
  const roundedValue = Math.round(value * 10000) / 10000

  if (roundedValue === 0) {
    return '0'
  }

  const isNegative = roundedValue < 0
  const absoluteValue = Math.abs(roundedValue)
  const valueText = absoluteValue.toFixed(4).replace(/0+$/, '').replace(/\.$/, '')

  if (!valueText.includes('.')) {
    return `${isNegative ? '-' : ''}${valueText}`
  }

  const decimalPlaces = valueText.split('.')[1].length
  const denominator = 10 ** decimalPlaces
  const totalNumerator = Math.round(absoluteValue * denominator)
  const whole = Math.floor(totalNumerator / denominator)
  const remainder = totalNumerator % denominator

  if (remainder === 0) {
    return `${isNegative ? '-' : ''}${whole}`
  }

  const divisor = gcd(remainder, denominator)
  const reducedNumerator = remainder / divisor
  const reducedDenominator = denominator / divisor
  const fractionPart = `${reducedNumerator}/${reducedDenominator}`

  if (whole === 0) {
    return `${isNegative ? '-' : ''}${fractionPart}`
  }

  return `${isNegative ? '-' : ''}${whole} ${fractionPart}`
}

const isNumericColumn = (column) => numericColumns.includes(column)

const buildOverviewRowsFromRecords = (records = [], startDate, endDate) => {
  const totalsByItem = new Map()

  records.forEach((record) => {
    const recordDate = String(record?.date || '')
    const rows = Array.isArray(record?.rows) ? record.rows : []

    rows.forEach((row) => {
      const particular = String(row?.Particular || '').trim()
      const designation = String(row?.Designation || '').trim()
      const category = String(row?.Category || '').trim()
      const uom = String(row?.UOM || '').trim()

      if (!particular && !designation && !category && !uom) {
        return
      }

      const key = [particular, designation, category, uom].join('||')
      const existing = totalsByItem.get(key) || {
        Particular: particular,
        Designation: designation,
        Category: category,
        UOM: uom,
        beginCountAtStart: null,
        beginCountFirstSeen: null,
        endCountAtEnd: null,
        transInTotal: 0,
        spoilageTotal: 0,
        usageTotal: 0,
      }

      if (existing.beginCountFirstSeen === null) {
        existing.beginCountFirstSeen = toNumber(row?.['Begin Count'])
      }

      if (recordDate === startDate) {
        existing.beginCountAtStart = toNumber(row?.['Begin Count'])
      }

      if (recordDate === endDate) {
        existing.endCountAtEnd = toNumber(row?.['End Count'])
      }

      existing.transInTotal += toNumber(row?.['Trans In'])
      existing.spoilageTotal += toNumber(row?.Spoilage)
      existing.usageTotal += toNumber(row?.Usage)
      totalsByItem.set(key, existing)
    })
  })

  return Array.from(totalsByItem.values())
    .map((item) => {
      const beginCountValue = item.beginCountAtStart ?? item.beginCountFirstSeen ?? 0
      const totalAvailableValue = beginCountValue + item.transInTotal

      return {
        Particular: item.Particular,
        Designation: item.Designation,
        Category: item.Category,
        UOM: item.UOM,
        'Begin Count': formatToFraction(beginCountValue),
        'Trans In': item.transInTotal === 0 ? '' : formatToFraction(item.transInTotal),
        'Total Available': formatToFraction(totalAvailableValue),
        Spoilage: item.spoilageTotal === 0 ? '' : formatToFraction(item.spoilageTotal),
        Usage: item.usageTotal === 0 ? '' : formatToFraction(item.usageTotal),
        'End Count':
          item.endCountAtEnd === null ? '' : formatToFraction(item.endCountAtEnd),
      }
    })
    .sort((first, second) => {
      const designationCompare = first.Designation.localeCompare(second.Designation)
      if (designationCompare !== 0) {
        return designationCompare
      }

      return first.Particular.localeCompare(second.Particular)
    })
}

function App() {
  const todayIso = getDateOffsetIso(0)
  const [selectedPage, setSelectedPage] = useState('Dashboard')
  const [selectedCollaborators, setSelectedCollaborators] = useState([])
  const [collaboratorSelection, setCollaboratorSelection] = useState('')
  const [notes, setNotes] = useState('')
  const [inventorySearch, setInventorySearch] = useState('')
  const [activeDesignationFilters, setActiveDesignationFilters] = useState(['All'])
  const [inventoryRows, setInventoryRows] = useState(createInventoryRows)
  const [inventoryDate, setInventoryDate] = useState(todayIso)
  const [toast, setToast] = useState(null)
  const [isSavingToDb, setIsSavingToDb] = useState(false)
  const [isLoadingFromDb, setIsLoadingFromDb] = useState(false)
  const [isExportModalOpen, setIsExportModalOpen] = useState(false)
  const [isExporting, setIsExporting] = useState(false)
  const [isOpeningFormExport, setIsOpeningFormExport] = useState(false)
  const [overviewStartDate, setOverviewStartDate] = useState('')
  const [overviewEndDate, setOverviewEndDate] = useState('')
  const [overviewRows, setOverviewRows] = useState([])
  const [overviewLoadedRange, setOverviewLoadedRange] = useState(null)
  const [overviewSearch, setOverviewSearch] = useState('')
  const [overviewDesignationFilters, setOverviewDesignationFilters] = useState(['All'])
  const [isOverviewLoading, setIsOverviewLoading] = useState(false)
  const [overviewError, setOverviewError] = useState('')
  const [editingCell, setEditingCell] = useState(null)
  const [editingValue, setEditingValue] = useState('')
  const [expandedMenus, setExpandedMenus] = useState({
    'Stocks Inventory': true,
    'Purchase Order': true,
  })
  const inventoryDateInputRef = useRef(null)
  const overviewStartDateInputRef = useRef(null)
  const overviewEndDateInputRef = useRef(null)

  const showToast = (message, type = 'info') => {
    setToast({ message, type })
  }

  useEffect(() => {
    if (!toast) {
      return undefined
    }

    const timer = setTimeout(() => {
      setToast(null)
    }, 2800)

    return () => clearTimeout(timer)
  }, [toast])

  const handleMenuClick = (menu) => {
    if (!menu.children) {
      setSelectedPage(menu.label)
      return
    }

    setExpandedMenus((prev) => ({
      ...prev,
      [menu.label]: !prev[menu.label],
    }))
  }

  const handleCollaboratorChange = (event) => {
    const selectedValue = event.target.value
    setCollaboratorSelection(selectedValue)

    if (!selectedValue) {
      return
    }

    setSelectedCollaborators((prev) => {
      if (prev.includes(selectedValue)) {
        return prev
      }

      return [...prev, selectedValue]
    })

    setCollaboratorSelection('')
  }

  const handleRemoveCollaborator = (nameToRemove) => {
    setSelectedCollaborators((prev) => prev.filter((name) => name !== nameToRemove))
  }

  const handleCellValueChange = (column, value) => {
    if (isNumericColumn(column) && value !== '' && !/^\d*\.?\d*$/.test(value)) {
      return
    }

    setEditingValue(value)
  }

  const startEditingCell = (rowIndex, column, currentValue) => {
    if (computedColumns.includes(column) || lockedColumns.includes(column)) {
      return
    }

    const nextValue = isNumericColumn(column) && currentValue !== ''
      ? String(toNumber(currentValue))
      : currentValue

    setEditingCell({ rowIndex, column })
    setEditingValue(nextValue)
  }

  const stopEditingCell = () => {
    setEditingCell(null)
    setEditingValue('')
  }

  const commitCellValue = (rowIndex, column) => {
    const normalizedValue = editingValue.trim()

    let valueToSave = normalizedValue
    if (isNumericColumn(column)) {
      const parsedValue = Number.parseFloat(normalizedValue)
      valueToSave = normalizedValue === '' || Number.isNaN(parsedValue) ? '' : formatToFraction(parsedValue)
    }

    setInventoryRows((prev) =>
      prev.map((row, index) => (index === rowIndex ? { ...row, [column]: valueToSave } : row)),
    )

    stopEditingCell()
  }

  const getComputedCellValue = (row, column) => {
    const beginCount = toNumber(row['Begin Count'])
    const transIn = toNumber(row['Trans In'])
    const spoilage = toNumber(row['Spoilage'])
    const usage = toNumber(row['Usage'])

    const totalAvailable = beginCount + transIn

    if (column === 'Total Available') {
      return formatToFraction(totalAvailable)
    }

    const endCount = totalAvailable - spoilage - usage

    return formatToFraction(endCount)
  }

  const getDisplayCellValue = (row, column) => {
    if (computedColumns.includes(column)) {
      return getComputedCellValue(row, column)
    }

    if (blankWhenZeroColumns.includes(column) && toNumber(row[column]) === 0) {
      return ''
    }

    if (isNumericColumn(column) && String(row[column] ?? '').trim() !== '') {
      return formatToFraction(toNumber(row[column]))
    }

    if (zeroDefaultColumns.includes(column) && row[column] === '') {
      return '0'
    }

    return row[column]
  }

  const getFilteredRowEntries = (rows) => {
    const query = inventorySearch.trim().toLowerCase()
    const selectedDesignations = activeDesignationFilters.includes('All')
      ? []
      : activeDesignationFilters

    return rows
      .map((row, rowIndex) => ({ row, rowIndex }))
      .filter(({ row }) => {
        const designation = String(row.Designation || '').trim()
        const matchesDesignation =
          selectedDesignations.length === 0 || selectedDesignations.includes(designation)

        if (!matchesDesignation) {
          return false
        }

        if (!query) {
          return true
        }

        const particular = String(row.Particular || '').toLowerCase()
        const category = String(row.Category || '').toLowerCase()

        return particular.includes(query) || category.includes(query)
      })
  }

  const handleDesignationFilterToggle = (filterLabel) => {
    if (filterLabel === 'All') {
      setActiveDesignationFilters(['All'])
      return
    }

    setActiveDesignationFilters((prev) => {
      const withoutAll = prev.filter((item) => item !== 'All')
      const next = withoutAll.includes(filterLabel)
        ? withoutAll.filter((item) => item !== filterLabel)
        : [...withoutAll, filterLabel]

      return next.length > 0 ? next : ['All']
    })
  }

  const exportInventoryToXlsx = async (rows, dateValue, options = {}) => {
    const { isOpeningForm = false } = options
    const workbook = new ExcelJS.Workbook()

    try {
      const templateResponse = await fetch(exportTemplatePath, { cache: 'no-store' })
      if (templateResponse.ok) {
        const templateArrayBuffer = await templateResponse.arrayBuffer()
        await workbook.xlsx.load(templateArrayBuffer)
      }
    } catch (error) {
      exportSheetDesignations.forEach((designation) => {
        if (!workbook.getWorksheet(designation)) {
          workbook.addWorksheet(designation)
        }
      })
    }

    const getExportComputedCellValue = (row, column) => {
      const beginCount = toNumber(row['Begin Count'])
      const transIn = toNumber(row['Trans In'])
      const spoilage = toNumber(row['Spoilage'])
      const usage = toNumber(row['Usage'])
      const totalAvailable = beginCount + transIn

      if (column === 'Total Available') {
        return formatToFraction(totalAvailable)
      }

      const endCount = isOpeningForm
        ? totalAvailable - usage
        : totalAvailable - spoilage - usage

      return formatToFraction(endCount)
    }

    const getExportCellValue = (row, column) => {
      if (computedColumns.includes(column)) {
        if (isOpeningForm && column === 'End Count') {
          return ''
        }

        return getExportComputedCellValue(row, column)
      }

      if (isOpeningForm && (column === 'Spoilage' || column === 'Usage')) {
        return ''
      }

      if (column === 'Begin Count') {
        if (String(row[column] || '').trim() === '') {
          return '0'
        }

        return formatToFraction(toNumber(row[column]))
      }

      if (blankWhenZeroColumns.includes(column)) {
        const numericValue = toNumber(row[column])
        if (numericValue === 0) {
          return ''
        }

        return formatToFraction(numericValue)
      }

      return row[column] || ''
    }

    const dateLabel = formatIsoDateLabel(dateValue || new Date().toISOString().slice(0, 10))

    exportSheetDesignations.forEach((designation) => {
      let worksheet = workbook.getWorksheet(designation)

      if (!worksheet) {
        worksheet = workbook.addWorksheet(designation)
      }

      worksheet.getCell('G4').value = dateLabel

      const categoryOrder = exportCategoryOrderByDesignation[designation] || []
      const categoryIndexMap = new Map(
        categoryOrder.map((category, index) => [category.toLowerCase(), index]),
      )

      const designationRows = rows
        .filter((row) => String(row?.Designation || '').trim() === designation)
        .filter((row) => {
          const particular = String(row?.Particular || '').trim()
          const category = String(row?.Category || '').trim()
          const uom = String(row?.UOM || '').trim()
          const beginCount = String(row?.['Begin Count'] || '').trim()
          const transIn = String(row?.['Trans In'] || '').trim()
          const spoilage = String(row?.Spoilage || '').trim()
          const usage = String(row?.Usage || '').trim()

          return Boolean(particular || category || uom || beginCount || transIn || spoilage || usage)
        })
        .sort((firstRow, secondRow) => {
          const firstCategory = String(firstRow?.Category || '').trim().toLowerCase()
          const secondCategory = String(secondRow?.Category || '').trim().toLowerCase()

          const firstCategoryIndex = categoryIndexMap.has(firstCategory)
            ? categoryIndexMap.get(firstCategory)
            : Number.MAX_SAFE_INTEGER
          const secondCategoryIndex = categoryIndexMap.has(secondCategory)
            ? categoryIndexMap.get(secondCategory)
            : Number.MAX_SAFE_INTEGER

          if (firstCategoryIndex !== secondCategoryIndex) {
            return firstCategoryIndex - secondCategoryIndex
          }

          const categoryCompare = firstCategory.localeCompare(secondCategory)
          if (categoryCompare !== 0) {
            return categoryCompare
          }

          const firstParticular = String(firstRow?.Particular || '').trim().toLowerCase()
          const secondParticular = String(secondRow?.Particular || '').trim().toLowerCase()
          return firstParticular.localeCompare(secondParticular)
        })
        .map((row) => exportColumns.map((column) => getExportCellValue(row, column)))

      for (let rowIndex = 6; rowIndex <= 500; rowIndex += 1) {
        const worksheetRow = worksheet.getRow(rowIndex)
        for (let columnIndex = 1; columnIndex <= exportColumns.length; columnIndex += 1) {
          worksheetRow.getCell(columnIndex).value = null
        }
      }

      designationRows.forEach((rowValues, rowOffset) => {
        const worksheetRow = worksheet.getRow(6 + rowOffset)
        rowValues.forEach((cellValue, columnOffset) => {
          const cell = worksheetRow.getCell(columnOffset + 1)
          cell.value = cellValue
          cell.border = {
            top: { style: 'thin' },
            left: { style: 'thin' },
            bottom: { style: 'thin' },
            right: { style: 'thin' },
          }
        })
      })
    })

    const safeDate = dateValue || new Date().toISOString().slice(0, 10)
    const fileName = `daily-inventory-${safeDate}.xlsx`
    const workbookArrayBuffer = await workbook.xlsx.writeBuffer()
    const workbookBlob = new Blob([workbookArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })

    if (window.showSaveFilePicker) {
      try {
        const fileHandle = await window.showSaveFilePicker({
          suggestedName: fileName,
          types: [
            {
              description: 'Excel Workbook',
              accept: {
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
              },
            },
          ],
        })

        const writable = await fileHandle.createWritable()
        await writable.write(workbookArrayBuffer)
        await writable.close()
        return { exported: true }
      } catch (error) {
        if (error?.name === 'AbortError') {
          return { exported: false }
        }
      }
    }

    const link = document.createElement('a')
    const objectUrl = URL.createObjectURL(workbookBlob)
    link.href = objectUrl
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    link.remove()
    setTimeout(() => URL.revokeObjectURL(objectUrl), 1000)
    return { exported: true }
  }

  const handleConfirmExport = async () => {
    setIsExporting(true)
    const exportResult = await exportInventoryToXlsx(inventoryRows, inventoryDate, {
      isOpeningForm: isOpeningFormExport,
    })
    if (exportResult.exported) {
      showToast(`Exported ${formatIsoDateLabel(inventoryDate)} XLSX.`, 'success')
    }
    setIsExporting(false)
    setIsExportModalOpen(false)
    setIsOpeningFormExport(false)
  }

  const saveInventoryToDb = async () => {
    setIsSavingToDb(true)

    try {
      const response = await fetch(`${apiBaseUrl}/api/inventory/${inventoryDate}`, {
        method: 'PUT',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          collaborators: selectedCollaborators,
          notes,
          rows: inventoryRows,
        }),
      })

      if (!response.ok) {
        throw new Error('Save failed')
      }

      await loadInventoryFromDb(inventoryDate, { silent: true })
      showToast('Saved to MongoDB.', 'success')
    } catch (error) {
      showToast('Failed to save to MongoDB.', 'error')
    } finally {
      setIsSavingToDb(false)
    }
  }

  const loadInventoryFromDb = async (date, options = {}) => {
    const { silent = false } = options
    setIsLoadingFromDb(true)

    try {
      const response = await fetch(`${apiBaseUrl}/api/inventory/${date}`)

      if (response.status === 404) {
        setSelectedCollaborators([])
        setNotes('')
        setInventoryRows(createInventoryRows())
        if (!silent) {
          showToast('No saved record for selected date.', 'info')
        }
        return
      }

      if (!response.ok) {
        throw new Error('Load failed')
      }

      const payload = await response.json()
      setSelectedCollaborators(Array.isArray(payload.collaborators) ? payload.collaborators : [])
      setNotes(payload.notes || '')
      setInventoryRows(normalizeRows(payload.rows))
      if (!silent) {
        const loadedCount = Array.isArray(payload.rows) ? payload.rows.length : 0
        showToast(`Loaded ${formatIsoDateLabel(date)} from MongoDB (${loadedCount} rows).`, 'success')
      }
    } catch (error) {
      if (!silent) {
        showToast('Failed to load from MongoDB.', 'error')
      }
    } finally {
      setIsLoadingFromDb(false)
    }
  }

  useEffect(() => {
    if (selectedPage !== 'Daily Inventory') {
      return
    }

    loadInventoryFromDb(inventoryDate)
  }, [inventoryDate, selectedPage])

  const loadOverviewFromDb = async (startDate, endDate) => {
    setIsOverviewLoading(true)
    setOverviewError('')

    try {
      const params = new URLSearchParams({
        startDate,
        endDate,
      })
      const response = await fetch(`${apiBaseUrl}/api/inventory?${params.toString()}`)

      if (!response.ok) {
        throw new Error('Overview load failed')
      }

      const payload = await response.json()
      const records = Array.isArray(payload?.records) ? payload.records : []
      const aggregatedRows = buildOverviewRowsFromRecords(records, startDate, endDate)
      setOverviewRows(aggregatedRows)
      setOverviewLoadedRange({
        startDate,
        endDate,
        itemCount: aggregatedRows.length,
      })

      if (aggregatedRows.length === 0) {
        setOverviewError('No inventory records found for the selected date range.')
        showToast(
          `Loaded ${formatIsoDateLabel(startDate)} to ${formatIsoDateLabel(endDate)} from MongoDB (0 items).`,
          'info',
        )
      } else {
        showToast(
          `Loaded ${formatIsoDateLabel(startDate)} to ${formatIsoDateLabel(endDate)} from MongoDB (${aggregatedRows.length} items).`,
          'success',
        )
      }
    } catch (error) {
      setOverviewRows([])
      setOverviewLoadedRange(null)
      setOverviewError('Failed to load overview data from MongoDB.')
    } finally {
      setIsOverviewLoading(false)
    }
  }

  const handleOverviewLoad = () => {
    if (!overviewStartDate || !overviewEndDate) {
      return
    }

    loadOverviewFromDb(overviewStartDate, overviewEndDate)
  }

  const getOverviewDisplayCellValue = (row, column) => {
    if (column === 'Total Available') {
      const beginCount = toNumber(row['Begin Count'])
      const transIn = toNumber(row['Trans In'])
      return formatToFraction(beginCount + transIn)
    }

    if (blankWhenZeroColumns.includes(column) && toNumber(row[column]) === 0) {
      return ''
    }

    if (column === 'Begin Count' && row[column] === '') {
      return '0'
    }

    if (column === 'Total Available' && row[column] === '') {
      return '0'
    }

    return row[column]
  }

  const getOverviewFilteredRows = (rows) => {
    const query = overviewSearch.trim().toLowerCase()
    const selectedDesignations = overviewDesignationFilters.includes('All')
      ? []
      : overviewDesignationFilters

    return rows.filter((row) => {
      const designation = String(row?.Designation || '').trim()
      const matchesDesignation =
        selectedDesignations.length === 0 || selectedDesignations.includes(designation)

      if (!matchesDesignation) {
        return false
      }

      if (!query) {
        return true
      }

      const particular = String(row?.Particular || '').toLowerCase()
      const category = String(row?.Category || '').toLowerCase()
      return particular.includes(query) || category.includes(query)
    })
  }

  const handleOverviewDesignationFilterToggle = (filterLabel) => {
    if (filterLabel === 'All') {
      setOverviewDesignationFilters(['All'])
      return
    }

    setOverviewDesignationFilters((prev) => {
      const withoutAll = prev.filter((item) => item !== 'All')
      const next = withoutAll.includes(filterLabel)
        ? withoutAll.filter((item) => item !== filterLabel)
        : [...withoutAll, filterLabel]

      return next.length > 0 ? next : ['All']
    })
  }

  const renderInventoryView = ({ title, dateLabel, rows, collaborators, notesValue, readOnly, showDatePicker }) => {
    const filteredRowEntries = getFilteredRowEntries(rows)

    return (
      <div className="inventory-page">
        <h1 className="page-title">{title}</h1>

        {showDatePicker && (
          <div className="overview-date-picker-wrap">
            <label className="field-group" htmlFor="inventory-date">
              <span className="field-label">Select Inventory Date</span>
              <div className="overview-date-picker-control">
                <input
                  type="text"
                  className="field-input overview-date-display"
                  value={formatIsoDateLabel(inventoryDate)}
                  readOnly
                />
                <button
                  type="button"
                  className="calendar-button"
                  aria-label="Open calendar"
                  onClick={() => {
                    if (inventoryDateInputRef.current?.showPicker) {
                      inventoryDateInputRef.current.showPicker()
                      return
                    }

                    inventoryDateInputRef.current?.focus()
                    inventoryDateInputRef.current?.click()
                  }}
                >
                  <svg viewBox="0 0 24 24" className="calendar-icon" aria-hidden="true">
                    <path d="M7 2a1 1 0 0 1 1 1v1h8V3a1 1 0 1 1 2 0v1h1a3 3 0 0 1 3 3v11a3 3 0 0 1-3 3H5a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3h1V3a1 1 0 0 1 1-1Zm12 8H5v8a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-8ZM6 6a1 1 0 0 0-1 1v1h14V7a1 1 0 0 0-1-1H6Z" />
                  </svg>
                </button>
                <input
                  ref={inventoryDateInputRef}
                  id="inventory-date"
                  type="date"
                  className="overview-date-native"
                  max={todayIso}
                  value={inventoryDate}
                  onChange={(event) => {
                    setInventoryDate(event.target.value)
                    setEditingCell(null)
                  }}
                />
              </div>
            </label>
          </div>
        )}

        <div className={`inventory-top-panels ${!readOnly ? 'with-functions' : ''}`}>
          <section className="panel-section inventory-header-section">
            <div className="header-row">
              <div className="field-group">
                <span className="field-label">Collaborator</span>

                {readOnly ? (
                  <div className="collaborator-cards">
                    {collaborators.length > 0 ? (
                      collaborators.map((name) => (
                        <span key={name} className="collaborator-card read-only-card">
                          <span>{name}</span>
                        </span>
                      ))
                    ) : (
                      <span className="empty-text">No collaborators recorded</span>
                    )}
                  </div>
                ) : (
                  <>
                    <select
                      id="collaborators"
                      className="field-input"
                      value={collaboratorSelection}
                      onChange={handleCollaboratorChange}
                    >
                      <option value="">Select collaborator</option>
                      {collaboratorOptions.map((name) => (
                        <option key={name} value={name}>
                          {name}
                        </option>
                      ))}
                    </select>

                    <div className="collaborator-cards">
                      {collaborators.map((name) => (
                        <span key={name} className="collaborator-card">
                          <span>{name}</span>
                          <button
                            type="button"
                            className="remove-collaborator"
                            onClick={() => handleRemoveCollaborator(name)}
                            aria-label={`Remove ${name}`}
                          >
                            ×
                          </button>
                        </span>
                      ))}
                    </div>
                  </>
                )}
              </div>
            </div>

            <div className="notes-row">
              <label className="field-group" htmlFor={readOnly ? 'overview-notes' : 'notes'}>
                <span className="field-label">Notes</span>
                {readOnly ? (
                  <p id="overview-notes" className="read-only-notes">
                    {notesValue || 'No notes recorded'}
                  </p>
                ) : (
                  <input
                    id="notes"
                    type="text"
                    className="field-input"
                    value={notesValue}
                    onChange={(event) => setNotes(event.target.value)}
                    placeholder="Add notes"
                  />
                )}
              </label>
            </div>
          </section>

          {!readOnly && (
            <aside className="functions-panel">
              <h3 className="functions-title">Functions</h3>
              <button
                type="button"
                className="db-button"
                onClick={saveInventoryToDb}
                disabled={isSavingToDb || isLoadingFromDb}
              >
                {isSavingToDb ? 'Saving...' : 'Save to MongoDB'}
              </button>
              <button
                type="button"
                className="export-button"
                onClick={() => {
                  setIsOpeningFormExport(false)
                  setIsExportModalOpen(true)
                }}
                disabled={isLoadingFromDb}
              >
                Export XLSX
              </button>
            </aside>
          )}
        </div>

        <section className="panel-section inventory-table-section">
          <div className="section-header-row">
            <h2 className="section-title">Inventory Table</h2>
            <div className="section-actions">
              <div className="search-control">
                <input
                  type="text"
                  className="inventory-search"
                  placeholder="Search Particular or Category"
                  value={inventorySearch}
                  onChange={(event) => setInventorySearch(event.target.value)}
                />
                {inventorySearch && (
                  <button
                    type="button"
                    className="search-clear-button"
                    aria-label="Reset filters"
                    onClick={() => setInventorySearch('')}
                  >
                    ×
                  </button>
                )}
              </div>

              <div className="designation-filters">
                <label className="filter-checkbox">
                  <input
                    type="checkbox"
                    checked={activeDesignationFilters.includes('All')}
                    onChange={() => handleDesignationFilterToggle('All')}
                  />
                  <span>All</span>
                </label>

                {designationFilters.map((filterLabel) => (
                  <label key={filterLabel} className="filter-checkbox">
                    <input
                      type="checkbox"
                      checked={activeDesignationFilters.includes(filterLabel)}
                      onChange={() => handleDesignationFilterToggle(filterLabel)}
                    />
                    <span>{filterLabel}</span>
                  </label>
                ))}
              </div>
            </div>
          </div>
          <div className="table-wrap">
            <div className="inventory-grid">
              {inventoryColumns.map((column) => (
                <div key={column} className="grid-header-cell centered-header-cell">
                  {column}
                </div>
              ))}

              {filteredRowEntries.map(({ row, rowIndex }) =>
                inventoryColumns.map((column, columnIndex) => {
                  const isComputedColumn = computedColumns.includes(column)
                  const isLockedColumn = lockedColumns.includes(column)
                  const isCenteredValueColumn = columnIndex >= 4
                  const isEditing =
                    !readOnly &&
                    !isLockedColumn &&
                    editingCell?.rowIndex === rowIndex &&
                    editingCell?.column === column
                  const cellValue = getDisplayCellValue(row, column)

                  return (
                    <div
                      key={`${title}-${rowIndex}-${column}`}
                      className={`grid-body-cell ${isEditing ? 'editing' : ''} ${isComputedColumn ? 'computed-cell' : ''} ${isLockedColumn ? 'locked-cell' : ''} ${isCenteredValueColumn ? 'centered-value-cell' : ''} ${readOnly ? 'read-only-cell' : ''}`}
                      onClick={() => {
                        if (!readOnly && !isLockedColumn) {
                          startEditingCell(rowIndex, column, row[column])
                        }
                      }}
                    >
                      {isEditing ? (
                        <input
                          type="text"
                          className="grid-cell-input"
                          autoFocus
                          value={editingValue}
                          onChange={(event) => handleCellValueChange(column, event.target.value)}
                          onFocus={(event) => event.target.select()}
                          onBlur={() => commitCellValue(rowIndex, column)}
                          onKeyDown={(event) => {
                            if (event.key === 'Enter') {
                              commitCellValue(rowIndex, column)
                            }

                            if (event.key === 'Escape') {
                              stopEditingCell()
                            }
                          }}
                        />
                      ) : (
                        <span className="grid-cell-text">{cellValue}</span>
                      )}
                    </div>
                  )
                }),
              )}
            </div>
          </div>
        </section>
      </div>
    )
  }

  const renderPageContent = () => {
    if (selectedPage === 'Daily Inventory') {
      return renderInventoryView({
        title: 'Daily Inventory',
        dateLabel: formatIsoDateLabel(inventoryDate),
        rows: inventoryRows,
        collaborators: selectedCollaborators,
        notesValue: notes,
        readOnly: false,
        showDatePicker: true,
      })
    }

    if (selectedPage === 'Overview') {
      const filteredOverviewRows = getOverviewFilteredRows(overviewRows)

      return (
        <div className="overview-page">
          <h1 className="page-title">Overview</h1>

          <section className="panel-section overview-range-section">
            <div className="date-range-grid">
              <label className="field-group" htmlFor="overview-start-date">
                <span className="field-label">Start Date</span>
                <div className="overview-date-picker-control">
                  <input
                    type="text"
                    className="field-input overview-date-display"
                    value={formatIsoDateLabel(overviewStartDate)}
                    readOnly
                  />
                  <button
                    type="button"
                    className="calendar-button"
                    aria-label="Open start date calendar"
                    onClick={() => {
                      if (overviewStartDateInputRef.current?.showPicker) {
                        overviewStartDateInputRef.current.showPicker()
                        return
                      }

                      overviewStartDateInputRef.current?.focus()
                      overviewStartDateInputRef.current?.click()
                    }}
                  >
                    <svg viewBox="0 0 24 24" className="calendar-icon" aria-hidden="true">
                      <path d="M7 2a1 1 0 0 1 1 1v1h8V3a1 1 0 1 1 2 0v1h1a3 3 0 0 1 3 3v11a3 3 0 0 1-3 3H5a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3h1V3a1 1 0 0 1 1-1Zm12 8H5v8a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-8ZM6 6a1 1 0 0 0-1 1v1h14V7a1 1 0 0 0-1-1H6Z" />
                    </svg>
                  </button>
                  <input
                    ref={overviewStartDateInputRef}
                    id="overview-start-date"
                    type="date"
                    className="overview-date-native"
                    value={overviewStartDate}
                    max={overviewEndDate || todayIso}
                    onChange={(event) => {
                      setOverviewStartDate(event.target.value)
                      setOverviewError('')
                    }}
                  />
                </div>
              </label>

              <label className="field-group" htmlFor="overview-end-date">
                <span className="field-label">End Date</span>
                <div className="overview-date-picker-control">
                  <input
                    type="text"
                    className="field-input overview-date-display"
                    value={formatIsoDateLabel(overviewEndDate)}
                    readOnly
                  />
                  <button
                    type="button"
                    className="calendar-button"
                    aria-label="Open end date calendar"
                    onClick={() => {
                      if (overviewEndDateInputRef.current?.showPicker) {
                        overviewEndDateInputRef.current.showPicker()
                        return
                      }

                      overviewEndDateInputRef.current?.focus()
                      overviewEndDateInputRef.current?.click()
                    }}
                  >
                    <svg viewBox="0 0 24 24" className="calendar-icon" aria-hidden="true">
                      <path d="M7 2a1 1 0 0 1 1 1v1h8V3a1 1 0 1 1 2 0v1h1a3 3 0 0 1 3 3v11a3 3 0 0 1-3 3H5a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3h1V3a1 1 0 0 1 1-1Zm12 8H5v8a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-8ZM6 6a1 1 0 0 0-1 1v1h14V7a1 1 0 0 0-1-1H6Z" />
                    </svg>
                  </button>
                  <input
                    ref={overviewEndDateInputRef}
                    id="overview-end-date"
                    type="date"
                    className="overview-date-native"
                    value={overviewEndDate}
                    min={overviewStartDate || undefined}
                    max={todayIso}
                    onChange={(event) => {
                      setOverviewEndDate(event.target.value)
                      setOverviewError('')
                    }}
                  />
                </div>
              </label>
            </div>
            {overviewStartDate && overviewEndDate && (
              <button
                type="button"
                className="db-button"
                onClick={handleOverviewLoad}
                disabled={isOverviewLoading}
              >
                {isOverviewLoading ? 'Loading...' : 'Load Data'}
              </button>
            )}
          </section>

          <section className="panel-section overview-table-section">
            <div className="section-header-row">
              <h2 className="section-title">Inventory Table</h2>
              <div className="section-actions">
                <div className="search-control">
                  <input
                    type="text"
                    className="inventory-search"
                    placeholder="Search Particular or Category"
                    value={overviewSearch}
                    onChange={(event) => setOverviewSearch(event.target.value)}
                  />
                  {overviewSearch && (
                    <button
                      type="button"
                      className="search-clear-button"
                      aria-label="Reset overview search"
                      onClick={() => setOverviewSearch('')}
                    >
                      ×
                    </button>
                  )}
                </div>

                <div className="designation-filters">
                  <label className="filter-checkbox">
                    <input
                      type="checkbox"
                      checked={overviewDesignationFilters.includes('All')}
                      onChange={() => handleOverviewDesignationFilterToggle('All')}
                    />
                    <span>All</span>
                  </label>

                  {designationFilters.map((filterLabel) => (
                    <label key={filterLabel} className="filter-checkbox">
                      <input
                        type="checkbox"
                        checked={overviewDesignationFilters.includes(filterLabel)}
                        onChange={() => handleOverviewDesignationFilterToggle(filterLabel)}
                      />
                      <span>{filterLabel}</span>
                    </label>
                  ))}
                </div>
              </div>
            </div>
            {overviewLoadedRange && !isOverviewLoading && (
              <p className="page-status">
                Loaded data: {formatIsoDateLabel(overviewLoadedRange.startDate)} to {formatIsoDateLabel(overviewLoadedRange.endDate)} ({overviewLoadedRange.itemCount} items)
              </p>
            )}
            {isOverviewLoading && <p className="page-status">Loading overview...</p>}
            {!isOverviewLoading && overviewError && <p className="page-status">{overviewError}</p>}
            <div className="table-wrap">
              <div className="inventory-grid">
                {inventoryColumns.map((column) => (
                  <div key={`overview-header-${column}`} className="grid-header-cell centered-header-cell">
                    {column}
                  </div>
                ))}

                {!isOverviewLoading && filteredOverviewRows.length > 0
                  ? filteredOverviewRows.map((row, rowIndex) =>
                    inventoryColumns.map((column, columnIndex) => {
                      const isComputedColumn = computedColumns.includes(column)
                      const isCenteredValueColumn = columnIndex >= 4
                      const cellValue = getOverviewDisplayCellValue(row, column)

                      return (
                        <div
                          key={`overview-row-${rowIndex}-${column}`}
                          className={`grid-body-cell ${isComputedColumn ? 'computed-cell' : ''} ${isCenteredValueColumn ? 'centered-value-cell' : ''} read-only-cell`}
                        >
                          <span className="grid-cell-text">{cellValue}</span>
                        </div>
                      )
                    }),
                  )
                  : Array.from({ length: inventoryRowCount }).map((_, rowIndex) =>
                    inventoryColumns.map((column, columnIndex) => {
                      const isComputedColumn = computedColumns.includes(column)
                      const isCenteredValueColumn = columnIndex >= 4

                      return (
                        <div
                          key={`overview-row-${rowIndex}-${column}`}
                          className={`grid-body-cell ${isComputedColumn ? 'computed-cell' : ''} ${isCenteredValueColumn ? 'centered-value-cell' : ''} read-only-cell`}
                        >
                          <span className="grid-cell-text" />
                        </div>
                      )
                    }),
                  )}
              </div>
            </div>
          </section>
        </div>
      )
    }

    if (selectedPage !== 'Daily Inventory') {
      return (
        <>
          <h1 className="page-title">{selectedPage}</h1>
          <p className="page-status">Under development</p>
        </>
      )
    }

    return null
  }

  return (
    <div className="app-layout">
      <aside className="sidebar">
        <div className="brand">
          <img src="/logo.svg" alt="OM WIZ" className="brand-logo" />
        </div>
        <nav>
          <ul className="menu-list">
            {menuSections.map((menu) => (
              <li key={menu.label} className="menu-item">
                <button
                  type="button"
                  className={`menu-button ${menu.children ? (expandedMenus[menu.label] ? 'active' : '') : selectedPage === menu.label ? 'active' : ''}`}
                  onClick={() => handleMenuClick(menu)}
                  aria-expanded={menu.children ? expandedMenus[menu.label] : undefined}
                >
                  <span>{menu.label}</span>
                  {menu.children && (
                    <span className={`expand-icon ${expandedMenus[menu.label] ? 'expanded' : ''}`}>
                      ▾
                    </span>
                  )}
                </button>
                {menu.children && expandedMenus[menu.label] && (
                  <ul className="submenu-list">
                    {menu.children.map((child) => (
                      <li key={child}>
                        <button
                          type="button"
                          className={`submenu-button ${selectedPage === child ? 'active' : ''}`}
                          onClick={() => setSelectedPage(child)}
                        >
                          {child}
                        </button>
                      </li>
                    ))}
                  </ul>
                )}
              </li>
            ))}
          </ul>
        </nav>
      </aside>
      <main className={`content ${selectedPage === 'Overview' ? 'overview-content' : ''} ${selectedPage === 'Daily Inventory' ? 'daily-content' : ''}`}>{renderPageContent()}</main>

      {toast && <div className={`toast-message ${toast.type}`}>{toast.message}</div>}

      {isExportModalOpen && (
        <div className="modal-overlay" role="presentation">
          <div className="confirm-modal" role="dialog" aria-modal="true" aria-labelledby="export-modal-title">
            <h3 id="export-modal-title" className="modal-title">
              Confirm Export
            </h3>
            <p className="modal-text">Export Daily Inventory to XLSX?</p>
            {inventoryDate === todayIso && (
              <label className="filter-checkbox">
                <input
                  type="checkbox"
                  checked={isOpeningFormExport}
                  onChange={(event) => setIsOpeningFormExport(event.target.checked)}
                />
                <span>Opening form (exclude spoilage from End Count)</span>
              </label>
            )}
            <div className="modal-actions">
              <button
                type="button"
                className="modal-button secondary"
                onClick={() => setIsExportModalOpen(false)}
                disabled={isExporting}
              >
                Cancel
              </button>
              <button
                type="button"
                className="modal-button primary"
                onClick={handleConfirmExport}
                disabled={isExporting}
              >
                {isExporting ? 'Exporting...' : 'Confirm'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}

export default App
