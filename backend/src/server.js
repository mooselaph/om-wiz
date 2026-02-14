import express from 'express'
import cors from 'cors'
import mongoose from 'mongoose'

const app = express()
const port = process.env.PORT || 4000
const mongoUri = process.env.MONGODB_URI || 'mongodb://localhost:27017/om-wiz'

const formatIsoToDisplayDate = (isoDate) => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) {
    return null
  }

  const parsedDate = new Date(`${isoDate}T00:00:00`)
  return parsedDate.toLocaleDateString('en-US', {
    year: 'numeric',
    month: 'long',
    day: 'numeric',
  })
}

const toCellValue = (value) => {
  if (value === undefined || value === null) {
    return ''
  }

  return String(value)
}

const normalizeFieldKey = (key) => String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '')

const getFieldValue = (doc, candidateKeys) => {
  for (const key of candidateKeys) {
    if (doc[key] !== undefined && doc[key] !== null) {
      return doc[key]
    }
  }

  const normalizedCandidates = candidateKeys.map((key) => normalizeFieldKey(key))
  for (const [key, value] of Object.entries(doc)) {
    if (normalizedCandidates.includes(normalizeFieldKey(key))) {
      return value
    }
  }

  return ''
}

const stockRowsToDocuments = (rows, displayDate) => {
  const now = new Date()

  return rows
    .filter((row) => {
      const particular = toCellValue(row?.Particular).trim()
      const designation = toCellValue(row?.Designation).trim()
      const category = toCellValue(row?.Category).trim()
      const uom = toCellValue(row?.UOM).trim()
      const beginCount = toCellValue(row?.['Begin Count']).trim()
      const transIn = toCellValue(row?.['Trans In']).trim()
      const spoilage = toCellValue(row?.Spoilage).trim()
      const usage = toCellValue(row?.Usage).trim()

      return Boolean(
        particular ||
          designation ||
          category ||
          uom ||
          beginCount ||
          transIn ||
          spoilage ||
          usage,
      )
    })
    .map((row) => ({
      particular: toCellValue(row.Particular),
      designation: toCellValue(row.Designation),
      category: toCellValue(row.Category),
      uom: toCellValue(row.UOM),
      date: displayDate,
      'begin count': toCellValue(row['Begin Count']),
      'trans in': toCellValue(row['Trans In']),
      'total available': toCellValue(row['Total Available']),
      spoilage: toCellValue(row.Spoilage),
      usage: toCellValue(row.Usage),
      'end count': toCellValue(row['End Count']),
      updatedAt: now,
      createdAt: now,
    }))
}

const mapRawStockDocToRow = (doc) => ({
  Particular: toCellValue(getFieldValue(doc, ['particular', 'Particular', '﻿particular', 'ï»¿particular'])),
  Designation: toCellValue(getFieldValue(doc, ['designation', 'Designation'])),
  Category: toCellValue(getFieldValue(doc, ['category', 'Category'])),
  UOM: toCellValue(getFieldValue(doc, ['uom', 'UOM'])),
  'Begin Count': toCellValue(getFieldValue(doc, ['begin count', 'beginCount', 'Begin Count'])),
  'Trans In': toCellValue(getFieldValue(doc, ['trans in', 'transIn', 'Trans In'])),
  'Total Available': toCellValue(
    getFieldValue(doc, ['total available', 'totalAvailable', 'Total Available']),
  ),
  Spoilage: toCellValue(getFieldValue(doc, ['spoilage', 'Spoilage'])),
  Usage: toCellValue(getFieldValue(doc, ['usage', 'Usage'])),
  'End Count': toCellValue(getFieldValue(doc, ['end count', 'endCount', 'End Count'])),
})

const inventoryMetaSchema = new mongoose.Schema(
  {
    date: { type: String, required: true, unique: true },
    collaborators: { type: [String], default: [] },
    notes: { type: String, default: '' },
  },
  {
    timestamps: true,
    collection: 'stocks_meta',
  },
)

const InventoryMeta = mongoose.model('InventoryMeta', inventoryMetaSchema)

app.use(cors())
app.use(express.json())

app.get('/api/health', (req, res) => {
  res.json({
    status: 'ok',
    name: 'OM WIZ API',
    dbState: mongoose.connection.readyState,
  })
})

app.get('/api/inventory/:date', async (req, res) => {
  const { date } = req.params

  try {
    const displayDate = formatIsoToDisplayDate(date)
    if (!displayDate) {
      return res.status(400).json({ message: 'Date must be in YYYY-MM-DD format.' })
    }

    const rawStockDocs = await mongoose.connection.db
      .collection('stocks')
      .find({ date: displayDate })
      .sort({ particular: 1 })
      .toArray()

    const meta = await InventoryMeta.findOne({ date }).lean()

    if (!rawStockDocs.length) {
      if (!meta) {
        return res.status(404).json({ message: 'No inventory found for this date.' })
      }

      return res.json({
        date,
        collaborators: meta.collaborators || [],
        notes: meta.notes || '',
        rows: [],
        source: 'stocks',
      })
    }

    return res.json({
      date,
      collaborators: meta?.collaborators || [],
      notes: meta?.notes || '',
      rows: rawStockDocs.map(mapRawStockDocToRow),
      source: 'stocks',
    })
  } catch (error) {
    return res.status(500).json({ message: 'Failed to load inventory data.' })
  }
})

app.put('/api/inventory/:date', async (req, res) => {
  const { date } = req.params
  const { collaborators = [], notes = '', rows = [] } = req.body

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
    return res.status(400).json({ message: 'Date must be in YYYY-MM-DD format.' })
  }

  if (!Array.isArray(collaborators) || !Array.isArray(rows)) {
    return res.status(400).json({ message: 'Invalid payload format.' })
  }

  try {
    const displayDate = formatIsoToDisplayDate(date)

    if (!displayDate) {
      return res.status(400).json({ message: 'Date must be in YYYY-MM-DD format.' })
    }

    const stocksCollection = mongoose.connection.db.collection('stocks')
    const documents = stockRowsToDocuments(rows, displayDate)

    await stocksCollection.deleteMany({ date: displayDate })

    if (documents.length > 0) {
      await stocksCollection.insertMany(documents)
    }

    const updatedMeta = await InventoryMeta.findOneAndUpdate(
      { date },
      {
        $set: {
          date,
          collaborators,
          notes,
        },
      },
      {
        new: true,
        upsert: true,
        setDefaultsOnInsert: true,
      },
    ).lean()

    return res.json({
      message: 'Inventory saved successfully.',
      date: updatedMeta.date,
      updatedAt: updatedMeta.updatedAt,
      rowsSaved: documents.length,
    })
  } catch (error) {
    return res.status(500).json({ message: 'Failed to save inventory data.' })
  }
})

app.get('/api/inventory', async (req, res) => {
  const { startDate, endDate } = req.query

  if (!startDate || !endDate) {
    return res.status(400).json({ message: 'startDate and endDate are required.' })
  }

  try {
    const records = await InventoryMeta.find({
      date: {
        $gte: String(startDate),
        $lte: String(endDate),
      },
    })
      .sort({ date: 1 })
      .lean()

    return res.json(
      records.map((record) => ({
        date: record.date,
        collaborators: record.collaborators,
        notes: record.notes,
        rows: record.rows,
      })),
    )
  } catch (error) {
    return res.status(500).json({ message: 'Failed to load inventory list.' })
  }
})

const startServer = async () => {
  try {
    await mongoose.connect(mongoUri)
    app.listen(port, () => {
      console.log(`OM WIZ API listening on port ${port}`)
      console.log(`MongoDB connected: ${mongoUri}`)
    })
  } catch (error) {
    console.error('MongoDB connection failed:', error.message)
    process.exit(1)
  }
}

startServer()
