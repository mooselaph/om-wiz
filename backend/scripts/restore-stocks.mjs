import fs from 'node:fs'
import mongoose from 'mongoose'
import { parse } from 'csv-parse/sync'

const filePath = 'C:/Users/mcmm6/Desktop/OM stocks.csv'
const mongoUri = 'mongodb://localhost:27017/om-wiz'

const run = async () => {
  const csvText = fs.readFileSync(filePath, 'utf8')
  const records = parse(csvText, {
    columns: true,
    skip_empty_lines: true,
    trim: true,
    bom: true,
  })

  const docs = records.map((row) => ({
    particular: row.particular ?? '',
    category: row.category ?? '',
    uom: row.uom ?? '',
    designation: row.designation ?? '',
    date: row.date ?? '',
    'begin count': row['begin count'] ?? '',
    'trans in': row['trans in'] ?? '',
    'total available': row['total available'] ?? '',
    spoilage: row.spoilage ?? '',
    usage: row.usage ?? '',
    'end count': row['end count'] ?? '',
    createdAt: new Date(),
    updatedAt: new Date(),
  }))

  await mongoose.connect(mongoUri)

  const db = mongoose.connection.db
  const stocks = db.collection('stocks')
  const dates = [...new Set(docs.map((item) => item.date).filter(Boolean))]

  if (dates.length > 0) {
    await stocks.deleteMany({ date: { $in: dates } })
  }

  if (docs.length > 0) {
    await stocks.insertMany(docs)
  }

  await db.collection('stocks_meta').deleteMany({ date: '2026-02-14' })

  console.log(JSON.stringify({ inserted: docs.length, dates }, null, 2))

  await mongoose.disconnect()
}

run().catch(async (error) => {
  console.error('Restore failed:', error)
  await mongoose.disconnect()
  process.exit(1)
})
