import mongoose from 'mongoose'

const run = async () => {
  await mongoose.connect('mongodb://localhost:27017/om-wiz')
  const db = mongoose.connection.db
  const docs = await db.collection('stocks').find({}).limit(3).toArray()
  console.log(JSON.stringify(docs.map((d) => Object.keys(d)), null, 2))
  console.log(JSON.stringify(docs, null, 2))
  await mongoose.disconnect()
}

run().catch(async (error) => {
  console.error(error)
  await mongoose.disconnect()
  process.exit(1)
})
