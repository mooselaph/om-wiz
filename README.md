# OM WIZ

Inventory management system starter workspace using Vite (React) + Node.js (Express).

## Structure

- `frontend` - React app powered by Vite
- `backend` - Node.js API powered by Express + MongoDB

## MongoDB Setup

Backend uses MongoDB for Daily Inventory persistence.

- Default connection: `mongodb://localhost:27017/om-wiz`
- Database: `om-wiz`
- Collection: `stocks`
- Override with environment variable:

```bash
MONGODB_URI=mongodb://localhost:27017/om-wiz
```

Frontend calls backend at `http://localhost:4000` by default.
If needed, set:

```bash
VITE_API_BASE_URL=http://localhost:4000
```

## Run

### Frontend

```bash
cd frontend
npm install
npm run dev
```

### Backend

```bash
cd backend
npm install
npm run dev
```

## Data API

- `PUT /api/inventory/:date` save Daily Inventory for `YYYY-MM-DD`
- `GET /api/inventory/:date` load Daily Inventory by date
- `GET /api/inventory?startDate=YYYY-MM-DD&endDate=YYYY-MM-DD` list records by date range
