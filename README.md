# PCL Auction 2024 🏏

A real-time cricket player auction platform with Excel data backend.

## Quick Deploy Options

### Option 1 — Vercel (recommended, free)
1. Push this folder to a GitHub repo
2. Go to [vercel.com](https://vercel.com) → "Add New Project"
3. Import your GitHub repo
4. Click **Deploy** — done! You get a live URL like `pcl-auction.vercel.app`

### Option 2 — Netlify (free)
1. Go to [netlify.com](https://netlify.com) → "Add new site" → "Deploy manually"
2. Drag and drop the entire `pcl-auction` folder
3. Netlify builds and gives you a live URL instantly

### Option 3 — Run locally
```bash
npm install
npm run dev
# Open http://localhost:5173
```

### Option 4 — StackBlitz (no install)
1. Go to https://stackblitz.com/fork/react
2. Upload all files from `src/` into the project
3. Add `xlsx` to dependencies
4. Share the StackBlitz URL

## How to use with Excel

1. Download `PCL_Auction_2024_Data.xlsx`
2. Edit Players and Teams sheets with your data
3. Upload to the app via the Lobby screen drag-and-drop
4. Run the auction — bids tracked live in-app
5. Export results as Excel when done

## Project structure
```
pcl-auction/
├── index.html
├── package.json
├── vite.config.js
├── vercel.json
└── src/
    ├── main.jsx
    └── App.jsx        ← full auction app
```
