# Michael Iji Financial Dashboard

Interactive financial model for Michael Iji Custom Design & Tailoring Studio.

## Features

- 📊 **Dashboard** - KPIs, charts, growth scenarios
- ⚙️ **Inputs** - Adjust all assumptions in real-time
- 💰 **P&L** - Full monthly profit & loss breakdown
- 📣 **Marketing** - Funnel metrics, LTV, CAC analysis
- 📅 **12-Month Projection** - Seasonal forecasting with editable factors
- 📱/🖥️ **Mobile/Desktop Toggle** - Preview both views
- 📥📤 **Excel Import/Export** - Bidirectional sync with .xlsx files

## Deploy to Vercel (Easiest - Free)

1. Go to [vercel.com](https://vercel.com) and sign up with GitHub
2. Unzip this folder and push to a GitHub repo
3. Click "New Project" → Import your repo
4. Vercel auto-detects Vite → Click Deploy
5. Done! You'll get a URL like `michael-iji-dashboard.vercel.app`

## Deploy to Netlify (Also Free)

1. Go to [netlify.com](https://netlify.com)
2. Drag & drop the `dist` folder onto the deploy zone
3. Instant deploy! Get a URL like `random-name.netlify.app`
4. Optionally set a custom domain

## Deploy to GitHub Pages

```bash
# In the project folder:
npm install
npm run build
# Push the dist folder to gh-pages branch
```

## Run Locally

```bash
npm install
npm run dev
# Opens at http://localhost:5173
```

## Build for Production

```bash
npm run build
# Output in ./dist folder - deploy anywhere that serves static files
```

## File Structure

```
michael-iji-dashboard/
├── dist/                 # Built files (deploy this folder)
├── src/
│   ├── App.jsx          # Main dashboard component
│   └── main.jsx         # React entry point
├── index.html
├── package.json
├── vite.config.js
└── README.md
```

## Tech Stack

- React 18
- Vite 5
- Recharts (charts)
- SheetJS (Excel import/export)

---

**Michael Iji Custom Design & Tailoring Studio**  
1371 Southeast Maynard, Cary, NC 27511  
(919) 694-5440 | fashion@michaeliji.com
