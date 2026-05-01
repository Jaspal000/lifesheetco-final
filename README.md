# LifeSheetCo — Autopilot Pipeline

> Nuclear-grade Etsy spreadsheet planner generator · 50 products · 12K sales standard · Vercel-deployed

## Live App
Deployed on Vercel. Opens instantly — no install, no backend.

## What It Does
- Generates all 50 Etsy planner listings at bestseller quality via Claude API
- Hyper-niched titles, 1,000-word SEO descriptions, 13 optimised tags per product
- Q4 seasonal variants + bundle strategy per product
- Builds actual `.xlsx` planner files with charts via Python engine
- Export: CSV (Vela bulk upload), JSON (pipeline), full listings TXT
- Weekly GitHub Actions cron for autopilot new products

## Stack
- **Frontend:** Vanilla HTML/CSS/JS — zero dependencies, instant load
- **AI:** Claude Sonnet 4 API (browser-direct)
- **Sheet engine:** Python + openpyxl (server/local generation)
- **Deploy:** Vercel static

## Deploy in 60 seconds
```bash
git clone https://github.com/YOUR_USERNAME/lifesheetco-pipeline
cd lifesheetco-pipeline
vercel --prod
```

## Sheet Engine (local)
```bash
pip install openpyxl
python pipeline.py --ids 1 2 3          # generate specific products
python pipeline.py --all                 # all 50
```

## Cost
| Run | Cost |
|-----|------|
| Full 50-product run | ~$1.98 (Batch API) |
| Weekly cron (5 products) | ~$0.14/week |
| $4.55 budget covers | ~32 weeks of weeklies |

## Categories
| Category | Products |
|----------|---------|
| 💰 Money & Finance | 20 |
| 🏋️ Health & Fitness | 10 |
| 📚 Productivity & Life | 10 |
| 🏠 Home & Events | 5 |
| 💼 Business & Work | 5 |

## Sheet Standards
Every `.xlsx` file includes:
- Bestseller sage/blush palette
- 6–8 tabs per planner
- Blue input cells, black formula cells
- IFERROR on every division
- 2–4 embedded charts per sheet
- Zero formula errors (verified by recalc engine)

---
Built for **LifeSheetCo** Etsy shop · Powered by Claude API · Deployed on Vercel
