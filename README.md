# Funding Round Calculator

A professional-grade equity financing tool for corporate lawyers and fund managers. Calculate share allotment, investor subscriptions, and headroom analysis in real-time.

## Features

- **Share Allotment**: Automatically calculate total shares based on round target and price per share
- **Investor Management**: Track multiple investors and their commitments
- **Real-time Calculations**: 
  - Number of shares per investor (rounded down)
  - Exact subscription amounts (rounded up to nearest penny)
  - Headroom in both shares and £ GBP
- **Excel Export**: Download detailed calculations with Excel formulas (not hardcoded values)
- **Responsive Design**: Works on desktop and mobile devices

## Quick Start

### Prerequisites
- Node.js 14+ installed

### Installation

```bash
npm install
```

### Run Development Server

```bash
npm start
```

Opens [http://localhost:3000](http://localhost:3000) to view in the browser.

### Build for Production

```bash
npm run build
```

## How to Use

1. **Enter Round Parameters**
   - Round Target (£) - total amount to raise
   - Price Per Share (£) - valuation per share

2. **Add Investors**
   - Enter investor name and commitment amount
   - Click "+ Add Investor" to add more

3. **View Calculations**
   - Shares allotted automatically updates
   - Each investor's share count and subscription amount calculated
   - Headroom (shares and £) displayed at bottom

4. **Export to Excel**
   - Click "Export to Excel" to download spreadsheet
   - All formulas are preserved (can update values in Excel and recalculate)

## Calculations

### Shares to be Allotted
```
= FLOOR(Round Target ÷ Price Per Share)
```

### Investor Shares
```
= FLOOR(Commitment ÷ Price Per Share)
```

### Subscription Amount
```
= CEILING(Shares × Price Per Share, £0.01)
```

### Headroom (Shares)
```
= Shares Allotted - Total Investor Shares
```

### Headroom (£)
```
= Headroom Shares × Price Per Share
```

## Tech Stack

- React 18
- XLSX (for Excel export)
- Vanilla CSS (no dependencies)

## License

Private / Proprietary
