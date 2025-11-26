# Excel Generator - Test

A web application that processes sales API responses and generates formatted Excel reports with automatic category-based calculations.

## Quick Start

1. Open `index.html` in your browser
2. Select a date
3. Paste your API JSON response
4. Click "Add Data"
5. Click "Generate Excel"

## Features

- ✅ Single & Multi-Day Reports
- ✅ Automatic Category Calculations
- ✅ Excel Format Matching (colors, borders, styling)
- ✅ Local Storage for Multi-Day Data
- ✅ Case-Insensitive Category Matching
- ✅ No Backend Required - Pure Client-Side

## Category Mapping

### Dine Sales
French Fries, Burgers, Sandwiches, Quick Meals, Maggi, Pasta, Egg Dishes, Wrap, Paratha, Rice Bowls, Breakfast, Combos, Grandwiches

### Chocolate+Gifting+Retail's
Retail Food, Gift Items, Niketan Chocolate, Jus Truff Chocolates, Bottle

### Savouries +Ice cream + Desserts
Quick Bites, Chaat, Desserts & Bakery, Ice Cream

### Beverage Sales
Hot Beverages, Cold Beverages, Milkshake, Coffee

## Excel Output Format

| Row | Field | Type |
|-----|-------|------|
| 1 | OUTLET NAME:- | Header |
| 2 | Date | Green header with dates |
| 3 | Gross Sales | Empty (user input) |
| 4 | Net Sales | Empty (user input) |
| 5 | Dine Sales | **Calculated** |
| 6 | Chocolate+Gifting+Retail's | **Calculated** |
| 7 | Savouries +Ice cream + Desserts | **Calculated** |
| 8 | Beverage sales | **Calculated** |
| 9 | No of Transaction | Empty (user input) |
| 10 | ATV | Empty (user input) |

## Configuration

Edit `app.js` to change settings:

```javascript
const CONFIG = {
    multiDayMode: true,      // true = store & combine, false = auto-download
    outletName: "Test"
};
```

## Local Network Hosting

To access from other devices on your network:

```bash
# Start server
python3 -m http.server 8000

# Find your IP
hostname -I

# Access from other devices
http://YOUR_IP:8000
```

## GitHub Pages Deployment

See `DEPLOYMENT.md` for detailed instructions.

## Browser Support

- ✅ Chrome (Recommended)
- ✅ Firefox
- ✅ Edge
- ✅ Safari
- ❌ Internet Explorer

## Files

- `index.html` - Main application
- `styles.css` - Styling
- `app.js` - Logic and calculations
- `sample_data.json` - Test data

## Version

v1.1 - Production Ready


