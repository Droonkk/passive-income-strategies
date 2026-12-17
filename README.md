# passive-income-strategies

Digital products built to sell as passive income: each one is a downloadable file plus everything needed to list it for sale.

## Products

| Product | Files | Status |
|---|---|---|
| [Freelancer Income, Expense & Tax Tracker](products/freelancer-tracker/) | `.xlsx` template, listing cover image, launch kit | Ready to list |
| [Etsy Seller Profit Tracker](products/etsy-seller-tracker/) | `.xlsx` template, listing cover image, launch kit | Ready to list |

## Layout

```
products/<name>/
  <product file>       # what buyers download
  listing-cover.png    # main listing image
  LAUNCH-KIT.md        # title, price, description, tags, launch steps
  source/              # scripts that regenerate the product and cover
```

## Rebuilding a product

```bash
python products/<name>/source/build_tracker.py
```

Each script needs `openpyxl`. It writes formulas without cached values, so open and save the file once in Excel or LibreOffice (or run a recalculation) before you upload it, so previews show the numbers.

Each cover image is `source/cover.html` rendered at 1500×1200 with a device scale factor of 2 (for example with Playwright).
