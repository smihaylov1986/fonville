# Cleaning planning analyzer starter files

Copy these files into a Next.js project that uses the App Router and the `src` directory.

## Install dependency

```bash
npm install xlsx
```

## Files included

- `src/app/layout.tsx` — required App Router root layout with `<html>` and `<body>`.
- `src/app/globals.css` — small global reset.
- `src/app/page.tsx` — upload screen, result table, agency collapsibles, and CSV export.
- `src/app/page.module.css` — styling for the upload screen, table, and collapsible agency details.
- `src/app/api/analyze/route.ts` — server route that reads the Excel file and calculates totals.
- `.env.local.example` — included only as a placeholder; no environment variables are needed.

## Logic

The analyzer:

1. Finds the sheet named `Planning`.
2. Detects the header row containing `Type` and `Medewerker` or `Medewerkers`.
3. Skips rows where the cleaner cell is blank.
4. Splits cleaner names on `+`.
5. Assigns `1 / number of cleaners` per cleaner for shared rows, so two cleaners each receive `0,5`.
6. Groups normal cleaner totals by cleaner and house type.
7. Groups uitzendbureau cleaner names by prefix:
   - `PO` → `Power Option`
   - `PF` → `Power Flex`
   - `PS` → `Power Schoon`
   - `YO` → `Youngones`
8. Adds totals from `HSD` and displays that column as `Huisdieren`.
9. Adds totals from `Bed opmaak` and displays that column with the same name.
10. Splits `Huisdieren` and `Bed opmaak` values across shared `+` cleaners using the same share as the house total.
11. Shows the uitzendbureau company total in the main table and hides individual agency employees inside a collapsible detail section.
12. Exports the company totals plus agency employee detail rows in the CSV, including `Huisdieren` and `Bed opmaak`.

## Create a compatible project

```bash
npx create-next-app@latest cleaning-planning --ts --src-dir --app
cd cleaning-planning
npm install xlsx
```

Then copy the `src` folder from this zip over the generated `src` folder. You can also copy `.env.local.example` if you want, but it is not required.
