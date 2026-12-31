# Tindahan sa Excel

Larong nagtuturo ng Excel sa Tagalog. Pinapatakbo mo ang sari-sari store ni Aling Nena gamit ang isang gumaganang spreadsheet. Bawat misyon ay may paliwanag kung **para saan** ang tool at **bakit** ito ang gagamitin.

## Paano laruin

Buksan ang `index.html` sa browser. Kailangan ng internet dahil sa CDN galing ang mga library. Kusang nase-save ang progress sa browser.

## Mga misyon

1. Cell, row at column
2. Formula at cell reference
3. AutoFill
4. SUM
5. AVERAGE, MAX, MIN
6. Formatting
7. Absolute reference (`$`)
8. IF
9. COUNTIF at SUMIF
10. XLOOKUP
11. Sort at Filter
12. Conditional formatting at Chart
13. Huling hamon: buong sales report

May "Malayang papel" din para sa sarili mong sheet, at puwedeng i-download ang bawat sheet bilang `.xlsx`.

## Teknolohiya

| Library | Gamit | Lisensya |
| --- | --- | --- |
| [HyperFormula](https://hyperformula.handsontable.com/) 3.0.1 | Nagkukuwenta ng mga formula | GPLv3 |
| [Chart.js](https://www.chartjs.org/) 4.4.9 | Mga chart | MIT |
| [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 | Paggawa ng `.xlsx` | MIT |

Ginagamit ang HyperFormula sa ilalim ng GPLv3. Kung ibebenta o isasara ang code, kailangan ng commercial license mula sa Handsoncode.

## Mga file

- `js/sheet.js`: ang spreadsheet (grid, formula bar, mga utos, shortcut)
- `js/missions.js`: mga misyon, function, at pagsusuri ng sagot
- `js/game.js`: kuwento, bituin, ribbon, pag-save, pag-download

Hindi ito gawa o kaakibat ng Microsoft.
