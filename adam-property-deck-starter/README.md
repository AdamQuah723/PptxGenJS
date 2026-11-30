# Adam's Property Investment Deck Starter

A reusable starter project for generating **editable PowerPoint presentations** with PptxGenJS.

The starter lives in its own folder so the upstream PptxGenJS source remains unchanged.

## What's included

- A 16:9 presentation example
- Reusable typography and colour palette
- Editable text, shapes, KPI cards, tables and a native PowerPoint chart
- A sample investor-deck flow: cover, project snapshot, rental analysis, cash-flow illustration and due-diligence checklist

## Run locally

From this folder:

```bash
npm install
npm run build-deck
```

The example writes the PowerPoint file to `dist/property-investment-demo.pptx`.

## Important

The figures and project details in the example are **illustrative placeholders only**. Replace them with verified project-specific information before presenting to clients or investors.

Text, shapes, tables and the chart are PowerPoint objects rather than a single flattened slide image. Photos, maps and floorplans can be added as separate image assets using `slide.addImage()`.

## Suggested workflow

1. Gather and verify project facts, asking prices, actual rental listings and costs.
2. Replace the sample data in `examples/property-investment.js`.
3. Add project photos, maps and original floorplans in an `assets/` folder.
4. Generate the PPTX and review every slide in PowerPoint.
5. Import the PPTX into Canva only if additional visual editing is needed.
