/**
 * Office.js Excel Dashboard Transformation Script
 * Transforms Raw Data into a comprehensive dashboard with calculations and charts
 */

async function transformExcelDashboard() {
  try {
    await Excel.run(async (context) => {
      // Get the workbook and sheets
      const workbook = context.workbook;
      const rawDataSheet = workbook.worksheets.getItem("Raw Data");

      // Create or get Dashboard sheet
      let dashboardSheet;
      try {
        dashboardSheet = workbook.worksheets.getItem("Dashboard");
        dashboardSheet.delete();
        await context.sync();
      } catch (e) {
        // Sheet doesn't exist, which is fine
      }
      dashboardSheet = workbook.worksheets.add("Dashboard");

      await context.sync();

      // MILESTONE 1: Setup Dashboard Headers
      // Row 7: Column headers
      const headers = dashboardSheet.getRange("A7:G7");
      headers.values = [
        [
          "Product",
          "Quarter",
          "Total Revenue",
          "Weighted Avg Margin",
          "Rolling 3-Mo Trend",
          "YoY Margin Delta",
          "Margin Health",
        ],
      ];
      headers.format.font.bold = true;
      headers.format.fill.color = "#4472C4";
      headers.format.font.color = "white";

      await context.sync();

      // Create data rows (32 rows = 4 products × 8 quarters)
      const products = [
        "Widget Pro",
        "Widget Standard",
        "Service Package",
        "Accessory Kit",
      ];
      const quarters = [
        "2023 Q1",
        "2023 Q2",
        "2023 Q3",
        "2023 Q4",
        "2024 Q1",
        "2024 Q2",
        "2024 Q3",
        "2024 Q4",
      ];

      const productQuarterData = [];

      for (const product of products) {
        for (const quarter of quarters) {
          productQuarterData.push([product, quarter]);
        }
      }

      // Fill Product and Quarter columns
      const productQuarterRange = dashboardSheet.getRangeByIndexes(7, 0, 32, 2);
      productQuarterRange.values = productQuarterData;

      await context.sync();

      // MILESTONE 1: Step 1 - Total Revenue (Column C)
      const revenueRange = dashboardSheet.getRange("C8:C39");
      const revenueFormulas = [];
      for (let i = 0; i < 32; i++) {
        const rowNum = 8 + i;
        revenueFormulas.push([
          `=SUMIFS('Raw Data'!$E$2:$E$187,'Raw Data'!$D$2:$D$187,$A${rowNum},'Raw Data'!$B$2:$B$187,VALUE(LEFT($B${rowNum},4)),'Raw Data'!$C$2:$C$187,RIGHT($B${rowNum},2))`,
        ]);
      }
      revenueRange.formulas = revenueFormulas;
      revenueRange.numberFormat = [["$#,##0"]];

      await context.sync();

      // MILESTONE 1: Step 2 - Weighted Average Margin (Column D)
      const marginRange = dashboardSheet.getRange("D8:D39");
      const marginFormulas = [];
      for (let i = 0; i < 32; i++) {
        const rowNum = 8 + i;
        marginFormulas.push([
          `=SUMPRODUCT(('Raw Data'!$D$2:$D$187=$A${rowNum})*('Raw Data'!$B$2:$B$187=VALUE(LEFT($B${rowNum},4)))*('Raw Data'!$C$2:$C$187=RIGHT($B${rowNum},2))*'Raw Data'!$G$2:$G$187)/C${rowNum}`,
        ]);
      }
      marginRange.formulas = marginFormulas;
      marginRange.numberFormat = [["0.0%"]];

      await context.sync();

      // MILESTONE 2: Step 3 - Rolling 3-Month Trend (Column E)
      const trendRange = dashboardSheet.getRange("E8:E39");
      const trendFormulas = [];
      for (let i = 0; i < 32; i++) {
        const rowNum = 8 + i;
        trendFormulas.push([
          `=IF(AND(LEFT($B${rowNum},4)="2023",RIGHT($B${rowNum},2)="Q1"),"N/A",D${rowNum}-D${rowNum - 1})`,
        ]);
      }
      trendRange.formulas = trendFormulas;
      trendRange.numberFormat = [["0.0%"]];

      await context.sync();

      // MILESTONE 2: Step 4 - Year-over-Year Margin Delta (Column F)
      const yoyRange = dashboardSheet.getRange("F8:F39");
      const yoyFormulas = [];
      for (let i = 0; i < 32; i++) {
        const rowNum = 8 + i;
        yoyFormulas.push([
          `=IF(LEFT($B${rowNum},4)="2023","N/A",D${rowNum}-INDEX($D$8:$D$39,MATCH($A${rowNum}&LEFT($B${rowNum},4)-1&RIGHT($B${rowNum},2),$A$8:$A$39&LEFT($B$8:$B$39,4)&RIGHT($B$8:$B$39,2),0)))`,
        ]);
      }
      yoyRange.formulas = yoyFormulas;
      yoyRange.numberFormat = [["0.0%"]];

      await context.sync();

      // MILESTONE 2: Step 5 - Margin Health Classification (Column G)
      const healthRange = dashboardSheet.getRange("G8:G39");
      const healthFormulas = [];
      for (let i = 0; i < 32; i++) {
        const rowNum = 8 + i;
        healthFormulas.push([
          `=IF(D${rowNum}>0.35,"Strong",IF(D${rowNum}>=0.2,"Moderate","At Risk"))`,
        ]);
      }
      healthRange.formulas = healthFormulas;

      await context.sync();

      // Apply conditional formatting to Margin Health column
      try {
        // Strong (Green)
        const strongFormat = healthRange.conditionalFormats.add(
          Excel.ConditionalFormatType.cellValue,
        );
        strongFormat.cellValue.format.fill.color = "#C6EFCE";
        strongFormat.cellValue.format.font.color = "#006100";
        strongFormat.cellValue.rule = {
          formula1: '"Strong"',
          operator: "EqualTo",
        };

        // Moderate (Yellow)
        const moderateFormat = healthRange.conditionalFormats.add(
          Excel.ConditionalFormatType.cellValue,
        );
        moderateFormat.cellValue.format.fill.color = "#FFEB9C";
        moderateFormat.cellValue.format.font.color = "#9C6500";
        moderateFormat.cellValue.rule = {
          formula1: '"Moderate"',
          operator: "EqualTo",
        };

        // At Risk (Red)
        const riskFormat = healthRange.conditionalFormats.add(
          Excel.ConditionalFormatType.cellValue,
        );
        riskFormat.cellValue.format.fill.color = "#FFC7CE";
        riskFormat.cellValue.format.font.color = "#9C0006";
        riskFormat.cellValue.rule = {
          formula1: '"At Risk"',
          operator: "EqualTo",
        };

        await context.sync();
      } catch (e) {
        console.log(
          "Conditional formatting may not be fully supported, continuing...",
        );
      }

      // MILESTONE 3: Create Chart Data Table
      // Row 42: Title
      dashboardSheet.getRange("A42").values = [["Chart Data"]];
      dashboardSheet.getRange("A42").format.font.bold = true;
      dashboardSheet.getRange("A42").format.font.size = 14;

      // Row 43: Headers
      const chartHeaders = dashboardSheet.getRange("A43:F43");
      chartHeaders.values = [
        [
          "Quarter",
          "Widget Pro",
          "Widget Standard",
          "Service Package",
          "Accessory Kit",
          "Total Revenue",
        ],
      ];
      chartHeaders.format.font.bold = true;

      // Rows 44-51: Quarters
      const quarterLabels = dashboardSheet.getRange("A44:A51");
      quarterLabels.values = quarters.map((q) => [q]);

      await context.sync();

      // MILESTONE 3: Step 7 - Chart Data Formulas
      const chartFormulas = [];
      for (let i = 0; i < 8; i++) {
        const rowNum = 44 + i;
        chartFormulas.push([
          `=SUMPRODUCT(($A$8:$A$39="Widget Pro")*($B$8:$B$39=$A${rowNum})*($D$8:$D$39))`,
          `=SUMPRODUCT(($A$8:$A$39="Widget Standard")*($B$8:$B$39=$A${rowNum})*($D$8:$D$39))`,
          `=SUMPRODUCT(($A$8:$A$39="Service Package")*($B$8:$B$39=$A${rowNum})*($D$8:$D$39))`,
          `=SUMPRODUCT(($A$8:$A$39="Accessory Kit")*($B$8:$B$39=$A${rowNum})*($D$8:$D$39))`,
          `=SUMIF($B$8:$B$39,$A${rowNum},$C$8:$C$39)`,
        ]);
      }

      const chartDataRange = dashboardSheet.getRange("B44:F51");
      chartDataRange.formulas = chartFormulas;

      // Format chart data
      dashboardSheet.getRange("B44:E51").numberFormat = [["0.0%"]];
      dashboardSheet.getRange("F44:F51").numberFormat = [["$#,##0"]];

      await context.sync();

      // MILESTONE 3: Step 8 - Create Combo Chart
      try {
        const chartSourceRange = dashboardSheet.getRange("A43:F51");
        const chart = dashboardSheet.charts.add(
          Excel.ChartType.columnClustered,
          chartSourceRange,
          Excel.ChartSeriesBy.columns,
        );

        await context.sync();

        // Set basic chart properties
        chart.setPosition("A55");
        chart.height = 400;
        chart.width = 700;

        await context.sync();

        // Try to set chart title and formatting
        try {
          chart.title.text = "Quarterly Margin Trends by Product";
          chart.legend.position = "Bottom";
          await context.sync();
        } catch (e) {
          console.log(
            "Chart title/legend setting may have issues, continuing...",
          );
        }

        // Try to modify the series
        try {
          const series = chart.series;
          series.load("count");
          await context.sync();

          if (series.count >= 5) {
            const revenueSeries = series.getItemAt(4);
            revenueSeries.axisGroup = "Secondary";
            revenueSeries.chartType = "Line";
            await context.sync();
          }
        } catch (e) {
          console.log("Series modification may have issues, continuing...");
        }
      } catch (e) {
        console.log("Chart creation encountered an issue:", e.message);
        console.log(
          "Dashboard data has been created successfully, but chart may need manual creation.",
        );
      }

      // Auto-fit columns
      dashboardSheet.getUsedRange().format.autofitColumns();
      dashboardSheet.activate();

      await context.sync();

      console.log("Dashboard transformation completed!");
      return "Success! Dashboard has been created with all calculations.";
    });
  } catch (error) {
    console.error("Error:", error);
    if (error.debugInfo) {
      console.error("Debug info:", JSON.stringify(error.debugInfo));
    }
    throw error;
  }
}

// Run the transformation
transformExcelDashboard()
  .then((result) => console.log(result))
  .catch((error) => console.error("Failed:", error));
