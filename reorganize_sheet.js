function reorganizarPlanilha() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Gastos Mensais 2026");
  
  // ===== STEP 1: Read all current data =====
  var allData = sheet.getDataRange().getValues();
  
  // Read current expense values (rows 5-13, columns B-M = index 1-12)
  // Row indices (0-based): 4=MEI, 5=Agencia, 6=FaturaCredito, 7=Nubank, 8=Investimento, 9=CompraDolar, 10=JAE, 11=VistoCan, 12=RenPassaporte
  var mei = [], agencia = [], fatCredito = [], nubank = [], investimento = [], compraDolar = [], jae = [], vistoCanada = [], renPassaporte = [];
  var salario = [];
  var carteira = [];
  
  for (var c = 1; c <= 12; c++) {
    mei.push(allData[4] ? (allData[4][c] || "") : "");
    agencia.push(allData[5] ? (allData[5][c] || "") : "");
    fatCredito.push(allData[6] ? (allData[6][c] || "") : "");
    nubank.push(allData[7] ? (allData[7][c] || "") : "");
    investimento.push(allData[8] ? (allData[8][c] || "") : "");
    compraDolar.push(allData[9] ? (allData[9][c] || "") : "");
    jae.push(allData[10] ? (allData[10][c] || "") : "");
    vistoCanada.push(allData[11] ? (allData[11][c] || "") : "");
    renPassaporte.push(allData[12] ? (allData[12][c] || "") : "");
    salario.push(allData[21] ? (allData[21][c] || "") : "");
  }
  
  // Read carteira value
  var carteiraVal = allData[23] ? (allData[23][1] || "") : "";
  
  // Read distribution tables (P-R)
  var distFixo = {
    gastos: allData[3] ? (allData[3][16] || 1500) : 1500,
    investimento: allData[4] ? (allData[4][16] || 1000) : 1000,
    agencia: allData[5] ? (allData[5][16] || 1000) : 1000
  };
  var distVar = {
    gastos: allData[10] ? (allData[10][16] || 500) : 500,
    investimento: allData[11] ? (allData[11][16] || 1000) : 1000,
    agencia: allData[12] ? (allData[12][16] || 500) : 500
  };
  
  // ===== STEP 2: Clear and rebuild the sheet =====
  sheet.clear();
  sheet.clearFormats();
  
  // Remove all merged cells
  var merges = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
  merges.breakApart();
  
  // ===== STEP 3: Set column widths =====
  sheet.setColumnWidth(1, 30); // A - spacer
  sheet.setColumnWidth(14, 180); // N - Description
  for (var i = 2; i <= 13; i++) {
    sheet.setColumnWidth(i, 100); // B-M months
  }
  sheet.setColumnWidth(15, 20); // O - spacer
  
  // ===== STEP 4: Build new layout =====
  var months = ["Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro", "Janeiro", "Fevereiro"];
  
  // Colors
  var blue = "#1565C0";
  var blueBg = "#E3F2FD";
  var blueSubtotal = "#BBDEFB";
  var orange = "#E65100";
  var orangeBg = "#FFF3E0";
  var orangeSubtotal = "#FFE0B2";
  var green = "#2E7D32";
  var greenBg = "#E8F5E9";
  var greenSubtotal = "#C8E6C9";
  var purple = "#6A1B9A";
  var purpleBg = "#F3E5F5";
  var purpleSubtotal = "#E1BEE7";
  var darkBg = "#263238";
  var white = "#FFFFFF";
  var lightGray = "#F5F5F5";
  
  var row = 1;
  
  // ===== TITLE ROW =====
  sheet.getRange(row, 2, 1, 13).merge();
  sheet.getRange(row, 2).setValue("📊 CONTROLE DE GASTOS MENSAIS 2026")
    .setFontSize(16).setFontWeight("bold").setFontColor(white)
    .setBackground(darkBg).setHorizontalAlignment("center");
  sheet.getRange(row, 2, 1, 13).setBackground(darkBg);
  sheet.setRowHeight(row, 45);
  row++;
  
  // ===== MONTH HEADERS =====
  sheet.getRange(row, 14).setValue("DESCRIÇÃO").setFontWeight("bold").setFontSize(10)
    .setBackground("#455A64").setFontColor(white).setHorizontalAlignment("center");
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(months[i])
      .setFontWeight("bold").setFontSize(10).setFontColor(white)
      .setBackground("#455A64").setHorizontalAlignment("center");
  }
  sheet.setRowHeight(row, 30);
  row++;
  
  // ===== CATEGORY 1: CUSTOS FIXOS (Blue) =====
  var cat1Start = row;
  sheet.getRange(row, 2, 1, 13).merge();
  sheet.getRange(row, 2).setValue("🏠 CUSTOS FIXOS")
    .setFontSize(11).setFontWeight("bold").setFontColor(white).setBackground(blue)
    .setHorizontalAlignment("left");
  sheet.getRange(row, 14).setValue("").setBackground(blue);
  sheet.setRowHeight(row, 28);
  row++;
  
  // MEI
  sheet.getRange(row, 14).setValue("MEI").setFontWeight("bold").setBackground(blueBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(mei[i]).setNumberFormat("R$ #,##0.00").setBackground(blueBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Agência/Ferramentas
  sheet.getRange(row, 14).setValue("Agência/Ferramentas").setFontWeight("bold").setBackground(blueBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(agencia[i]).setNumberFormat("R$ #,##0.00").setBackground(blueBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Sub-total Custos Fixos
  sheet.getRange(row, 14).setValue("Sub-total").setFontWeight("bold").setFontStyle("italic").setBackground(blueSubtotal);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i); // B=66
    sheet.getRange(row, i + 2).setFormula("=SUM(" + col + (cat1Start + 1) + ":" + col + (row - 1) + ")")
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setBackground(blueSubtotal).setHorizontalAlignment("center");
  }
  row++;
  
  // Spacer
  sheet.setRowHeight(row, 8);
  sheet.getRange(row, 2, 1, 13).setBackground(lightGray);
  row++;
  
  // ===== CATEGORY 2: CARTÃO / DIA-A-DIA (Orange) =====
  var cat2Start = row;
  sheet.getRange(row, 2, 1, 13).merge();
  sheet.getRange(row, 2).setValue("💳 CARTÃO / DIA-A-DIA")
    .setFontSize(11).setFontWeight("bold").setFontColor(white).setBackground(orange)
    .setHorizontalAlignment("left");
  sheet.getRange(row, 14).setValue("").setBackground(orange);
  sheet.setRowHeight(row, 28);
  row++;
  
  // Fatura Crédito
  sheet.getRange(row, 14).setValue("Fatura Crédito").setFontWeight("bold").setBackground(orangeBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(fatCredito[i]).setNumberFormat("R$ #,##0.00").setBackground(orangeBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Nubank
  sheet.getRange(row, 14).setValue("Nubank").setFontWeight("bold").setBackground(orangeBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(nubank[i]).setNumberFormat("R$ #,##0.00").setBackground(orangeBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Sub-total Cartão
  sheet.getRange(row, 14).setValue("Sub-total").setFontWeight("bold").setFontStyle("italic").setBackground(orangeSubtotal);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i);
    sheet.getRange(row, i + 2).setFormula("=SUM(" + col + (cat2Start + 1) + ":" + col + (row - 1) + ")")
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setBackground(orangeSubtotal).setHorizontalAlignment("center");
  }
  row++;
  
  // Spacer
  sheet.setRowHeight(row, 8);
  sheet.getRange(row, 2, 1, 13).setBackground(lightGray);
  row++;
  
  // ===== CATEGORY 3: INVESTIMENTOS (Green) =====
  var cat3Start = row;
  sheet.getRange(row, 2, 1, 13).merge();
  sheet.getRange(row, 2).setValue("📈 INVESTIMENTOS")
    .setFontSize(11).setFontWeight("bold").setFontColor(white).setBackground(green)
    .setHorizontalAlignment("left");
  sheet.getRange(row, 14).setValue("").setBackground(green);
  sheet.setRowHeight(row, 28);
  row++;
  
  // Investimento
  sheet.getRange(row, 14).setValue("Investimento").setFontWeight("bold").setBackground(greenBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(investimento[i]).setNumberFormat("R$ #,##0.00").setBackground(greenBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Compra de Dólar
  sheet.getRange(row, 14).setValue("Compra de Dólar").setFontWeight("bold").setBackground(greenBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(compraDolar[i]).setNumberFormat("R$ #,##0.00").setBackground(greenBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Sub-total Investimentos
  sheet.getRange(row, 14).setValue("Sub-total").setFontWeight("bold").setFontStyle("italic").setBackground(greenSubtotal);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i);
    sheet.getRange(row, i + 2).setFormula("=SUM(" + col + (cat3Start + 1) + ":" + col + (row - 1) + ")")
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setBackground(greenSubtotal).setHorizontalAlignment("center");
  }
  row++;
  
  // Spacer
  sheet.setRowHeight(row, 8);
  sheet.getRange(row, 2, 1, 13).setBackground(lightGray);
  row++;
  
  // ===== CATEGORY 4: PROJETOS / VIAGEM (Purple) =====
  var cat4Start = row;
  sheet.getRange(row, 2, 1, 13).merge();
  sheet.getRange(row, 2).setValue("✈️ PROJETOS / VIAGEM")
    .setFontSize(11).setFontWeight("bold").setFontColor(white).setBackground(purple)
    .setHorizontalAlignment("left");
  sheet.getRange(row, 14).setValue("").setBackground(purple);
  sheet.setRowHeight(row, 28);
  row++;
  
  // JAE
  sheet.getRange(row, 14).setValue("JAE").setFontWeight("bold").setBackground(purpleBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(jae[i]).setNumberFormat("R$ #,##0.00").setBackground(purpleBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Visto Canadá
  sheet.getRange(row, 14).setValue("Visto Canadá").setFontWeight("bold").setBackground(purpleBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(vistoCanada[i]).setNumberFormat("R$ #,##0.00").setBackground(purpleBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Renovação Passaporte
  sheet.getRange(row, 14).setValue("Renovação Passaporte").setFontWeight("bold").setBackground(purpleBg);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(renPassaporte[i]).setNumberFormat("R$ #,##0.00").setBackground(purpleBg).setHorizontalAlignment("center");
  }
  row++;
  
  // Sub-total Projetos
  sheet.getRange(row, 14).setValue("Sub-total").setFontWeight("bold").setFontStyle("italic").setBackground(purpleSubtotal);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i);
    sheet.getRange(row, i + 2).setFormula("=SUM(" + col + (cat4Start + 1) + ":" + col + (row - 1) + ")")
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setBackground(purpleSubtotal).setHorizontalAlignment("center");
  }
  row++;
  
  // Spacer before totals
  sheet.setRowHeight(row, 12);
  row++;
  
  // ===== SUMMARY SECTION =====
  var subtotalRows = {
    fixos: cat1Start + 3, // sub-total row for custos fixos
    cartao: cat2Start + 3, // sub-total row for cartão
    invest: cat3Start + 3, // sub-total row for investimentos
    projetos: cat4Start + 4 // sub-total row for projetos (has 3 items)
  };
  
  // MOVIMENTAÇÃO
  var movRow = row;
  sheet.getRange(row, 14).setValue("MOVIMENTAÇÃO").setFontWeight("bold").setFontSize(11)
    .setBackground("#FF6F00").setFontColor(white);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i);
    sheet.getRange(row, i + 2).setFormula(
      "=" + col + subtotalRows.fixos + "+" + col + subtotalRows.cartao + "+" + col + subtotalRows.invest + "+" + col + subtotalRows.projetos
    ).setNumberFormat("R$ #,##0.00").setFontWeight("bold").setFontSize(11)
      .setBackground("#FF6F00").setFontColor(white).setHorizontalAlignment("center");
  }
  sheet.setRowHeight(row, 32);
  row++;
  
  // SALÁRIO
  sheet.getRange(row, 14).setValue("SALÁRIO").setFontWeight("bold").setFontSize(11)
    .setBackground("#1B5E20").setFontColor(white);
  for (var i = 0; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue(salario[i]).setNumberFormat("R$ #,##0.00").setFontWeight("bold")
      .setFontSize(11).setBackground("#1B5E20").setFontColor(white).setHorizontalAlignment("center");
  }
  sheet.setRowHeight(row, 32);
  row++;
  
  // SALDO
  var saldoRow = row;
  sheet.getRange(row, 14).setValue("SALDO").setFontWeight("bold").setFontSize(11)
    .setBackground("#0D47A1").setFontColor(white);
  for (var i = 0; i < 12; i++) {
    var col = String.fromCharCode(66 + i);
    sheet.getRange(row, i + 2).setFormula("=" + col + (row - 1) + "-" + col + (row - 2))
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setFontSize(11)
      .setBackground("#0D47A1").setFontColor(white).setHorizontalAlignment("center");
  }
  sheet.setRowHeight(row, 32);
  row++;
  
  // CARTEIRA
  sheet.getRange(row, 14).setValue("Carteira").setFontWeight("bold").setBackground("#37474F").setFontColor(white);
  sheet.getRange(row, 2).setValue(carteiraVal).setNumberFormat("R$ #,##0.00").setFontWeight("bold")
    .setBackground("#37474F").setFontColor(white).setHorizontalAlignment("center");
  for (var i = 1; i < 12; i++) {
    sheet.getRange(row, i + 2).setValue("-").setBackground("#37474F").setFontColor(white).setHorizontalAlignment("center");
  }
  sheet.setRowHeight(row, 32);
  row++;
  
  // ===== STEP 5: Right side - Distribution tables with per-category limits =====
  var distCol = 16; // Column P
  
  // Distribution Salário Fixo
  sheet.getRange(3, distCol, 1, 3).merge();
  sheet.getRange(3, distCol).setValue("Distribuição do Salário Fixo")
    .setFontWeight("bold").setFontSize(11).setBackground("#455A64").setFontColor(white).setHorizontalAlignment("center");
  sheet.getRange(3, distCol, 1, 3).setBackground("#455A64");
  
  sheet.getRange(4, distCol).setValue("Categoria").setFontWeight("bold").setBackground("#CFD8DC");
  sheet.getRange(4, distCol + 1).setValue("Limite").setFontWeight("bold").setBackground("#CFD8DC").setHorizontalAlignment("center");
  sheet.getRange(4, distCol + 2).setValue("").setBackground("#CFD8DC");
  
  var fixItems = [
    ["🏠 Custos Fixos", ""],
    ["💳 Cartão/Dia-a-dia", ""],
    ["📈 Investimentos", distFixo.investimento],
    ["✈️ Projetos/Viagem", ""],
    ["Agência", distFixo.agencia]
  ];
  
  for (var i = 0; i < fixItems.length; i++) {
    sheet.getRange(5 + i, distCol).setValue(fixItems[i][0]).setBackground("#ECEFF1");
    sheet.getRange(5 + i, distCol + 1).setValue(fixItems[i][1]).setNumberFormat("#,##0").setBackground("#ECEFF1").setHorizontalAlignment("center");
  }
  
  sheet.getRange(10, distCol).setValue("Total").setFontWeight("bold").setBackground("#B0BEC5");
  sheet.getRange(10, distCol + 1).setFormula("=SUM(Q5:Q9)").setNumberFormat("#,##0").setFontWeight("bold").setBackground("#B0BEC5").setHorizontalAlignment("center");
  
  // Distribution Salário Variável
  sheet.getRange(12, distCol, 1, 3).merge();
  sheet.getRange(12, distCol).setValue("Distribuição do Salário Variável")
    .setFontWeight("bold").setFontSize(11).setBackground("#455A64").setFontColor(white).setHorizontalAlignment("center");
  sheet.getRange(12, distCol, 1, 3).setBackground("#455A64");
  
  sheet.getRange(13, distCol).setValue("Categoria").setFontWeight("bold").setBackground("#CFD8DC");
  sheet.getRange(13, distCol + 1).setValue("Limite").setFontWeight("bold").setBackground("#CFD8DC").setHorizontalAlignment("center");
  sheet.getRange(13, distCol + 2).setValue("").setBackground("#CFD8DC");
  
  var varItems = [
    ["🏠 Custos Fixos", ""],
    ["💳 Cartão/Dia-a-dia", ""],
    ["📈 Investimentos", distVar.investimento],
    ["✈️ Projetos/Viagem", ""],
    ["Agência", distVar.agencia]
  ];
  
  for (var i = 0; i < varItems.length; i++) {
    sheet.getRange(14 + i, distCol).setValue(varItems[i][0]).setBackground("#ECEFF1");
    sheet.getRange(14 + i, distCol + 1).setValue(varItems[i][1]).setNumberFormat("#,##0").setBackground("#ECEFF1").setHorizontalAlignment("center");
  }
  
  sheet.getRange(19, distCol).setValue("Total").setFontWeight("bold").setBackground("#B0BEC5");
  sheet.getRange(19, distCol + 1).setFormula("=SUM(Q14:Q18)").setNumberFormat("#,##0").setFontWeight("bold").setBackground("#B0BEC5").setHorizontalAlignment("center");
  
  // Set column widths for distribution
  sheet.setColumnWidth(16, 170); // P
  sheet.setColumnWidth(17, 100); // Q  
  sheet.setColumnWidth(18, 20);  // R spacer
  
  // ===== STEP 6: Add borders =====
  // Main table borders
  var lastDataRow = row - 1;
  sheet.getRange(2, 2, lastDataRow - 1, 13).setBorder(true, true, true, true, true, true, "#BDBDBD", SpreadsheetApp.BorderStyle.SOLID);
  
  // ===== STEP 7: Apply conditional formatting to SALDO =====
  var saldoRange = sheet.getRange(saldoRow, 2, 1, 12);
  var positiveRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThan(0)
    .setBackground("#1B5E20")
    .setFontColor(white)
    .setRanges([saldoRange])
    .build();
  var negativeRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0)
    .setBackground("#B71C1C")
    .setFontColor(white)
    .setRanges([saldoRange])
    .build();
  
  var rules = sheet.getConditionalFormatRules();
  rules.push(positiveRule);
  rules.push(negativeRule);
  sheet.setConditionalFormatRules(rules);
  
  // ===== STEP 8: Create Dashboard tab =====
  criarDashboard(ss, subtotalRows, movRow);
}

function criarDashboard(ss, subtotalRows, movRow) {
  // Delete existing Dashboard if any
  var existing = ss.getSheetByName("Dashboard");
  if (existing) ss.deleteSheet(existing);
  
  var dash = ss.insertSheet("Dashboard");
  
  // Title
  dash.getRange(1, 1, 1, 8).merge();
  dash.getRange(1, 1).setValue("📊 DASHBOARD DE GASTOS")
    .setFontSize(18).setFontWeight("bold").setFontColor("#FFFFFF").setBackground("#263238")
    .setHorizontalAlignment("center");
  dash.setRowHeight(1, 50);
  
  // Summary data table for charts (references the main sheet)
  var mainSheet = "Gastos Mensais 2026";
  var categories = ["🏠 Custos Fixos", "💳 Cartão/Dia-a-dia", "📈 Investimentos", "✈️ Projetos/Viagem"];
  var subRows = [subtotalRows.fixos, subtotalRows.cartao, subtotalRows.invest, subtotalRows.projetos];
  
  // Data table for Pie chart - Current month totals
  dash.getRange(3, 1).setValue("Categoria").setFontWeight("bold").setBackground("#455A64").setFontColor("#FFFFFF");
  dash.getRange(3, 2).setValue("Total Março").setFontWeight("bold").setBackground("#455A64").setFontColor("#FFFFFF").setHorizontalAlignment("center");
  
  for (var i = 0; i < categories.length; i++) {
    dash.getRange(4 + i, 1).setValue(categories[i]).setBackground("#ECEFF1");
    dash.getRange(4 + i, 2).setFormula("='" + mainSheet + "'!B" + subRows[i])
      .setNumberFormat("R$ #,##0.00").setBackground("#ECEFF1").setHorizontalAlignment("center");
  }
  
  // Monthly comparison table
  var months = ["Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez", "Jan", "Fev"];
  
  dash.getRange(10, 1).setValue("Categoria").setFontWeight("bold").setBackground("#455A64").setFontColor("#FFFFFF");
  for (var m = 0; m < 12; m++) {
    dash.getRange(10, m + 2).setValue(months[m]).setFontWeight("bold").setBackground("#455A64").setFontColor("#FFFFFF").setHorizontalAlignment("center");
  }
  
  for (var i = 0; i < categories.length; i++) {
    dash.getRange(11 + i, 1).setValue(categories[i]).setBackground("#ECEFF1");
    for (var m = 0; m < 12; m++) {
      var col = String.fromCharCode(66 + m);
      dash.getRange(11 + i, m + 2).setFormula("='" + mainSheet + "'!" + col + subRows[i])
        .setNumberFormat("R$ #,##0.00").setBackground("#ECEFF1").setHorizontalAlignment("center");
    }
  }
  
  // Total row
  dash.getRange(15, 1).setValue("TOTAL").setFontWeight("bold").setBackground("#FF6F00").setFontColor("#FFFFFF");
  for (var m = 0; m < 12; m++) {
    var col = String.fromCharCode(66 + m);
    dash.getRange(15, m + 2).setFormula("='" + mainSheet + "'!" + col + movRow)
      .setNumberFormat("R$ #,##0.00").setFontWeight("bold").setBackground("#FF6F00").setFontColor("#FFFFFF").setHorizontalAlignment("center");
  }
  
  // Create Pie Chart
  var pieDataRange = dash.getRange(3, 1, 5, 2);
  var pieChart = dash.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(pieDataRange)
    .setPosition(3, 4, 0, 0)
    .setOption('title', 'Distribuição de Gastos - Março')
    .setOption('pieHole', 0.4)
    .setOption('width', 500)
    .setOption('height', 300)
    .setOption('colors', ['#1565C0', '#E65100', '#2E7D32', '#6A1B9A'])
    .setOption('legend', {position: 'right'})
    .setOption('backgroundColor', '#FAFAFA')
    .build();
  dash.insertChart(pieChart);
  
  // Create Bar Chart
  var barDataRange = dash.getRange(10, 1, 5, 13);
  var barChart = dash.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(barDataRange)
    .setPosition(17, 1, 0, 0)
    .setOption('title', 'Comparativo Mensal por Categoria')
    .setOption('width', 900)
    .setOption('height', 350)
    .setOption('colors', ['#1565C0', '#E65100', '#2E7D32', '#6A1B9A'])
    .setOption('legend', {position: 'top'})
    .setOption('isStacked', true)
    .setOption('backgroundColor', '#FAFAFA')
    .setOption('vAxis', {format: 'R$ #,##0'})
    .build();
  dash.insertChart(barChart);
  
  // Set column widths
  dash.setColumnWidth(1, 180);
  for (var i = 2; i <= 13; i++) {
    dash.setColumnWidth(i, 90);
  }
}
