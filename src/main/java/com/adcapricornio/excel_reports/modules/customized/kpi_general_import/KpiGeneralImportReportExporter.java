package com.adcapricornio.excel_reports.modules.customized.kpi_general_import;

import com.adcapricornio.excel_reports.common.exceptions.ExcelReportException;
import com.adcapricornio.excel_reports.modules.customized.kpi_general_import.helpers.KpiGeneralImportStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

import java.io.IOException;
import java.io.OutputStream;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.Collections;
import java.util.List;
import java.util.Objects;

public class KpiGeneralImportReportExporter {

    private static final DateTimeFormatter DATE_FORMATTER = DateTimeFormatter.ofPattern("dd/MM/yyyy");
    private static final int EXCEL_MAX_CELL_CHARS = 32_767;

    private static final String DEFAULT_KPI_TITLE = "Reporte de KPI General Importación";
    private static final String DEFAULT_SUMMARY_TITLE = "Resumen de KPI General Importación";
    private static final String DEFAULT_TOTALS_LABEL = "TOTALES";
    private static final String DEFAULT_DISPATCH_TOTAL_LABEL = "TOTAL OPERACIONES";
    private static final String DEFAULT_SUMMARY_TOTAL_LABEL = "TOTAL";
    private static final String DEFAULT_DASH = "-";

    private static final float TITLE_ROW_HEIGHT = 32f;
    private static final float SECTION_TITLE_ROW_HEIGHT = 24f;
    private static final float KPI_HEADER_ROW_HEIGHT = 34f;
    private static final float SUMMARY_HEADER_ROW_HEIGHT = 26f;
    private static final float DATA_ROW_HEIGHT = 21f;
    private static final float TOTALS_ROW_HEIGHT = 24f;
    private static final float CARD_ROW_HEIGHT = 19f;
    private static final float SPACER_ROW_HEIGHT = 10f;

    private static final int[] KPI_COLUMN_WIDTHS = {
            2400, 4200, 2800, 2800, 2600, 3400, 6800, 6200, 5600, 4200,
            4000, 6400, 4200, 4600, 4200, 4200, 4200, 4200, 4800, 4800,
            4600, 3600, 8400, 4800, 7400, 2800, 4600, 2800, 4600, 2800,
            2600, 4200, 2800, 4200, 2800, 4200, 2800, 4200, 6400, 2800
    };

    private static final int[] SUMMARY_COLUMN_WIDTHS = {
            1100, 3400, 5800, 3600, 4000, 1400, 1400, 3200, 12800, 1400,
            3600, 4200, 4800, 4000, 1100
    };

    private static final String[] KPI_HEADERS = {
            "ITEM", "FECHA TARJA", "ADUANA", "REGIMEN", "AÑO",
            "NRO ORDEN", "REFERENCIA", "MERCANCIA", "TIPO DESPACHO", "TIPO CARGA",
            "CONTENEDOR", "NAVE", "FECHA LLEGADA", "FECHA TERMINO DESCARGA", "FECHA VOLANTE",
            "FECHA PREVIO", "FECHA SENASA", "FECHA AFORO", "FECHA MAXIMA DE ALMACENAJE", "FECHA LIMITE DE SOBREESTADIA",
            "FECHA REGULARIZACIÓN", "CANTIDAD SERIE", "ALMACEN", "FECHA DOCUMENTO COMPLETO", "NRO. DAM",
            "KPI 01", "FECHA NUMERACIÓN", "KPI 02", "FECHA CANCELACIÓN", "KPI 03",
            "CANAL", "FECHA LEVANTE", "KPI 04", "FECHA RETIRO", "KPI 05",
            "FECHA ENTREGA", "KPI 06", "FECHA FACTURA", "SITUACIÓN ACTUAL", "KPI 07"
    };

    private static final List<KpiGeneralImportReportInput.KpiLegend> DEFAULT_LEGENDS = List.of(
            new KpiGeneralImportReportInput.KpiLegend("KPI 01", "Documento Completos vs Numeración"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 02", "Numeración vs Pago"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 03", "Pago de Derechos vs Levante"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 04", "Levante vs Retiro de Mercadería"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 05", "Retiro de Mercadería vs Entrega de Mercadería"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 06", "Entrega de Mercadería vs Facturación"),
            new KpiGeneralImportReportInput.KpiLegend("KPI 07", "Fecha de Retiro vs Fecha de Regularización")
    );

    public void build(KpiGeneralImportReportInput data, OutputStream outputStream) {
        if (data == null) {
            throw new ExcelReportException("KPI General Import report input cannot be null");
        }
        if (outputStream == null) {
            throw new ExcelReportException("Output stream cannot be null");
        }

        try (SXSSFWorkbook workbook = new SXSSFWorkbook()) {
            workbook.setCompressTempFiles(true);
            try {
                KpiGeneralImportStyle styles = new KpiGeneralImportStyle(workbook);
                List<KpiGeneralImportReportInput.KpiLegend> legends = resolveLegends(data.getKpiLegends());

                buildKpiSheet(workbook, data, legends, styles);
                buildSummarySheet(workbook, data, legends, styles);

                workbook.write(outputStream);
            } finally {
                workbook.dispose();
            }
        } catch (IOException e) {
            throw new ExcelReportException("Error generating KPI General Import report", e);
        }
    }

    private void buildKpiSheet(
            SXSSFWorkbook workbook,
            KpiGeneralImportReportInput data,
            List<KpiGeneralImportReportInput.KpiLegend> legends,
            KpiGeneralImportStyle styles
    ) {
        Sheet sheet = workbook.createSheet("KPI");
        sheet.setDisplayGridlines(false);
        applyColumnWidths(sheet, KPI_COLUMN_WIDTHS);

        int currentRow = 0;

        // Top executive title banner
        Row titleRow = sheet.createRow(currentRow);
        titleRow.setHeightInPoints(TITLE_ROW_HEIGHT);
        setMergedStyledCell(sheet, titleRow, 0, 14, defaultIfBlank(data.getTitle(), DEFAULT_KPI_TITLE), styles.getMainTitleStyle());
        currentRow++;

        // Breathing spacer
        Row spacerAfterTitle = sheet.createRow(currentRow++);
        spacerAfterTitle.setHeightInPoints(SPACER_ROW_HEIGHT);

        // Compact filters card
        List<KpiGeneralImportReportInput.Filter> filters = safeList(data.getFilters());
        for (KpiGeneralImportReportInput.Filter filter : filters) {
            Row row = sheet.createRow(currentRow);
            row.setHeightInPoints(CARD_ROW_HEIGHT);

            setMergedStyledCell(sheet, row, 0, 2, safeString(filter.getKey()), styles.getFilterKeyStyle());
            CellStyle valueStyle = filter.isDateValue() ? styles.getFilterDateValueStyle() : styles.getFilterTextValueStyle();
            setMergedStyledCell(sheet, row, 3, 7, safeString(filter.getValue()), valueStyle);
            currentRow++;
        }

        // Creation date inside the same card
        Row creationRow = sheet.createRow(currentRow);
        creationRow.setHeightInPoints(CARD_ROW_HEIGHT);
        setMergedStyledCell(sheet, creationRow, 0, 2, "Fecha de Creación", styles.getFilterKeyStyle());
        String creationDate = (data.getCreationDate() != null && !data.getCreationDate().isBlank())
                ? data.getCreationDate()
                : LocalDate.now().format(DATE_FORMATTER);
        setMergedStyledCell(sheet, creationRow, 3, 7, creationDate, styles.getFilterDateValueStyle());
        currentRow++;

        // Breathing spacer before table
        Row spacerBeforeTable = sheet.createRow(currentRow++);
        spacerBeforeTable.setHeightInPoints(SPACER_ROW_HEIGHT);

        // Table headers (40 columns)
        int headerRowIndex = currentRow;
        Row headerRow = sheet.createRow(headerRowIndex);
        headerRow.setHeightInPoints(KPI_HEADER_ROW_HEIGHT);
        for (int c = 0; c < KPI_HEADERS.length; c++) {
            Cell cell = headerRow.createCell(c);
            cell.setCellValue(KPI_HEADERS[c]);
            cell.setCellStyle(styles.getTableHeaderWrappedStyle());
        }
        currentRow++;

        // Freeze header row for easy scrolling
        sheet.createFreezePane(0, headerRowIndex + 1);

        // Detail rows with subtle zebra striping
        List<KpiGeneralImportReportInput.KpiRow> rows = safeList(data.getKpiRows());
        int lastDataRowIndex = headerRowIndex;
        for (int i = 0; i < rows.size(); i++) {
            KpiGeneralImportReportInput.KpiRow item = rows.get(i);
            boolean tintRow = (i % 2 == 1);
            Row row = sheet.createRow(currentRow);
            row.setHeightInPoints(DATA_ROW_HEIGHT);

            CellStyle leftStyle = tintRow ? styles.getZebraTintLeftWrappedStyle() : styles.getZebraWhiteLeftWrappedStyle();
            CellStyle centerStyle = tintRow ? styles.getZebraTintCenterWrappedStyle() : styles.getZebraWhiteCenterWrappedStyle();
            CellStyle dateStyle = tintRow ? styles.getZebraTintDateWrappedStyle() : styles.getZebraWhiteDateWrappedStyle();
            CellStyle intStyle = tintRow ? styles.getZebraTintIntegerWrappedStyle() : styles.getZebraWhiteIntegerWrappedStyle();
            CellStyle kpiStyle = tintRow ? styles.getZebraTintKpiIntegerStyle() : styles.getZebraWhiteKpiIntegerStyle();

            int itemNum = item.getItem() != null ? item.getItem() : (i + 1);
            setIntegerCell(row, 0, itemNum, centerStyle);
            setStringCell(row, 1, item.getTallyDate(), dateStyle);
            setStringCell(row, 2, item.getCustoms(), centerStyle);
            setStringCell(row, 3, item.getRegimen(), centerStyle);
            setStringCell(row, 4, item.getYear(), centerStyle);
            setStringCell(row, 5, item.getOrderNumber(), centerStyle);
            setStringCell(row, 6, item.getReference(), leftStyle);
            setStringCell(row, 7, item.getMerchandise(), leftStyle);
            setStringCell(row, 8, item.getDispatchType(), centerStyle);
            setStringCell(row, 9, item.getCargoType(), centerStyle);
            setStringCell(row, 10, item.getContainer(), centerStyle);
            setStringCell(row, 11, item.getVessel(), leftStyle);
            setStringCell(row, 12, item.getArrivalDate(), dateStyle);
            setStringCell(row, 13, item.getDischargeEndDate(), dateStyle);
            setStringCell(row, 14, item.getFlyerDate(), dateStyle);
            setStringCell(row, 15, item.getPreviousDate(), dateStyle);
            setStringCell(row, 16, item.getSenasaDate(), dateStyle);
            setStringCell(row, 17, item.getInspectionDate(), dateStyle);
            setStringCell(row, 18, item.getMaxStorageDate(), dateStyle);
            setStringCell(row, 19, item.getDemurrageLimitDate(), dateStyle);
            setStringCell(row, 20, item.getRegularizationDate(), dateStyle);
            setIntegerOrBlankCell(row, 21, item.getSeriesQuantity(), intStyle);
            setStringCell(row, 22, item.getWarehouse(), leftStyle);
            setStringCell(row, 23, item.getCompleteDocumentDate(), dateStyle);
            setStringCell(row, 24, item.getDamNumber(), centerStyle);
            setIntegerOrBlankCell(row, 25, item.getKpi01(), kpiStyle);
            setStringCell(row, 26, item.getNumberingDate(), dateStyle);
            setIntegerOrBlankCell(row, 27, item.getKpi02(), kpiStyle);
            setStringCell(row, 28, item.getCancellationDate(), dateStyle);
            setIntegerOrBlankCell(row, 29, item.getKpi03(), kpiStyle);
            setStringCell(row, 30, item.getChannel(), centerStyle);
            setStringCell(row, 31, item.getReleaseDate(), dateStyle);
            setIntegerOrBlankCell(row, 32, item.getKpi04(), kpiStyle);
            setStringCell(row, 33, item.getWithdrawalDate(), dateStyle);
            setIntegerOrBlankCell(row, 34, item.getKpi05(), kpiStyle);
            setStringCell(row, 35, item.getDeliveryDate(), dateStyle);
            setIntegerOrBlankCell(row, 36, item.getKpi06(), kpiStyle);
            setStringCell(row, 37, item.getInvoiceDate(), dateStyle);
            setStringCell(row, 38, item.getCurrentStatus(), leftStyle);
            setIntegerOrBlankCell(row, 39, item.getKpi07(), kpiStyle);

            lastDataRowIndex = currentRow;
            currentRow++;
        }

        // Enable AutoFilter on KPI data table
        sheet.setAutoFilter(new CellRangeAddress(headerRowIndex, lastDataRowIndex, 0, KPI_HEADERS.length - 1));

        // Totals row
        if (data.getKpiTotals() != null) {
            Row totalsRow = sheet.createRow(currentRow);
            totalsRow.setHeightInPoints(TOTALS_ROW_HEIGHT);
            for (int c = 0; c < KPI_HEADERS.length; c++) {
                Cell cell = totalsRow.createCell(c);
                cell.setCellStyle(styles.getTotalsBlankStyle());
            }

            KpiGeneralImportReportInput.KpiTotals totals = data.getKpiTotals();
            setStringCell(totalsRow, 4, defaultIfBlank(totals.getLabel(), DEFAULT_TOTALS_LABEL), styles.getTotalsLabelStyle());
            setDoubleOrBlankCell(totalsRow, 25, totals.getKpi01(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 27, totals.getKpi02(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 29, totals.getKpi03(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 32, totals.getKpi04(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 34, totals.getKpi05(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 36, totals.getKpi06(), styles.getTotalsDecimalStyle());
            setDoubleOrBlankCell(totalsRow, 39, totals.getKpi07(), styles.getTotalsDecimalStyle());
            currentRow++;
        }

        // Clean structured Legend Card below totals
        Row spacerBeforeLegend = sheet.createRow(currentRow++);
        spacerBeforeLegend.setHeightInPoints(SPACER_ROW_HEIGHT);

        Row legendHeaderRow = sheet.createRow(currentRow++);
        legendHeaderRow.setHeightInPoints(22f);
        setMergedStyledCell(sheet, legendHeaderRow, 0, 8, "LEYENDA DE INDICADORES", styles.getLegendHeaderStyle());

        for (KpiGeneralImportReportInput.KpiLegend legend : legends) {
            Row legendRow = sheet.createRow(currentRow++);
            legendRow.setHeightInPoints(CARD_ROW_HEIGHT);
            setMergedStyledCell(sheet, legendRow, 0, 1, safeString(legend.getCode()), styles.getLegendCodeStyle());
            setMergedStyledCell(sheet, legendRow, 2, 8, safeString(legend.getDescription()), styles.getLegendDescriptionStyle());
        }
    }

    private void buildSummarySheet(
            SXSSFWorkbook workbook,
            KpiGeneralImportReportInput data,
            List<KpiGeneralImportReportInput.KpiLegend> legends,
            KpiGeneralImportStyle styles
    ) {
        Sheet sheet = workbook.createSheet("Resumen");
        sheet.setDisplayGridlines(false);
        applyColumnWidths(sheet, SUMMARY_COLUMN_WIDTHS);

        // Row 0: Main title spanning B1:N1
        Row mainTitleRow = sheet.createRow(0);
        mainTitleRow.setHeightInPoints(TITLE_ROW_HEIGHT);
        setMergedStyledCell(sheet, mainTitleRow, 1, 13, defaultIfBlank(data.getSummaryTitle(), DEFAULT_SUMMARY_TITLE), styles.getMainTitleStyle());

        Row spacerRow = sheet.createRow(1);
        spacerRow.setHeightInPoints(SPACER_ROW_HEIGHT);

        // Row 2: Section titles for the 3 parallel tables
        Row sectionTitleRow = sheet.createRow(2);
        sectionTitleRow.setHeightInPoints(SECTION_TITLE_ROW_HEIGHT);
        setMergedStyledCell(sheet, sectionTitleRow, 1, 4, "Cantidad de despachos por aduanas", styles.getSectionTitleStyle());
        setMergedStyledCell(sheet, sectionTitleRow, 7, 8, "Leyenda", styles.getSectionTitleStyle());
        setMergedStyledCell(sheet, sectionTitleRow, 10, 13, "Resumen de Indicadores", styles.getSectionTitleStyle());

        // Row 3: Table headers for the 3 parallel tables
        Row headerRow = sheet.createRow(3);
        headerRow.setHeightInPoints(SUMMARY_HEADER_ROW_HEIGHT);
        // Table 1 (B:E)
        setStringCell(headerRow, 1, "CÓDIGO", styles.getTableHeaderStyle());
        setStringCell(headerRow, 2, "ADUANA", styles.getTableHeaderStyle());
        setStringCell(headerRow, 3, "CANTIDAD", styles.getTableHeaderStyle());
        setStringCell(headerRow, 4, "PORCENTAJE", styles.getTableHeaderStyle());
        // Table 2 (H:I)
        setStringCell(headerRow, 7, "INDICADOR", styles.getTableHeaderStyle());
        setStringCell(headerRow, 8, "DESCRIPCIÓN", styles.getTableHeaderStyle());
        // Table 3 (K:N)
        setStringCell(headerRow, 10, "INDICADOR", styles.getTableHeaderStyle());
        setStringCell(headerRow, 11, "DÍAS ÚTILES", styles.getTableHeaderStyle());
        setStringCell(headerRow, 12, "DÍAS ACUMULADOS", styles.getTableHeaderStyle());
        setStringCell(headerRow, 13, "PORCENTAJE", styles.getTableHeaderStyle());

        List<KpiGeneralImportReportInput.CustomsDispatchRow> dispatches = safeList(data.getCustomsDispatches());
        List<KpiGeneralImportReportInput.KpiSummaryRow> summaryRows = safeList(data.getKpiSummaryRows());

        int table1Rows = dispatches.size() + (data.getCustomsDispatchTotal() != null ? 1 : 0);
        int table2Rows = legends.size();
        int table3Rows = summaryRows.size() + (data.getKpiSummaryTotal() != null ? 1 : 0);
        int maxRows = Math.max(table1Rows, Math.max(table2Rows, table3Rows));

        for (int i = 0; i < maxRows; i++) {
            Row row = sheet.createRow(4 + i);
            boolean tintRow = (i % 2 == 1);
            boolean isAnyTotalRow = (i == dispatches.size() && data.getCustomsDispatchTotal() != null)
                    || (i == summaryRows.size() && data.getKpiSummaryTotal() != null);
            row.setHeightInPoints(isAnyTotalRow ? TOTALS_ROW_HEIGHT : DATA_ROW_HEIGHT);

            CellStyle textStyle = tintRow ? styles.getSummaryTintTextStyle() : styles.getSummaryWhiteTextStyle();
            CellStyle centerStyle = tintRow ? styles.getSummaryTintCenterStyle() : styles.getSummaryWhiteCenterStyle();
            CellStyle intStyle = tintRow ? styles.getSummaryTintIntegerStyle() : styles.getSummaryWhiteIntegerStyle();
            CellStyle decimalStyle = tintRow ? styles.getSummaryTintDecimalStyle() : styles.getSummaryWhiteDecimalStyle();
            CellStyle percentStyle = tintRow ? styles.getSummaryTintPercentStyle() : styles.getSummaryWhitePercentStyle();

            // Table 1: Customs Dispatches (B:E)
            if (i < dispatches.size()) {
                KpiGeneralImportReportInput.CustomsDispatchRow dispatch = dispatches.get(i);
                setStringCell(row, 1, dispatch.getCode(), centerStyle);
                setStringCell(row, 2, dispatch.getCustomsName(), textStyle);
                setIntegerOrBlankCell(row, 3, dispatch.getQuantity(), intStyle);
                setDoubleOrBlankCell(row, 4, dispatch.getPercentage(), percentStyle);
            } else if (i == dispatches.size() && data.getCustomsDispatchTotal() != null) {
                KpiGeneralImportReportInput.CustomsDispatchTotal total = data.getCustomsDispatchTotal();
                setStringCell(row, 1, defaultIfBlank(total.getCode(), DEFAULT_DASH), styles.getTotalsCenterStyle());
                setStringCell(row, 2, defaultIfBlank(total.getLabel(), DEFAULT_DISPATCH_TOTAL_LABEL), styles.getTotalsTextLeftStyle());
                setIntegerOrBlankCell(row, 3, total.getQuantity(), styles.getTotalsIntegerStyle());
                setDoubleOrBlankCell(row, 4, total.getPercentage(), styles.getTotalsPercentStyle());
            }

            // Table 2: Legend (H:I)
            if (i < legends.size()) {
                KpiGeneralImportReportInput.KpiLegend legend = legends.get(i);
                setStringCell(row, 7, legend.getCode(), centerStyle);
                setStringCell(row, 8, legend.getDescription(), textStyle);
            }

            // Table 3: KPI Summary (K:N)
            if (i < summaryRows.size()) {
                KpiGeneralImportReportInput.KpiSummaryRow summary = summaryRows.get(i);
                setStringCell(row, 10, summary.getIndicator(), centerStyle);
                setDoubleOrBlankCell(row, 11, summary.getBusinessDays(), decimalStyle);
                setDoubleOrBlankCell(row, 12, summary.getAccumulatedDays(), decimalStyle);
                setDoubleOrBlankCell(row, 13, summary.getPercentage(), percentStyle);
            } else if (i == summaryRows.size() && data.getKpiSummaryTotal() != null) {
                KpiGeneralImportReportInput.KpiSummaryTotal total = data.getKpiSummaryTotal();
                setStringCell(row, 10, defaultIfBlank(total.getLabel(), DEFAULT_SUMMARY_TOTAL_LABEL), styles.getTotalsCenterStyle());
                setDoubleOrBlankCell(row, 11, total.getBusinessDays(), styles.getTotalsDecimalStyle());
                setStringCell(row, 12, defaultIfBlank(total.getAccumulatedDays(), DEFAULT_DASH), styles.getTotalsCenterStyle());
                setDoubleOrBlankCell(row, 13, total.getPercentage(), styles.getTotalsPercentStyle());
            }
        }
    }

    private void setMergedStyledCell(Sheet sheet, Row row, int firstCol, int lastCol, String value, CellStyle style) {
        Cell firstCell = row.createCell(firstCol);
        firstCell.setCellValue(safeString(value));
        firstCell.setCellStyle(style);
        for (int c = firstCol + 1; c <= lastCol; c++) {
            Cell filler = row.createCell(c);
            filler.setCellStyle(style);
        }
        if (lastCol > firstCol) {
            sheet.addMergedRegion(new CellRangeAddress(row.getRowNum(), row.getRowNum(), firstCol, lastCol));
        }
    }

    private void applyColumnWidths(Sheet sheet, int[] widths) {
        for (int c = 0; c < widths.length; c++) {
            sheet.setColumnWidth(c, widths[c]);
        }
    }

    private void setStringCell(Row row, int col, String value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(safeString(value));
        cell.setCellStyle(style);
    }

    private void setIntegerCell(Row row, int col, int value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private void setIntegerOrBlankCell(Row row, int col, Integer value, CellStyle style) {
        Cell cell = row.createCell(col);
        if (value != null) {
            cell.setCellValue(value);
        }
        cell.setCellStyle(style);
    }

    private void setDoubleOrBlankCell(Row row, int col, Double value, CellStyle style) {
        Cell cell = row.createCell(col);
        if (value != null && Double.isFinite(value)) {
            cell.setCellValue(value);
        }
        cell.setCellStyle(style);
    }

    private List<KpiGeneralImportReportInput.KpiLegend> resolveLegends(List<KpiGeneralImportReportInput.KpiLegend> legends) {
        List<KpiGeneralImportReportInput.KpiLegend> cleaned = safeList(legends);
        return cleaned.isEmpty() ? DEFAULT_LEGENDS : cleaned;
    }

    private <T> List<T> safeList(List<T> list) {
        if (list == null || list.isEmpty()) {
            return Collections.emptyList();
        }
        return list.stream().filter(Objects::nonNull).toList();
    }

    private String safeString(String value) {
        if (value == null) {
            return "";
        }
        return value.length() > EXCEL_MAX_CELL_CHARS
                ? value.substring(0, EXCEL_MAX_CELL_CHARS)
                : value;
    }

    private String defaultIfBlank(String value, String defaultValue) {
        return (value == null || value.isBlank()) ? defaultValue : value;
    }

}
