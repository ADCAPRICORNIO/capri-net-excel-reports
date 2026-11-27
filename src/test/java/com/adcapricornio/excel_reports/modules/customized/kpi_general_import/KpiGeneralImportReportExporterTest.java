package com.adcapricornio.excel_reports.modules.customized.kpi_general_import;

import com.adcapricornio.excel_reports.common.exceptions.ExcelReportException;
import junit.framework.TestCase;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.Arrays;
import java.util.List;

public class KpiGeneralImportReportExporterTest extends TestCase {

    public void testBuildFullReportStructure() throws Exception {
        KpiGeneralImportReportInput input = KpiGeneralImportReportInput.builder()
                .filename("kpigeneralimportacion.xlsx")
                .creationDate("27/11/2026")
                .filters(List.of(
                        KpiGeneralImportReportInput.Filter.builder().key("Tipo de Busqueda").value("FECHA NUMERACIÓN").dateValue(false).build(),
                        KpiGeneralImportReportInput.Filter.builder().key("Fecha Inicio").value("01/11/2026").dateValue(true).build(),
                        KpiGeneralImportReportInput.Filter.builder().key("Fecha Fin").value("27/11/2026").dateValue(true).build(),
                        KpiGeneralImportReportInput.Filter.builder().key("Cliente").value("KIA IMPORT PERU SAC").dateValue(false).build()
                ))
                .kpiRows(List.of(
                        KpiGeneralImportReportInput.KpiRow.builder()
                                .customs("118")
                                .regimen("10")
                                .year("2026")
                                .orderNumber("28544")
                                .reference("G26080151")
                                .merchandise("REPUESTOS")
                                .dispatchType("Despacho Anticipado")
                                .cargoType("CONTENEDOR")
                                .container("1x40")
                                .vessel("RIO DE JANEIRO EXPRE")
                                .arrivalDate("08/11/2026")
                                .dischargeEndDate("10/11/2026")
                                .demurrageLimitDate("26/11/2026")
                                .regularizationDate("20/11/2026")
                                .seriesQuantity(40)
                                .warehouse("DP WORLD CALLAO S.R.L.")
                                .completeDocumentDate("06/11/2026")
                                .damNumber("118-2026-10-563446-01-7-00")
                                .kpi01(0)
                                .numberingDate("07/11/2026")
                                .kpi02(0)
                                .cancellationDate("07/11/2026")
                                .kpi03(0)
                                .channel("V")
                                .releaseDate("08/11/2026")
                                .kpi04(4)
                                .withdrawalDate("12/11/2026")
                                .kpi05(0)
                                .deliveryDate("12/11/2026")
                                .kpi06(0)
                                .invoiceDate("12/11/2026")
                                .kpi07(6)
                                .build(),
                        KpiGeneralImportReportInput.KpiRow.builder()
                                .customs("235")
                                .regimen("10")
                                .year("2026")
                                .orderNumber("28545")
                                .reference("G26080152")
                                .kpi01(1)
                                .kpi02(0)
                                .kpi03(2)
                                .kpi04(1)
                                .kpi05(-1)
                                .kpi06(0)
                                .kpi07(2)
                                .build()
                ))
                .kpiTotals(KpiGeneralImportReportInput.KpiTotals.builder()
                        .kpi01(0.10)
                        .kpi02(0.00)
                        .kpi03(1.70)
                        .kpi04(2.00)
                        .kpi05(-0.10)
                        .kpi06(0.00)
                        .kpi07(1.70)
                        .build())
                .customsDispatches(List.of(
                        KpiGeneralImportReportInput.CustomsDispatchRow.builder().code("235").customsName("AEREA").quantity(6).percentage(60.00).build(),
                        KpiGeneralImportReportInput.CustomsDispatchRow.builder().code("118").customsName("MARITIMA").quantity(4).percentage(40.00).build()
                ))
                .customsDispatchTotal(KpiGeneralImportReportInput.CustomsDispatchTotal.builder()
                        .quantity(10)
                        .percentage(100.00)
                        .build())
                .kpiSummaryRows(List.of(
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 01").businessDays(0.10).accumulatedDays(0.10).percentage(1.85).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 02").businessDays(0.00).accumulatedDays(0.10).percentage(0.00).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 03").businessDays(1.70).accumulatedDays(1.80).percentage(31.48).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 04").businessDays(2.00).accumulatedDays(3.80).percentage(37.04).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 05").businessDays(-0.10).accumulatedDays(3.70).percentage(0.00).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 06").businessDays(0.00).accumulatedDays(3.70).percentage(0.00).build(),
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 07").businessDays(1.70).accumulatedDays(5.40).percentage(31.48).build()
                ))
                .kpiSummaryTotal(KpiGeneralImportReportInput.KpiSummaryTotal.builder()
                        .businessDays(5.40)
                        .accumulatedDays("-")
                        .percentage(101.85)
                        .build())
                .build();

        ByteArrayOutputStream out = new ByteArrayOutputStream();
        new KpiGeneralImportReportExporter().build(input, out);

        try (XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
            assertEquals(2, wb.getNumberOfSheets());
            assertEquals("KPI", wb.getSheetName(0));
            assertEquals("Resumen", wb.getSheetName(1));

            // Validate KPI sheet executive design
            XSSFSheet kpi = wb.getSheetAt(0);
            assertFalse(kpi.isDisplayGridlines());
            assertEquals("Reporte de KPI General Importación", kpi.getRow(0).getCell(0).getStringCellValue());
            assertEquals("Tipo de Busqueda", kpi.getRow(2).getCell(0).getStringCellValue());
            assertEquals("FECHA NUMERACIÓN", kpi.getRow(2).getCell(3).getStringCellValue());
            assertEquals("Fecha de Creación", kpi.getRow(6).getCell(0).getStringCellValue());
            assertEquals("27/11/2026", kpi.getRow(6).getCell(3).getStringCellValue());

            Row headerRow = kpi.getRow(8);
            assertEquals(34.0f, headerRow.getHeightInPoints(), 0.1f);
            assertEquals("ITEM", headerRow.getCell(0).getStringCellValue());
            assertEquals("KPI 01", headerRow.getCell(25).getStringCellValue());
            assertEquals("KPI 07", headerRow.getCell(39).getStringCellValue());
            assertNotNull(kpi.getPaneInformation());
            assertEquals(9, kpi.getPaneInformation().getHorizontalSplitPosition());
            assertTrue(kpi.getCTWorksheet().isSetAutoFilter());

            // Detail rows (9 and 10)
            assertEquals(1.0, kpi.getRow(9).getCell(0).getNumericCellValue(), 0.001);
            assertEquals(4.0, kpi.getRow(9).getCell(32).getNumericCellValue(), 0.001);
            assertEquals(6.0, kpi.getRow(9).getCell(39).getNumericCellValue(), 0.001);
            assertEquals(2.0, kpi.getRow(10).getCell(0).getNumericCellValue(), 0.001);
            assertEquals(-1.0, kpi.getRow(10).getCell(34).getNumericCellValue(), 0.001);

            // Totals row (row 11)
            Row totalsRow = kpi.getRow(11);
            assertEquals("TOTALES", totalsRow.getCell(4).getStringCellValue());
            assertEquals(0.10, totalsRow.getCell(25).getNumericCellValue(), 0.001);
            assertEquals(-0.10, totalsRow.getCell(34).getNumericCellValue(), 0.001);
            assertEquals(1.70, totalsRow.getCell(39).getNumericCellValue(), 0.001);
            assertEquals("#,##0.00", totalsRow.getCell(25).getCellStyle().getDataFormatString());

            // Structured Legend Card below totals (row 13 header, rows 14..20 items)
            assertEquals("LEYENDA DE INDICADORES", kpi.getRow(13).getCell(0).getStringCellValue());
            assertEquals("KPI 01", kpi.getRow(14).getCell(0).getStringCellValue());
            assertEquals("Documento Completos vs Numeración", kpi.getRow(14).getCell(2).getStringCellValue());
            assertEquals("KPI 07", kpi.getRow(20).getCell(0).getStringCellValue());
            assertTrue(hasMergedRegion(kpi, "A14:I14"));

            // Validate Resumen sheet
            XSSFSheet summary = wb.getSheetAt(1);
            assertFalse(summary.isDisplayGridlines());
            assertEquals("Resumen de KPI General Importación", summary.getRow(0).getCell(1).getStringCellValue());
            assertEquals("Cantidad de despachos por aduanas", summary.getRow(2).getCell(1).getStringCellValue());
            assertEquals("Leyenda", summary.getRow(2).getCell(7).getStringCellValue());
            assertEquals("Resumen de Indicadores", summary.getRow(2).getCell(10).getStringCellValue());

            // Parallel table row 0 (index 4)
            Row r4 = summary.getRow(4);
            assertEquals("235", r4.getCell(1).getStringCellValue());
            assertEquals("AEREA", r4.getCell(2).getStringCellValue());
            assertEquals(6.0, r4.getCell(3).getNumericCellValue(), 0.001);
            assertEquals(60.00, r4.getCell(4).getNumericCellValue(), 0.001);
            assertEquals("#,##0.00\"%\"", r4.getCell(4).getCellStyle().getDataFormatString());
            assertEquals("KPI 01", r4.getCell(7).getStringCellValue());
            assertEquals("KPI 01", r4.getCell(10).getStringCellValue());
            assertEquals(0.10, r4.getCell(11).getNumericCellValue(), 0.001);

            // Table 1 total row (index 6) alongside Table 2 & 3 data
            Row r6 = summary.getRow(6);
            assertEquals("-", r6.getCell(1).getStringCellValue());
            assertEquals("TOTAL OPERACIONES", r6.getCell(2).getStringCellValue());
            assertEquals(10.0, r6.getCell(3).getNumericCellValue(), 0.001);
            assertEquals("KPI 03", r6.getCell(7).getStringCellValue());
            assertEquals("KPI 03", r6.getCell(10).getStringCellValue());

            // Table 3 total row (index 11) where Table 1 & 2 already ended
            Row r11 = summary.getRow(11);
            assertNull(r11.getCell(1));
            assertNull(r11.getCell(7));
            assertEquals("TOTAL", r11.getCell(10).getStringCellValue());
            assertEquals(5.40, r11.getCell(11).getNumericCellValue(), 0.001);
            assertEquals(CellType.STRING, r11.getCell(12).getCellType());
            assertEquals("-", r11.getCell(12).getStringCellValue());
            assertEquals(101.85, r11.getCell(13).getNumericCellValue(), 0.001);
        }
    }

    public void testBuildWithMinimalEmptyInput() throws Exception {
        KpiGeneralImportReportInput input = new KpiGeneralImportReportInput();
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        new KpiGeneralImportReportExporter().build(input, out);

        try (XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
            assertEquals(2, wb.getNumberOfSheets());
            assertEquals("Reporte de KPI General Importación", wb.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
            assertEquals("KPI 01", wb.getSheetAt(1).getRow(4).getCell(7).getStringCellValue());
        }
    }

    public void testBuildNullInputThrowsException() {
        try {
            new KpiGeneralImportReportExporter().build(null, new ByteArrayOutputStream());
            fail("Expected ExcelReportException for null input");
        } catch (ExcelReportException expected) {
            assertNotNull(expected.getMessage());
        }
    }

    public void testBuildNullOutputStreamThrowsException() {
        try {
            new KpiGeneralImportReportExporter().build(new KpiGeneralImportReportInput(), null);
            fail("Expected ExcelReportException for null outputStream");
        } catch (ExcelReportException expected) {
            assertNotNull(expected.getMessage());
        }
    }

    public void testBuildHandlesNullListElementsLongTextAndNonFiniteDoubles() throws Exception {
        String oversizedText = "X".repeat(35_000);
        KpiGeneralImportReportInput input = KpiGeneralImportReportInput.builder()
                .filters(Arrays.asList(
                        null,
                        KpiGeneralImportReportInput.Filter.builder().key("Cliente").value(oversizedText).build()
                ))
                .kpiRows(Arrays.asList(
                        null,
                        KpiGeneralImportReportInput.KpiRow.builder().reference(oversizedText).kpi01(2).build()
                ))
                .kpiTotals(KpiGeneralImportReportInput.KpiTotals.builder()
                        .kpi01(Double.NaN)
                        .kpi02(Double.POSITIVE_INFINITY)
                        .kpi03(1.50)
                        .build())
                .kpiLegends(Arrays.asList(null, null))
                .customsDispatches(Arrays.asList(
                        null,
                        KpiGeneralImportReportInput.CustomsDispatchRow.builder().code("118").customsName("MARITIMA").quantity(1).percentage(Double.NaN).build()
                ))
                .kpiSummaryRows(Arrays.asList(
                        null,
                        KpiGeneralImportReportInput.KpiSummaryRow.builder().indicator("KPI 01").businessDays(Double.NEGATIVE_INFINITY).accumulatedDays(1.0).percentage(100.0).build()
                ))
                .build();

        ByteArrayOutputStream out = new ByteArrayOutputStream();
        new KpiGeneralImportReportExporter().build(input, out);

        try (XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
            XSSFSheet kpi = wb.getSheetAt(0);
            assertEquals(32_767, kpi.getRow(2).getCell(3).getStringCellValue().length());
            assertEquals(32_767, kpi.getRow(6).getCell(6).getStringCellValue().length());

            // Row 7 is totals: NaN and Infinity left blank, finite value written
            assertEquals(CellType.BLANK, kpi.getRow(7).getCell(25).getCellType());
            assertEquals(CellType.BLANK, kpi.getRow(7).getCell(27).getCellType());
            assertEquals(1.50, kpi.getRow(7).getCell(29).getNumericCellValue(), 0.001);

            // All-null legends falls back to defaults
            assertEquals("KPI 01", kpi.getRow(10).getCell(0).getStringCellValue());

            XSSFSheet summary = wb.getSheetAt(1);
            assertEquals(CellType.BLANK, summary.getRow(4).getCell(4).getCellType());
            assertEquals(CellType.BLANK, summary.getRow(4).getCell(11).getCellType());
            assertEquals(1.0, summary.getRow(4).getCell(12).getNumericCellValue(), 0.001);
        }
    }

    private boolean hasMergedRegion(Sheet sheet, String ref) {
        for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
            CellRangeAddress region = sheet.getMergedRegion(i);
            if (region.formatAsString().equals(ref)) {
                return true;
            }
        }
        return false;
    }

}
