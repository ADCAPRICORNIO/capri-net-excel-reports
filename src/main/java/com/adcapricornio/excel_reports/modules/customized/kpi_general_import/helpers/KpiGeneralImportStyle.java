package com.adcapricornio.excel_reports.modules.customized.kpi_general_import.helpers;

import lombok.Getter;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.extensions.XSSFCellBorder;

@Getter
public class KpiGeneralImportStyle {

    private static final String COLOR_BRAND_PRIMARY = "#074390";
    private static final String COLOR_BRAND_SOFT_TINT = "#EAF1FA";
    private static final String COLOR_ZEBRA_SURFACE = "#F7F9FC";
    private static final String COLOR_WHITE = "#FFFFFF";
    private static final String COLOR_TEXT_PRIMARY = "#0F172A";
    private static final String COLOR_TEXT_SECONDARY = "#475569";
    private static final String COLOR_BORDER_SOFT = "#D8E1EC";

    private static final String FONT_FAMILY = "Calibri";

    private final CellStyle mainTitleStyle;
    private final CellStyle sectionTitleStyle;
    private final CellStyle filterKeyStyle;
    private final CellStyle filterTextValueStyle;
    private final CellStyle filterDateValueStyle;

    private final CellStyle tableHeaderWrappedStyle;
    private final CellStyle tableHeaderStyle;

    private final CellStyle zebraTintLeftWrappedStyle;
    private final CellStyle zebraWhiteLeftWrappedStyle;
    private final CellStyle zebraTintCenterWrappedStyle;
    private final CellStyle zebraWhiteCenterWrappedStyle;
    private final CellStyle zebraTintDateWrappedStyle;
    private final CellStyle zebraWhiteDateWrappedStyle;
    private final CellStyle zebraTintIntegerWrappedStyle;
    private final CellStyle zebraWhiteIntegerWrappedStyle;
    private final CellStyle zebraTintKpiIntegerStyle;
    private final CellStyle zebraWhiteKpiIntegerStyle;

    private final CellStyle summaryTintTextStyle;
    private final CellStyle summaryWhiteTextStyle;
    private final CellStyle summaryTintCenterStyle;
    private final CellStyle summaryWhiteCenterStyle;
    private final CellStyle summaryTintIntegerStyle;
    private final CellStyle summaryWhiteIntegerStyle;
    private final CellStyle summaryTintDecimalStyle;
    private final CellStyle summaryWhiteDecimalStyle;
    private final CellStyle summaryTintPercentStyle;
    private final CellStyle summaryWhitePercentStyle;

    private final CellStyle totalsLabelStyle;
    private final CellStyle totalsTextLeftStyle;
    private final CellStyle totalsCenterStyle;
    private final CellStyle totalsIntegerStyle;
    private final CellStyle totalsDecimalStyle;
    private final CellStyle totalsPercentStyle;
    private final CellStyle totalsBlankStyle;

    private final CellStyle legendHeaderStyle;
    private final CellStyle legendCodeStyle;
    private final CellStyle legendDescriptionStyle;

    public KpiGeneralImportStyle(SXSSFWorkbook workbook) {
        XSSFWorkbook xssfWorkbook = workbook.getXSSFWorkbook();
        DataFormat format = xssfWorkbook.createDataFormat();

        short textFmt = format.getFormat("@");
        short dateFmt = format.getFormat("dd/mm/yyyy");
        short integerFmt = format.getFormat("#,##0");
        short decimalFmt = format.getFormat("#,##0.00");
        short percentFmt = format.getFormat("#,##0.00\"%\"");

        XSSFColor brandColor = createRgbColor(COLOR_BRAND_PRIMARY);
        XSSFColor softBorderColor = createRgbColor(COLOR_BORDER_SOFT);

        XSSFFont titleFont = createFont(xssfWorkbook, (short) 16, true, COLOR_TEXT_PRIMARY);
        XSSFFont sectionTitleFont = createFont(xssfWorkbook, (short) 11, true, COLOR_BRAND_PRIMARY);
        XSSFFont headerFont = createFont(xssfWorkbook, (short) 10, true, COLOR_WHITE);
        XSSFFont bodyFont = createFont(xssfWorkbook, (short) 10, false, COLOR_TEXT_PRIMARY);
        XSSFFont secondaryFont = createFont(xssfWorkbook, (short) 10, false, COLOR_TEXT_SECONDARY);
        XSSFFont secondaryBoldFont = createFont(xssfWorkbook, (short) 10, true, COLOR_TEXT_SECONDARY);
        XSSFFont brandBoldFont = createFont(xssfWorkbook, (short) 10, true, COLOR_BRAND_PRIMARY);
        XSSFFont legendHeaderFont = createFont(xssfWorkbook, (short) 9, true, COLOR_BRAND_PRIMARY);
        XSSFFont legendCodeFont = createFont(xssfWorkbook, (short) 9, true, COLOR_BRAND_PRIMARY);
        XSSFFont legendDescFont = createFont(xssfWorkbook, (short) 9, false, COLOR_TEXT_SECONDARY);

        // Titles with crisp brand underline
        this.mainTitleStyle = createTitleStyle(xssfWorkbook, titleFont, BorderStyle.MEDIUM, brandColor, HorizontalAlignment.LEFT);
        this.sectionTitleStyle = createTitleStyle(xssfWorkbook, sectionTitleFont, BorderStyle.THIN, brandColor, HorizontalAlignment.LEFT);

        // Filter card styles
        this.filterKeyStyle = createCardCellStyle(xssfWorkbook, secondaryBoldFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, textFmt);
        this.filterTextValueStyle = createCardCellStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, textFmt);
        this.filterDateValueStyle = createCardCellStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, dateFmt);

        // Table headers
        this.tableHeaderWrappedStyle = createHeaderStyle(xssfWorkbook, headerFont, true);
        this.tableHeaderStyle = createHeaderStyle(xssfWorkbook, headerFont, false);

        // KPI table zebra styles
        this.zebraTintLeftWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, true, textFmt);
        this.zebraWhiteLeftWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.LEFT, true, textFmt);
        this.zebraTintCenterWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.CENTER, true, textFmt);
        this.zebraWhiteCenterWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.CENTER, true, textFmt);
        this.zebraTintDateWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.CENTER, true, dateFmt);
        this.zebraWhiteDateWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.CENTER, true, dateFmt);
        this.zebraTintIntegerWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.RIGHT, true, integerFmt);
        this.zebraWhiteIntegerWrappedStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.RIGHT, true, integerFmt);
        this.zebraTintKpiIntegerStyle = createDataStyle(xssfWorkbook, brandBoldFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.RIGHT, false, integerFmt);
        this.zebraWhiteKpiIntegerStyle = createDataStyle(xssfWorkbook, brandBoldFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.RIGHT, false, integerFmt);

        // Summary tables zebra styles
        this.summaryTintTextStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, false, textFmt);
        this.summaryWhiteTextStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.LEFT, false, textFmt);
        this.summaryTintCenterStyle = createDataStyle(xssfWorkbook, secondaryBoldFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.CENTER, false, textFmt);
        this.summaryWhiteCenterStyle = createDataStyle(xssfWorkbook, secondaryBoldFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.CENTER, false, textFmt);
        this.summaryTintIntegerStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.RIGHT, false, integerFmt);
        this.summaryWhiteIntegerStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.RIGHT, false, integerFmt);
        this.summaryTintDecimalStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.RIGHT, false, decimalFmt);
        this.summaryWhiteDecimalStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.RIGHT, false, decimalFmt);
        this.summaryTintPercentStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.RIGHT, false, percentFmt);
        this.summaryWhitePercentStyle = createDataStyle(xssfWorkbook, bodyFont, COLOR_WHITE, softBorderColor, HorizontalAlignment.RIGHT, false, percentFmt);

        // Totals styles (soft brand tint + brand bold text + crisp top/bottom brand borders)
        this.totalsLabelStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.CENTER, textFmt);
        this.totalsTextLeftStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.LEFT, textFmt);
        this.totalsCenterStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.CENTER, textFmt);
        this.totalsIntegerStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.RIGHT, integerFmt);
        this.totalsDecimalStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.RIGHT, decimalFmt);
        this.totalsPercentStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.RIGHT, percentFmt);
        this.totalsBlankStyle = createTotalsStyle(xssfWorkbook, brandBoldFont, brandColor, HorizontalAlignment.RIGHT, (short) 0);

        // Legend card styles
        this.legendHeaderStyle = createLegendHeaderStyle(xssfWorkbook, legendHeaderFont, brandColor);
        this.legendCodeStyle = createCardCellStyle(xssfWorkbook, legendCodeFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, textFmt);
        this.legendDescriptionStyle = createCardCellStyle(xssfWorkbook, legendDescFont, COLOR_ZEBRA_SURFACE, softBorderColor, HorizontalAlignment.LEFT, textFmt);
    }

    private XSSFFont createFont(XSSFWorkbook workbook, short sizePt, boolean bold, String hexColor) {
        XSSFFont font = workbook.createFont();
        font.setFontName(FONT_FAMILY);
        font.setFontHeightInPoints(sizePt);
        font.setBold(bold);
        font.setColor(createRgbColor(hexColor));
        return font;
    }

    private XSSFCellStyle createTitleStyle(
            XSSFWorkbook workbook,
            XSSFFont font,
            BorderStyle bottomBorder,
            XSSFColor borderColor,
            HorizontalAlignment hAlign
    ) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(hAlign);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setBorderBottom(bottomBorder);
        style.setBorderColor(XSSFCellBorder.BorderSide.BOTTOM, borderColor);
        return style;
    }

    private XSSFCellStyle createCardCellStyle(
            XSSFWorkbook workbook,
            XSSFFont font,
            String bgHex,
            XSSFColor borderColor,
            HorizontalAlignment hAlign,
            short dataFormat
    ) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(hAlign);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setFillForegroundColor(createRgbColor(bgHex));
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderColor(XSSFCellBorder.BorderSide.BOTTOM, borderColor);
        if (dataFormat != 0) {
            style.setDataFormat(dataFormat);
        }
        return style;
    }

    private XSSFCellStyle createHeaderStyle(XSSFWorkbook workbook, XSSFFont font, boolean wrapText) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setWrapText(wrapText);
        style.setFillForegroundColor(createRgbColor(COLOR_BRAND_PRIMARY));
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        return style;
    }

    private XSSFCellStyle createDataStyle(
            XSSFWorkbook workbook,
            XSSFFont font,
            String bgHex,
            XSSFColor borderColor,
            HorizontalAlignment hAlign,
            boolean wrapText,
            short dataFormat
    ) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(hAlign);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setWrapText(wrapText);
        style.setFillForegroundColor(createRgbColor(bgHex));
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderColor(XSSFCellBorder.BorderSide.BOTTOM, borderColor);
        if (dataFormat != 0) {
            style.setDataFormat(dataFormat);
        }
        return style;
    }

    private XSSFCellStyle createTotalsStyle(
            XSSFWorkbook workbook,
            XSSFFont font,
            XSSFColor borderColor,
            HorizontalAlignment hAlign,
            short dataFormat
    ) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(hAlign);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setFillForegroundColor(createRgbColor(COLOR_BRAND_SOFT_TINT));
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setBorderTop(BorderStyle.MEDIUM);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderColor(XSSFCellBorder.BorderSide.TOP, borderColor);
        style.setBorderColor(XSSFCellBorder.BorderSide.BOTTOM, borderColor);
        if (dataFormat != 0) {
            style.setDataFormat(dataFormat);
        }
        return style;
    }

    private XSSFCellStyle createLegendHeaderStyle(XSSFWorkbook workbook, XSSFFont font, XSSFColor borderColor) {
        XSSFCellStyle style = workbook.createCellStyle();
        style.setFont(font);
        style.setAlignment(HorizontalAlignment.LEFT);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        style.setFillForegroundColor(createRgbColor(COLOR_BRAND_SOFT_TINT));
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderColor(XSSFCellBorder.BorderSide.BOTTOM, borderColor);
        return style;
    }

    private XSSFColor createRgbColor(String hex) {
        String clean = hex.replace("#", "");
        byte[] rgb = new byte[]{
                (byte) Integer.parseInt(clean.substring(0, 2), 16),
                (byte) Integer.parseInt(clean.substring(2, 4), 16),
                (byte) Integer.parseInt(clean.substring(4, 6), 16)
        };
        return new XSSFColor(rgb, null);
    }

}
