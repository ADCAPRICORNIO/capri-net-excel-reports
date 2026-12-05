package com.adcapricornio.excel_reports.modules.customized.kpi_general_import;

import lombok.AllArgsConstructor;
import lombok.Builder;
import lombok.Getter;
import lombok.NoArgsConstructor;
import lombok.Setter;

import java.util.List;

@Getter
@Setter
@Builder
@NoArgsConstructor
@AllArgsConstructor
public class KpiGeneralImportReportInput {

    private String filename;
    private String title;
    private String summaryTitle;
    private String creationDate;
    private List<Filter> filters;
    private List<KpiRow> kpiRows;
    private KpiTotals kpiTotals;
    private List<KpiLegend> kpiLegends;
    private List<CustomsDispatchRow> customsDispatches;
    private CustomsDispatchTotal customsDispatchTotal;
    private List<KpiSummaryRow> kpiSummaryRows;
    private KpiSummaryTotal kpiSummaryTotal;

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class Filter {
        private String key;
        private String value;
        private boolean dateValue;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiRow {
        private Integer item;
        private String customsCode;
        private String regimenCode;
        private String yearOrderCreation;
        private String orderNumber;
        private String reference;
        private String clientCode;
        private String merchandise;
        private String dispatchType;
        private String loadType;
        private String container;
        private String ship;
        private String arrivalDate;
        private String unloadingEndDate;
        private String tallyDate;
        private String dispatchSlipDate;
        private String preInspectionDate;
        private String senasaDate;
        private String physicalInspectionDate;
        private String storageDeadline;
        private String overstayLimitDate;
        private String regularizationDate;
        private Integer seriesQuantity;
        private String warehouse;
        private String fullDocsDate;
        private String damNumberDef;
        private Integer kpi1;
        private String numberingDate;
        private Integer kpi2;
        private String cancellationDate;
        private Integer kpi3;
        private String channel;
        private String releaseDate;
        private Integer kpi4;
        private String withdrawalDate;
        private Integer kpi5;
        private String deliveryDate;
        private Integer kpi6;
        private String invoiceDate;
        private String incidence;
        private Integer kpi7;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiTotals {
        private String label;
        private Double kpi1;
        private Double kpi2;
        private Double kpi3;
        private Double kpi4;
        private Double kpi5;
        private Double kpi6;
        private Double kpi7;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiLegend {
        private String code;
        private String description;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class CustomsDispatchRow {
        private String customsCode;
        private String customs;
        private Integer quantity;
        private Double percentage;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class CustomsDispatchTotal {
        private String code;
        private String label;
        private Integer quantity;
        private Double percentage;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiSummaryRow {
        private String kpi;
        private Double businessDays;
        private Double accumulated;
        private Double percentage;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiSummaryTotal {
        private String label;
        private Double businessDays;
        private Double accumulated;
        private Double percentage;
    }

}
