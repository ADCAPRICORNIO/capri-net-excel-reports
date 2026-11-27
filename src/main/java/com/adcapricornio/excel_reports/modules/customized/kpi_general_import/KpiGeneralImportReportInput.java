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
        private String tallyDate;
        private String customs;
        private String regimen;
        private String year;
        private String orderNumber;
        private String reference;
        private String merchandise;
        private String dispatchType;
        private String cargoType;
        private String container;
        private String vessel;
        private String arrivalDate;
        private String dischargeEndDate;
        private String flyerDate;
        private String previousDate;
        private String senasaDate;
        private String inspectionDate;
        private String maxStorageDate;
        private String demurrageLimitDate;
        private String regularizationDate;
        private Integer seriesQuantity;
        private String warehouse;
        private String completeDocumentDate;
        private String damNumber;
        private Integer kpi01;
        private String numberingDate;
        private Integer kpi02;
        private String cancellationDate;
        private Integer kpi03;
        private String channel;
        private String releaseDate;
        private Integer kpi04;
        private String withdrawalDate;
        private Integer kpi05;
        private String deliveryDate;
        private Integer kpi06;
        private String invoiceDate;
        private String currentStatus;
        private Integer kpi07;
    }

    @Getter
    @Setter
    @Builder
    @NoArgsConstructor
    @AllArgsConstructor
    public static class KpiTotals {
        private String label;
        private Double kpi01;
        private Double kpi02;
        private Double kpi03;
        private Double kpi04;
        private Double kpi05;
        private Double kpi06;
        private Double kpi07;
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
        private String code;
        private String customsName;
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
        private String indicator;
        private Double businessDays;
        private Double accumulatedDays;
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
        private String accumulatedDays;
        private Double percentage;
    }

}
