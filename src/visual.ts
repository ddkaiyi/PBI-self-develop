/*
* Power BI Visual CLI
*
* Copyright (c) Microsoft Corporation
* All rights reserved.
* MIT License
*
* Permission is hereby granted, free of charge, to any person obtaining a copy
* of this software and associated documentation files (the ""Software""), to deal
* in the Software without restriction, including without limitation the rights
* to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
* copies of the Software, and to permit persons to whom the Software is
* furnished to do so, subject to the following conditions:
*
* The above copyright notice and this permission notice shall be included in
* all copies or substantial portions of the Software.
*
* THE SOFTWARE IS PROVIDED *AS IS*, WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
* IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
* FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
* AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
* LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
* OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
* THE SOFTWARE.
*/
"use strict";

import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import * as d3 from "d3";
import "./../style/visual.less";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
import DataView = powerbi.DataView;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;

import { VisualFormattingSettingsModel } from "./settings";

interface ChartDataPoint {
Brand: string;
Year_Month: string;
sales: number;
trans: number;
}

interface BarData {
key: string;
month: string;
brand: string;
type: 'sales' | 'trans';
value: number;
x: number;
y: number;
width: number;
height: number;
color: string;
opacity: number;
percentage: string;
identity?: powerbi.visuals.ISelectionId;
}

export class Visual implements IVisual {
private target: HTMLElement;
private svg: d3.Selection<SVGSVGElement, unknown, null, undefined>;
private g: d3.Selection<SVGGElement, unknown, null, undefined>;
private tooltip: d3.Selection<HTMLDivElement, unknown, null, undefined>;
private formattingSettings: VisualFormattingSettingsModel;
private formattingSettingsService: FormattingSettingsService;
private host: IVisualHost;

// Chart elements
private xAxisGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private yLeftAxisGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private yRightAxisGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private barsGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private labelsGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private linesGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private dotsGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private legendGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private rateLabelsGroup: d3.Selection<SVGGElement, unknown, null, undefined>;
private landingGroup: d3.Selection<SVGGElement, unknown, null, undefined>;

// Get color from formatting settings
private getColorMap(): { [brand: string]: string } {
return {
'Biotherm': this.formattingSettings.brandColorsCard.biothermColor.value.value || '#2649B2',
"Kiehl's": this.formattingSettings.brandColorsCard.kiehlsColor.value.value || '#4A74F3',
'Lancome': this.formattingSettings.brandColorsCard.lancomeColor.value.value || '#8E7DE3',
'Urban Decay': this.formattingSettings.brandColorsCard.urbanDecayColor.value.value || '#9D5CE6',
'Valentino': this.formattingSettings.brandColorsCard.valentinoColor.value.value || '#D4D9F0',
'LUXE Total': this.formattingSettings.brandColorsCard.luxeTotalColor.value.value || '#6C8BE0'
};
}

private margin = { top: 80, right: 120, bottom: 80, left: 80 }; // Increased top margin to move chart down
private chartSize = { width: 0, height: 0, fullWidth: 0, fullHeight: 0 };

constructor(options: VisualConstructorOptions) {
console.log('Visual constructor', options);
this.formattingSettingsService = new FormattingSettingsService();
this.host = options.host;
this.target = options.element;

// Create SVG container
this.svg = d3.select(this.target)
.append("svg")
.attr("class", "chart-svg");

// Create main group
this.g = this.svg.append("g");

// Create chart element groups
this.xAxisGroup = this.g.append("g").attr("class", "x-axis axis");
this.yLeftAxisGroup = this.g.append("g").attr("class", "y-left-axis axis");
this.yRightAxisGroup = this.g.append("g").attr("class", "y-right-axis axis");
this.barsGroup = this.g.append("g").attr("class", "bars-group");
this.labelsGroup = this.g.append("g").attr("class", "labels-group");
this.linesGroup = this.g.append("g").attr("class", "lines-group");
this.dotsGroup = this.g.append("g").attr("class", "dots-group");
this.legendGroup = this.svg.append("g");

// Create tooltip
this.tooltip = d3.select(this.target)
.append("div")
.attr("class", "tooltip")
.style("position", "absolute")
.style("background-color", "rgba(0, 0, 0, 0.8)")
.style("color", "white")
.style("padding", "10px")
.style("border-radius", "5px")
.style("pointer-events", "none")
.style("font-size", "12px")
.style("opacity", 0)
.style("z-index", "1000");

// Create rate labels group
this.rateLabelsGroup = this.g.append("g").attr("class", "rate-labels");

// Create landing placeholder (shown when no data)
this.landingGroup = this.svg.append("g").attr("class", "landing-group");
const landingRect = this.landingGroup.append("rect")
    .attr("fill", "#f0f0f0")
    .attr("stroke", "#ccc")
    .attr("stroke-width", 1)
    .attr("rx", 4);
const landingText = this.landingGroup.append("text")
    .attr("class", "landing-text")
    .attr("text-anchor", "middle")
    .attr("dominant-baseline", "middle")
    .attr("fill", "#666")
    .style("font-size", "14px")
    .text("请将 Brand、Year Month、Sales、Transactions 拖入字段");
this.landingGroup.style("pointer-events", "none");

// Create rate labels (Sales and Trans)
const salesLabelGroup = this.rateLabelsGroup.append("g");
salesLabelGroup.append("rect")
.attr("class", "rate-label-bg")
.attr("x", 0).attr("y", -10) // Start from x=0 for easier centering
.attr("width", 60).attr("height", 20)
.attr("fill", "#B55CE6");
salesLabelGroup.append("text")
.attr("class", "rate-label sales-label")
.attr("x", 2) // Start from left edge of rectangle with small padding
.attr("text-anchor", "start") // Align text to start (left)
.attr("dominant-baseline", "middle")
.text("Sales");

const transLabelGroup = this.rateLabelsGroup.append("g")
.attr("transform", "translate(10, 0)");
transLabelGroup.append("rect")
.attr("class", "rate-label-bg")
.attr("x", 0).attr("y", -10) // Start from x=0 for easier centering
.attr("width", 80).attr("height", 20)//是这里设置
.attr("fill", "#FF6B9D");
transLabelGroup.append("text")
.attr("class", "rate-label trans-label")
.attr("x", 2) // Start from left edge of rectangle with small padding
.attr("text-anchor", "start") // Align text to start (left)
.attr("dominant-baseline", "middle")
.text("Trans");

}

public update(options: VisualUpdateOptions) {
    const dataView = options.dataViews && options.dataViews[0];
    if (dataView) {
        this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(VisualFormattingSettingsModel, dataView);
    } else {
        this.formattingSettings = new VisualFormattingSettingsModel();
    }

    console.log('Visual update', options);

    // Update chart size based on viewport (always, so we have valid dimensions)
    this.updateChartSize(options.viewport);

    if (dataView) {
        this.hideLanding();
        this.renderChart(dataView);
    } else {
        this.showLanding();
    }
}

private updateChartSize(viewport: powerbi.IViewport) {
// 下坐标轴与底边距离：由格式窗格「下坐标轴与底边距离」固定，用于参与计算图表高度
const bottomGap = this.formattingSettings?.chartSettingsCard?.bottomAxisMargin?.value ?? 80;
this.margin.bottom = Math.max(20, Math.min(200, bottomGap));

// 宽度：跟随容器，最大1400
const containerWidth = viewport.width;
const fullWidth = Math.min(containerWidth, 1400);

// 高度：始终跟随容器高度；仅设最小 280（过小难读）与最大 820，往上拉时矩形图会继续缩小而非固定
const availableHeight = viewport.height;
const fullHeight = Math.max(280, Math.min(availableHeight, 820));

this.chartSize = {
width: fullWidth - this.margin.left - this.margin.right,
height: fullHeight - this.margin.top - this.margin.bottom,
fullWidth: fullWidth,
fullHeight: fullHeight
};

this.svg
.attr("viewBox", `0 0 ${fullWidth} ${fullHeight}`)
.attr("preserveAspectRatio", "xMidYMid meet")
.attr("width", fullWidth)
.attr("height", fullHeight);

this.g.attr("transform", `translate(${this.margin.left},${this.margin.top})`);

this.xAxisGroup.attr("transform", `translate(0,${this.chartSize.height})`);
this.yRightAxisGroup.attr("transform", `translate(${this.chartSize.width},0)`);
this.legendGroup.attr("transform", `translate(${this.margin.left}, 10)`);

// Position rate labels with left offset for rectangle width
const rateLabelX = this.margin.left + this.chartSize.width - 80; // Move left by approximately rectangle width
const rateLabelY = Math.max(20, this.margin.top - 10);
this.rateLabelsGroup.attr("transform", `translate(${rateLabelX}, -${rateLabelY})`);

// Update landing placeholder size/position
if (this.landingGroup) {
    const fw = this.chartSize.fullWidth ?? (this.chartSize.width + this.margin.left + this.margin.right);
    const fh = this.chartSize.fullHeight ?? (this.chartSize.height + this.margin.top + this.margin.bottom);
    this.landingGroup.select("rect")
        .attr("x", 20).attr("y", 20)
        .attr("width", Math.max(200, fw - 40))
        .attr("height", Math.max(80, fh - 40));
    this.landingGroup.select("text")
        .attr("x", fw / 2)
        .attr("y", fh / 2);
}
}

private showLanding() {
    this.clearChart();
    if (this.landingGroup) {
        this.landingGroup.style("display", null);
    }
}

private hideLanding() {
    if (this.landingGroup) {
        this.landingGroup.style("display", "none");
    }
}

private renderChart(dataView: DataView) {
if (!dataView || !dataView.categorical || !dataView.categorical.categories || !dataView.categorical.values) {
this.clearChart();
return;
}

const categoryColumn = dataView.categorical.categories[0]; // Brand
const monthColumn = dataView.categorical.categories[1]; // Year_Month
const measureColumns = dataView.categorical.values; // sales and trans

if (!categoryColumn || !monthColumn || measureColumns.length < 2) {
this.clearChart();
return;
}

// Get field display names（图例左侧标签用 Brand 字段名）
const leftAxisLabel = measureColumns[0].source.displayName || 'Sales';
const rightAxisLabel = measureColumns[1].source.displayName || 'Transactions';
const brandFieldName = categoryColumn.source?.displayName ?? '图例';

// Build selectionId per row for PBI Tooltip（General 面板 Tooltip 用 identities 取数）
const identityMap = new Map<string, powerbi.visuals.ISelectionId>();
const identityByMonth = new Map<string, powerbi.visuals.ISelectionId>();
if (this.host?.createSelectionIdBuilder) {
    const builder = this.host.createSelectionIdBuilder();
    const n = categoryColumn.values.length;
    for (let i = 0; i < n; i++) {
        const selId = builder.withCategory(categoryColumn as powerbi.DataViewCategoryColumn, i)
            .withCategory(monthColumn as powerbi.DataViewCategoryColumn, i)
            .createSelectionId();
        const brand = String(categoryColumn.values[i] ?? '');
        const month = String(monthColumn.values[i] ?? '');
        identityMap.set(`${brand}|${month}`, selId);
        identityByMonth.set(month, selId);
    }
}

// Convert Power BI data to chart data format
const rawData: ChartDataPoint[] = [];
const rowCount = categoryColumn.values.length;

for (let i = 0; i < rowCount; i++) {
rawData.push({
Brand: categoryColumn.values[i] as string,
Year_Month: monthColumn.values[i] as string,
sales: measureColumns[0].values[i] as number,
trans: measureColumns[1].values[i] as number
});
}

this.updateChart(rawData, leftAxisLabel, rightAxisLabel, brandFieldName, identityMap, identityByMonth);
}

private updateChart(
    filteredData: ChartDataPoint[],
    leftAxisLabel?: string,
    rightAxisLabel?: string,
    legendLabel?: string,
    tooltipIdentityMap?: Map<string, powerbi.visuals.ISelectionId>,
    tooltipIdentityByMonth?: Map<string, powerbi.visuals.ISelectionId>
) {
const duration = 750;
const { width, height } = this.chartSize;

if (filteredData.length === 0) {
this.clearChart();
return;
}

// Get unique brands and months
const activeBrands = [...new Set(filteredData.map(d => d.Brand))];
const months = [...new Set(filteredData.map(d => d.Year_Month))].sort();

// Group data by month
const dataByMonth = d3.group(filteredData, d => d.Year_Month);

// Calculate totals for each month
const totals = months.map(month => {
const monthData = dataByMonth.get(month) || [];
return {
month,
salesTotal: d3.sum(monthData, d => d.sales),
transTotal: d3.sum(monthData, d => d.trans)
};
});

// Create unified color scale for brands with more unique colors
const brandColors = [
'#2649B2', '#4A74F3', '#8E7DE3', '#9D5CE6', '#D4D9F0', '#6C8BE0', // Original brand colors
'#FF6B9D', '#B55CE6', '#FFA500', '#32CD32', '#FF6347', '#00CED1', // Additional colors
'#FFD700', '#FF69B4', '#87CEEB', '#DDA0DD', '#F0E68C', '#98FB98' // More colors for expansion
];
const brandColorScale = d3.scaleOrdinal(brandColors);

// Prepare line chart data
const transactionRateData = totals.map(t => ({
month: t.month,
sales: t.transTotal,
trans: t.transTotal * 0.85
}));

// Calculate scales
const maxValueBar = d3.max(totals, d => d.salesTotal) || 0;
const maxValueLine = d3.max(transactionRateData, d => Math.max(d.sales, d.trans)) || 0;

const x0 = d3.scaleBand().domain(months).range([0, width]).padding(0.2);
const x1 = d3.scaleBand().domain(['sales', 'trans']).range([0, x0.bandwidth()]).padding(0.1);
const yLeft = d3.scaleLinear().domain([0, maxValueBar * 1.1 || 1]).range([height, 0]);
const yRight = d3.scaleLinear().domain([0, maxValueLine * 1.2 || 1]).range([height, 0]);

// Update axes
this.xAxisGroup.transition().duration(duration).call(d3.axisBottom(x0));
this.yLeftAxisGroup.transition().duration(duration).call(d3.axisLeft(yLeft).tickFormat(d => d3.format(',')(d)));
this.yRightAxisGroup.transition().duration(duration).call(d3.axisRight(yRight).tickFormat(d => d3.format(',')(d)));

// 坐标轴刻度数字大小：使用格式窗格 axisTickFontSize 设置（左、右、下三条轴）
const axisTickSize = this.formattingSettings.chartSettingsCard.axisTickFontSize.value ?? 10;
const axisTickFontSizePx = `${axisTickSize}px`;
this.xAxisGroup.selectAll('.tick text').style('font-size', axisTickFontSizePx);
this.yLeftAxisGroup.selectAll('.tick text').style('font-size', axisTickFontSizePx);
this.yRightAxisGroup.selectAll('.tick text').style('font-size', axisTickFontSizePx);

// Add axis labels（传入左右轴刻度最大值，用于按数字长度动态计算标题与轴的距离）
this.addAxisLabels(
    leftAxisLabel || 'Sales',
    rightAxisLabel || 'Transactions',
    yLeft.domain()[1],
    yRight.domain()[1]
);

// Update rate labels with actual field names
this.updateRateLabels(leftAxisLabel || 'Sales', rightAxisLabel || 'Transactions');

// Prepare bar data
const barData: BarData[] = [];
months.forEach(month => {
const monthData = dataByMonth.get(month);
if (!monthData) return;

const salesTotalForMonth = d3.sum(monthData, d => d.sales);
const transTotalForMonth = d3.sum(monthData, d => d.trans);

let salesCumValue = 0;
let transCumValue = 0;

activeBrands.forEach(brand => {
const brandData = monthData.find(d => d.Brand === brand);
if (!brandData) return;

// Sales bars (left axis)
const salesValue = brandData.sales;
const salesY0 = salesCumValue;
const salesY1 = salesCumValue + salesValue;
barData.push({
key: `${month}-${brand}-sales`,
month, brand, type: 'sales',
value: salesValue,
x: (x0(month) || 0) + (x1('sales') || 0),
y: yLeft(salesY1),
width: x1.bandwidth(),
height: yLeft(salesY0) - yLeft(salesY1),
color: brandColorScale(activeBrands.indexOf(brand).toString()),
opacity: 1,
percentage: salesTotalForMonth ? (salesValue / salesTotalForMonth * 100).toFixed(2) : '0.00',
identity: tooltipIdentityMap?.get(`${brand}|${month}`)
});
salesCumValue = salesY1;

// Trans bars (right axis)
const transValue = brandData.trans;
const transY0 = transCumValue;
const transY1 = transCumValue + transValue;
barData.push({
key: `${month}-${brand}-trans`,
month, brand, type: 'trans',
value: transValue,
x: (x0(month) || 0) + (x1('trans') || 0),
y: yRight(transY1),
width: x1.bandwidth(),
height: yRight(transY0) - yRight(transY1),
color: brandColorScale(activeBrands.indexOf(brand).toString()),
opacity: 0.85,
percentage: transTotalForMonth ? (transValue / transTotalForMonth * 100).toFixed(2) : '0.00',
identity: tooltipIdentityMap?.get(`${brand}|${month}`)
});
transCumValue = transY1;
});
});

// Render bars
const bars = this.barsGroup.selectAll('rect').data(barData, (d: any) => d.key);
bars.join(
enter => enter.append('rect')
.attr('x', (d: BarData) => d.x)
.attr('y', height)
.attr('width', (d: BarData) => d.width)
.attr('height', 0)
.attr('fill', (d: BarData) => d.color)
.attr('opacity', (d: BarData) => d.opacity)
.on('mouseover', (event: MouseEvent, d: BarData) => {
if (!this.formattingSettings.chartSettingsCard.showTooltips.value) return;
const sv = this.host?.tooltipService;
if (sv?.enabled?.()) {
    const items: powerbi.extensibility.VisualTooltipDataItem[] = [
        { displayName: d.brand, value: d.type === 'sales' ? d3.format(',')(d.value) : String(d.value) },
        { displayName: d.type === 'sales' ? 'Sales' : 'Trans', value: `${d.percentage}%` }
    ];
    sv.show({
        coordinates: [event.clientX, event.clientY],
        isTouchEvent: false,
        dataItems: items,
        identities: d.identity ? [d.identity] : []
    });
} else {
    this.tooltip.style('opacity', '1')
        .html(`<b>${d.brand} - ${d.type === 'sales' ? 'Sales' : 'Trans'}</b><br/>Value: ${d.type === 'sales' ? d3.format(',')(d.value) : d.value}<br/>Percentage: ${d.percentage}%`)
        .style('left', (event.pageX + 10) + 'px')
        .style('top', (event.pageY - 28) + 'px');
}
})
.on('mousemove', (event: MouseEvent, d: BarData) => {
if (this.formattingSettings.chartSettingsCard.showTooltips.value && this.host?.tooltipService?.enabled?.()) {
    this.host.tooltipService.move({ coordinates: [event.clientX, event.clientY], isTouchEvent: false, identities: d.identity ? [d.identity] : [] });
}
})
.on('mouseout', () => {
if (this.host?.tooltipService?.enabled?.()) {
    this.host.tooltipService.hide({ isTouchEvent: false, immediately: false });
} else {
    this.tooltip.style('opacity', '0');
}
})
.call(enter => enter.transition().duration(duration).attr('y', (d: BarData) => d.y).attr('height', (d: BarData) => d.height)),
update => update.call(update => update.transition().duration(duration)
.attr('x', (d: BarData) => d.x).attr('y', (d: BarData) => d.y).attr('width', (d: BarData) => d.width).attr('height', (d: BarData) => d.height)
.attr('fill', (d: BarData) => d.color).attr('opacity', (d: BarData) => d.opacity)),
exit => exit.call(exit => exit.transition().duration(duration).attr('y', height).attr('height', 0).remove())
);

// Render lines
const lineSales = d3.line<{month: string, sales: number, trans: number}>()
.x(d => (x0(d.month) || 0) + x0.bandwidth() / 2)
.y(d => yRight(d.sales));

const lineTrans = d3.line<{month: string, sales: number, trans: number}>()
.x(d => (x0(d.month) || 0) + x0.bandwidth() / 2)
.y(d => yRight(d.trans));

this.linesGroup.selectAll('.line-sales')
.data([transactionRateData])
.join(
enter => enter.append('path').attr('class', 'line line-sales').attr('d', lineSales),
update => update.transition().duration(duration).attr('d', lineSales)
);

this.linesGroup.selectAll('.line-trans')
.data([transactionRateData])
.join(
enter => enter.append('path').attr('class', 'line line-trans').attr('d', lineTrans),
update => update.transition().duration(duration).attr('d', lineTrans)
);

// Render dots
this.dotsGroup.selectAll('.dot-sales')
.data(transactionRateData, (d: any) => d.month)
.join(
enter => enter.append('circle')
.attr('class', 'dot dot-sales')
.attr('cx', (d: any) => (x0(d.month) || 0) + x0.bandwidth() / 2)
.attr('cy', (d: any) => yRight(d.sales))
.attr('r', 0)
.attr('fill', '#B55CE6')
.on('mouseover', (event: MouseEvent, d: any) => {
if (!this.formattingSettings.chartSettingsCard.showTooltips.value) return;
const sv = this.host?.tooltipService;
const id = tooltipIdentityByMonth?.get(d.month);
if (sv?.enabled?.()) {
    sv.show({
        coordinates: [event.clientX, event.clientY],
        isTouchEvent: false,
        dataItems: [{ displayName: 'Month', value: d.month }, { displayName: 'Sales', value: d3.format(',')(d.sales) }],
        identities: id ? [id] : []
    });
} else {
    this.tooltip.style('opacity', '1')
        .html(`<b>Transaction Total - Sales</b><br/>Value: ${d.sales.toFixed(0)}`)
        .style('left', (event.pageX + 10) + 'px')
        .style('top', (event.pageY - 28) + 'px');
}
})
.on('mousemove', (event: MouseEvent, d: any) => {
if (this.formattingSettings.chartSettingsCard.showTooltips.value && this.host?.tooltipService?.enabled?.()) {
    const id = tooltipIdentityByMonth?.get(d.month);
    this.host.tooltipService.move({ coordinates: [event.clientX, event.clientY], isTouchEvent: false, identities: id ? [id] : [] });
}
})
.on('mouseout', () => {
if (this.host?.tooltipService?.enabled?.()) {
    this.host.tooltipService.hide({ isTouchEvent: false, immediately: false });
} else {
    this.tooltip.style('opacity', '0');
}
})
.call(enter => enter.transition().duration(duration).attr('r', 4)),
update => update.call(update => update.transition().duration(duration)
.attr('cx', (d: any) => (x0(d.month) || 0) + x0.bandwidth() / 2)
.attr('cy', (d: any) => yRight(d.sales))),
exit => exit.call(exit => exit.transition().duration(duration).attr('r', 0).remove())
);

this.dotsGroup.selectAll('.dot-trans')
.data(transactionRateData, (d: any) => d.month)
.join(
enter => enter.append('circle')
.attr('class', 'dot dot-trans')
.attr('cx', (d: any) => (x0(d.month) || 0) + x0.bandwidth() / 2)
.attr('cy', (d: any) => yRight(d.trans))
.attr('r', 0)
.attr('fill', '#FF6B9D')
.on('mouseover', (event: MouseEvent, d: any) => {
if (!this.formattingSettings.chartSettingsCard.showTooltips.value) return;
const sv = this.host?.tooltipService;
const id = tooltipIdentityByMonth?.get(d.month);
if (sv?.enabled?.()) {
    sv.show({
        coordinates: [event.clientX, event.clientY],
        isTouchEvent: false,
        dataItems: [{ displayName: 'Month', value: d.month }, { displayName: 'Trans', value: d3.format(',')(d.trans) }],
        identities: id ? [id] : []
    });
} else {
    this.tooltip.style('opacity', '1')
        .html(`<b>Transaction Total - Trans</b><br/>Value: ${d.trans.toFixed(0)}`)
        .style('left', (event.pageX + 10) + 'px')
        .style('top', (event.pageY - 28) + 'px');
}
})
.on('mousemove', (event: MouseEvent, d: any) => {
if (this.formattingSettings.chartSettingsCard.showTooltips.value && this.host?.tooltipService?.enabled?.()) {
    const id = tooltipIdentityByMonth?.get(d.month);
    this.host.tooltipService.move({ coordinates: [event.clientX, event.clientY], isTouchEvent: false, identities: id ? [id] : [] });
}
})
.on('mouseout', () => {
if (this.host?.tooltipService?.enabled?.()) {
    this.host.tooltipService.hide({ isTouchEvent: false, immediately: false });
} else {
    this.tooltip.style('opacity', '0');
}
})
.call(enter => enter.transition().duration(duration).attr('r', 4)),
update => update.call(update => update.transition().duration(duration)
.attr('cx', (d: any) => (x0(d.month) || 0) + x0.bandwidth() / 2)
.attr('cy', (d: any) => yRight(d.trans))),
exit => exit.call(exit => exit.transition().duration(duration).attr('r', 0).remove())
);

// Render brand legend - circles with text labels like HTML version (always show)
// 图例大小（圆圈与文字）：使用格式窗格 legendFontSize，圆圈直径与文字字号一致
// 图例左侧标签：效果如左右坐标轴名称，位置不占用图例空间（负 x，图例位置不动）
{
    const legendSize = this.formattingSettings.chartSettingsCard.legendFontSize.value ?? 10;
    const legendSizePx = `${legendSize}px`;
    const legendRadius = legendSize / 2;        // 圆圈半径，直径 = legendSize 与文字同高
    const legendTextOffsetX = legendSize + 4;   // 文字相对圆心的 x，紧接圆圈右侧
    const rowHeight = Math.max(15, legendSize + 4);

    // Clear existing legend（仅清空图例项，随后先画标签再画项，不改变图例位置）
    this.legendGroup.selectAll('*').remove();

    // 图例左侧标签：使用放入 Brand 的字段名称，字号由格式窗格「图例标签大小」调节，稍加粗
    const legendLabelText = (legendLabel ?? (this.formattingSettings.chartSettingsCard.legendLabelText?.value ?? '图例')).trim() || '图例';
    const legendLabelSize = this.formattingSettings.chartSettingsCard.legendLabelFontSize.value ?? 10;
    const legendLabelSizePx = `${legendLabelSize}px`;
    this.legendGroup.append('text')
        .attr('class', 'legend-label')
        .attr('x', -8)
        .attr('y', rowHeight / 2)
        .attr('text-anchor', 'end')
        .attr('dominant-baseline', 'middle')
        .style('font-size', legendLabelSizePx)
        .style('font-weight', '600')
        .attr('fill', '#666')
        .text(legendLabelText);

    // Use same color scheme as bars
    const brandColors = [
        '#2649B2', '#4A74F3', '#8E7DE3', '#9D5CE6', '#D4D9F0', '#6C8BE0', // Original brand colors
        '#FF6B9D', '#B55CE6', '#FFA500', '#32CD32', '#FF6347', '#00CED1', // Additional colors
        '#FFD700', '#FF69B4', '#87CEEB', '#DDA0DD', '#F0E68C', '#98FB98' // More colors for expansion
    ];
    const colorScale = d3.scaleOrdinal(brandColors);

    // Create brand legend items - one for each active brand
    const legendItems = this.legendGroup.selectAll('.legend-item')
        .data(activeBrands, (d: any) => d);

    // Calculate layout: use consistent spacing based on longest brand name
    const longestBrandLength = Math.max(...activeBrands.map(brand => brand.length));
    const baseSpacing = 80; // Minimum spacing
    const textWidth = longestBrandLength * (legendSize * 0.6); // Approximate text width
    const spacing = Math.max(baseSpacing, textWidth + legendTextOffsetX + 10);

    // Calculate layout: single row or multiple rows based on available space
    const availableWidth = width;
    const itemsPerRow = Math.max(1, Math.floor(availableWidth / spacing));

    const legendEnter = legendItems.enter()
        .append('g')
        .attr('class', 'legend-item')
        .attr('transform', (d: string, i: number) => {
            const row = Math.floor(i / itemsPerRow);
            const col = i % itemsPerRow;
            return `translate(${col * spacing}, ${row * rowHeight})`;
        });

    // Add colored circle for each brand（半径 = legendSize/2，与文字同高）
    legendEnter.append('circle')
        .attr('cx', 0)
        .attr('cy', 0)
        .attr('r', legendRadius)
        .attr('fill', (d: string, i: number) => colorScale(i.toString()));

    // Add brand name text next to circle（字号与圆圈直径一致）
    legendEnter.append('text')
        .attr('class', 'legend-text')
        .attr('x', legendTextOffsetX)
        .attr('y', 0)
        .attr('dominant-baseline', 'middle')
        .style('font-size', legendSizePx)
        .attr('fill', '#333')
        .text((d: string) => d);

    // Handle updates：同步圆圈半径与文字大小
    const merged = legendItems.merge(legendEnter);
    merged.select('circle').attr('r', legendRadius);
    merged.select('text').style('font-size', legendSizePx).attr('x', legendTextOffsetX);
    merged.transition()
        .duration(duration)
        .attr('transform', (d: string, i: number) => {
            const row = Math.floor(i / itemsPerRow);
            const col = i % itemsPerRow;
            return `translate(${col * spacing}, ${row * rowHeight})`;
        });

    legendItems.exit().remove();
}

// Render bar labels (always show in middle of bars) - 支持数字颜色、背景小框及背景框颜色
const barLabelSize = this.formattingSettings.chartSettingsCard.barLabelFontSize.value ?? 8;
const barLabelFontSizePx = `${barLabelSize}px`;
const barLabelColor = this.formattingSettings.chartSettingsCard.barLabelColor.value?.value ?? '#333333';
const barLabelShowBackground = this.formattingSettings.chartSettingsCard.barLabelShowBackground.value ?? false;
const barLabelBackgroundColor = this.formattingSettings.chartSettingsCard.barLabelBackgroundColor.value?.value ?? '#FFFFFF';
const barLabelBackgroundOpacity = (this.formattingSettings.chartSettingsCard.barLabelBackgroundOpacity.value ?? 80) / 100; // 0–100 → 0–1

const measureLabel = (d: BarData, fontSizePx: string): { w: number; h: number } => {
    const t = d.type === 'sales' ? d3.format(',')(d.value) : String(d.value);
    const el = this.g.append('text').attr('x', -9999).attr('y', -9999).style('font-size', fontSizePx).style('font-family', 'sans-serif').text(t);
    const b = el.node()!.getBBox();
    el.remove();
    return { w: b.width, h: b.height };
};

const labelData = barData.filter(d => d.height > 3);
const pad = 3;
const labels = this.labelsGroup.selectAll<SVGGElement, BarData>('g.bar-label-wrap').data(labelData, (d: BarData) => d.key);
labels.join(
    enter => {
        const g = enter.append('g').attr('class', 'bar-label-wrap')
            .attr('transform', (d: BarData) => `translate(${d.x + d.width / 2},${height})`);
        g.each(function(this: SVGGElement, d: BarData) {
            const sel = d3.select(this);
            const M = measureLabel(d, barLabelFontSizePx);
            sel.append('rect').attr('class', 'bar-label-bg')
                .attr('x', -M.w / 2 - pad).attr('y', -M.h / 2 - pad)
                .attr('width', M.w + 2 * pad).attr('height', M.h + 2 * pad)
                .attr('rx', 2).attr('fill', barLabelBackgroundColor).attr('opacity', barLabelBackgroundOpacity)
                .style('display', barLabelShowBackground ? null : 'none');
            sel.append('text').attr('class', 'bar-label')
                .attr('text-anchor', 'middle').attr('dominant-baseline', 'middle')
                .style('font-size', barLabelFontSizePx).style('fill', barLabelColor)
                .text(d.type === 'sales' ? d3.format(',')(d.value) : d.value);
        });
        g.transition().duration(duration).attr('transform', (d: BarData) => `translate(${d.x + d.width / 2},${d.y + d.height / 2})`);
        return g;
    },
    update => {
        update.each(function(this: SVGGElement, d: BarData) {
            const sel = d3.select(this);
            const M = measureLabel(d, barLabelFontSizePx);
            sel.select('rect.bar-label-bg')
                .attr('x', -M.w / 2 - pad).attr('y', -M.h / 2 - pad)
                .attr('width', M.w + 2 * pad).attr('height', M.h + 2 * pad)
                .attr('fill', barLabelBackgroundColor).attr('rx', 2).attr('opacity', barLabelBackgroundOpacity)
                .style('display', barLabelShowBackground ? null : 'none');
            sel.select('text.bar-label')
                .style('font-size', barLabelFontSizePx).style('fill', barLabelColor)
                .text(d.type === 'sales' ? d3.format(',')(d.value) : d.value);
        });
        return update.transition().duration(duration).attr('transform', (d: BarData) => `translate(${d.x + d.width / 2},${d.y + d.height / 2})`);
    },
    exit => exit.transition().duration(duration).attr('transform', (d: BarData) => `translate(${d.x + d.width / 2},${height})`).remove()
);
}

private clearChart() {
this.barsGroup.selectAll('*').remove();
this.labelsGroup.selectAll('*').remove();
this.linesGroup.selectAll('*').remove();
this.dotsGroup.selectAll('*').remove();
this.legendGroup.selectAll('*').remove();
this.g.selectAll('.left-axis-label').remove();
this.g.selectAll('.right-axis-label').remove();
}

private addAxisLabels(
    leftLabel: string,
    rightLabel: string,
    leftAxisMaxValue?: number,
    rightAxisMaxValue?: number
) {
    const { height, width } = this.chartSize;
    const axisLabelSize = this.formattingSettings.chartSettingsCard.axisLabelFontSize.value ?? 10;
    const axisLabelFontSizePx = `${axisLabelSize}px`;
    const axisTickSize = this.formattingSettings.chartSettingsCard.axisTickFontSize.value ?? 10;
    const axisTickFontSizePx = `${axisTickSize}px`;

    // 根据刻度数字长度动态计算标题与坐标轴的距离（数字越长，标题离轴越远）
    const gap = 10; // 标题与刻度数字之间的最小间距
    const tickPadding = 3; // 与 d3 轴默认一致
    let leftLabelX = -this.margin.left + 15;
    let rightLabelX = width + 15; // 默认在轴线右侧 15px，后续会按刻度数字宽度放大

    const measureText = (text: string, fontSizePx: string): number => {
        const m = this.g.append('text')
            .attr('x', -9999).attr('y', -9999)
            .style('font-size', fontSizePx)
            .style('font-family', 'sans-serif')
            .style('visibility', 'hidden')
            .text(text);
        const w = m.node()!.getBBox().width;
        m.remove();
        return w;
    };

    if (leftAxisMaxValue != null && isFinite(leftAxisMaxValue)) {
        const leftText = d3.format(',')(leftAxisMaxValue);
        const leftNumWidth = measureText(leftText, axisTickFontSizePx);
        leftLabelX = -(tickPadding + leftNumWidth + gap);
    } else {
        const leftAxisNode = this.yLeftAxisGroup.node();
        if (leftAxisNode) {
            try {
                const leftBBox = (leftAxisNode as SVGGElement).getBBox();
                leftLabelX = Math.min(leftLabelX, leftBBox.x - gap);
            } catch (_) { /* ignore */ }
        }
    }
    if (rightAxisMaxValue != null && isFinite(rightAxisMaxValue)) {
        const rightText = d3.format(',')(rightAxisMaxValue);
        const rightNumWidth = measureText(rightText, axisTickFontSizePx);
        rightLabelX = width + tickPadding + rightNumWidth + gap;
    } else {
        const rightAxisNode = this.yRightAxisGroup.node();
        if (rightAxisNode) {
            try {
                const rightBBox = (rightAxisNode as SVGGElement).getBBox();
                rightLabelX = width + rightBBox.x + rightBBox.width + gap;
            } catch (_) { /* ignore */ }
        }
    }

    const leftLabelSelection = this.g.selectAll<SVGTextElement, number>('.left-axis-label').data([1]);
    leftLabelSelection.enter()
        .append('text')
        .attr('class', 'left-axis-label')
        .merge(leftLabelSelection)
        .attr('x', leftLabelX)
        .attr('y', height / 2)
        .attr('text-anchor', 'middle')
        .attr('dominant-baseline', 'middle')
        .style('font-size', axisLabelFontSizePx)
        .attr('fill', '#666')
        .attr('transform', `rotate(-90, ${leftLabelX}, ${height / 2})`)
        .text(leftLabel);

    const rightLabelSelection = this.g.selectAll<SVGTextElement, number>('.right-axis-label').data([1]);
    rightLabelSelection.enter()
        .append('text')
        .attr('class', 'right-axis-label')
        .merge(rightLabelSelection)
        .attr('x', rightLabelX)
        .attr('y', height / 2)
        .attr('text-anchor', 'middle')
        .attr('dominant-baseline', 'middle')
        .style('font-size', axisLabelFontSizePx)
        .attr('fill', '#666')
        .attr('transform', `rotate(90, ${rightLabelX}, ${height / 2})`)
        .text(rightLabel);
}

private updateRateLabels(leftLabel: string, rightLabel: string) {
    // 右上角标签大小：使用格式窗格 rateLabelFontSize 设置
    const rateLabelSize = this.formattingSettings.chartSettingsCard.rateLabelFontSize.value ?? 10;
    const rateLabelSizePx = `${rateLabelSize}px`;

    this.rateLabelsGroup.select('.sales-label').text(leftLabel).style('font-size', rateLabelSizePx);
    this.rateLabelsGroup.select('.trans-label').text(rightLabel).style('font-size', rateLabelSizePx);

    // Measure actual text widths at same font-size as rendered
    const textData = [leftLabel, rightLabel];
    const measurer = this.g.append('text')
        .attr('x', -9999)
        .attr('y', -9999)
        .style('font-size', rateLabelSizePx)
        .style('font-family', 'sans-serif')
        .style('visibility', 'hidden');

    const textWidths = textData.map(text => {
        measurer.text(text);
        return measurer.node()!.getBBox().width;
    });
    measurer.remove();

    const maxTextWidth = d3.max(textWidths) || 0;
    const padX = Math.max(12, rateLabelSize * 0.8);
    const rectWidth = maxTextWidth + padX;
    const rectHeight = Math.max(18, rateLabelSize + 8);
    const spacing = Math.max(6, rateLabelSize * 0.5);

    // Update sales rectangle
    this.rateLabelsGroup.select('.rate-label-bg').filter((d, i) => i === 0)
        .attr('width', rectWidth)
        .attr('height', rectHeight);

    this.rateLabelsGroup.select('.sales-label')
        .attr('x', rectWidth / 2)
        .attr('text-anchor', 'middle')
        .attr('dominant-baseline', 'middle');

    const allRects = this.rateLabelsGroup.selectAll('rect');
    allRects.each(function(d, i) {
        if (i === 1) {
            d3.select(this).attr('width', rectWidth).attr('height', rectHeight);
        }
    });

    this.rateLabelsGroup.select('.trans-label')
        .attr('x', rectWidth / 2)
        .attr('text-anchor', 'middle')
        .attr('dominant-baseline', 'middle');

    this.rateLabelsGroup.select(function() { return this.children[0]; }).attr('transform', 'translate(0, 0)');
    this.rateLabelsGroup.select(function() { return this.children[1]; }).attr('transform', `translate(0, ${rectHeight + spacing})`);
}

/**
* Returns properties pane formatting model content hierarchies, properties and latest formatting values, Then populate properties pane.
* This method is called once every time we open properties pane or when the user edit any format property.
*/
public getFormattingModel(): powerbi.visuals.FormattingModel {
return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
}
}
