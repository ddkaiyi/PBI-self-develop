/*
 *  Power BI Visualizations
 *
 *  Copyright (c) Microsoft Corporation
 *  All rights reserved.
 *  MIT License
 *
 *  Permission is hereby granted, free of charge, to any person obtaining a copy
 *  of this software and associated documentation files (the ""Software""), to deal
 *  in the Software without restriction, including without limitation the rights
 *  to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
 *  copies of the Software, and to permit persons to whom the Software is
 *  furnished to do so, subject to the following conditions:
 *
 *  The above copyright notice and this permission notice shall be included in
 *  all copies or substantial portions of the Software.
 *
 *  THE SOFTWARE IS PROVIDED *AS IS*, WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
 *  IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
 *  FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
 *  AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
 *  LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
 *  OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
 *  THE SOFTWARE.
 */

"use strict";

import powerbi from "powerbi-visuals-api";
import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

/**
 * Brand Colors Formatting Card
 */
class BrandColorsCardSettings extends FormattingSettingsCard {
    biothermColor = new formattingSettings.ColorPicker({
        name: "biothermColor",
        displayName: "Biotherm",
        value: { value: "#2649B2" }
    });

    kiehlsColor = new formattingSettings.ColorPicker({
        name: "kiehlsColor",
        displayName: "Kiehl's",
        value: { value: "#4A74F3" }
    });

    lancomeColor = new formattingSettings.ColorPicker({
        name: "lancomeColor",
        displayName: "Lancome",
        value: { value: "#8E7DE3" }
    });

    urbanDecayColor = new formattingSettings.ColorPicker({
        name: "urbanDecayColor",
        displayName: "Urban Decay",
        value: { value: "#9D5CE6" }
    });

    valentinoColor = new formattingSettings.ColorPicker({
        name: "valentinoColor",
        displayName: "Valentino",
        value: { value: "#D4D9F0" }
    });

    luxeTotalColor = new formattingSettings.ColorPicker({
        name: "luxeTotalColor",
        displayName: "LUXE Total",
        value: { value: "#6C8BE0" }
    });

    name: string = "brandColors";
    displayName: string = "Brand Colors";
    slices: Array<FormattingSettingsSlice> = [
        this.biothermColor,
        this.kiehlsColor,
        this.lancomeColor,
        this.urbanDecayColor,
        this.valentinoColor,
        this.luxeTotalColor
    ];
}

/**
 * Chart Settings Formatting Card
 */
class ChartSettingsCard extends FormattingSettingsCard {
    showLegend = new formattingSettings.ToggleSwitch({
        name: "showLegend",
        displayName: "Show Legend",
        value: true
    });

    showTooltips = new formattingSettings.ToggleSwitch({
        name: "showTooltips",
        displayName: "Show Tooltips",
        value: true
    });

    showLabels = new formattingSettings.ToggleSwitch({
        name: "showLabels",
        displayName: "Show Labels",
        value: true
    });

    enableDrilldown = new formattingSettings.ToggleSwitch({
        name: "enableDrilldown",
        displayName: "Enable Drilldown",
        value: true
    });

    /** 矩形（柱状图）内数字的字号，可在格式窗格中调节 */
    barLabelFontSize = new formattingSettings.NumUpDown({
        name: "barLabelFontSize",
        displayName: "矩形内数字大小",
        value: 8,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 24 }
        }
    });

    /** 矩形内数字的颜色 */
    barLabelColor = new formattingSettings.ColorPicker({
        name: "barLabelColor",
        displayName: "矩形内数字颜色",
        value: { value: "#333333" }
    });

    /** 是否显示矩形内数字的背景小框 */
    barLabelShowBackground = new formattingSettings.ToggleSwitch({
        name: "barLabelShowBackground",
        displayName: "矩形内数字背景框",
        value: false
    });

    /** 矩形内数字背景框的颜色 */
    barLabelBackgroundColor = new formattingSettings.ColorPicker({
        name: "barLabelBackgroundColor",
        displayName: "背景框颜色",
        value: { value: "#FFFFFF" }
    });

    /** 矩形内数字背景框的透明度（0 完全透明，100 不透明） */
    barLabelBackgroundOpacity = new formattingSettings.NumUpDown({
        name: "barLabelBackgroundOpacity",
        displayName: "背景框透明度",
        value: 80,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 0 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 100 }
        }
    });

    /** 左右坐标轴标签（如 Sales、Transactions）的字号 */
    axisLabelFontSize = new formattingSettings.NumUpDown({
        name: "axisLabelFontSize",
        displayName: "左右坐标轴标签大小",
        value: 10,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 28 }
        }
    });

    /** 左、右、下坐标轴刻度数字的字号 */
    axisTickFontSize = new formattingSettings.NumUpDown({
        name: "axisTickFontSize",
        displayName: "坐标轴刻度数字大小",
        value: 10,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 28 }
        }
    });

    /** 上面图例（legend）圆圈与文字大小，二者一致 */
    legendFontSize = new formattingSettings.NumUpDown({
        name: "legendFontSize",
        displayName: "图例大小（圆圈与文字）",
        value: 10,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 28 }
        }
    });

    /** 图例左侧的标签文字，效果类似左右坐标轴名称（通常由放入 Brand 的字段名自动填充） */
    legendLabelText = new formattingSettings.TextInput({
        name: "legendLabelText",
        displayName: "图例标签",
        value: "图例",
        placeholder: "图例"
    } as any);

    /** 图例左侧标签的字号，可在格式窗格中调节 */
    legendLabelFontSize = new formattingSettings.NumUpDown({
        name: "legendLabelFontSize",
        displayName: "图例标签大小",
        value: 10,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 28 }
        }
    });

    /** 下坐标轴与可视化矩形底边的距离（像素），可在格式窗格中调节 */
    bottomAxisMargin = new formattingSettings.NumUpDown({
        name: "bottomAxisMargin",
        displayName: "下坐标轴与底边距离",
        value: 80,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 20 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 200 }
        }
    });

    /** 右上角 Sales/Transaction 标签的字号 */
    rateLabelFontSize = new formattingSettings.NumUpDown({
        name: "rateLabelFontSize",
        displayName: "右上角标签大小",
        value: 10,
        options: {
            minValue: { type: powerbi.visuals.ValidatorType.Min, value: 6 },
            maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 24 }
        }
    });

    name: string = "chartSettings";
    displayName: string = "Chart Settings";
    slices: Array<FormattingSettingsSlice> = [
        this.showLegend,
        this.showTooltips,
        this.showLabels,
        this.enableDrilldown,
        this.barLabelFontSize,
        this.barLabelColor,
        this.barLabelShowBackground,
        this.barLabelBackgroundColor,
        this.barLabelBackgroundOpacity,
        this.axisLabelFontSize,
        this.axisTickFontSize,
        this.legendFontSize,
        this.legendLabelText,
        this.legendLabelFontSize,
        this.bottomAxisMargin,
        this.rateLabelFontSize
    ];
}

/**
 * Top-level formatting model exported for use in the visual.
 */
export class VisualFormattingSettingsModel extends FormattingSettingsModel {
    brandColorsCard = new BrandColorsCardSettings();
    chartSettingsCard = new ChartSettingsCard();
    cards = [this.brandColorsCard, this.chartSettingsCard];
}
