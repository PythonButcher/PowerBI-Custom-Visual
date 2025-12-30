/*
*  Power BI Visual CLI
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
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import "./../style/visual.less";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;

import { VisualFormattingSettingsModel } from "./settings";

export class Visual implements IVisual {
    private target: HTMLElement;
    private updateCount: number;
    private textNode: Text;
    private formattingSettings: VisualFormattingSettingsModel;
    private formattingSettingsService: FormattingSettingsService;

    constructor(options: VisualConstructorOptions) {
        this.formattingSettingsService = new FormattingSettingsService();
        this.target = options.element;
        this.updateCount = 0;

        this.target.innerHTML = "";

        const wrapper = document.createElement("div");
        wrapper.style.padding = "8px";

        const btn = document.createElement("button");
        btn.textContent = "Run AI (stub)";
        btn.onclick = () => {
            if (this.textNode) {
                this.textNode.textContent = "AI Result (stub): connected UI works.";
            }
        };

        const output = document.createElement("div");
        output.style.marginTop = "8px";
        output.appendChild(document.createTextNode("Output: "));

        const em = document.createElement("em");
        this.textNode = document.createTextNode("Waiting...");
        em.appendChild(this.textNode);
        output.appendChild(em);

        wrapper.appendChild(btn);
        wrapper.appendChild(output);
        this.target.appendChild(wrapper);
    }

    public update(options: VisualUpdateOptions) {
        this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(
            VisualFormattingSettingsModel,
            options.dataViews?.[0]
        );

        const dataView = options.dataViews?.[0];
        const categorical = dataView?.categorical;

        if (!categorical) {
            if (this.textNode) this.textNode.textContent = "No categorical data";
            return;
        }

        const categories = categorical.categories?.[0]?.values ?? [];
        const values = categorical.values?.[0]?.values ?? [];

        if (this.textNode) {
            const labels = categories.map(String);
            const preview = labels.slice(0, 10).join(", ");
            this.textNode.textContent =
                `Rows: ${categories.length} | Values: ${values.length}\nFirst categories: ${preview}`;
        }
    }

    public getFormattingModel(): powerbi.visuals.FormattingModel {
        return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
    }
}
