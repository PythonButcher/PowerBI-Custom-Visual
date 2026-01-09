/*
*  Power BI Visual CLI
*
*  Copyright (c) Microsoft Corporation
*  All rights reserved.
*  MIT License
*/
"use strict";

import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import "./../style/visual.less";

import * as d3 from "d3";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import VisualTooltipDataItem = powerbi.extensibility.VisualTooltipDataItem;

import { VisualFormattingSettingsModel } from "./settings";

interface CalendarEvent {
    date: Date;
    title: string;
    type: string;
    location: string;
    subHeader: string;
    visualIndicator: boolean;
    selectionId: powerbi.visuals.ISelectionId;
}

export class Visual implements IVisual {
    private target: HTMLElement;
    private formattingSettings: VisualFormattingSettingsModel;
    private formattingSettingsService: FormattingSettingsService;
    private host: IVisualHost;
    private selectionManager: ISelectionManager;
    private container: d3.Selection<HTMLElement, any, any, any>;

    // State
    private currentMonth: Date;
    private allEvents: CalendarEvent[] = [];
    private currentViewport: powerbi.IViewport;

    constructor(options: VisualConstructorOptions) {
        this.formattingSettingsService = new FormattingSettingsService();
        this.target = options.element;
        this.host = options.host;
        this.selectionManager = this.host.createSelectionManager();

        this.container = d3.select(this.target)
            .append("div")
            .classed("calendar-container", true);
    }

    public update(options: VisualUpdateOptions) {
        this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(
            VisualFormattingSettingsModel,
            options.dataViews?.[0]
        );
        const settings = this.formattingSettings.starfieldSettings;

        // Update Viewport
        this.currentViewport = options.viewport;

        // Clear previous render
        this.container.selectAll("*").remove();

        // Fix Viewport Height
        this.container.style("height", `${this.currentViewport.height}px`);

        // Handle Starfield Background
        if (settings.showStarBackground.value) {
            this.container.style("background-color", "#0a0b0d");
            this.container.classed("starfield-bg", true);
        } else {
            this.container.style("background-color", "#ffffff");
            this.container.classed("starfield-bg", false);
        }

        const dataView = options.dataViews?.[0];

        // Handle No Data (Terminal Offline)
        if (!dataView || !dataView.table || !dataView.table.rows || dataView.table.rows.length === 0) {
            this.renderOfflineState();
            return;
        }

        this.allEvents = this.parseData(dataView);

        if (this.allEvents.length === 0) {
            this.renderOfflineState();
            return;
        }

        // Initialize Current Month (Default to Now logic)
        if (!this.currentMonth) {
            const now = new Date();
            // Determine range of data
            const dates = this.allEvents.map(e => e.date.getTime());
            const minDate = new Date(Math.min(...dates));
            const maxDate = new Date(Math.max(...dates));

            // Check if Now is within range (ignoring day, just month/year roughly or strict time)
            // User requested "If the current date (January 2026) is within the slicer range"
            // We'll interpret slicer range as the min/max of the data we received.
            if (now >= minDate && now <= maxDate) {
                this.currentMonth = new Date(now.getFullYear(), now.getMonth(), 1);
            } else {
                // Default to first available data
                const firstDate = this.allEvents[0].date;
                this.currentMonth = new Date(firstDate.getFullYear(), firstDate.getMonth(), 1);
            }
        }

        this.renderCalendar();
    }

    private navigateMonth(offset: number) {
        if (!this.currentMonth) return;
        this.currentMonth.setMonth(this.currentMonth.getMonth() + offset);
        this.renderCalendar();
    }

    private parseData(dataView: powerbi.DataView): CalendarEvent[] {
        const table = dataView.table;
        const columns = table.columns;
        const rows = table.rows;

        // Map column roles to indices
        const colIndex = {
            date: -1,
            title: -1,
            type: -1,
            location: -1,
            subHeader: -1,
            visualIndicator: -1
        };

        columns.forEach((col, index) => {
            if (col.roles) {
                if (col.roles["date"]) colIndex.date = index;
                if (col.roles["title"]) colIndex.title = index;
                if (col.roles["type"]) colIndex.type = index;
                if (col.roles["location"]) colIndex.location = index;
                if (col.roles["subHeader"]) colIndex.subHeader = index;
                if (col.roles["visualIndicator"]) colIndex.visualIndicator = index;
            }
        });

        if (colIndex.date === -1) return [];

        return rows.map((row, idx) => {
            const selectionId = this.host.createSelectionIdBuilder()
                .withTable(table, idx)
                .createSelectionId();

            // Parse Date
            const rawDate = row[colIndex.date];
            const date = new Date(rawDate as string | number | Date);

            return {
                date: date,
                title: colIndex.title >= 0 ? String(row[colIndex.title]) : "",
                type: colIndex.type >= 0 ? String(row[colIndex.type]) : "",
                location: colIndex.location >= 0 ? String(row[colIndex.location]) : "",
                subHeader: colIndex.subHeader >= 0 ? String(row[colIndex.subHeader]) : "",
                visualIndicator: colIndex.visualIndicator >= 0 ? Boolean(row[colIndex.visualIndicator]) : false,
                selectionId: selectionId
            };
        }).filter(e => !isNaN(e.date.getTime()));
    }

    private renderOfflineState() {
        this.container.selectAll("*").remove(); // Ensure clean slate
        const container = this.container.append("div")
            .classed("offline-container", true);

        container.append("h2")
            .text("TERMINAL OFFLINE");

        container.append("p")
            .text("NO DATA DETECTED");
    }

    private renderCalendar() {
        // Clear previous render
        this.container.selectAll("*").remove();

        // Ensure background is set in case we came from offline state
        const settings = this.formattingSettings.starfieldSettings;
        if (settings.showStarBackground.value) {
            this.container.style("background-color", "#0a0b0d");
            this.container.classed("starfield-bg", true);
        } else {
            this.container.style("background-color", "#ffffff");
            this.container.classed("starfield-bg", false);
        }

        // Re-apply height
        this.container.style("height", `${this.currentViewport.height}px`);


        const year = this.currentMonth.getFullYear();
        const month = this.currentMonth.getMonth();

        // Header
        const header = this.container.append("div")
            .classed("calendar-header", true);

        // Previous Button
        header.append("button")
            .classed("nav-button", true)
            .text("<")
            .on("click", () => this.navigateMonth(-1));

        // Title
        const monthName = this.currentMonth.toLocaleString('default', { month: 'long' }).toUpperCase();
        header.append("span")
            .text(`${monthName} ${year} // SYSTEM_LOG`);

        // Next Button
        header.append("button")
            .classed("nav-button", true)
            .text(">")
            .on("click", () => this.navigateMonth(1));


        // Grid
        const grid = this.container.append("div")
            .classed("calendar-grid", true);

        // Weekday Headers
        const days = ["SUN", "MON", "TUE", "WED", "THU", "FRI", "SAT"];
        days.forEach(d => {
            grid.append("div").classed("day-header", true).text(d);
        });

        // Calendar Days Logic
        const firstDayOfMonth = new Date(year, month, 1);
        const startingDay = firstDayOfMonth.getDay(); // 0-6
        const daysInMonth = new Date(year, month + 1, 0).getDate();

        // Empty cells for previous month padding
        for (let i = 0; i < startingDay; i++) {
            grid.append("div").classed("calendar-cell empty", true);
        }

        // Days cells
        for (let day = 1; day <= daysInMonth; day++) {
            // const currentLoopDate = new Date(year, month, day); // Optimized out
            const cell = grid.append("div")
                .classed("calendar-cell", true);

            // Date Number
            cell.append("div")
                .classed("cell-date", true)
                .text(day < 10 ? `0${day}` : `${day}`); // Technical zero-padding

            // Find events for this day
            // Only filter EVENTS matching the CURRENT VIEW
            const dayEvents = this.allEvents.filter(e =>
                e.date.getDate() === day &&
                e.date.getMonth() === month &&
                e.date.getFullYear() === year
            );

            // Render Events (Technical Chips)
            const eventList = cell.append("div").classed("event-list", true);

            dayEvents.forEach(evt => {
                const chip = eventList.append("div")
                    .classed("event-chip", true)
                    .on("click", (e) => {
                        e.stopPropagation(); // Prevent bubbling
                        const isCtrlPressed = e.ctrlKey;
                        this.selectionManager.select(evt.selectionId, isCtrlPressed);
                    })
                    .on("mouseenter", () => {
                        chip.classed("hover-flicker", true);
                    })
                    .on("mouseleave", () => {
                        chip.classed("hover-flicker", false);
                    });

                // Chip Content
                if (evt.visualIndicator) {
                    chip.append("span").classed("warrant-icon", true).text("!");
                }

                chip.append("span").classed("event-title", true).text(evt.title);

                // Tooltip
                chip.attr("title", `${evt.title}\n${evt.type}\n${evt.location}\n${evt.subHeader}`);
            });

            // Cell Selection (Clear selection)
            cell.on("click", () => {
                this.selectionManager.clear();
            });
        }
    }

    public getFormattingModel(): powerbi.visuals.FormattingModel {
        return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
    }
}
