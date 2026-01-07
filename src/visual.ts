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
import IVisual = powerbi.extensibility.visual.IVisual;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import DataView = powerbi.DataView;
import { VisualSettings } from "./settings";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import * as d3 from "d3";
import "./../style/visual.less";
import ISandboxExtendedColorPalette  = powerbi.extensibility.ISandboxExtendedColorPalette ;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import ISelectionId = powerbi.visuals.ISelectionId;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import ILocalizationManager = powerbi.extensibility.ILocalizationManager;
import IVisualEventService = powerbi.extensibility.IVisualEventService;
import TooltipShowOptions = powerbi.extensibility.TooltipShowOptions;
import TooltipMoveOptions = powerbi.extensibility.TooltipMoveOptions;
import TooltipHideOptions = powerbi.extensibility.TooltipHideOptions;
import ITooltipServiceWrapper = powerbi.extensibility.ITooltipService;

interface ITooltipService {
    enabled(): boolean;
    show(options: TooltipShowOptions): void;
    move(options: TooltipHideOptions): void;
    hide(options: TooltipHideOptions): void;
}

interface DataPoint {
    category: string;
    selectionId: ISelectionId;
}

export class Visual implements IVisual {
    private target: HTMLElement;
    private visualSettings: VisualSettings;
    private formattingSettingsService: FormattingSettingsService;
    private host: IVisualHost;
    private selectionManager: ISelectionManager;
    private colorPalette: ISandboxExtendedColorPalette;
    private localizationManager: ILocalizationManager;
    private events: IVisualEventService;
    private tooltipServiceWrapper: ITooltipServiceWrapper;
    private rootSelection: any;
    private level: number = 0;
    private parentId: string = "";
    private parentName: string = "";
    private oldParentId: string = "";
    private oldParentName: string = "";
    private taskShapeShadowInclination: string = "";
    private statuses = [];
    private parentIds = [];

    constructor(options: powerbi.extensibility.visual.VisualConstructorOptions) {
        this.localizationManager = options.host.createLocalizationManager();
        this.events = options.host.eventService;
        
        this.target = options.element;  // Power BI container for the visual
        this.formattingSettingsService = new FormattingSettingsService();
        this.host = options.host; // host: IVisualHost

        let allowInteractions = options.host.hostCapabilities.allowInteractions;
        this.selectionManager = this.host.createSelectionManager();
        
        this.rootSelection = d3.select(options.element);
        this.handleContextMenu();

        this.target.oncontextmenu = (event) => {
            event.preventDefault();
        };
    }

    public update(options: VisualUpdateOptions) {
        this.events.renderingStarted(options);

        console.log("dataView", options.dataViews[0]);

        if (!options.dataViews || options.dataViews.length === 0 || !options.dataViews[0].matrix || !options.dataViews[0].matrix.rows || !options.dataViews[0].matrix.rows.root || !options.dataViews[0].matrix.rows.root.children) {
            // Clear previous content
            d3.select(this.target).selectAll("*").remove();
            let noDataAvailableSVG = d3.select(this.target)
                .append('svg')
                .attr("width", options.viewport.width)
                .attr("height", options.viewport.height)
                .classed('svg', true);
            noDataAvailableSVG.append("text")
                .text("No Data Available")
                .attr("text-anchor", "middle")
                .attr("width", options.viewport.width)
                .attr("height", options.viewport.height)
                .attr("x", Number.parseFloat(noDataAvailableSVG.attr("width"))/2)
                .attr("y", Number.parseFloat(noDataAvailableSVG.attr("height"))/2)
                .style("font-size", "16px")
                .style("fill", "gray");
            return;
        }

        this.colorPalette = this.host.colorPalette;

        let width: number = options.viewport.width;
        let height: number = options.viewport.height * 0.9;
        
        let dataView = options.dataViews[0];
        if (!dataView || !dataView.matrix) {
            return;
        }

        this.visualSettings = this.formattingSettingsService.populateFormattingSettingsModel(VisualSettings, options.dataViews[0]);

        //console.log("dataView", dataView);
    
        let matrix = dataView.matrix;
        // let rows = matrix.rows.root.children;
        // let columns = matrix.columns.root.children;
        let rows = matrix.columns.root.children;
        let columns = matrix.rows.root.children;        

        this.statuses = [];
        this.parentIds = [];

        let count = true;
        let field = null;
        let counter = 0;

        columns.forEach(task => {
            let addStatus = true;

            count = true;
            field = task;
            let tempField = task;
            counter = 0;

            while(count){
                if(tempField.children){
                    counter++;
                    tempField = tempField.children[0];
                }else{
                    count = false;
                }                
            }

            console.log("counter", counter);

            let newCounter = 0;

            while (newCounter < counter - 2) {
                field = field.children[0];
                newCounter++;
            }

            if(this.statuses.length == 0){
                addStatus = true;
            }else{
                this.statuses.forEach(status => {                    
                    
                    if (field.value == status.id) {
                        addStatus = false;
                    }
                });
            }
            if(task.children[0].children[0].children[0].children[0].children[0].children[0].value != null || task.children[0].children[0].children[0].children[0].children[0].children[0].value != ""){
                this.parentIds.push(task.children[0].children[0].children[0].children[0].children[0].children[0].value);
            }
            console.log("field.value", field);
            if(addStatus){
                this.statuses.push({"id": field.value,
                    "name": field.children[0].value,
                    "color": field.children[0].children[0].value
                });
            }
        });

        console.log("statuses", this.statuses);

        if(this.level > 0){
            console.log("NEW LEVEL", this.parentId);
            // rows = columns;
            let newRows = [];
            let newColumns = [];
            columns.forEach(column => {
                if(column.children[0].children[0].children[0].children[0].children[0].value == this.level && column.children[0].children[0].children[0].children[0].children[0].children[0].value == this.parentId){
                    newRows.push(column);
                }
                if(column.children[0].children[0].children[0].children[0].children[0].value == this.level+1){
                    newColumns.push(column);
                }
            });
            console.log("LEVEL", this.level);
            if(newRows.length == 0 && this.level-1 == 0){
                this.level = 0;
                this.parentId = "";
                this.parentName = "";
                this.oldParentId = "";
                this.oldParentName = "";
            }else if(newRows.length == 0){
                this.level = 1;
                this.parentId = this.oldParentId;
                this.parentName = this.oldParentName;
                columns.forEach(column => {
                    if(column.children[0].children[0].children[0].children[0].children[0].value == this.level && column.children[0].children[0].children[0].children[0].children[0].children[0].value == this.parentId){
                        newRows.push(column);
                    }
                    if(column.children[0].children[0].children[0].children[0].children[0].value == this.level+1){
                        newColumns.push(column);
                    }
                });
                rows = newRows;
                columns = newColumns;
                console.log("SUB-LEVEL WITHOUT DATA");
            }else{
                rows = newRows;
                columns = newColumns;
            }
        }

        // let fontSizeValue: number = Math.min(width, height) / 7;
        // let fontSizeLabel: number = fontSizeValue / 3;
        let tasksFontSize: number = this.visualSettings.tasks.fontSize.value;
        let milestonesFontSize: number = this.visualSettings.milestones.fontSize.value;
        let milestonesSize = 5; // A BIG NUMBER IS A SMALLER SHAPE

        console.log(matrix);

        // SORT MILESTONES BY TASK ORDER
        for (let i = 0; i < rows.length; i++) {
            for (let j = 0; j < rows.length; j++) {
                let order1 = <string>rows[i].children[0].children[0].children[0].value;
                let order2 = <string>rows[j].children[0].children[0].children[0].value;
                if(Number.parseInt(order1) < Number.parseInt(order2)){
                    var pivot = rows[i];
                    rows[i] = rows[j];
                    rows[j] = pivot;
                }
            }
        }

        // SORT TASKS BY TASK ORDER
        for (let i = 0; i < columns.length; i++) {
            for (let j = 0; j < columns.length; j++) {
                let order1 = <string>columns[i].children[0].children[0].children[0].children[0].value;
                let order2 = <string>columns[j].children[0].children[0].children[0].children[0].value;
                if(Number.parseInt(order1) < Number.parseInt(order2)){
                    var pivot = columns[i];
                    columns[i] = columns[j];
                    columns[j] = pivot;
                }
            }
        }
        // SORT TASKS BY START DATE
        // for (let i = 0; i < columns.length; i++) {
        //     for (let j = 0; j < columns.length; j++) {
        //         if(new Date(<string>columns[i].children[0].children[0].children[0].children[0].value) < new Date(<string>columns[j].children[0].children[0].children[0].children[0].value)){
        //             var pivot = columns[i];
        //             columns[i] = columns[j];
        //             columns[j] = pivot;
        //         }
        //     }
        // }

        console.log("columns", columns);
    
        // Clear previous content
        d3.select(this.target).selectAll("*").remove();

        // CREATE THE SVG LEGENDS
        let legendsSVG = d3.select(this.target)
            .append('svg')
            .attr("width", width)
            .attr("height", height * 0.1)
            .attr("xmlns:xlink", "http://www.w3.org/1999/xlink")
            .style("fill", "red")
            .classed('svg', true)
            .on("contextmenu", (event, d) => this.showContextMenu(event, d));


        for (let i = 0; i < this.statuses.length; i++) {
            console.log("this.statuses[i]", this.statuses[i]);
            this.createLegends(legendsSVG, this.statuses[i].name, this.statuses[i].color, this.visualSettings.milestones.milestonesColor.value.value, (100*i));
        }
        // this.createLegends(legendsSVG, "Not Started", this.visualSettings.tasks.notStarted.value.value, this.visualSettings.milestones.milestonesColor.value.value, 0);
        // this.createLegends(legendsSVG, "In Progress", this.visualSettings.tasks.inProgress.value.value, this.visualSettings.milestones.milestonesColor.value.value, 100);
        // this.createLegends(legendsSVG, "Completed", this.visualSettings.tasks.completed.value.value, this.visualSettings.milestones.milestonesColor.value.value, 200);
        // this.createLegends(legendsSVG, "Over due", this.visualSettings.tasks.overDue.value.value, this.visualSettings.milestones.milestonesColor.value.value, 300);

        // CREATE THE SVG CHART 
        let chartContainer = d3.select(this.target)
            .append("div")
            .style("width", width)
            .style("height", height + "px");

        let processFlowSVG = chartContainer
            .append('svg')
            .attr('id', 'mainSVG')
            // .attr('viewBox', "0 0 "+width+" "+height)
            .attr('preserveAspectRatio', "xMidYMid meet")
            .attr("width", width)
            .attr("height", height)
            .classed('svg', true);
    

        // GET COLUMNS AMOUNT
        let columnsAmount = 0;
        rows.forEach((row) => {
            let tempColumnsAmount = 0;
            let milestoneId = row.value;
            columns.forEach((column) => {
                let taskMilestoneId = column.children[0].children[0].value;
                if(this.level > 0){
                    taskMilestoneId = column.children[0].children[0].children[0].children[0].children[0].children[0].value;
                    tempColumnsAmount++;
                }
                if(milestoneId == taskMilestoneId){
                    tempColumnsAmount++;
                }
            });
            if(columnsAmount < tempColumnsAmount){
                columnsAmount = tempColumnsAmount;
            }
        });

        columnsAmount++; // TO ADD COMPLETE ARROW AT THE END

        // ACTIVATE HORIZONTAL SCROLL IF THERE ARE MORE THAN X TASKS
        let columnsWidth = (((width / milestonesSize * (milestonesSize - 1)) / columnsAmount));
        this.visualSettings.tasks.minAmount.value = Math.max(1, this.visualSettings.tasks.minAmount.value);
        this.visualSettings.tasks.minAmount.value = Math.min(columnsAmount, this.visualSettings.tasks.minAmount.value);
        let minTasksAmount = this.visualSettings.tasks.minAmount.value;

        if(columnsAmount > minTasksAmount){
            columnsWidth = (((width / milestonesSize * (milestonesSize - 1)) / minTasksAmount));
            chartContainer.style("overflow-y", "hidden").style("overflow-x", "scroll");
            processFlowSVG.attr("width", width + ((width / minTasksAmount) * (columnsAmount - minTasksAmount)));
        }else{
            columnsWidth = (((width / milestonesSize * (milestonesSize - 1)) / columnsAmount));
        }

        // CREATE SVG CONTENT
        let mainGroup = processFlowSVG.append("g")
            .classed("mainGroup", true);

        let heightCount = 0;

        if(this.level > 0){

            // DRILL UP ICON
            legendsSVG.append("path")
                .attr("transform", "translate(" + (width - 25) + ", 2)")
                .attr("width", "24")
                .attr("height", "24")
                .attr("stroke", "black")
                .attr("stroke-width", "1.5")
                .attr("stroke-linecap", "round")
                .attr("stroke-linejoin", "round")
                .style("fill", "black")
                .attr("d", "M12 4L6 10M12 4L18 10M12 4V14.5M12 20V17.5")
                .on('click', (event) => {
                    this.level = 0;
                    this.parentId = "";
                    this.parentName = "";
                    this.update(options);
                });

            // PARENT TEXT
            legendsSVG.append("text")
                .text(<string>this.parentName)
                .attr("x", width - 30)
                .attr("y", 20)
                .attr("text-anchor", "end")
                .style("fill", "black")
                .style("font-size", tasksFontSize + "px")
                .on('click', (event) => {
                    this.level = 0;
                    this.parentId = "";
                    this.parentName = "";
                    this.update(options);
                });
        }

        // ACTIVATE VERTICAL SCROLL IF THERE ARE MORE THAN X MILESTONES
        let rowsHeight = height / rows.length;
        this.visualSettings.milestones.minAmount.value = Math.max(1, this.visualSettings.milestones.minAmount.value);
        let minMilestonesAmount = this.visualSettings.milestones.minAmount.value;

        if(rows.length > minMilestonesAmount){
            rowsHeight = height / minMilestonesAmount;
            chartContainer.style("overflow-y", "scroll").style("overflow-x", "hidden");
            processFlowSVG.attr("height", height + ((height / minMilestonesAmount) * (rows.length - minMilestonesAmount)));
        }else{
            rowsHeight = height / rows.length;
        }

        // VALIDATE IF THERE ARE BOTH SCROLLS
        if(rows.length > minMilestonesAmount && columnsAmount > minTasksAmount){
            chartContainer.style("overflow-y", "scroll").style("overflow-x", "scroll");
        }

        let maxRowEffort = 0;

        rows.forEach((row, index) => {
            let milestoneGroup = mainGroup.append("g")
                .classed("milestoneGroup", true)
                .attr("transform", "translate(0, " + (rowsHeight) * heightCount + ")");

            milestoneGroup.on("mouseover", () => this.showMilestoneTooltip(mainGroup, milestoneGroup, height, width, (rowsHeight) - 10, <string>row.children[0].value))
                .on("mouseout", this.hideMilestoneTooltip)
    
            // MILESTONE HEADERS
            let rect = milestoneGroup.append("rect")
                .style("fill", this.visualSettings.milestones.milestonesColor.value.value) //#24487D
                .attr("width", (width / milestonesSize) - 10)
                .attr("height", (rowsHeight) - 10)
                .attr("rx", "10");

            // MILESTONE HEADERS TEXT
            milestoneGroup.append("text")
                .text(this.dotText(<string>row.children[0].value, Number.parseFloat(rect.attr("width")), milestonesFontSize))
                .attr("x", 10)
                .attr("y", Number.parseFloat(rect.attr("height"))/1.8)
                .attr("text-anchor", "start")
                .style("fill", this.visualSettings.milestones.fontColor.value.value)
                .style("font-size", milestonesFontSize + "px");
            
            // ADD TASK VALUES
            let milestoneId = row.value;
            let widthCount = 0;
            let pathShape = "";
            let completedPathShape = "";
            let xTranslate = 0;
            let xTaskText = 0;
            let completedXText = 0;
            let arrowPercentage = 0.1;
            let taskWidthCount = 0;
            let completeShapeHeight = 0;
            let completeShapeWidth = 0;

            let tasks = [];
            let rowEffort = 0;

            columns.forEach((column) => {
                if(milestoneId == column.children[0].children[0].value && column.children[0].children[0].children[0].children[0].children[0].value == this.level){
                    console.log();
                    taskWidthCount++;
                    rowEffort+= Number.parseInt(<string>column.children[0].children[0].children[0].children[0].children[0].children[0].children[0].children[0].value);

                    console.log("maxEffort", maxRowEffort);

                    if(rowEffort > maxRowEffort){
                        maxRowEffort = rowEffort;
                    }
                }
                if(this.level > 0){
                    rowEffort+= Number.parseInt(<string>column.children[0].children[0].children[0].children[0].children[0].children[0].children[0].children[0].value);

                    console.log("maxEffort", maxRowEffort);

                    if(rowEffort > maxRowEffort){
                        maxRowEffort = rowEffort;
                    }
                }
            });

            let tempTaskWidthCount = 0;
            let rowEffortCounter: number = 0;
            let effortUnit = columnsWidth/2;

            if(this.visualSettings.tasks.proportionalView.value){
                processFlowSVG.attr("width", (effortUnit * (maxRowEffort + 3)));
            }else{
                processFlowSVG.attr("width", width + ((width / minTasksAmount) * (columnsAmount - minTasksAmount)));
            }

            columns.forEach((column) => {

                let taskMilestoneId = column.children[0].children[0].value;
                let taskLevel = this.level;

                if(this.level > 0){
                    taskMilestoneId = column.children[0].children[0].children[0].children[0].children[0].children[0].value;
                    taskLevel = this.level + 1;
                    // console.log("milestoneId", milestoneId);
                    // console.log("taskMilestoneId", taskMilestoneId);
                }

                if(milestoneId == taskMilestoneId && column.children[0].children[0].children[0].children[0].children[0].value == taskLevel){
                    
                    let taskStatus = column.children[0].children[0].children[0].value;
                    let shapeColor = "#FFFEFF";
                    let shapeFill = "";

                    // console.log("Task Name and taskStatus", column.children[0].value + ", " + taskStatus);

                    if(this.visualSettings.tasks.tasksShape.value == "parallellogram"){
                        this.taskShapeShadowInclination = "55";
                    }else{
                        this.taskShapeShadowInclination = "25";
                    }

                    this.statuses.forEach(status => {
                        if(status.id == taskStatus.toString()){
                            shapeColor = status.color;
                        }
                    });

                    // TASKS GRADIENT
                    let defs = mainGroup.append("defs");
                    switch(taskStatus.toString()){
                        case "0": // NOT STARTED
                            // shapeColor = this.visualSettings.tasks.notStarted.value.value;
                            shapeFill = "URL(#" + this.createTaskGradients(defs, shapeColor, 0) + ")";
                            break;

                        case "1": // IN PROGRESS
                            // shapeColor = this.visualSettings.tasks.inProgress.value.value;
                            shapeFill = "URL(#" + this.createTaskGradients(defs, shapeColor, 1) + ")";
                            break;

                        case "2": // COMPLETED
                            // shapeColor = this.visualSettings.tasks.completed.value.value;
                            shapeFill = "URL(#" + this.createTaskGradients(defs, shapeColor, 2) + ")";
                            break;

                        case "3": // OVER DUE
                            // shapeColor = this.visualSettings.tasks.overDue.value.value;
                            shapeFill = "URL(#" + this.createTaskGradients(defs, shapeColor, 3) + ")";
                            break;

                        default: // DEFAULT - NOT STARTED
                            // shapeColor = this.visualSettings.tasks.notStarted.value.value;
                            break;
                    }
                        
                    // console.log("taskStatus", taskStatus);

                    let shapeHeight = ((rowsHeight) - 25);
                    completeShapeHeight = shapeHeight;
                    let shapeMidHeight = (shapeHeight / 2);
                    let shapeWidth = columnsWidth;

                    // PROPORTIONAL TASK VIEW
                    let effort = Number.parseInt(<string>column.children[0].children[0].children[0].children[0].children[0].children[0].children[0].children[0].value);                    
                    console.log("Effort", effort);
                    if (this.visualSettings.tasks.proportionalView.value) {                        
                        shapeWidth = effortUnit * effort;
                        completeShapeWidth = effortUnit*2;
                    }else{
                        shapeWidth = columnsWidth;
                        completeShapeWidth = shapeWidth;
                    }
                    let horizontalFinish = shapeWidth - 10; //(shapeWidth * (1 - arrowPercentage));
                    let horizontalBegin = 10; //(shapeWidth * arrowPercentage);

                    tempTaskWidthCount++;
                    widthCount = tempTaskWidthCount-1;

                    if(widthCount == 0){
                        if (this.visualSettings.tasks.proportionalView.value) {
                            xTranslate = ((effortUnit * rowEffortCounter) + (width / milestonesSize));
                        }else{
                            xTranslate = ((shapeWidth * widthCount) + (width / milestonesSize));
                        }
                        
                        switch(this.visualSettings.tasks.tasksShape.value){
                            case "arrow":
                                //<path d="M0 50V0H75L102.5 25L75 50H0Z" fill="#B8B8B8"/>
                                pathShape = "M0 "+shapeHeight+"V0H"+horizontalFinish+"L"+shapeWidth+" "+shapeMidHeight+"L"+horizontalFinish+" "+shapeHeight+"H0Z";
                                break;
                            case "rectangle":
                                // <path d="M75 50H0 L0 0H75Z" fill="#D9D9D9"/>
                                pathShape = "M"+horizontalFinish+" "+shapeHeight+"H0"+"L0 0H"+horizontalFinish+"Z";
                                break;
                            case "parallellogram":
                                // <path d="M95 50H0 L0 0H75Z" fill="#D9D9D9"/>                        
                                pathShape = "M"+(horizontalFinish + 30)+" "+shapeHeight+"H0"+"L0 0H"+horizontalFinish+"Z";
                                break;
                        }
                        xTaskText = 10;
                        shapeFill = shapeColor;
                    }else{
                        if (this.visualSettings.tasks.proportionalView.value) {
                            xTranslate = (((effortUnit * (1 - arrowPercentage)) * rowEffortCounter) + (width / milestonesSize)) - 3;
                        }else{
                            xTranslate = (((shapeWidth * (1 - arrowPercentage)) * widthCount) + (width / milestonesSize)) - 3;
                        }
                        
                        switch(this.visualSettings.tasks.tasksShape.value){
                            case "arrow":
                                //<path d="M75 50H0L27.5 25L0 0H75L102.5 25L75 50Z" fill="#D9D9D9"/>
                                pathShape = "M"+horizontalFinish+" "+shapeHeight+"H0L"+horizontalBegin+" "+shapeMidHeight+"L0 0H"+horizontalFinish+"L"+shapeWidth+" "+shapeMidHeight+"L"+horizontalFinish+" "+shapeHeight+"Z";

                                // Completed shape
                                horizontalFinish = (completeShapeWidth * (1 - arrowPercentage));
                                horizontalBegin = (completeShapeWidth * arrowPercentage);
                                completedPathShape = "M"+horizontalFinish+" "+shapeHeight+"H0L"+horizontalBegin+" "+shapeMidHeight+"L0 0H"+horizontalFinish+"L"+completeShapeWidth+" "+shapeMidHeight+"L"+horizontalFinish+" "+shapeHeight+"Z";
                                break;
                            case "rectangle":
                                // <path d="M75 50H0 L0 0H75Z" fill="#D9D9D9"/>                        
                                pathShape = "M"+horizontalFinish+" "+shapeHeight+"H0"+"L0 0H"+horizontalFinish+"Z";

                                // Completed shape
                                horizontalFinish = (completeShapeWidth * (1 - arrowPercentage));
                                horizontalBegin = (completeShapeWidth * arrowPercentage);
                                completedPathShape = "M"+horizontalFinish+" "+shapeHeight+"H0"+"L0 0H"+horizontalFinish+"Z";
                                break;
                            case "parallellogram":
                                // <path d="M75 50H0 L0 0H75Z" fill="#D9D9D9"/>                        
                                pathShape = "M"+(horizontalFinish + 30)+" "+shapeHeight+"H30"+"L0 0H"+horizontalFinish+"Z";

                                // Completed shape
                                horizontalFinish = (completeShapeWidth * (1 - arrowPercentage));
                                horizontalBegin = (completeShapeWidth * arrowPercentage);
                                completedPathShape = "M"+(horizontalFinish + 30)+" "+shapeHeight+"H30"+"L0 0H"+horizontalFinish+"Z";
                                break;
                        }
                        xTaskText = (shapeWidth * arrowPercentage) + 5;
                    }
                    completedXText = (shapeWidth * arrowPercentage) + 5;

                    // TASK GROUP
                    let taskGroup = mainGroup.append("g")
                        .classed("taskGroup", true)
                        .attr("transform", "translate(" + xTranslate + ", " + (((rowsHeight) * heightCount) + 7.5) + ")");  // Hide tooltip on mouse out;

                    taskGroup.on("mouseover", () => this.showTooltip(mainGroup, taskGroup, height, width, shapeHeight, column))
                        .on("mouseout", this.hideTooltip);

                    const selectionId = this.host.createSelectionIdBuilder()
                    .withMatrixNode(row, matrix.rows.levels)
                    .createSelectionId();
        
                    const data: DataPoint[] = [];
                    
                    data.push({
                        category: <string>column.children[0].value.toString(),
                        selectionId: selectionId
                    });
        
                    console.log("DATA", data);

                    // TASK SHAPE
                    taskGroup.selectAll('g')
                        .data(data)
                        .enter()
                        .append("path")
                        .style("fill", shapeFill)
                        .style("stroke", this.visualSettings.milestones.milestonesColor.value.value)
                        .style("stroke-width", 1)
                        .attr("d", pathShape)
                        .on('click', (event, d: DataPoint) => {
                            this.selectionManager.select(d.selectionId).then((ids: ISelectionId[]) => {
                                // if (ids.length > 0) {
                                //     d3.selectAll('path').style('opacity', 0.5);
                                //     d3.select(event.target).style('opacity', 1);
                                // } else {
                                //     d3.selectAll('path').style('opacity', 1);
                                // }
                                this.level++;
                                this.oldParentId = this.parentId;
                                this.oldParentName = this.parentName;
                                this.parentId = <string>column.value;
                                this.parentName = <string>column.children[0].value;
                                this.update(options);
                            });
                        })
                        .on('contextmenu', (event, d: DataPoint) => {
                            this.selectionManager.showContextMenu(d.selectionId, { x: event.clientX, y: event.clientY });
                            event.preventDefault();
                        });

                    this.parentIds.forEach(parent => {
                        if(parent == column.value){
                            // DRILL DOWN ICON
                            taskGroup.append("path")
                                .attr("transform", "translate(" + (shapeWidth - 40) + ", 2)")
                                .attr("width", "24")
                                .attr("height", "24")
                                .attr("stroke", this.visualSettings.tasks.fontColor.value.value)
                                .attr("stroke-width", "1.5")
                                .attr("stroke-linecap", "round")
                                .attr("stroke-linejoin", "round")
                                .style("fill", this.visualSettings.tasks.fontColor.value.value)
                                .attr("d", "M12 20L18 14M12 20L6 14M12 20L12 9.5M12 4L12 6.5");
                        }
                    });

                    // TASK TEXT
                    taskGroup.append("text")
                        .text(this.dotText(<string>column.children[0].value, shapeWidth, tasksFontSize))
                        .attr("x", xTaskText)
                        .attr("y", shapeHeight/1.8)
                        .attr("text-anchor", "left")
                        .style("fill", <string>this.visualSettings.tasks.fontColor.value.value)
                        .style("font-size", tasksFontSize + "px");

                    rowEffortCounter+= effort;
                    console.log("rowEffortCounter", rowEffortCounter);
                }
                
                if(widthCount == columnsAmount - 2){
                    widthCount = 0;
                }else{
                    widthCount++;
                }
            });

            // ADD COMPLETED SHAPE OF MILESTONE
            if(<string>row.children[0].children[0].value == "1"){
                // ------------------------------------ IF MILESTONE IS COMPLETED

                if (this.visualSettings.tasks.proportionalView.value) {
                    xTranslate = (((effortUnit * (1 - arrowPercentage)) * rowEffortCounter) + (width / milestonesSize)) - 3;
                }else{
                    xTranslate = (((completeShapeWidth * (1 - arrowPercentage)) * taskWidthCount) + (width / milestonesSize)) - 3;
                }

                // COMPLETE MILESTONE GRADIENT
                let defs = mainGroup.append("defs");
                let gradient = defs.append("linearGradient")
                    .attr("id", "CompleteMilestoneGradient")
                    .attr("x1", "102")
                    .attr("y1", "25")
                    .attr("x2", "-8.07116e-07")
                    .attr("y2", "25")
                    .attr("gradientUnits", "userSpaceOnUse");
                let stop1 = gradient.append("stop")
                    .attr("offset", "0.7")
                    .attr("stop-color", this.visualSettings.milestones.milestonesColor.value.value);
                let stop2 = gradient.append("stop")
                    .attr("offset", "1")
                    .attr("stop-color", this.adjustHexColor(this.visualSettings.milestones.milestonesColor.value.value, -30));

                // TASK GROUP
                let taskGroup = mainGroup.append("g")
                    .classed("taskGroup", true)
                    .attr("transform", "translate(" + xTranslate + ", " + (((rowsHeight) * heightCount) + 7.5) + ")");

                // TASK SHAPE
                taskGroup.append("path")
                    .style("fill", "URL(#CompleteMilestoneGradient)")
                    .style("stroke", this.visualSettings.milestones.milestonesColor.value.value)
                    .style("stroke-width", 1)
                    .attr("d", completedPathShape);

                // TASK TEXT
                taskGroup.append("text")
                    .text("Complete")
                    .attr("x", completedXText)
                    .attr("y", completeShapeHeight/1.8)
                    .attr("text-anchor", "left")
                    .style("fill", this.visualSettings.milestones.fontColor.value.value)
                    .style("font-size", tasksFontSize + "px");
                // ------------------------------------ IF MILESTONE IS COMPLETED
            }

            rowEffortCounter = 0;
            taskWidthCount = 0;
            tempTaskWidthCount = 0;
            heightCount++;
        });
        

        //----------------------- EXPORT CANVAS AS PDF -----------------------------------------------------------

        // // Step 1: Create a hidden canvas element
        // const canvas = document.createElement('canvas');
        // const ctx = canvas.getContext('2d');

        // // Step 2: Set canvas size to match your custom visual size
        // canvas.width = Number.parseFloat(processFlowSVG.attr("width"));
        // canvas.height = Number.parseFloat(processFlowSVG.attr("height"));
        // // canvas.width = options.viewport.width;
        // // canvas.height = options.viewport.height;

        // // Step 3: Draw your visual content onto the canvas
        // // (For example, if you are using D3.js or other rendering library, draw your visual here)

        // const svg = document.querySelector('#mainSVG'); // The SVG element
        // const svgData = new XMLSerializer().serializeToString(svg);

        // const img = new Image();
        // img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgData);

        // ctx.drawImage(img, 0, 0);

        // // Step 4: Convert canvas content to PNG
        // const dataURL = canvas.toDataURL("image/png"); 

        // // let link = legendsSVG.append("a")
        // //     .attr("xlink:href", dataURL)
        // //     .attr("target", "_blank");

        // // let toPng = legendsSVG.append("circle")
        // //     .attr("fill", "purple")
        // //     .style("stroke", "black")
        // //     .style("stroke-width", 1)
        // //     .attr("r", 6)
        // //     .attr("cx", width - 50)
        // //     .attr("cy", Number.parseFloat(legendsSVG.attr("height"))/2)
        // //     .on("click", () => {
        // //         navigator.clipboard.writeText(dataURL);
        // //         console.log("dataURL", dataURL);
        // //     });

        // // link.append("text")
        // //     .attr("text", "↓PNG")
        // //     .attr("x", width*0.9)
        // //     .attr("y", 5)
        // //     .attr("fill", "black");

        //----------------------- EXPORT CANVAS AS PDF -----------------------------------------------------------

        this.events.renderingFinished(options);
    }

    // ADD ELLIPSIS TO TEXTS
    dotText(text, size, fontSize){
        let newText = text;

        var chAmount = text.length;
        var characters = text.split('');
        var wAmount = characters.length;

        var newSize = size/(fontSize/1.6);

        while(chAmount > newSize){
            characters.pop();
            newText = characters.join("");
            chAmount = newText.length;
        }

        if(wAmount != characters.length){
            newText += "...";
        }

        // console.log("words", characters);

        return newText;
    }

    // WRAP TOOLTIP LABEL TEXT
    wrapText(text, size, fontSize, titleLabels, initialWordsCount, type){
        let newText = text;

        // console.log("WRAP TEXT", text);

        
        var words = text.split(/\s+/);
        var chars = text.split("");
        var wAmount = words.length;
        var chAmount = chars.length;
        var initialCharsAmount = chAmount;

        if(initialWordsCount == 0){
            initialWordsCount = words.length;
        }

        var newSize = size/(fontSize/1.6);
        // console.log("newSize", newSize);
        // console.log("chars", chars);
        // console.log("chAmount", chAmount);

        if(type == "WORDS"){
            while(chAmount > newSize){
                words.pop();
                newText = words.join(" ");
                chAmount = newText.length;
            }

            titleLabels.push(newText);
            // console.log("WRAP NEW TEXT", newText);

            if(wAmount != words.length){
                let otherText = text.replace(newText, "");
                this.wrapText(otherText, size, fontSize, titleLabels, initialWordsCount, type);
            }
        }else if(type == "CHAR"){
            while(chAmount > newSize - 2){
                chars.pop();
                newText = chars.join("");
                chAmount = newText.length;
            }

            titleLabels.push(newText);
            // console.log("WRAP NEW TEXT", newText);

            if(initialCharsAmount != chars.length){
                let otherText = text.replace(newText, "");
                this.wrapText(otherText, size, fontSize, titleLabels, initialWordsCount, type);
            }
        }

        return titleLabels;
    }

    // TOOLTIP
    showTooltip(mainGroup, taskGroup, height, width, shapeHeight, column) {
        // console.log("showTooltip", info);

        let parentTransform = taskGroup.attr("transform");
        let values = parentTransform.split("(");
        values = values[1].split(")");
        values = values[0].split(",");

        let x = Number.parseFloat(values[0].replace(/\s+/g, '')) + 30;
        let y = Number.parseFloat(values[1].replace(/\s+/g, '')) + (shapeHeight * 0.9);

        let tooltip = mainGroup.append("g")
            .classed("tooltip", true)
            .style("display", "block")
            .style("z-index", "1000");

        if(y < height/2){
            tooltip.attr("transform", "translate("+x+", "+y+")");
        }else{
            tooltip.attr("transform", "translate("+x+", "+ (y-(shapeHeight * 2.5)) +")");
        }

        let tooltipFill = "";
        let status = "";
        
        this.statuses.forEach(statusRow => {
            if(statusRow.id == column.children[0].children[0].children[0].value.toString()){
                tooltipFill = statusRow.color;
                status = statusRow.name;
                console.log("Tooltip status", statusRow);
            }
        });

        let count = true;
        let field = column.children[0].children[0].children[0].children[0];
        let labels = ["Name:", "Status:"];
        let data = [column.children[0].value, status];

        let counter = 0;

        // FILL TOOLTIP ARRAYS WITH DATA
        while(count){
            if(field.childIdentityFields){
                if(counter > 1){
                    labels.push(field.childIdentityFields[0].ref+":");
                    data.push(field.children[0].value);
                }
                field = field.children[0];
            }else{
                count = false;
            }
            counter++;
        }

        // console.log("labels", labels);
        // console.log("data", data);

        let spacing = 55;

        let titleHeightLines = 0;

        // let fontSize = Math.min(width, height) / 30;
        let fontSize = 10;

        let textWrappedAmount = 0;
        let tooltipBg = null;

        for (let i = 0; i < labels.length - 3; i++) {

            if(i == 0){
                let titleWords = [];

                titleWords = this.wrapText(data[i], width * 0.2, fontSize, [], 0, "WORDS");
                titleHeightLines = titleWords.length - 1;

                // console.log("wrapText", titleWords);

                tooltipBg = tooltip.append("rect")
                    .classed("tooltip", true)
                    .style("fill", this.adjustHexColor(tooltipFill, 10))
                    .style("stroke", this.visualSettings.milestones.milestonesColor.value.value)
                    .style("stroke-width", 1)
                    // .style("fill", "#000000")
                    // .style("fill-opacity", "0.8")
                    .attr("width", width * 0.2)
                    .attr("height", (50 + (25 * ((labels.length - 2) + titleHeightLines))))
                    .attr("rx", "5");

                for (let i = 0; i < titleWords.length; i++) {
                    tooltip.append("text")
                        .text(<string>titleWords[i])
                        .attr("x", 10)
                        // .attr("x", (width*0.1) - 2)
                        .attr("y", 20 + (i*16))
                        .attr("text-anchor", "start")
                        .style("fill", this.visualSettings.tasks.fontColor.value.value)
                        .style("display", "block")
                        .style("font-size", fontSize)
                        .style("font-weight", "bold")
                        .classed("tooltipText", true);
                    
                }
            }else{
                let tooltipLabel = tooltip.append("text")
                .text(<string>labels[i])
                .attr("x", 10)
                // .attr("x", (width*0.1) - 2)
                .attr("y", 20 + ((i+titleHeightLines+textWrappedAmount)*22))
                .attr("text-anchor", "start")
                .style("fill", this.visualSettings.tasks.fontColor.value.value)
                .style("display", "block")
                .style("font-size", fontSize)
                .style("font-weight", "bold")
                .classed("tooltipText", true);

                spacing = labels[i].trim().length * fontSize;

                let textWrapped = this.wrapText(data[i].toString(), (width * 0.2) - (spacing/2), fontSize, [], 0, "WORDS");
                // console.log("textWrapped", textWrapped);

                for (let c = 0; c < textWrapped.length; c++) {
                    // console.log("textWrappedAmount", textWrappedAmount);

                    tooltip.append("text")
                        .text(textWrapped[c])
                        .attr("x", (spacing / 1.6) + 10)
                        // .attr("x", (width*0.1) + 2)
                        .attr("y", 20 + ((i+titleHeightLines+textWrappedAmount)*22))
                        .attr("text-anchor", "start")
                        .style("fill", this.visualSettings.tasks.fontColor.value.value)
                        .style("display", "block")
                        .style("font-size", fontSize)
                        .classed("tooltipText", true);

                        if(textWrapped.length > 1 && c < textWrapped.length - 1){
                            textWrappedAmount++;
                        }
                } 
            }
        }

        tooltip.attr("height", (50 + (25 * ((labels.length - 5) + titleHeightLines + textWrappedAmount))));
        tooltipBg.attr("height", (50 + (25 * ((labels.length - 5) + titleHeightLines + textWrappedAmount))));
        tooltip.attr("height", (50 + (25 * ((labels.length - 5) + titleHeightLines))));
        if(y < height/2){
            tooltip.attr("transform", "translate("+x+", "+y+")");
        }else{
            tooltip.attr("transform", "translate("+x+", "+ (y-(shapeHeight*0.8 + Number.parseFloat(tooltip.attr("height")))) +")");
        }
    }

    showMilestoneTooltip(mainGroup, taskGroup, height, width, shapeHeight, text) {
        // console.log("showTooltip", info);

        let parentTransform = taskGroup.attr("transform");
        let values = parentTransform.split("(");
        values = values[1].split(")");
        values = values[0].split(",");

        let x = Number.parseFloat(values[0].replace(/\s+/g, '')) + 30;
        let y = Number.parseFloat(values[1].replace(/\s+/g, '')) + 50;

        let tooltip = mainGroup.append("g")
            .classed("milestoneTooltip", true)
            .style("display", "block")
            .style("z-index", "1000");

        if(y < height/2){
            tooltip.attr("transform", "translate("+x+", "+y+")");
        }else{
            tooltip.attr("transform", "translate("+x+", "+ (y-70) +")");
        }

        // let fontSize = Math.min(width, height) / 40;
        let fontSize = 10;

        // console.log("wrapText", titleWords);

        tooltip.append("rect")
            .classed("milestoneTooltip", true)
            .style("fill", "#000000")
            .style("fill-opacity", "0.9")
            // .attr("width", width * 0.2)
            .attr("width", text.length*(fontSize/1.6))
            .attr("height", 35)
            .attr("rx", "5");

        tooltip.append("text")
            .text(text)
            .attr("x", 10)
            // .attr("x", (width*0.1) - 2)
            .attr("y", 20)
            .attr("text-anchor", "start")
            .style("fill", "white")
            .style("display", "block")
            .style("font-size", fontSize)
            .style("font-weight", "bold")
            .classed("tooltipText", true);
    }

    hideMilestoneTooltip() {
        // console.log("hideTooltip");
        d3.select(".milestoneTooltip").remove();
    }
    hideTooltip() {
        // console.log("hideTooltip");
        d3.select(".tooltip").remove();
    }

    createTaskGradients(defs, shapeColor, num){
        let id = "TasksGradient"+num;
        let gradient = d3.select(".defs").select("#"+id);
        if(gradient.empty()){
            gradient = defs.append("linearGradient")
                .attr("id", id)
                .attr("x1", "102")
                .attr("y1", "25")
                .attr("x2", "-8.07116e-07")
                .attr("y2", this.taskShapeShadowInclination)
                .attr("gradientUnits", "userSpaceOnUse");
            gradient.append("stop")
                .attr("offset", "0.75")
                .attr("stop-color", shapeColor);
            gradient.append("stop")
                .attr("offset", "1")
                .attr("stop-color", this.adjustHexColor(shapeColor, -30));
        }

        return id;
    }

    createLegends(legendsSVG, text, fillColor, strokeColor, position){
        legendsSVG.append("circle")
            .attr("fill", fillColor)
            .style("stroke", strokeColor)
            .style("stroke-width", 1)
            .attr("r", 6)
            .attr("cx", 20+position)
            .attr("cy", Number.parseFloat(legendsSVG.attr("height"))/2);
        legendsSVG.append("text")
            .text(text)
            .attr("text-anchor", "left")
            .style("fill", "black")
            .style("font-size", 12 + "px")
            .attr("x", 35+position)
            .attr("y", Number.parseFloat(legendsSVG.attr("height"))/1.58);
    }

    adjustHexColor(hex, percent) {
        // Ensure hex is a valid string and remove the hash if present
        let cleanHex = hex.replace(/^#/, '');
    
        // If the hex is shorthand (like "#abc"), expand it to full form
        if (cleanHex.length === 3) {
            cleanHex = cleanHex.split('').map(c => c + c).join('');
        }
    
        // Parse the red, green, and blue values from the hex string
        let r = parseInt(cleanHex.substring(0, 2), 16);
        let g = parseInt(cleanHex.substring(2, 4), 16);
        let b = parseInt(cleanHex.substring(4, 6), 16);
    
        // Adjust the color brightness by the given percentage
        r = Math.min(255, Math.max(0, Math.round(r * (100 + percent) / 100)));
        g = Math.min(255, Math.max(0, Math.round(g * (100 + percent) / 100)));
        b = Math.min(255, Math.max(0, Math.round(b * (100 + percent) / 100)));
    
        // Convert back to hex and return the adjusted color
        return `#${(1 << 24 | r << 16 | g << 8 | b).toString(16).slice(1)}`;
    }
    
    public getFormattingModel(): powerbi.visuals.FormattingModel {
        return this.formattingSettingsService.buildFormattingModel(this.visualSettings);
    }

    private showContextMenu(event: MouseEvent, dataPoint: any) {
        const selectionId: ISelectionId = this.host.createSelectionIdBuilder()
            .withCategory(dataPoint.category, 0)
            .createSelectionId();
    
        // Use the selection manager to handle context menu
        this.selectionManager.showContextMenu(selectionId, {
            x: event.clientX,
            y: event.clientY
        });
    }

    private applyHighContrastColors() {
        // Check if high contrast mode is enabled
        if (this.colorPalette.isHighContrast) {
            // Retrieve high contrast foreground and background colors
            const foregroundColor = this.colorPalette.foreground.value;
            const backgroundColor = this.colorPalette.background.value;

            // Apply colors to your visual's elements
            this.target.style.backgroundColor = backgroundColor;
            this.target.style.color = foregroundColor;

            // Additional example of using foreground color in a chart or other elements
            d3.select(this.target).selectAll("circle")
                .style("fill", foregroundColor)
                .style("stroke", backgroundColor);
        } else {
            // Default colors if high contrast mode is not enabled
            this.target.style.backgroundColor = "white";
            this.target.style.color = "black";
        }
    }

    private handleContextMenu() {
        this.rootSelection.on('contextmenu', (event: PointerEvent, dataPoint) => {
            this.selectionManager.showContextMenu(dataPoint ? dataPoint : {}, { x: event.clientX, y: event.clientY });
            event.preventDefault();
        });
    }

}