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

import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

export class MilestoneSettings extends FormattingSettingsCard{
    public milestonesColor = new formattingSettings.ColorPicker({
        name: "milestonesColor",
        displayName: "Color",
        value: { value: "#24487D" },
        // value: { value: "#085462" },
        visible: true
    });

    public minAmount = new formattingSettings.NumUpDown({
        name: "minAmount",
        displayName: "Vertical scroll after",
        value: 5,
        visible: true
    });

    public fontSize = new formattingSettings.NumUpDown({
        name: "fontSize",
        displayName: "Font size",
        value: 12,
        visible: true
    });

    public fontColor = new formattingSettings.ColorPicker({
        name: "fontColor",
        displayName: "Font color",
        value: { value: "#FFFFFF" },
        visible: true
    });

    public name: string = "milestones";
    public displayName: string = "Milestones";
    public visible: boolean = true;
    public slices: FormattingSettingsSlice[] = [this.minAmount, this.fontSize, this.milestonesColor, this.fontColor]
}

export class TasksSettings extends FormattingSettingsCard{

    public tasksShape = new formattingSettings.AutoDropdown({
        name: "tasksShape",
        displayName: "Tasks Shape",
        value: "arrow",
        visible: true
    });

    public proportionalView = new formattingSettings.ToggleSwitch({
        name: "proportionalView",
        displayName: "Proportional View",
        value: false,
        visible: true
    }); 

    public minAmount = new formattingSettings.NumUpDown({
        name: "minAmount",
        displayName: "Horizontal scroll after",
        value: 5,
        visible: true
    });

    public fontSize = new formattingSettings.NumUpDown({
        name: "fontSize",
        displayName: "Font size",
        value: 12,
        visible: true
    });

    public fontColor = new formattingSettings.ColorPicker({
        name: "fontColor",
        displayName: "Font color",
        value: { value: "#000000" },
        visible: true
    });
    
    public notStarted = new formattingSettings.ColorPicker({
        name: "notStarted",
        displayName: "Not Started",
        value: { value: "#FFFEFF" },
        // value: { value: "#FFFEFF" },
        visible: true
    });
    public inProgress = new formattingSettings.ColorPicker({
        name: "inProgress",
        displayName: "In Progress",
        value: { value: "#BBCDE8" },
        // value: { value: "#B8DDDC" },
        visible: true
    });
    public completed = new formattingSettings.ColorPicker({
        name: "completed",
        displayName: "Completed",
        value: { value: "#C6D79E" },
        // value: { value: "#38E4E2" },
        visible: true
    });
    public overDue = new formattingSettings.ColorPicker({
        name: "overDue",
        displayName: "Over due",
        value: { value: "#E8BBBB" },
        // value: { value: "#E8BBBB" },
        visible: true
    });

    public name: string = "tasks";
    public displayName: string = "Tasks";
    public visible: boolean = true;
    public slices: FormattingSettingsSlice[] = [this.tasksShape, this.proportionalView, this.minAmount, this.fontSize, this.fontColor]
}

export class VisualSettings extends FormattingSettingsModel {
    public milestones: MilestoneSettings = new MilestoneSettings();
    public tasks: TasksSettings = new TasksSettings();
    public cards: FormattingSettingsCard[] = [this.milestones, this.tasks];
}
