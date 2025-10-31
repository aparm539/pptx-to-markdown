import { App, PluginSettingTab, Setting } from "obsidian";
import type PptxToMarkdownPlugin from "./main";

export interface PluginSettings {
  pythonPath: string;
  defaultOutputDir: string;
}

export const DEFAULT_SETTINGS: PluginSettings = {
  pythonPath: "python3",
  defaultOutputDir: ""
};

export class PptxToMarkdownSettingTab extends PluginSettingTab {
  plugin: PptxToMarkdownPlugin;

  constructor(app: App, plugin: PptxToMarkdownPlugin) {
    super(app, plugin);
    this.plugin = plugin;
  }

  display(): void {
    const { containerEl } = this;
    containerEl.empty();

    containerEl.createEl("h2", { text: "PPTX to Markdown" });

    new Setting(containerEl)
      .setName("Python executable")
      .setDesc("Path to the Python interpreter that has python-pptx and Pillow installed.")
      .addText((text) =>
        text
          .setPlaceholder("python3")
          .setValue(this.plugin.settings.pythonPath)
          .onChange(async (value) => {
            this.plugin.settings.pythonPath = value.trim() || "python3";
            await this.plugin.saveSettings();
          })
      );

    new Setting(containerEl)
      .setName("Default output folder")
      .setDesc(
        "Vault-relative folder where converted Markdown files are stored by default. Leave blank to choose each time."
      )
      .addText((text) =>
        text
          .setPlaceholder("Notes/PPT Exports")
          .setValue(this.plugin.settings.defaultOutputDir)
          .onChange(async (value) => {
            this.plugin.settings.defaultOutputDir = value.trim();
            await this.plugin.saveSettings();
          })
      );
  }
}

