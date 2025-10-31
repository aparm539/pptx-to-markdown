'use strict';

var obsidian = require('obsidian');
var child_process = require('child_process');
var fs = require('fs');
var path = require('path');

function _interopNamespaceDefault(e) {
    var n = Object.create(null);
    if (e) {
        Object.keys(e).forEach(function (k) {
            if (k !== 'default') {
                var d = Object.getOwnPropertyDescriptor(e, k);
                Object.defineProperty(n, k, d.get ? d : {
                    enumerable: true,
                    get: function () { return e[k]; }
                });
            }
        });
    }
    n.default = e;
    return Object.freeze(n);
}

var path__namespace = /*#__PURE__*/_interopNamespaceDefault(path);

class FolderSuggestModal extends obsidian.FuzzySuggestModal {
    constructor(app, initialFolderPath) {
        super(app);
        this.initialFolderPath = initialFolderPath;
        this.hasResolved = false;
        this.setPlaceholder("Select target folder");
    }
    getItems() {
        const folders = this.app.vault
            .getAllLoadedFiles()
            .filter((file) => file instanceof obsidian.TFolder);
        const root = this.app.vault.getRoot();
        if (!folders.includes(root)) {
            folders.unshift(root);
        }
        return folders;
    }
    getItemText(item) {
        return item.path || "/";
    }
    onOpen() {
        super.onOpen();
        if (this.initialFolderPath) {
            this.inputEl.value = this.initialFolderPath;
            this.inputEl.select();
        }
    }
    onChooseItem(item) {
        this.hasResolved = true;
        this.resolveSelection(item);
    }
    onClose() {
        window.setTimeout(() => {
            if (!this.hasResolved) {
                this.resolveSelection(null);
            }
        }, 0);
    }
    async openAndGetResult() {
        return new Promise((resolve) => {
            this.resolveSelection = resolve;
            this.hasResolved = false;
            this.open();
        });
    }
}
class ConversionProgressModal extends obsidian.Modal {
    onOpen() {
        const { contentEl } = this;
        this.titleElRef = contentEl.createEl("h3", { text: "Converting PowerPoint..." });
        const progressBar = contentEl.createDiv({ cls: "pptx-md-progress" });
        progressBar.setCssStyles({
            position: "relative",
            height: "10px",
            background: "var(--background-modifier-border)",
            borderRadius: "4px",
            overflow: "hidden",
            marginBottom: "8px"
        });
        this.progressBarInner = progressBar.createDiv();
        this.progressBarInner.setCssStyles({
            height: "100%",
            width: "0%",
            background: "var(--interactive-accent)",
            transition: "width 150ms ease"
        });
        this.statusEl = contentEl.createEl("div", { text: "Starting..." });
        this.statusEl.setCssStyles({ marginBottom: "8px", opacity: "0.9" });
        this.logEl = contentEl.createEl("pre");
        this.logEl.setCssStyles({
            maxHeight: "240px",
            overflow: "auto",
            whiteSpace: "pre-wrap",
            background: "var(--background-secondary)",
            padding: "8px",
            borderRadius: "4px"
        });
    }
    setTitleText(text) {
        this.titleElRef.setText(text);
    }
    setStatus(text) {
        this.statusEl.setText(text);
    }
    setProgress(percent) {
        const p = Math.max(0, Math.min(100, Math.floor(percent)));
        this.progressBarInner.style.width = `${p}%`;
    }
    appendLog(line) {
        this.logEl.appendText((this.logEl.textContent ? "\n" : "") + line);
        this.logEl.scrollTo({ top: this.logEl.scrollHeight });
    }
}

const DEFAULT_SETTINGS = {
    pythonPath: "python3",
    defaultOutputDir: ""
};
class PptxToMarkdownSettingTab extends obsidian.PluginSettingTab {
    constructor(app, plugin) {
        super(app, plugin);
        this.plugin = plugin;
    }
    display() {
        const { containerEl } = this;
        containerEl.empty();
        containerEl.createEl("h2", { text: "PPTX to Markdown" });
        new obsidian.Setting(containerEl)
            .setName("Python executable")
            .setDesc("Path to the Python interpreter that has python-pptx and Pillow installed.")
            .addText((text) => text
            .setPlaceholder("python3")
            .setValue(this.plugin.settings.pythonPath)
            .onChange(async (value) => {
            this.plugin.settings.pythonPath = value.trim() || "python3";
            await this.plugin.saveSettings();
        }));
        new obsidian.Setting(containerEl)
            .setName("Default output folder")
            .setDesc("Vault-relative folder where converted Markdown files are stored by default. Leave blank to choose each time.")
            .addText((text) => text
            .setPlaceholder("Notes/PPT Exports")
            .setValue(this.plugin.settings.defaultOutputDir)
            .onChange(async (value) => {
            this.plugin.settings.defaultOutputDir = value.trim();
            await this.plugin.saveSettings();
        }));
    }
}

class PptxToMarkdownPlugin extends obsidian.Plugin {
    constructor() {
        super(...arguments);
        this.settings = DEFAULT_SETTINGS;
    }
    async onload() {
        await this.loadSettings();
        this.addSettingTab(new PptxToMarkdownSettingTab(this.app, this));
        this.addCommand({
            id: "convert-pptx-to-markdown",
            name: "Convert PowerPoint to Markdown",
            callback: () => this.handleConvertCommand()
        });
    }
    async handleConvertCommand() {
        const progress = new ConversionProgressModal(this.app);
        progress.open();
        progress.setStatus("Preparing environment...");
        progress.setProgress(5);
        const pythonInterpreter = await this.ensurePythonEnvironment();
        progress.setStatus("Environment ready. Selecting files...");
        progress.setProgress(15);
        const picked = await this.pickExternalPowerPointFile();
        if (!picked) {
            progress.setStatus("No file selected.");
            progress.setProgress(15);
            // keep modal visible briefly so user can see the message
            await new Promise((r) => window.setTimeout(r, 1200));
            progress.close();
            return;
        }
        progress.setStatus(`Selected: ${picked.absolutePath}`);
        progress.setProgress(25);
        const targetFolder = await this.selectOutputFolder();
        if (!targetFolder) {
            progress.setStatus("No output folder selected.");
            progress.setProgress(25);
            await new Promise((r) => window.setTimeout(r, 1200));
            progress.close();
            return;
        }
        progress.setStatus(`Output folder: ${targetFolder.path || "/"}`);
        progress.setProgress(30);
        const adapter = this.app.vault.adapter;
        if (!(adapter instanceof obsidian.FileSystemAdapter)) {
            new obsidian.Notice("This plugin only works with the default filesystem adapter.");
            return;
        }
        const vaultBasePath = adapter.getBasePath();
        const pptAbsolutePath = picked.absolutePath;
        const folderPath = targetFolder.path === "/" ? "" : targetFolder.path;
        const outputDirectory = path__namespace.join(vaultBasePath, folderPath);
        const markdownFileName = `${picked.baseName}.md`;
        const markdownAbsolutePath = path__namespace.join(outputDirectory, markdownFileName);
        const markdownVaultRelative = obsidian.normalizePath(path__namespace.posix.join(folderPath, markdownFileName));
        const pythonScriptPath = path__namespace.join(vaultBasePath, ".obsidian", "plugins", this.manifest.id, "python", "pptx_to_md.py");
        if (!fs.existsSync(pythonScriptPath)) {
            new obsidian.Notice("Python helper script not found. Please reinstall the plugin.");
            return;
        }
        const args = [pythonScriptPath, "--input", pptAbsolutePath, "--output", markdownAbsolutePath];
        progress.setTitleText("Converting PowerPoint...");
        progress.setStatus("Running converter...");
        progress.setProgress(35);
        try {
            await this.runPythonWithStreaming(pythonInterpreter, args, outputDirectory, (line) => {
                progress.appendLog(line);
                const m = line.match(/(\b|^)PROGRESS:?\s*(\d{1,3})\b/i);
                if (m) {
                    const pct = Math.max(0, Math.min(100, Number(m[2])));
                    progress.setProgress(pct);
                }
            }, (line) => progress.appendLog(line));
        }
        catch (error) {
            console.error(error);
            new obsidian.Notice("PowerPoint conversion failed. See console for details.");
            progress.setStatus("Conversion failed.");
            progress.setProgress(100);
            progress.close();
            return;
        }
        progress.setStatus("Finalizing...");
        progress.setProgress(85);
        const newlyCreatedFile = await this.waitForVaultFile(markdownVaultRelative, 20, 250, (attempt, total) => {
            const base = 85;
            const span = 10;
            const pct = base + Math.floor((attempt / total) * span);
            progress.setProgress(pct);
            progress.setStatus(`Waiting for file in vault... (${attempt + 1}/${total})`);
        });
        if (newlyCreatedFile instanceof obsidian.TFile) {
            await this.app.workspace.openLinkText(markdownVaultRelative, "");
            new obsidian.Notice("PowerPoint converted to Markdown.");
            progress.setStatus("Done.");
            progress.setProgress(100);
            progress.close();
        }
        else {
            new obsidian.Notice("Conversion finished, but the Markdown file was not detected in the vault.");
            progress.setStatus("Finished, but output not detected.");
            progress.setProgress(100);
            progress.close();
        }
    }
    async loadSettings() {
        this.settings = Object.assign({}, DEFAULT_SETTINGS, await this.loadData());
    }
    async saveSettings() {
        await this.saveData(this.settings);
    }
    async pickExternalPowerPointFile() {
        var _a, _b, _c;
        // Prefer Electron native dialog (reliable absolute path), fallback to HTML file input
        try {
            const electron = (_b = (_a = window).require) === null || _b === void 0 ? void 0 : _b.call(_a, "electron");
            const dialog = (electron === null || electron === void 0 ? void 0 : electron.dialog) || ((_c = electron === null || electron === void 0 ? void 0 : electron.remote) === null || _c === void 0 ? void 0 : _c.dialog);
            if (dialog) {
                const result = dialog.showOpenDialogSync({
                    title: "Select a PowerPoint file",
                    properties: ["openFile"],
                    filters: [
                        { name: "PowerPoint", extensions: ["ppt", "pptx"] },
                        { name: "All Files", extensions: ["*"] }
                    ]
                });
                if (!result || result.length === 0)
                    return null;
                const filePath = result[0];
                const baseName = path__namespace.basename(filePath, path__namespace.extname(filePath));
                return { absolutePath: filePath, baseName };
            }
        }
        catch (_) {
            // fall through to HTML input
        }
        return new Promise((resolve) => {
            const input = document.createElement("input");
            input.type = "file";
            input.accept = ".ppt,.pptx";
            input.style.position = "fixed";
            input.style.left = "-10000px";
            document.body.appendChild(input);
            input.addEventListener("change", () => {
                const file = input.files && input.files[0];
                document.body.removeChild(input);
                if (!file) {
                    resolve(null);
                    return;
                }
                const filePath = file === null || file === void 0 ? void 0 : file.path;
                if (!filePath) {
                    new obsidian.Notice("Unable to access selected file path. Please try again.");
                    resolve(null);
                    return;
                }
                const baseName = path__namespace.basename(filePath, path__namespace.extname(filePath));
                resolve({ absolutePath: filePath, baseName });
            });
            input.click();
        });
    }
    async selectOutputFolder() {
        const defaultFolder = this.settings.defaultOutputDir || null;
        const modal = new FolderSuggestModal(this.app, defaultFolder);
        return modal.openAndGetResult();
    }
    spawnPythonProcess(args, cwd) {
        return new Promise((resolve, reject) => {
            const child = child_process.spawn(this.settings.pythonPath || "python3", args, { cwd });
            let stderr = "";
            child.stderr.on("data", (data) => {
                stderr += data.toString();
            });
            child.on("error", (error) => {
                reject(error);
            });
            child.on("close", (code) => {
                if (code === 0) {
                    resolve();
                }
                else {
                    reject(new Error(stderr || `Python process exited with code ${code}`));
                }
            });
        });
    }
    spawnPythonProcessWith(python, args, cwd) {
        return new Promise((resolve, reject) => {
            const child = child_process.spawn(python, args, { cwd });
            let stderr = "";
            child.stderr.on("data", (data) => {
                stderr += data.toString();
            });
            child.on("error", (error) => {
                reject(error);
            });
            child.on("close", (code) => {
                if (code === 0) {
                    resolve();
                }
                else {
                    reject(new Error(stderr || `Python process exited with code ${code}`));
                }
            });
        });
    }
    async ensurePythonEnvironment() {
        const adapter = this.app.vault.adapter;
        if (!(adapter instanceof obsidian.FileSystemAdapter)) {
            return this.settings.pythonPath || "python3";
        }
        const vaultBasePath = adapter.getBasePath();
        const pluginDir = path__namespace.join(vaultBasePath, ".obsidian", "plugins", this.manifest.id);
        const pythonDir = path__namespace.join(pluginDir, "python");
        const venvPath = path__namespace.join(pythonDir, ".venv");
        const binDir = process.platform === "win32" ? "Scripts" : "bin";
        const pyName = process.platform === "win32" ? "python.exe" : "python3";
        const venvPython = path__namespace.join(venvPath, binDir, pyName);
        try {
            if (!fs.existsSync(venvPython)) {
                await this.runCommand(this.settings.pythonPath || "python3", ["-m", "venv", venvPath], pythonDir);
                await this.runCommand(venvPython, ["-m", "pip", "install", "--upgrade", "pip"], pythonDir);
                const reqFile = path__namespace.join(pythonDir, "requirements.txt");
                if (fs.existsSync(reqFile)) {
                    await this.runCommand(venvPython, ["-m", "pip", "install", "-r", reqFile], pythonDir);
                }
            }
            return venvPython;
        }
        catch (_a) {
            return this.settings.pythonPath || "python3";
        }
    }
    async runCommand(cmd, args, cwd) {
        return new Promise((resolve, reject) => {
            const child = child_process.spawn(cmd, args, { cwd });
            let stderr = "";
            child.stderr.on("data", (data) => {
                stderr += data.toString();
            });
            child.on("error", (err) => reject(err));
            child.on("close", (code) => {
                if (code === 0)
                    resolve();
                else
                    reject(new Error(stderr || `${cmd} exited with code ${code}`));
            });
        });
    }
    async waitForVaultFile(relativePath, retries = 10, delay = 200, onAttempt) {
        for (let attempt = 0; attempt < retries; attempt++) {
            const file = this.app.vault.getAbstractFileByPath(relativePath);
            if (file instanceof obsidian.TFile) {
                return file;
            }
            if (onAttempt)
                onAttempt(attempt, retries);
            await new Promise((resolve) => window.setTimeout(resolve, delay));
        }
        return null;
    }
    runPythonWithStreaming(python, args, cwd, onStdout, onStderr) {
        return new Promise((resolve, reject) => {
            const child = child_process.spawn(python, args, { cwd });
            let stderr = "";
            if (child.stdout) {
                child.stdout.setEncoding("utf8");
                child.stdout.on("data", (chunk) => {
                    chunk.split(/\r?\n/).forEach((line) => line && onStdout && onStdout(line));
                });
            }
            if (child.stderr) {
                child.stderr.setEncoding("utf8");
                child.stderr.on("data", (chunk) => {
                    stderr += chunk;
                    chunk.split(/\r?\n/).forEach((line) => line && onStderr && onStderr(line));
                });
            }
            child.on("error", (error) => reject(error));
            child.on("close", (code) => {
                if (code === 0)
                    resolve();
                else
                    reject(new Error(stderr || `Python process exited with code ${code}`));
            });
        });
    }
}

module.exports = PptxToMarkdownPlugin;
//# sourceMappingURL=main.js.map
