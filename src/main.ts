import { FileSystemAdapter, Notice, Plugin, normalizePath, TFile, TFolder } from "obsidian";
import { spawn } from "child_process";
import { existsSync } from "fs";
import * as path from "path";
import { FolderSuggestModal, ConversionProgressModal } from "./modals";
import {
  DEFAULT_SETTINGS,
  PluginSettings,
  PptxToMarkdownSettingTab
} from "./settings";

export default class PptxToMarkdownPlugin extends Plugin {
  settings: PluginSettings = DEFAULT_SETTINGS;

  async onload(): Promise<void> {
    await this.loadSettings();
    this.addSettingTab(new PptxToMarkdownSettingTab(this.app, this));

    this.addCommand({
      id: "convert-pptx-to-markdown",
      name: "Convert PowerPoint to Markdown",
      callback: () => this.handleConvertCommand()
    });
  }

  async handleConvertCommand(): Promise<void> {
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
    if (!(adapter instanceof FileSystemAdapter)) {
      new Notice("This plugin only works with the default filesystem adapter.");
      return;
    }

    const vaultBasePath = adapter.getBasePath();
    const pptAbsolutePath = picked.absolutePath;
    const folderPath = targetFolder.path === "/" ? "" : targetFolder.path;
    const outputDirectory = path.join(vaultBasePath, folderPath);

    const markdownFileName = `${picked.baseName}.md`;
    const markdownAbsolutePath = path.join(outputDirectory, markdownFileName);
    const markdownVaultRelative = normalizePath(path.posix.join(folderPath, markdownFileName));

    const pythonScriptPath = path.join(
      vaultBasePath,
      ".obsidian",
      "plugins",
      this.manifest.id,
      "python",
      "pptx_to_md.py"
    );

    if (!existsSync(pythonScriptPath)) {
      new Notice("Python helper script not found. Please reinstall the plugin.");
      return;
    }

    const args = [pythonScriptPath, "--input", pptAbsolutePath, "--output", markdownAbsolutePath];

    progress.setTitleText("Converting PowerPoint...");
    progress.setStatus("Running converter...");
    progress.setProgress(35);
    try {
      await this.runPythonWithStreaming(
        pythonInterpreter,
        args,
        outputDirectory,
        (line) => {
          progress.appendLog(line);
          const m = line.match(/(\b|^)PROGRESS:?\s*(\d{1,3})\b/i);
          if (m) {
            const pct = Math.max(0, Math.min(100, Number(m[2])));
            progress.setProgress(pct);
          }
        },
        (line) => progress.appendLog(line)
      );
    } catch (error) {
      console.error(error);
      new Notice("PowerPoint conversion failed. See console for details.");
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
    if (newlyCreatedFile instanceof TFile) {
      await this.app.workspace.openLinkText(markdownVaultRelative, "");
      new Notice("PowerPoint converted to Markdown.");
      progress.setStatus("Done.");
      progress.setProgress(100);
      progress.close();
    } else {
      new Notice("Conversion finished, but the Markdown file was not detected in the vault.");
      progress.setStatus("Finished, but output not detected.");
      progress.setProgress(100);
      progress.close();
    }
  }

  async loadSettings(): Promise<void> {
    this.settings = Object.assign({}, DEFAULT_SETTINGS, await this.loadData());
  }

  async saveSettings(): Promise<void> {
    await this.saveData(this.settings);
  }

  private async pickExternalPowerPointFile(): Promise<{ absolutePath: string; baseName: string } | null> {
    // Prefer Electron native dialog (reliable absolute path), fallback to HTML file input
    try {
      const electron: any = (window as any).require?.("electron");
      const dialog: any = electron?.dialog || electron?.remote?.dialog;
      if (dialog) {
        const result = dialog.showOpenDialogSync({
          title: "Select a PowerPoint file",
          properties: ["openFile"],
          filters: [
            { name: "PowerPoint", extensions: ["ppt", "pptx"] },
            { name: "All Files", extensions: ["*"] }
          ]
        });
        if (!result || result.length === 0) return null;
        const filePath = result[0];
        const baseName = path.basename(filePath, path.extname(filePath));
        return { absolutePath: filePath, baseName };
      }
    } catch (_) {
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
        const filePath: string | undefined = (file as any)?.path;
        if (!filePath) {
          new Notice("Unable to access selected file path. Please try again.");
          resolve(null);
          return;
        }
        const baseName = path.basename(filePath, path.extname(filePath));
        resolve({ absolutePath: filePath, baseName });
      });
      input.click();
    });
  }

  private async selectOutputFolder(): Promise<TFolder | null> {
    const defaultFolder = this.settings.defaultOutputDir || null;
    const modal = new FolderSuggestModal(this.app, defaultFolder);
    return modal.openAndGetResult();
  }

  private spawnPythonProcess(args: string[], cwd: string): Promise<void> {
    return new Promise((resolve, reject) => {
      const child = spawn(this.settings.pythonPath || "python3", args, { cwd });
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
        } else {
          reject(new Error(stderr || `Python process exited with code ${code}`));
        }
      });
    });
  }

  private spawnPythonProcessWith(python: string, args: string[], cwd: string): Promise<void> {
    return new Promise((resolve, reject) => {
      const child = spawn(python, args, { cwd });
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
        } else {
          reject(new Error(stderr || `Python process exited with code ${code}`));
        }
      });
    });
  }

  private async ensurePythonEnvironment(): Promise<string> {
    const adapter = this.app.vault.adapter;
    if (!(adapter instanceof FileSystemAdapter)) {
      return this.settings.pythonPath || "python3";
    }

    const vaultBasePath = adapter.getBasePath();
    const pluginDir = path.join(
      vaultBasePath,
      ".obsidian",
      "plugins",
      this.manifest.id
    );
    const pythonDir = path.join(pluginDir, "python");
    const venvPath = path.join(pythonDir, ".venv");
    const binDir = process.platform === "win32" ? "Scripts" : "bin";
    const pyName = process.platform === "win32" ? "python.exe" : "python3";
    const venvPython = path.join(venvPath, binDir, pyName);

    try {
      if (!existsSync(venvPython)) {
        await this.runCommand(this.settings.pythonPath || "python3", ["-m", "venv", venvPath], pythonDir);
        await this.runCommand(venvPython, ["-m", "pip", "install", "--upgrade", "pip"], pythonDir);
        const reqFile = path.join(pythonDir, "requirements.txt");
        if (existsSync(reqFile)) {
          await this.runCommand(venvPython, ["-m", "pip", "install", "-r", reqFile], pythonDir);
        }
      }
      return venvPython;
    } catch {
      return this.settings.pythonPath || "python3";
    }
  }

  private async runCommand(cmd: string, args: string[], cwd: string): Promise<void> {
    return new Promise((resolve, reject) => {
      const child = spawn(cmd, args, { cwd });
      let stderr = "";
      child.stderr.on("data", (data) => {
        stderr += data.toString();
      });
      child.on("error", (err) => reject(err));
      child.on("close", (code) => {
        if (code === 0) resolve();
        else reject(new Error(stderr || `${cmd} exited with code ${code}`));
      });
    });
  }

  private async waitForVaultFile(
    relativePath: string,
    retries = 10,
    delay = 200,
    onAttempt?: (attempt: number, total: number) => void
  ): Promise<TFile | null> {
    for (let attempt = 0; attempt < retries; attempt++) {
      const file = this.app.vault.getAbstractFileByPath(relativePath);
      if (file instanceof TFile) {
        return file;
      }
      if (onAttempt) onAttempt(attempt, retries);
      await new Promise((resolve) => window.setTimeout(resolve, delay));
    }
    return null;
  }

  private runPythonWithStreaming(
    python: string,
    args: string[],
    cwd: string,
    onStdout?: (line: string) => void,
    onStderr?: (line: string) => void
  ): Promise<void> {
    return new Promise((resolve, reject) => {
      const child = spawn(python, args, { cwd });
      let stderr = "";
      if (child.stdout) {
        child.stdout.setEncoding("utf8");
        child.stdout.on("data", (chunk: string) => {
          chunk.split(/\r?\n/).forEach((line) => line && onStdout && onStdout(line));
        });
      }
      if (child.stderr) {
        child.stderr.setEncoding("utf8");
        child.stderr.on("data", (chunk: string) => {
          stderr += chunk;
          chunk.split(/\r?\n/).forEach((line) => line && onStderr && onStderr(line));
        });
      }
      child.on("error", (error) => reject(error));
      child.on("close", (code) => {
        if (code === 0) resolve();
        else reject(new Error(stderr || `Python process exited with code ${code}`));
      });
    });
  }
}

