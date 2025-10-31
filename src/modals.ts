import { FuzzySuggestModal, TFile, TFolder, App, Vault, Modal } from "obsidian";

const PPT_EXTENSIONS = new Set(["ppt", "pptx"]);

export class PowerPointFileModal extends FuzzySuggestModal<TFile> {
  private resolveSelection!: (value: TFile | null) => void;
  private hasResolved = false;

  constructor(app: App) {
    super(app);
    this.setPlaceholder("Select a PowerPoint file");
  }

  private getAllPowerPointFiles(vault: Vault): TFile[] {
    return vault
      .getAllLoadedFiles()
      .filter((file): file is TFile => file instanceof TFile)
      .filter((file) => PPT_EXTENSIONS.has(file.extension.toLowerCase()));
  }

  getItems(): TFile[] {
    return this.getAllPowerPointFiles(this.app.vault);
  }

  getItemText(item: TFile): string {
    return item.path;
  }

  onChooseItem(item: TFile): void {
    this.hasResolved = true;
    this.resolveSelection(item);
  }

  onClose(): void {
    // Defer to allow onChooseItem to flip hasResolved first
    window.setTimeout(() => {
      if (!this.hasResolved) {
        this.resolveSelection(null);
      }
    }, 0);
  }

  async openAndGetResult(): Promise<TFile | null> {
    return new Promise((resolve) => {
      this.resolveSelection = resolve;
      this.hasResolved = false;
      this.open();
    });
  }
}

export class FolderSuggestModal extends FuzzySuggestModal<TFolder> {
  private resolveSelection!: (value: TFolder | null) => void;
  private hasResolved = false;

  constructor(app: App, private initialFolderPath: string | null) {
    super(app);
    this.setPlaceholder("Select target folder");
  }

  getItems(): TFolder[] {
    const folders = this.app.vault
      .getAllLoadedFiles()
      .filter((file): file is TFolder => file instanceof TFolder);
    const root = this.app.vault.getRoot();
    if (!folders.includes(root)) {
      folders.unshift(root);
    }
    return folders;
  }

  getItemText(item: TFolder): string {
    return item.path || "/";
  }

  onOpen(): void {
    super.onOpen();
    if (this.initialFolderPath) {
      this.inputEl.value = this.initialFolderPath;
      this.inputEl.select();
    }
  }

  onChooseItem(item: TFolder): void {
    this.hasResolved = true;
    this.resolveSelection(item);
  }

  onClose(): void {
    window.setTimeout(() => {
      if (!this.hasResolved) {
        this.resolveSelection(null);
      }
    }, 0);
  }

  async openAndGetResult(): Promise<TFolder | null> {
    return new Promise((resolve) => {
      this.resolveSelection = resolve;
      this.hasResolved = false;
      this.open();
    });
  }
}

export class ConversionProgressModal extends Modal {
  private titleElRef!: HTMLElement;
  private progressBarInner!: HTMLElement;
  private statusEl!: HTMLElement;
  private logEl!: HTMLElement;

  onOpen(): void {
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

  setTitleText(text: string): void {
    this.titleElRef.setText(text);
  }

  setStatus(text: string): void {
    this.statusEl.setText(text);
  }

  setProgress(percent: number): void {
    const p = Math.max(0, Math.min(100, Math.floor(percent)));
    this.progressBarInner.style.width = `${p}%`;
  }

  appendLog(line: string): void {
    this.logEl.appendText((this.logEl.textContent ? "\n" : "") + line);
    this.logEl.scrollTo({ top: this.logEl.scrollHeight });
  }
}

