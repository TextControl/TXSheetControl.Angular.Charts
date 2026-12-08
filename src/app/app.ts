import { Component, OnInit, signal } from "@angular/core";
import { TXSheetControlComponent } from "@txtextcontrol/tx-sheet-control/angular";
import {
  StreamType,
  type Spreadsheet,
  type SpreadsheetOptions,
} from "@txtextcontrol/tx-sheet-control";
import { charts } from "./models.js";
@Component({
  selector: "app-root",
  standalone: true,
  imports: [TXSheetControlComponent],
  templateUrl: "./app.html",
  styleUrl: "./app.css",
})
export class App implements OnInit {
  readonly options = signal<SpreadsheetOptions | null>(null);
  readonly ready = signal(false);
  readonly status = signal("Starting editor…");
  private editor?: Spreadsheet;
  async ngOnInit() {
    try {
      const response = await fetch(
        new URL("tx-sheet-control-license.txt", document.baseURI),
      );
      if (!response.ok)
        throw new Error("Provide your TX Sheet Control browser license.");
      this.options.set({
        license: await response.text(),
        height: "fill",
        locale: "en-US",
        fontCatalogURL: new URL(
          "assets/sheet/fonts/catalog.json",
          document.baseURI,
        ).href,
        fontBaseURL: new URL("assets/sheet/fonts/", document.baseURI).href,
        ribbon: { layout: "compact" },
      });
    } catch (error) {
      this.onError(error);
    }
  }
  onReady(editor: Spreadsheet) {
    this.editor = editor;
    charts(editor.workbook);
    this.ready.set(true);
    this.status.set("Two worksheet charts created · June North: $22,000");
  }
  onError(error: unknown) {
    this.status.set(error instanceof Error ? error.message : String(error));
  }
  update() {
    this.editor?.workbook.sheets.at(0).cell("B7").setValue(27000);
    this.status.set(
      "June North updated to $27,000 · Both charts read the changed source.",
    );
  }
  async exportXlsx() {
    try {
      if (!this.editor) return;
      const bytes = await this.editor.save(StreamType.SpreadsheetML);
      const url = URL.createObjectURL(new Blob([bytes as BlobPart]));
      Object.assign(document.createElement("a"), {
        href: url,
        download: "monthly-sales-charts.xlsx",
      }).click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (error) {
      this.onError(error);
    }
  }
}
