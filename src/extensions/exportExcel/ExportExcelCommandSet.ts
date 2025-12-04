import {
  BaseListViewCommandSet,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
  type ListViewStateChangedEventArgs
} from '@microsoft/sp-listview-extensibility';
import { Dialog } from '@microsoft/sp-dialog';
import { Log } from "@microsoft/sp-core-library";

import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";

export interface IExportExcelCommandSetProperties {
  sampleTextOne: string;
  sampleTextTwo: string;
}

const LOG_SOURCE: string = 'ExportExcelCommandSet';

export default class ExportExcelCommandSet extends BaseListViewCommandSet<IExportExcelCommandSetProperties> {

  private sp: ReturnType<typeof spfi>;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized ExportExcelCommandSet');

    this.sp = spfi().using(SPFx(this.context));

    const compareOneCommand: Command = this.tryGetCommand('COMMAND_1');
    const compareTwoCommand: Command = this.tryGetCommand('COMMAND_2');

    compareOneCommand.visible = false;
    compareTwoCommand.visible = false;

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);

    return Promise.resolve();
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case 'COMMAND_1':
        this.exportSelectedItems();
        break;

      case 'COMMAND_2':
        Dialog.alert(`${this.properties.sampleTextTwo}`).catch(() => {});
        break;

      default:
        throw new Error('Unknown command');
    }
  }

  private async exportSelectedItems() {
    try {
      const listName = this.context.pageContext.list?.title || "";

      const selectedRows = this.context.listView.selectedRows || [];
      const ids = selectedRows.map(row => Number(row.getValueByName("ID")));

      if (ids.length === 0) {
        alert("Please select at least one item");
        return;
      }

      // Get fields
      const fields: any[] = await this.sp.web.lists
        .getByTitle(listName)
        .fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString,AllowMultipleValues")();

      let personFields = fields.filter(
        (f: any) => f.TypeAsString === "User" || f.TypeAsString === "UserMulti"
      );

      let lookupFields = fields.filter(
        (f: any) => f.TypeAsString === "Lookup" || f.TypeAsString === "LookupMulti"
      );

      let nonPersonFields = fields.filter(
        (f: any) =>
          !(f.TypeAsString === "User" || f.TypeAsString === "UserMulti") &&
          !(f.TypeAsString === "Lookup" || f.TypeAsString === "LookupMulti")
      );

      nonPersonFields = nonPersonFields.filter((f: any) => f.InternalName !== "ContentType");

      const ensurePerson = (internalName: string, titleFallback: string) => {
        const exists = personFields.find((p: any) => p.InternalName === internalName);
        if (!exists) {
          personFields.push({
            InternalName: internalName,
            Title: titleFallback,
            TypeAsString: "User",
            AllowMultipleValues: false
          });
        }
      };

      ensurePerson("Author", "Created By");
      ensurePerson("Editor", "Modified By");

      const ensureNonPerson = (internalName: string, titleFallback: string) => {
        const exists = nonPersonFields.find((n: any) => n.InternalName === internalName);
        if (!exists) {
          nonPersonFields.push({
            InternalName: internalName,
            Title: titleFallback,
            TypeAsString: "DateTime"
          });
        }
      };

      ensureNonPerson("Created", "Created");
      ensureNonPerson("Modified", "Modified");

      if (!nonPersonFields.find(f => f.InternalName === "ID")) {
        nonPersonFields.push({
          InternalName: "ID",
          Title: "ID",
          TypeAsString: "Counter"
        });
      }

      // Build select/expand clauses
      const selectParts = nonPersonFields.map(f => f.InternalName);

      const expandParts: string[] = [];
      const complexSelectParts: string[] = [];

      personFields.forEach(f => {
        expandParts.push(f.InternalName);
        complexSelectParts.push(`${f.InternalName}/Title`);
        complexSelectParts.push(`${f.InternalName}/EMail`);
      });

      lookupFields.forEach(f => {
        expandParts.push(f.InternalName);
        complexSelectParts.push(`${f.InternalName}/Title`);
        complexSelectParts.push(`${f.InternalName}/ID`);
      });

      const selectClause = selectParts.concat(complexSelectParts).join(",");
      const expandClause = expandParts.join(",");

      // ============================================================
      // 🔥 FIXED SECTION: SAFE BATCH QUERY (replaces huge filter URL)
      // ============================================================

      const chunkArray = (arr: number[], size: number): number[][] => {
        const out: number[][] = [];
        for (let i = 0; i < arr.length; i += size) {
          out.push(arr.slice(i, i + size));
        }
        return out;
      };

      const sortedIds = ids.sort((a, b) => a - b);
      const batches = chunkArray(sortedIds, 100);

      let items: any[] = [];

      for (const batch of batches) {
        const minId = batch[0];
        const maxId = batch[batch.length - 1];

        const rangedFilter = `ID ge ${minId} and ID le ${maxId}`;

        let batchItems: any[];

        if (expandParts.length > 0) {
          batchItems = await this.sp.web.lists
            .getByTitle(listName)
            .items.filter(rangedFilter)
            .select(selectClause)
            .expand(expandClause)();
        } else {
          batchItems = await this.sp.web.lists
            .getByTitle(listName)
            .items.filter(rangedFilter)
            .select(selectClause)();
        }

        batchItems = batchItems.filter((i: any) => batch.indexOf(i.ID) !== -1);
        items = items.concat(batchItems);
      }

      // ============================================================

      const normalize = (raw: any): any[] => {
        if (!raw) return [];
        if (Array.isArray(raw)) return raw;
        if (raw.results) return raw.results;
        if (typeof raw === "object") return [raw];
        return [];
      };

      const exportData = items.map(item => {
        const row: any = {};

        nonPersonFields.forEach(f => {
          row[f.Title] = item[f.InternalName];
        });

        personFields.forEach(f => {
          const users = normalize(item[f.InternalName]);
          row[f.Title + " Name"] = users.map(u => u?.Title).join("; ");
          row[f.Title + " Email"] = users.map(u => u?.EMail).join("; ");
        });

        lookupFields.forEach(f => {
          const lookups = normalize(item[f.InternalName]);
          row[f.Title + " (Lookup Title)"] = lookups.map(l => l?.Title).join("; ");
          row[f.Title + " (Lookup ID)"] = lookups.map(l => l?.ID).join("; ");
        });

        return row;
      });

      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Export");

      const buffer = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      saveAs(new Blob([buffer]), "Export.xlsx");

    } catch (error: any) {
      console.error(error);
      alert("Export failed: " + (error?.message || error?.value || error));
    }
  }

  private _onListViewStateChanged = (args: ListViewStateChangedEventArgs): void => {
    Log.info(LOG_SOURCE, 'List view state changed');

    const compareOneCommand: Command = this.tryGetCommand('COMMAND_1');

    if (compareOneCommand) {
      compareOneCommand.visible = ((this.context.listView.selectedRows?.length ?? 0) >= 1);
    }

    this.raiseOnChange();
  }
}
