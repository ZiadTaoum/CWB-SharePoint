import { SPFI } from "@pnp/sp";

export interface IWorkflowConfig {
  readLists?: string[];
  writeLists?: string[];
  mapping?: any;
}

export interface IWorkflowRuntimeContext {
  sp: SPFI;
  siteRoot?: string;
  context: any;
  isArabic?: boolean;
}

export interface IWorkflowExecuteArgs {
  runtime: IWorkflowRuntimeContext;
  formData: Record<string, unknown>;
  configJson?: string;
  readLists?: string[];
  writeLists?: string[];
}

const safeJsonParse = <T,>(json?: string): T | null => {
  if (!json || json.trim() === "") return null;
  try {
    return JSON.parse(json) as T;
  } catch (e) {
    console.error("[DynamicCrudWorkflow] Invalid JSON", e);
    return null;
  }
};

export class DynamicCrudWorkflow {
  public static parseConfig(args: Pick<IWorkflowExecuteArgs, "configJson" | "readLists" | "writeLists">): IWorkflowConfig {
    const parsed = safeJsonParse<any>(args.configJson) || {};

    return {
      readLists: args.readLists || parsed.readLists || [],
      writeLists: args.writeLists || parsed.writeLists || [],
      mapping: parsed.mapping || parsed
    };
  }

  public static async executeSubmit(args: IWorkflowExecuteArgs): Promise<{ results: any[] }> {
    const { runtime, formData } = args;
    const cfg = DynamicCrudWorkflow.parseConfig(args);

    const writes: any[] = (cfg.mapping && (cfg.mapping.writes || cfg.mapping.write || cfg.mapping.operations)) || [];
    if (!Array.isArray(writes) || writes.length === 0) {
      console.warn("[DynamicCrudWorkflow] No writes configured. Nothing to do.");
      return { results: [] };
    }

    const results: any[] = [];

    for (const op of writes) {
      const listName: string | undefined = op.list;
      const mode: string = (op.mode || "create").toLowerCase();
      const fieldsMap: Record<string, string> = op.fields || {};

      if (!listName) {
        console.warn("[DynamicCrudWorkflow] Skipping write op without list");
        continue;
      }

      const payload: Record<string, unknown> = {};
      for (const [targetField, sourceKey] of Object.entries(fieldsMap)) {
        payload[targetField] = (formData as any)[sourceKey];
      }

      if (mode === "update") {
        const itemIdFrom: string = op.itemIdFrom || "Id";
        const itemIdRaw = (formData as any)[itemIdFrom];
        const itemId = Number(itemIdRaw);
        if (!Number.isFinite(itemId)) {
          throw new Error(`[DynamicCrudWorkflow] Update requires numeric itemId. Got '${itemIdRaw}' from '${itemIdFrom}'`);
        }

        await runtime.sp.web.lists.getByTitle(listName).items.getById(itemId).update(payload);
        results.push({ list: listName, mode: "update", itemId, payload });
      } else {
        const created = await runtime.sp.web.lists.getByTitle(listName).items.add(payload);
        const newId = created?.data?.Id;
        results.push({ list: listName, mode: "create", itemId: newId, payload });

        if (op.storeIdAs && newId) {
          (formData as any)[op.storeIdAs] = newId;
        }
      }
    }

    return { results };
  }
}
