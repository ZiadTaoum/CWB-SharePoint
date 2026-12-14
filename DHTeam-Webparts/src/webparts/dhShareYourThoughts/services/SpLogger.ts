import { SPFI } from "@pnp/sp";

export type LogLevel = "Error" | "Warning" | "Info" | "Debug";

export interface ILogEntry {
  level: LogLevel;
  webPartName: string;
  message: string;
  details?: any;
  stack?: string;
  pageUrl?: string;
  userEmail?: string;
  userDisplayName?: string;
}

const ensuredLists = new Set<string>();

async function ensureLogList(sp: SPFI, listTitle = "WebPartLogs"): Promise<void> {
  if (ensuredLists.has(listTitle)) return;

  try {
    // If list exists, this succeeds; otherwise throws (404)
    await sp.web.lists.getByTitle(listTitle).select("Id")();
    ensuredLists.add(listTitle);
    return;
  } catch {
    // does not exist → create
  }

  // Create list (Generic List template = 100)
  await sp.web.lists.add(listTitle, "Logs for SPFx webparts", 100, false);

  // re-bind list instance
  const list = sp.web.lists.getByTitle(listTitle);

  // Create fields via XML
  const fieldsXml: string[] = [
    `<Field Type="Choice" Name="LogType" DisplayName="LogType" StaticName="LogType" Group="WebPart Logs">
       <CHOICES>
         <CHOICE>Error</CHOICE>
         <CHOICE>Warning</CHOICE>
         <CHOICE>Info</CHOICE>
         <CHOICE>Debug</CHOICE>
       </CHOICES>
       <Default>Info</Default>
     </Field>`,

    `<Field Type="Text" Name="WebPartName" DisplayName="WebPartName" StaticName="WebPartName" Group="WebPart Logs" />`,

    `<Field Type="Note" Name="Message" DisplayName="Message" StaticName="Message" Group="WebPart Logs" NumLines="10" RichText="FALSE" />`,

    `<Field Type="Note" Name="StackTrace" DisplayName="StackTrace" StaticName="StackTrace" Group="WebPart Logs" NumLines="15" RichText="FALSE" />`,

    `<Field Type="URL" Name="PageUrl" DisplayName="PageUrl" StaticName="PageUrl" Group="WebPart Logs" Format="Hyperlink" />`,

    `<Field Type="DateTime" Name="Timestamp" DisplayName="Timestamp" StaticName="Timestamp" Group="WebPart Logs" Format="DateTime" />`,

    `<Field Type="Note" Name="Details" DisplayName="Details" StaticName="Details" Group="WebPart Logs" NumLines="15" RichText="FALSE" />`,

    `<Field Type="Text" Name="SubmittedBy" DisplayName="SubmittedBy" StaticName="SubmittedBy" Group="WebPart Logs" />`,

    `<Field Type="Text" Name="UserEmail" DisplayName="UserEmail" StaticName="UserEmail" Group="WebPart Logs" />`,
  ];

  for (const xml of fieldsXml) {
    await list.fields.createFieldAsXml(xml);
  }

  // Add to default view
  await list.defaultView.fields.add("LogType");
  await list.defaultView.fields.add("WebPartName");
  await list.defaultView.fields.add("Message");
  await list.defaultView.fields.add("StackTrace");
  await list.defaultView.fields.add("PageUrl");
  await list.defaultView.fields.add("Timestamp");
  await list.defaultView.fields.add("Details");
  await list.defaultView.fields.add("SubmittedBy");
  await list.defaultView.fields.add("UserEmail");

  ensuredLists.add(listTitle);
}

export async function logToList(sp: SPFI, entry: ILogEntry, listTitle = "WebPartLogs") {
  try {
    await ensureLogList(sp, listTitle);

    const payload: any = {
      Title: (entry.message || "").substring(0, 255),
      LogType: entry.level,
      WebPartName: entry.webPartName,
      Message: entry.message,
      StackTrace: entry.stack || "",
      PageUrl: entry.pageUrl || (typeof window !== "undefined" ? window.location.href : ""),
      Timestamp: new Date().toISOString(),
    };

    if (entry.userDisplayName) payload.SubmittedBy = entry.userDisplayName;
    if (entry.userEmail) payload.UserEmail = entry.userEmail;

    if (entry.details) {
      try { payload.Details = JSON.stringify(entry.details, null, 2); }
      catch { payload.Details = String(entry.details); }
    }

    await sp.web.lists.getByTitle(listTitle).items.add(payload);
  } catch (e) {
    // never throw from logger
    // eslint-disable-next-line no-console
    console.warn("SpLogger failed:", e);
  }
}
