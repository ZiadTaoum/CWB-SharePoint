import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import { Log } from "@microsoft/sp-core-library";
import { ERROR_MAP } from "../errors";

const LOG_SOURCE = "LoggerService";

export class LoggerService {
    private static _context: any;

    public static init(context: any): void {
        if (!context) {
            console.error("❌ LoggerService.init() called with null context");
            return;
        }
        this._context = context;
        console.log("✅ LoggerService initialized for site:", context.pageContext.site.absoluteUrl);
    }

    /**
     * دالة مساعدة لاستخراج رابط الموقع الجذر الإنجليزي
     */
    private static getParentEnglishUrl(currentUrl: string): string {
        try {
            const url = new URL(currentUrl);
            let path = url.pathname.replace(/\/+/g, "/"); // normalize slashes

            // استبدال اللغة بأي مسار English
            path = path.replace(/\/(arabic|ar-sa|ar|en-us|en)(\/|$)/i, "/English$2");

            // إزالة أي شيء بعد SitePages أو Lists أو _layouts
            const cutoff = path.search(/\/(SitePages|Lists|_layouts|_catalogs)\b/i);
            if (cutoff !== -1) {
                path = path.substring(0, cutoff);
            }

            // إزالة الشرطة المائلة الأخيرة
            path = path.replace(/\/$/, "");

            return `${url.origin}${path}`;
        } catch (e) {
            console.warn("getParentEnglishUrl failed:", e);
            return currentUrl;
        }
    }

    /**
     * تسجيل الخطأ في قائمة WebPartLogs
     */
    public static async submitError(err: any): Promise<void> {
        if (!this._context) {
            console.warn("⚠️ LoggerService context not initialized");
            return;
        }

        const siteRoot = this.getParentEnglishUrl(window.location.href);

        try {
            const targetSP: SPFI = spfi(siteRoot).using(SPFx(this._context));
            const errorCode = err.status || err.code || "999";
            const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

            console.error(`[${errorCode}] ${errorInfo.en}`, err);

            const res = await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
                Title: `Error ${errorCode}`,
                LogType: "Error",
                WebPartName: "HeaderFooterExtensions",
                Message: errorInfo.en,
                ArabicMessage: errorInfo.ar,
                StackTrace: err.stack || "No stack trace",
                PageUrl: {
                    Url: window.location.href,
                    Description: document.title,
                },
                Timestamp: new Date(),
                Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
                SubmittedBy: this._context.pageContext.user.displayName || "Unknown User",
                UserEmail: this._context.pageContext.user.email || "N/A",
            });

            console.log("✅ Logged error to WebPartLogs:", res);
        } catch (logErr) {
            console.warn("⚠️ Failed to log error to WebPartLogs:", logErr);
        }
    }

    /**
     * دالة مختصرة لتسجيل الأخطاء من الخدمات الأخرى
     */
    public static async logError(err: any, source: string): Promise<void> {
        try {
            await this.submitError({
                ...err,
                source: source || "UnknownSource",
            });
        } catch (e) {
            Log.error(LOG_SOURCE, new Error(`Failed to call submitError: ${e}`));
        }
    }
}
