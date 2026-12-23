/** A report folder's files, as the server and the Builder screen (which holds the access to the user's folder) see them. */
export type FileEntry = { path: string; size: number; modified: number };
/** A file's content: text for the JSON files, base64 for the others (pictures). */
export type FileContent = { path: string; text?: string; base64?: string };

/** Files read as text (the others, pictures, as base64). */
export const isText = (path: string) => /\.(json|pbir|pbip|pbism|platform|tmdl|txt|md|xml)$/i.test(path) || /(^|\/)\.platform$/.test(path);
/** What a report's folder holds at its top (a project may be that folder itself, with other files beside the report's). */
export const REPORT_PART = /^((definition|StaticResources|CustomVisuals)(\/|$)|(definition\.pbir|report\.json|\.platform|mobileState\.json|semanticModelDiagramLayout\.json)$)/i;

/** What Power BI Desktop keeps for itself in the folder: never read nor shown. */
export const ignored = (path: string) => /(^|\/)\.pbi\//.test(path) || /(^|\/)(cache\.abf|localSettings\.json)$/i.test(path);
