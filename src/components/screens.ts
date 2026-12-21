/** The screens of the app: path, label, description (home cards and the rail); their icons: screen-icons.tsx. */
import type { ScreenId } from "@shared/types";

export const SCREEN_INFO: Record<ScreenId, { path: string; label: string; role: string; description: string }> = {
  chat: { path: "/chat", label: "Chat", role: "Ask anything", description: "The general assistant: every screen's abilities in one chat, with your files, the folders of your computer and a viewer of reports, tables and documents." },
  trainer: { path: "/trainer", label: "Trainer", role: "Understand a report", description: "Ask about a report: the AI reads it, sets the right slicers and filters, and explains what you see." },
  builder: { path: "/builder", label: "Builder", role: "Build reports", description: "Open a report's .Report folder (Power BI project): the AI changes its files with every option of Power BI Desktop, shown as Power BI draws it." },
  scientist: { path: "/scientist", label: "Data Scientist", role: "Analyse data", description: "Analyses on the Power BI models and your files: tables computed for you, downloaded as a workbook connected to Power BI." },
  excel: { path: "/excel", label: "Excel", role: "Work on a workbook", description: "Upload an Excel file: the AI changes its data, formulas, sheets and formats as you ask, and you download it." },
  presenter: { path: "/presenter", label: "Presenter", role: "Make decks", description: "Presentations from your templates: content in markdown, Power BI views live, PowerPoint and PDF." },
  teams: { path: "/teams", label: "Messager", role: "Answer in Teams", description: "An assistant in one of your Teams chats: it reads every message and answers when it concerns its documents and data." },
};
