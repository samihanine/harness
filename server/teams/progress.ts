/** What the assistant is doing, as shown in its live message (the words after its name): typing first, then its tools' work. */
export const TYPING = "est en train d'écrire…";
export const THINKING = "réfléchit…";

const LABELS: [RegExp, string][] = [
  [/^(run_dax|sql|describe_tables|get_visual_data|query_files|check_analysis)$/, "interroge les données…"],
  [/^(get_report_screenshot|send_report_picture|preview_report)$/, "capture du rapport et export des images en cours…"],
  [/^(read_attachment|look_at_message|read_chat|import_message_file|search_documents|read_document)$/, "lit les messages et documents…"],
  [/^(report_outline|read_report_files|write_report_files|add_report_visuals)$/, "construit le rapport Power BI…"],
  [/^(excel_outline|read_excel|edit_excel)$/, "travaille sur le fichier Excel…"],
  [/^(get_slide_screenshot|copy_layout|read_powerpoint)$/, "prépare la présentation PowerPoint…"],
  [/^(create_document|write_file|edit_file)$/, "prépare le document…"],
  [/^(attach_document)$/, "prépare les pièces jointes…"],
  [/^(send_gif)$/, "choisit un GIF…"],
];

/** The live message's label for a tool being run. */
export const labelOfTool = (name: string) => LABELS.find(([pattern]) => pattern.test(name))?.[1] ?? THINKING;
