/** What the assistant is doing, as shown in its live message (the words after its name): typing first, then its tools' work. */
export const TYPING = "est en train d'écrire…";
export const THINKING = "réfléchit…";

const LABELS: [RegExp, string][] = [
  [/^(run_dax|test_measure|get_measure|search_model|describe_table|model_structure|load_dax|model_grid)$/, "interroge les données…"],
  [/^(report_image|look_at_report)$/, "capture du rapport et export des images en cours…"],
  [/^(read_attachment|look_at_message|read_chat)$/, "lit les messages et pièces jointes…"],
  [/^(create_powerbi|add_page|add_visual|add_visuals|update_visual|format_visual|layout_page|place_visuals|remove_item|report_measure|write_definition_file)$/, "construit le rapport Power BI…"],
  [/^(save_report|discard_changes)$/, "enregistre le rapport Power BI…"],
  [/^(create_excel|write_range|format_range|conditional_format|data_validation|sheet_action|create_table|add_chart|load_dax|read_range|look_at_sheet|workbook_info)$/, "travaille sur le fichier Excel…"],
  [/^(create_presentation|write_deck|edit_slides)$/, "prépare la présentation PowerPoint…"],
  [/^(attach_document)$/, "prépare les pièces jointes…"],
  [/^(send_gif)$/, "choisit un GIF…"],
];

/** The live message's label for a tool being run. */
export const labelOfTool = (name: string) => LABELS.find(([pattern]) => pattern.test(name))?.[1] ?? THINKING;
