/** The use cases of the assistant (one markdown file each): the approach and the examples to follow, put in the system prompt. */
import measureFormula from "./measure-formula.md" with { type: "text" };
import measureExplain from "./measure-explain.md" with { type: "text" };
import measureCreate from "./measure-create.md" with { type: "text" };
import measureFix from "./measure-fix.md" with { type: "text" };
import dataQuestion from "./data-question.md" with { type: "text" };
import visualTableChart from "./visual-table-chart.md" with { type: "text" };
import presentation from "./presentation.md" with { type: "text" };
import excelFile from "./excel-file.md" with { type: "text" };
import findInformation from "./find-information.md" with { type: "text" };
import notFound from "./not-found.md" with { type: "text" };

type Capabilities = { dax?: boolean; powerbi?: boolean; powerpoint?: boolean; excel?: boolean };
export type Skill = { id: string; text: string; /** The capability the use case needs. */ needs?: keyof Capabilities };

export const SKILLS: Skill[] = [
  { id: "measure-formula", text: measureFormula, needs: "dax" },
  { id: "measure-explain", text: measureExplain, needs: "dax" },
  { id: "measure-create", text: measureCreate, needs: "dax" },
  { id: "measure-fix", text: measureFix, needs: "dax" },
  { id: "data-question", text: dataQuestion, needs: "dax" },
  { id: "find-information", text: findInformation },
  { id: "not-found", text: notFound },
  { id: "visual-table-chart", text: visualTableChart, needs: "powerbi" },
  { id: "presentation", text: presentation, needs: "powerpoint" },
  { id: "excel-file", text: excelFile, needs: "excel" },
];

/** The use cases available with the assistant's capabilities (DAX on by default), as one text. */
export function skillsPrompt(caps: Capabilities = {}) {
  const on = (k?: keyof Capabilities) => !k || (k === "dax" ? caps.dax !== false : !!caps[k]);
  const texts = SKILLS.filter((s) => on(s.needs)).map((s) => s.text.trim().replace(/^# /, "## Use case: "));
  return `# Use cases\nWhen the request matches one of these use cases, follow its flow and its answer format.\n\n${texts.join("\n\n")}`;
}
