/** The main screen: a conversation (`?c=…`), a project's page (`?p=…`), a linked Teams chat (`?t=…`), or a new chat. */
import { useRef } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { Conversation } from "@/features/chat/conversation";
import { TeamsChat } from "@/features/teams/chat";
import { mainSearch } from "@/lib/address";

export const Route = createFileRoute("/")({ component: Main, validateSearch: mainSearch });

function Main() {
  const { c, p, t } = Route.useSearch();
  // A new chat has its id from the start; once it is in the address, the next new chat takes another.
  const draft = useRef(crypto.randomUUID() as string);
  const shown = useRef(c);
  if (!c && shown.current === draft.current) draft.current = crypto.randomUUID();
  shown.current = c;
  const id = c ?? draft.current;
  if (t) return <TeamsChat key={t} id={t} />;
  return <Conversation key={id} id={id} projectId={p} fresh={id === draft.current} />;
}
