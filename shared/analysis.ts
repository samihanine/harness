import type { FileRef } from "./types";

export type Analysis = {
  id: string;
  title: string;
  itemId?: string;
  webUrl?: string;
  datasetIds: string[];
  files: FileRef[];
  updatedAt: string;
};
