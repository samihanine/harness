/** A Builder report and the temporary file containing its latest PBIX. */
export type BuilderReport = {
  id: string;
  name: string;
  fileId: string;
  reportId?: string;
  datasetId?: string;
  datasetGroupId?: string;
  format?: string;
  live?: boolean;
  referenceIds?: string[];
  updatedAt: string;
};
