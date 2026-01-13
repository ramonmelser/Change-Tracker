
export enum EditType {
  INSERTION = 'INSERTION',
  DELETION = 'DELETION',
  MODIFICATION = 'MODIFICATION'
}

export interface TrackedChange {
  id: string;
  type: EditType;
  author: string;
  date: string;
  text: string;
  paragraphIndex: number;
  lineNumber: number;
  context: string;
}

export interface GeminiAnalysis {
  changeId: string;
  intent: string;
  impact: 'low' | 'medium' | 'high';
  category: string;
  summary: string;
}

export interface DocumentData {
  fileName: string;
  changes: TrackedChange[];
  totalInserts: number;
  totalDeletes: number;
}
