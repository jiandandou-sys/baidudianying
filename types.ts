
export interface MovieRecord {
  originalTitle: string;
  extraInfo: string; // This preserves the '电影信息' (e.g., Baidu Pan link)
  relatedKeywords: string[];
  optimizedTitle: string;
  status: 'pending' | 'processing' | 'completed' | 'failed';
  error?: string;
  [key: string]: any;
}

export interface ProcessingState {
  isProcessing: boolean;
  currentIndex: number;
  total: number;
  records: MovieRecord[];
}

export enum FileType {
  XLSX = 'xlsx',
  CSV = 'csv'
}
