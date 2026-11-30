export interface ExportFormData {
  title: string;
  description: string;
  tags: string[];
}

export interface ExportResult {
  id: number;
  presentation_id: number;
  version_number: number;
  is_active: boolean;
  title: string;
  status: "success";
  sha256: string;
  drive_file_id: string;
  drive_url: string;
}

export interface BatchExportSuccess extends ExportResult {
  index: number;
  filename: string;
}

export interface BatchExportDuplicate {
  index: number;
  filename: string;
  status: "duplicate";
  code: number;
  error: string;
  drive_url?: string | null;
}

export interface BatchExportFailure {
  index: number;
  filename: string;
  status: "failed";
  code: number;
  error: string;
  drive_url?: string | null;
}

export type BatchExportItemResult = BatchExportSuccess | BatchExportDuplicate | BatchExportFailure;

export interface BatchExportResult {
  results: BatchExportItemResult[];
  total: number;
  succeeded: number;
  duplicates: number;
  failed: number;
}

export type FormErrors = Partial<Record<keyof ExportFormData, string>>;
