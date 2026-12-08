export type FileKind = "pptx" | "pdf";

export interface UploadedFile {
  id: string;
  file: File;
  name: string;
  size: number;
  kind: FileKind;
}

export interface MergedSlide {
  number: number;
  title: string;
  content: string[];
  fullText: string;
  sourceType: FileKind;
  sourceFile: string;
  previewImageUrl?: string;
}

export interface MergeResponse {
  success: boolean;
  downloadId: string;
  outputFormat: FileKind;
  slidesCount: number;
  slides: MergedSlide[];
  downloadUrl: string;
  downloadFilename: string;
}
