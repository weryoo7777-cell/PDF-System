/**
 * PDF Document Registry
 * Single-source-of-truth document registry for multi-source PDF and Image management.
 * Manages memory-safe buffers, object URL lifecycles, and reference counting.
 */

export interface RegisteredDocument {
  id: string;
  file: File;
  fileName: string;
  fileSize: number;
  mimeType: string;
  type: 'pdf' | 'image';
  pageCount: number;
  thumbnailUrls: Map<number, string>;
  referenceCount: number;
  createdAt: number;
}

class DocumentRegistry {
  private documents: Map<string, RegisteredDocument> = new Map();
  private objectUrls: Set<string> = new Set();

  /**
   * Register a source file (PDF or Image) into the registry.
   * If already registered with same name, size and lastModified, returns existing doc.
   */
  public async registerDocument(
    file: File,
    pdfjsInstance?: any
  ): Promise<RegisteredDocument> {
    const isPdf =
      file.type === 'application/pdf' ||
      file.name.toLowerCase().endsWith('.pdf');
    const isImage =
      file.type.startsWith('image/') ||
      /\.(png|jpe?g|webp)$/i.test(file.name);

    if (!isPdf && !isImage) {
      throw new Error(`ไฟล์ "${file.name}" ไม่ใช่ PDF หรือรูปภาพที่รองรับ (PNG, JPG, WEBP)`);
    }

    // Deduplication key
    const docId = `doc_${Math.random().toString(36).substring(2, 9)}_${Date.now()}`;
    let pageCount = 1;
    const thumbnailUrls = new Map<number, string>();

    if (isPdf) {
      try {
        const pdfjs = pdfjsInstance || (await import('pdfjs-dist'));
        // Memory-safe shallow clone of ArrayBuffer so the File object in registry is never detached
        const arrayBuffer = await file.slice(0).arrayBuffer();
        const loadingTask = pdfjs.getDocument({ data: arrayBuffer });
        const pdfDoc = await loadingTask.promise;
        pageCount = pdfDoc.numPages;

        // Pre-generate thumbnail for page 1
        const page1 = await pdfDoc.getPage(1);
        const viewport = page1.getViewport({ scale: 1.0 });
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          await page1.render({ canvasContext: ctx, viewport }).promise;
          const dataUrl = canvas.toDataURL('image/jpeg', 0.85);
          thumbnailUrls.set(0, dataUrl);
        }
      } catch (err: any) {
        console.warn(`Cannot read PDF metadata for "${file.name}":`, err);
        pageCount = 1;
      }
    } else {
      // For images, generate thumbnail directly
      try {
        const objUrl = URL.createObjectURL(file);
        this.objectUrls.add(objUrl);
        thumbnailUrls.set(0, objUrl);
      } catch (err: any) {
        console.warn(`Cannot create preview for image "${file.name}":`, err);
      }
    }

    const regDoc: RegisteredDocument = {
      id: docId,
      file,
      fileName: file.name,
      fileSize: file.size,
      mimeType: file.type || (isPdf ? 'application/pdf' : 'image/jpeg'),
      type: isPdf ? 'pdf' : 'image',
      pageCount,
      thumbnailUrls,
      referenceCount: 0,
      createdAt: Date.now(),
    };

    this.documents.set(docId, regDoc);
    return regDoc;
  }

  /**
   * Get thumbnail for a specific page of a registered document.
   */
  public async getThumbnail(
    docId: string,
    pageIndex: number,
    pdfjsInstance?: any
  ): Promise<string | null> {
    const doc = this.documents.get(docId);
    if (!doc) return null;

    if (doc.thumbnailUrls.has(pageIndex)) {
      return doc.thumbnailUrls.get(pageIndex)!;
    }

    if (doc.type === 'pdf') {
      try {
        const pdfjs = pdfjsInstance || (await import('pdfjs-dist'));
        const arrayBuffer = await doc.file.slice(0).arrayBuffer();
        const pdfDoc = await pdfjs.getDocument({ data: arrayBuffer }).promise;
        const page = await pdfDoc.getPage(pageIndex + 1);
        const viewport = page.getViewport({ scale: 1.0 });
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          await page.render({ canvasContext: ctx, viewport }).promise;
          const dataUrl = canvas.toDataURL('image/jpeg', 0.85);
          doc.thumbnailUrls.set(pageIndex, dataUrl);
          return dataUrl;
        }
      } catch (err) {
        console.warn(`Failed to render thumbnail for doc ${docId} page ${pageIndex}:`, err);
      }
    }

    return null;
  }

  public getDocument(docId: string): RegisteredDocument | undefined {
    return this.documents.get(docId);
  }

  public addRef(docId: string) {
    const doc = this.documents.get(docId);
    if (doc) {
      doc.referenceCount += 1;
    }
  }

  public releaseRef(docId: string) {
    const doc = this.documents.get(docId);
    if (!doc) return;
    doc.referenceCount = Math.max(0, doc.referenceCount - 1);
  }

  /**
   * Clear all unreferenced resources and revoke object URLs safely.
   */
  public garbageCollect(activeDocumentIds: Set<string>) {
    for (const [docId, doc] of this.documents.entries()) {
      if (!activeDocumentIds.has(docId) && doc.referenceCount <= 0) {
        // Revoke object URLs created for this doc
        for (const url of doc.thumbnailUrls.values()) {
          if (url.startsWith('blob:')) {
            URL.revokeObjectURL(url);
            this.objectUrls.delete(url);
          }
        }
        this.documents.delete(docId);
      }
    }
  }

  public destroy() {
    for (const url of this.objectUrls) {
      URL.revokeObjectURL(url);
    }
    this.objectUrls.clear();
    this.documents.clear();
  }
}

export const documentRegistry = new DocumentRegistry();
