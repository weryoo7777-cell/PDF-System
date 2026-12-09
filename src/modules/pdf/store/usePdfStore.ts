import { create } from 'zustand';
import { persist } from 'zustand/middleware';

export type PdfOperationType = 'add_text' | 'add_signature' | 'whiteout' | 'highlight' | 'add_checkbox' | 'add_date';

export interface PdfOperation {
  id: string; // unique ID for frontend tracking
  sequence_id: number;
  type: PdfOperationType;
  page: number;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
  z_index: number;
  
  // Specific fields
  text?: string;
  font_size?: number;
  font_family?: string;
  opacity?: number;
  image_base64?: string;
  checked?: boolean;
  value?: string;
  format?: string;

  // Phase 3: Form Automation Fields
  field_name?: string;
  is_form_field?: boolean;
  options?: string[];

  // Phase 4: Document Intelligence Metadata
  metadata?: {
    source: string;
    confidence: number;
    status: 'pending_review' | 'accepted' | 'edited' | 'rejected';
  };
}

interface PdfState {
  fileId: string | null;
  pdfUrl: string | null; // Runtime only
  operations: PdfOperation[];
  undoStack: PdfOperation[][];
  redoStack: PdfOperation[][];
  globalSequenceId: number;
  
  // Actions
  setFile: (fileId: string, pdfUrl: string) => void;
  restorePdfUrl: (pdfUrl: string) => void; // for runtime rehydration
  addOperation: (op: Omit<PdfOperation, 'sequence_id'>) => void;
  updateOperation: (id: string, updates: Partial<PdfOperation>, saveHistory?: boolean) => void;
  removeOperation: (id: string) => void;
  undo: () => void;
  redo: () => void;
  clear: () => void;
}

export const usePdfStore = create<PdfState>()(
  persist(
    (set, get) => ({
      fileId: null,
      pdfUrl: null,
      operations: [],
      undoStack: [],
      redoStack: [],
      globalSequenceId: 1,

      setFile: (fileId, pdfUrl) => set({ fileId, pdfUrl, operations: [], undoStack: [], redoStack: [], globalSequenceId: 1 }),
      
      restorePdfUrl: (pdfUrl) => set({ pdfUrl }),

      addOperation: (opWithoutSequence) => {
        const { operations, undoStack, globalSequenceId } = get();
        const newOp: PdfOperation = {
          ...opWithoutSequence,
          sequence_id: globalSequenceId
        };
        const nextStack = [...undoStack, operations].slice(-50);
        set({
          operations: [...operations, newOp],
          undoStack: nextStack,
          redoStack: [],
          globalSequenceId: globalSequenceId + 1
        });
      },

      updateOperation: (id, updates, saveHistory = true) => {
        const { operations, undoStack } = get();
        // Do not allow updating sequence_id
        if ('sequence_id' in updates) {
          delete updates.sequence_id;
        }
        const newOps = operations.map(op => op.id === id ? { ...op, ...updates } : op);
        const nextStack = saveHistory ? [...undoStack, operations].slice(-50) : undoStack;
        set({
          operations: newOps,
          undoStack: nextStack,
          redoStack: saveHistory ? [] : get().redoStack
        });
      },

      removeOperation: (id) => {
        const { operations, undoStack } = get();
        const newOps = operations.filter(op => op.id !== id);
        const nextStack = [...undoStack, operations].slice(-50);
        set({
          operations: newOps,
          undoStack: nextStack,
          redoStack: []
        });
      },

      undo: () => {
        const { operations, undoStack, redoStack } = get();
        if (undoStack.length === 0) return;
        
        const previousState = undoStack[undoStack.length - 1];
        set({
          operations: previousState,
          undoStack: undoStack.slice(0, -1),
          redoStack: [...redoStack, operations]
        });
      },

      redo: () => {
        const { operations, undoStack, redoStack } = get();
        if (redoStack.length === 0) return;
        
        const nextState = redoStack[redoStack.length - 1];
        set({
          operations: nextState,
          undoStack: [...undoStack, operations],
          redoStack: redoStack.slice(0, -1)
        });
      },

      clear: () => set({ fileId: null, pdfUrl: null, operations: [], undoStack: [], redoStack: [], globalSequenceId: 1 })
    }),
    {
      name: 'pdf-workspace-storage',
      // only persist these fields
      partialize: (state) => ({ 
        fileId: state.fileId, 
        operations: state.operations, 
        undoStack: state.undoStack, 
        redoStack: state.redoStack,
        globalSequenceId: state.globalSequenceId 
      }),
    }
  )
);
