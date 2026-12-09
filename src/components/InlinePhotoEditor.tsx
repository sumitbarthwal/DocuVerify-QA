import React, { useState, useRef, useEffect, useCallback } from 'react';
import {
  Crop,
  RotateCcw,
  RotateCw,
  FlipHorizontal2,
  FlipVertical2,
  SlidersHorizontal,
  Square,
  Droplets,
  Highlighter,
  Upload,
  Download,
  Undo2,
  Check,
  X,
  Lock,
  Unlock,
  ScanText,
  Loader2,
} from 'lucide-react';

export interface SavedPhotoPayload {
  dataUrl: string;
  alt: string;
  width: number;
  height: number;
}

export type InlinePhotoToolMode = 'resize' | 'crop' | 'redact' | 'blur' | 'callout';
export type CropAspectPreset = 'free' | '1:1' | '4:3' | '16:9';

export interface PhotoAdjustmentState {
  brightness: number;
  contrast: number;
  saturation: number;
  grayscale: boolean;
}

export interface PhotoAnnotation {
  id: string;
  type: 'redact' | 'blur' | 'callout';
  x: number; // normalized 0..1 relative to image dimensions
  y: number;
  w: number;
  h: number;
}

export interface PhotoRectBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

export const DEFAULT_PHOTO_ADJUSTMENTS: PhotoAdjustmentState = {
  brightness: 100,
  contrast: 100,
  saturation: 100,
  grayscale: false,
};

/**
 * Loads an image URL (data:, blob:, or relative) into an HTMLImageElement safely.
 */
export function loadImageElement(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Could not decode photograph'));
    img.src = src;
  });
}

/**
 * Normalizes any image source to a clean, bounded PNG or JPEG data URL via canvas.
 */
export async function renderTransformedPhotoToDataUrl(params: {
  src: string;
  rotationDeg?: number;
  flipH?: boolean;
  flipV?: boolean;
  adjustments?: PhotoAdjustmentState;
  cropNorm?: { x: number; y: number; w: number; h: number } | null;
  annotations?: PhotoAnnotation[];
  mimeType?: 'image/jpeg' | 'image/png';
}): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImageElement(params.src);
  const natW = Math.max(1, img.naturalWidth || img.width || 400);
  const natH = Math.max(1, img.naturalHeight || img.height || 300);

  const rot = (((params.rotationDeg || 0) % 360) + 360) % 360;
  const swapped = rot === 90 || rot === 270;
  const rotW = swapped ? natH : natW;
  const rotH = swapped ? natW : natH;

  // Step 1: Rotate/Flip/Filter onto full stage canvas
  const stage = document.createElement('canvas');
  stage.width = rotW;
  stage.height = rotH;
  const sCtx = stage.getContext('2d');
  if (!sCtx) throw new Error('Canvas 2D context unavailable');

  const adj = params.adjustments || DEFAULT_PHOTO_ADJUSTMENTS;
  sCtx.filter = [
    `brightness(${adj.brightness}%)`,
    `contrast(${adj.contrast}%)`,
    `saturate(${adj.saturation}%)`,
    adj.grayscale ? 'grayscale(100%)' : 'grayscale(0%)',
  ].join(' ');

  sCtx.save();
  sCtx.translate(rotW / 2, rotH / 2);
  sCtx.rotate((rot * Math.PI) / 180);
  sCtx.scale(params.flipH ? -1 : 1, params.flipV ? -1 : 1);
  sCtx.drawImage(img, -natW / 2, -natH / 2, natW, natH);
  sCtx.restore();
  sCtx.filter = 'none';

  // Apply normalized annotations onto stage before cropping
  if (params.annotations && params.annotations.length > 0) {
    for (const ann of params.annotations) {
      const rx = Math.round(ann.x * rotW);
      const ry = Math.round(ann.y * rotH);
      const rw = Math.max(4, Math.round(ann.w * rotW));
      const rh = Math.max(4, Math.round(ann.h * rotH));

      if (ann.type === 'redact') {
        sCtx.fillStyle = '#0f172a';
        sCtx.fillRect(rx, ry, rw, rh);
      } else if (ann.type === 'callout') {
        sCtx.save();
        sCtx.strokeStyle = '#ef4444';
        sCtx.lineWidth = Math.max(3, Math.round(Math.min(rotW, rotH) * 0.008));
        sCtx.strokeRect(rx, ry, rw, rh);
        sCtx.fillStyle = 'rgba(239, 68, 68, 0.14)';
        sCtx.fillRect(rx, ry, rw, rh);
        sCtx.restore();
      } else if (ann.type === 'blur') {
        const blockSize = Math.max(8, Math.round(Math.min(rw, rh) * 0.14));
        const tinyW = Math.max(1, Math.floor(rw / blockSize));
        const tinyH = Math.max(1, Math.floor(rh / blockSize));
        const tmp = document.createElement('canvas');
        tmp.width = tinyW;
        tmp.height = tinyH;
        const tCtx = tmp.getContext('2d');
        if (tCtx) {
          tCtx.drawImage(stage, rx, ry, rw, rh, 0, 0, tinyW, tinyH);
          sCtx.save();
          sCtx.imageSmoothingEnabled = false;
          sCtx.drawImage(tmp, 0, 0, tinyW, tinyH, rx, ry, rw, rh);
          sCtx.restore();
        }
      }
    }
  }

  // Step 2: Optional crop
  let outCanvas = stage;
  if (params.cropNorm && params.cropNorm.w > 0.02 && params.cropNorm.h > 0.02) {
    const cx = Math.max(0, Math.round(params.cropNorm.x * rotW));
    const cy = Math.max(0, Math.round(params.cropNorm.y * rotH));
    const cw = Math.max(12, Math.min(rotW - cx, Math.round(params.cropNorm.w * rotW)));
    const ch = Math.max(12, Math.min(rotH - cy, Math.round(params.cropNorm.h * rotH)));

    const cropped = document.createElement('canvas');
    cropped.width = cw;
    cropped.height = ch;
    const cCtx = cropped.getContext('2d');
    if (cCtx) {
      cCtx.drawImage(stage, cx, cy, cw, ch, 0, 0, cw, ch);
      outCanvas = cropped;
    }
  }

  const mime = params.mimeType || 'image/png';
  const dataUrl = outCanvas.toDataURL(mime, mime === 'image/jpeg' ? 0.92 : undefined);
  return {
    dataUrl,
    width: outCanvas.width,
    height: outCanvas.height,
  };
}

// =============================================================================
// 1. DOCKED IN-PANE PICTURE FORMAT & EDIT TOOLBAR
// =============================================================================
interface InlinePhotoFormatBarProps {
  imageLabel: string;
  widthPx: number;
  heightPx: number;
  altText: string;
  lockAspect: boolean;
  onToggleLockAspect: () => void;
  onNumericResize: (nextWidth: number, nextHeight: number) => void;
  onAltChange: (nextAlt: string) => void;
  toolMode: InlinePhotoToolMode;
  onChangeToolMode: (mode: InlinePhotoToolMode) => void;
  cropAspect: CropAspectPreset;
  onChangeCropAspect: (preset: CropAspectPreset) => void;
  hasPendingCropOrAnnotations: boolean;
  onApplyPendingOverlay: () => void;
  onCancelPendingOverlay: () => void;
  onRotate: (deltaDeg: number) => void;
  onFlip: (axis: 'h' | 'v') => void;
  adjustments: PhotoAdjustmentState;
  onPreviewAdjustments: (next: PhotoAdjustmentState) => void;
  onCommitAdjustments: (next: PhotoAdjustmentState) => void;
  onResetAdjustments: () => void;
  onReplaceFile: (file: File) => void;
  onUndoPhoto?: () => void;
  canUndoPhoto?: boolean;
  onDownloadPhoto: () => void;
  onOcrCheckPhoto?: () => void;
  isOcrScanning?: boolean;
  onClose: () => void;
}

export const InlinePhotoFormatBar: React.FC<InlinePhotoFormatBarProps> = ({
  imageLabel,
  widthPx,
  heightPx,
  altText,
  lockAspect,
  onToggleLockAspect,
  onNumericResize,
  onAltChange,
  toolMode,
  onChangeToolMode,
  cropAspect,
  onChangeCropAspect,
  hasPendingCropOrAnnotations,
  onApplyPendingOverlay,
  onCancelPendingOverlay,
  onRotate,
  onFlip,
  adjustments,
  onPreviewAdjustments,
  onCommitAdjustments,
  onResetAdjustments,
  onReplaceFile,
  onUndoPhoto,
  canUndoPhoto = false,
  onDownloadPhoto,
  onOcrCheckPhoto,
  isOcrScanning = false,
  onClose,
}) => {
  const [showAdjustPanel, setShowAdjustPanel] = useState(false);
  const [localW, setLocalW] = useState(String(Math.round(widthPx)));
  const [localH, setLocalH] = useState(String(Math.round(heightPx)));
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setLocalW(String(Math.round(widthPx)));
    setLocalH(String(Math.round(heightPx)));
  }, [widthPx, heightPx]);

  const commitWidthInput = (raw: string) => {
    const val = parseInt(raw, 10);
    if (!isNaN(val) && val >= 24 && val <= 1600) {
      const ratio = widthPx > 0 ? heightPx / widthPx : 1;
      const nextH = lockAspect ? Math.max(24, Math.round(val * ratio)) : heightPx;
      onNumericResize(val, nextH);
    } else {
      setLocalW(String(Math.round(widthPx)));
    }
  };

  const commitHeightInput = (raw: string) => {
    const val = parseInt(raw, 10);
    if (!isNaN(val) && val >= 24 && val <= 1600) {
      const ratio = heightPx > 0 ? widthPx / heightPx : 1;
      const nextW = lockAspect ? Math.max(24, Math.round(val * ratio)) : widthPx;
      onNumericResize(nextW, val);
    } else {
      setLocalH(String(Math.round(heightPx)));
    }
  };

  return (
    <div
      className="bg-slate-50 border-b border-slate-200 px-3 py-1.5 text-xs text-slate-700 select-none shrink-0 z-20 flex flex-col gap-1.5"
      onClick={(e) => e.stopPropagation()}
    >
      <div className="flex items-center justify-between gap-2 flex-wrap">
        <div className="flex items-center gap-1.5 flex-wrap">
          <span className="font-semibold text-slate-900 whitespace-nowrap mr-1">{imageLabel}</span>

          {/* Explicit Numeric Resize + Aspect Lock */}
          <div className="flex items-center gap-1 bg-white border border-slate-200 rounded px-1.5 py-0.5 tabular-nums">
            <label className="text-[10px] text-slate-400">W</label>
            <input
              type="number"
              min={24}
              max={1600}
              value={localW}
              onChange={(e) => setLocalW(e.target.value)}
              onBlur={(e) => commitWidthInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') commitWidthInput((e.target as HTMLInputElement).value);
              }}
              className="w-11 text-[11px] font-mono text-slate-800 outline-hidden text-right"
              title="Width in pixels"
            />
            <span className="text-slate-300">×</span>
            <label className="text-[10px] text-slate-400">H</label>
            <input
              type="number"
              min={24}
              max={1600}
              value={localH}
              onChange={(e) => setLocalH(e.target.value)}
              onBlur={(e) => commitHeightInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') commitHeightInput((e.target as HTMLInputElement).value);
              }}
              className="w-11 text-[11px] font-mono text-slate-800 outline-hidden text-right"
              title="Height in pixels"
            />
            <button
              type="button"
              onClick={onToggleLockAspect}
              className={`p-0.5 rounded transition ${
                lockAspect ? 'text-blue-600 bg-blue-50' : 'text-slate-400 hover:text-slate-700'
              }`}
              title={lockAspect ? 'Aspect ratio locked' : 'Free aspect ratio'}
            >
              {lockAspect ? <Lock className="w-3 h-3" /> : <Unlock className="w-3 h-3" />}
            </button>
          </div>

          <div className="h-4 w-px bg-slate-200 mx-0.5" />

          {/* In-Pane Tool Mode Selector */}
          <div className="flex items-center bg-white border border-slate-200 rounded p-0.5 gap-0.5">
            <button
              type="button"
              onClick={() => onChangeToolMode(toolMode === 'crop' ? 'resize' : 'crop')}
              className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                toolMode === 'crop' ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-100'
              }`}
              title="Crop directly inside the page"
            >
              <Crop className="w-3 h-3" />
              <span>Crop</span>
            </button>
            <button
              type="button"
              onClick={() => onChangeToolMode(toolMode === 'redact' ? 'resize' : 'redact')}
              className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                toolMode === 'redact' ? 'bg-slate-900 text-white' : 'text-slate-700 hover:bg-slate-100'
              }`}
              title="Draw redaction bars directly on photo"
            >
              <Square className="w-3 h-3" />
              <span>Redact</span>
            </button>
            <button
              type="button"
              onClick={() => onChangeToolMode(toolMode === 'blur' ? 'resize' : 'blur')}
              className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                toolMode === 'blur' ? 'bg-blue-600 text-white' : 'text-slate-700 hover:bg-slate-100'
              }`}
              title="Blur sensitive regions directly on photo"
            >
              <Droplets className="w-3 h-3" />
              <span>Blur</span>
            </button>
            <button
              type="button"
              onClick={() => onChangeToolMode(toolMode === 'callout' ? 'resize' : 'callout')}
              className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                toolMode === 'callout' ? 'bg-rose-600 text-white' : 'text-slate-700 hover:bg-slate-100'
              }`}
              title="Highlight/callout defect region directly on photo"
            >
              <Highlighter className="w-3 h-3" />
              <span>Callout</span>
            </button>
          </div>

          {toolMode === 'crop' && (
            <select
              value={cropAspect}
              onChange={(e) => onChangeCropAspect(e.target.value as CropAspectPreset)}
              className="bg-white border border-slate-200 rounded px-1.5 py-0.5 text-[11px] text-slate-700 outline-hidden"
              title="Crop Aspect Ratio"
            >
              <option value="free">Free</option>
              <option value="1:1">1:1</option>
              <option value="4:3">4:3</option>
              <option value="16:9">16:9</option>
            </select>
          )}

          {toolMode !== 'resize' && (
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={onApplyPendingOverlay}
                disabled={!hasPendingCropOrAnnotations}
                className="px-2 py-0.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-[11px] font-semibold flex items-center gap-1 disabled:opacity-45 transition whitespace-nowrap"
              >
                <Check className="w-3 h-3" />
                <span>Apply</span>
              </button>
              <button
                type="button"
                onClick={onCancelPendingOverlay}
                className="px-2 py-0.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-700 rounded text-[11px] font-medium transition whitespace-nowrap"
              >
                Cancel
              </button>
            </div>
          )}

          <div className="h-4 w-px bg-slate-200 mx-0.5" />

          {/* Rotate / Flip / Tone Adjustments */}
          <div className="flex items-center gap-0.5">
            <button
              type="button"
              onClick={() => onRotate(-90)}
              className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 transition"
              title="Rotate Left 90°"
            >
              <RotateCcw className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => onRotate(90)}
              className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 transition"
              title="Rotate Right 90°"
            >
              <RotateCw className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => onFlip('h')}
              className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 transition"
              title="Flip Horizontal"
            >
              <FlipHorizontal2 className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => onFlip('v')}
              className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 transition"
              title="Flip Vertical"
            >
              <FlipVertical2 className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => setShowAdjustPanel((p) => !p)}
              className={`px-2 py-0.5 border rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                showAdjustPanel
                  ? 'bg-blue-50 text-blue-700 border-blue-300'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
              }`}
              title="Adjust brightness, contrast, saturation"
            >
              <SlidersHorizontal className="w-3 h-3" />
              <span>Tone</span>
            </button>
          </div>
        </div>

        {/* Right Controls: Alt, Replace, OCR Check, Undo, Download, Done */}
        <div className="flex items-center gap-1.5 flex-wrap">
          <input
            type="text"
            value={altText}
            onChange={(e) => onAltChange(e.target.value)}
            placeholder="Caption / Alt text..."
            className="w-28 sm:w-36 bg-white border border-slate-200 rounded px-2 py-0.5 text-[11px] text-slate-700 outline-hidden focus:border-blue-400"
            title="Edit photograph caption / alt text"
          />

          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="px-2 py-0.5 bg-white border border-slate-200 hover:bg-slate-100 rounded text-[11px] font-medium text-slate-700 flex items-center gap-1 transition whitespace-nowrap"
            title="Replace photograph"
          >
            <Upload className="w-3 h-3" />
            <span>Replace</span>
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept="image/*"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onReplaceFile(f);
              e.target.value = '';
            }}
            className="hidden"
          />

          {onOcrCheckPhoto && (
            <button
              type="button"
              onClick={onOcrCheckPhoto}
              disabled={isOcrScanning}
              className="px-2 py-0.5 bg-blue-600 hover:bg-blue-700 text-white rounded text-[11px] font-semibold flex items-center gap-1 transition disabled:opacity-50 whitespace-nowrap"
              title="Run OCR to extract and cross-check calculations & text in this photo"
            >
              {isOcrScanning ? <Loader2 className="w-3 h-3 animate-spin" /> : <ScanText className="w-3 h-3" />}
              <span>{isOcrScanning ? 'OCR...' : 'OCR Check'}</span>
            </button>
          )}

          {onUndoPhoto && (
            <button
              type="button"
              onClick={onUndoPhoto}
              disabled={!canUndoPhoto}
              className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 disabled:opacity-40 transition"
              title="Undo photo edit"
            >
              <Undo2 className="w-3.5 h-3.5" />
            </button>
          )}

          <button
            type="button"
            onClick={onDownloadPhoto}
            className="p-1 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-700 transition"
            title="Download photo"
          >
            <Download className="w-3.5 h-3.5" />
          </button>

          <button
            type="button"
            onClick={onClose}
            className="px-2 py-0.5 bg-slate-900 hover:bg-slate-800 text-white rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap"
            title="Finish editing photo"
          >
            <X className="w-3 h-3" />
            <span>Done</span>
          </button>
        </div>
      </div>

      {/* Collapsible Inline Tone Adjustments Strip */}
      {showAdjustPanel && (
        <div className="flex items-center gap-4 flex-wrap pt-1.5 border-t border-slate-200 text-[11px]">
          <label className="flex items-center gap-1.5">
            <span className="text-slate-600 w-16">Brightness</span>
            <input
              type="range"
              min={40}
              max={180}
              value={adjustments.brightness}
              onChange={(e) => onPreviewAdjustments({ ...adjustments, brightness: Number(e.target.value) })}
              className="w-20 accent-blue-600 h-1 cursor-pointer"
            />
            <span className="font-mono tabular-nums w-8 text-right">{adjustments.brightness}%</span>
          </label>
          <label className="flex items-center gap-1.5">
            <span className="text-slate-600 w-14">Contrast</span>
            <input
              type="range"
              min={40}
              max={180}
              value={adjustments.contrast}
              onChange={(e) => onPreviewAdjustments({ ...adjustments, contrast: Number(e.target.value) })}
              className="w-20 accent-blue-600 h-1 cursor-pointer"
            />
            <span className="font-mono tabular-nums w-8 text-right">{adjustments.contrast}%</span>
          </label>
          <label className="flex items-center gap-1.5">
            <span className="text-slate-600 w-16">Saturation</span>
            <input
              type="range"
              min={0}
              max={200}
              value={adjustments.saturation}
              onChange={(e) => onPreviewAdjustments({ ...adjustments, saturation: Number(e.target.value) })}
              className="w-20 accent-blue-600 h-1 cursor-pointer"
            />
            <span className="font-mono tabular-nums w-8 text-right">{adjustments.saturation}%</span>
          </label>
          <label className="flex items-center gap-1 cursor-pointer">
            <input
              type="checkbox"
              checked={adjustments.grayscale}
              onChange={(e) => onPreviewAdjustments({ ...adjustments, grayscale: e.target.checked })}
              className="rounded accent-blue-600"
            />
            <span className="text-slate-700 font-medium">Grayscale</span>
          </label>

          <div className="flex items-center gap-1.5 ml-auto">
            <button
              type="button"
              onClick={onResetAdjustments}
              className="px-2 py-0.5 bg-white border border-slate-200 hover:bg-slate-100 rounded text-slate-600 transition"
            >
              Reset
            </button>
            <button
              type="button"
              onClick={() => {
                onCommitAdjustments(adjustments);
                setShowAdjustPanel(false);
              }}
              className="px-2.5 py-0.5 bg-blue-600 hover:bg-blue-700 text-white rounded font-semibold transition"
            >
              Apply Tone
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

// =============================================================================
// 2. IN-PLACE CURSOR DRAG-RESIZE + INTERACTIVE CROP/REDACT OVERLAY BOX
// =============================================================================
type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

const HANDLE_CURSORS: Record<ResizeHandle, string> = {
  nw: 'nwse-resize',
  n: 'ns-resize',
  ne: 'nesw-resize',
  e: 'ew-resize',
  se: 'nwse-resize',
  s: 'ns-resize',
  sw: 'nesw-resize',
  w: 'ew-resize',
};

interface InlinePhotoOverlayBoxProps {
  rect: PhotoRectBox;
  zoomScale: number;
  lockAspect: boolean;
  toolMode: InlinePhotoToolMode;
  cropAspect: CropAspectPreset;
  cropNorm: { x: number; y: number; w: number; h: number };
  onCropNormChange: (next: { x: number; y: number; w: number; h: number }) => void;
  annotations: PhotoAnnotation[];
  onAddAnnotation: (ann: PhotoAnnotation) => void;
  onLiveResize: (nextW: number, nextH: number) => void;
  onCommitResize: (finalW: number, finalH: number) => void;
}

export const InlinePhotoOverlayBox: React.FC<InlinePhotoOverlayBoxProps> = ({
  rect,
  zoomScale,
  lockAspect,
  toolMode,
  cropAspect,
  cropNorm,
  onCropNormChange,
  annotations,
  onAddAnnotation,
  onLiveResize,
  onCommitResize,
}) => {
  const [dragDims, setDragDims] = useState<{ w: number; h: number } | null>(null);
  const [draftAnn, setDraftAnn] = useState<{ x: number; y: number; w: number; h: number } | null>(null);

  // Manual cursor resize drag handler
  const startResizeDrag = (handle: ResizeHandle, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();

    const startX = e.clientX;
    const startY = e.clientY;
    const startW = Math.max(24, rect.width);
    const startH = Math.max(24, rect.height);
    const aspect = startW / startH;
    let latestW = startW;
    let latestH = startH;

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / Math.max(0.25, zoomScale);
      const dy = (ev.clientY - startY) / Math.max(0.25, zoomScale);

      let nextW = startW;
      let nextH = startH;

      if (handle.includes('e')) nextW = startW + dx;
      if (handle.includes('w')) nextW = startW - dx;
      if (handle.includes('s')) nextH = startH + dy;
      if (handle.includes('n')) nextH = startH - dy;

      const isCorner = handle.length === 2;
      const keepRatio = (lockAspect || ev.shiftKey) && isCorner;

      if (keepRatio) {
        if (Math.abs(dx) >= Math.abs(dy)) {
          nextW = Math.max(24, Math.min(1400, nextW));
          nextH = Math.max(24, Math.round(nextW / aspect));
        } else {
          nextH = Math.max(24, Math.min(1400, nextH));
          nextW = Math.max(24, Math.round(nextH * aspect));
        }
      } else {
        nextW = Math.max(24, Math.min(1400, Math.round(nextW)));
        nextH = Math.max(24, Math.min(1400, Math.round(nextH)));
      }

      latestW = Math.round(nextW);
      latestH = Math.round(nextH);
      setDragDims({ w: latestW, h: latestH });
      onLiveResize(latestW, latestH);
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      setDragDims(null);
      if (Math.abs(latestW - startW) >= 1 || Math.abs(latestH - startH) >= 1) {
        onCommitResize(latestW, latestH);
      }
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Interactive crop drag handler (runs directly on photo surface inside Word pane)
  const startCropDrag = (mode: 'move' | 'nw' | 'ne' | 'sw' | 'se', e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();

    const startX = e.clientX;
    const startY = e.clientY;
    const initial = { ...cropNorm };
    const safeW = Math.max(1, rect.width * zoomScale);
    const safeH = Math.max(1, rect.height * zoomScale);

    const targetRatio =
      cropAspect === '1:1'
        ? 1
        : cropAspect === '4:3'
        ? 4 / 3
        : cropAspect === '16:9'
        ? 16 / 9
        : null;

    const onMove = (ev: MouseEvent) => {
      const ndx = (ev.clientX - startX) / safeW;
      const ndy = (ev.clientY - startY) / safeH;

      let { x, y, w, h } = initial;
      if (mode === 'move') {
        x = Math.max(0, Math.min(1 - w, initial.x + ndx));
        y = Math.max(0, Math.min(1 - h, initial.y + ndy));
      } else {
        if (mode.includes('w')) {
          const maxLeft = initial.x + initial.w - 0.08;
          x = Math.max(0, Math.min(maxLeft, initial.x + ndx));
          w = initial.x + initial.w - x;
        }
        if (mode.includes('e')) {
          w = Math.max(0.08, Math.min(1 - initial.x, initial.w + ndx));
        }
        if (mode.includes('n')) {
          const maxTop = initial.y + initial.h - 0.08;
          y = Math.max(0, Math.min(maxTop, initial.y + ndy));
          h = initial.y + initial.h - y;
        }
        if (mode.includes('s')) {
          h = Math.max(0.08, Math.min(1 - initial.y, initial.h + ndy));
        }
        if (targetRatio) {
          const boxAspect = (w * rect.width) / Math.max(1, h * rect.height);
          if (boxAspect > targetRatio) {
            w = (h * rect.height * targetRatio) / Math.max(1, rect.width);
          } else {
            h = (w * rect.width) / Math.max(1, targetRatio * rect.height);
          }
          w = Math.min(1 - x, Math.max(0.08, w));
          h = Math.min(1 - y, Math.max(0.08, h));
        }
      }
      onCropNormChange({ x, y, w, h });
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Interactive annotation drawing handler (redact / blur / callout)
  const startAnnotationDraw = (e: React.MouseEvent<HTMLDivElement>) => {
    if (toolMode !== 'redact' && toolMode !== 'blur' && toolMode !== 'callout') return;
    e.preventDefault();
    e.stopPropagation();

    const bounds = e.currentTarget.getBoundingClientRect();
    const sx = Math.max(0, Math.min(1, (e.clientX - bounds.left) / Math.max(1, bounds.width)));
    const sy = Math.max(0, Math.min(1, (e.clientY - bounds.top) / Math.max(1, bounds.height)));
    let latestBox = { x: sx, y: sy, w: 0, h: 0 };
    setDraftAnn(latestBox);

    const onMove = (ev: MouseEvent) => {
      const cx = Math.max(0, Math.min(1, (ev.clientX - bounds.left) / Math.max(1, bounds.width)));
      const cy = Math.max(0, Math.min(1, (ev.clientY - bounds.top) / Math.max(1, bounds.height)));
      latestBox = {
        x: Math.min(sx, cx),
        y: Math.min(sy, cy),
        w: Math.abs(cx - sx),
        h: Math.abs(cy - sy),
      };
      setDraftAnn(latestBox);
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      setDraftAnn(null);
      if (latestBox.w >= 0.02 && latestBox.h >= 0.02) {
        onAddAnnotation({
          id: `ann-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          type: toolMode as 'redact' | 'blur' | 'callout',
          ...latestBox,
        });
      }
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const handlePositions: Array<{ id: ResizeHandle; style: React.CSSProperties }> = [
    { id: 'nw', style: { top: -5, left: -5 } },
    { id: 'n', style: { top: -5, left: '50%', transform: 'translateX(-50%)' } },
    { id: 'ne', style: { top: -5, right: -5 } },
    { id: 'e', style: { top: '50%', right: -5, transform: 'translateY(-50%)' } },
    { id: 'se', style: { bottom: -5, right: -5 } },
    { id: 's', style: { bottom: -5, left: '50%', transform: 'translateX(-50%)' } },
    { id: 'sw', style: { bottom: -5, left: -5 } },
    { id: 'w', style: { top: '50%', left: -5, transform: 'translateY(-50%)' } },
  ];

  return (
    <div
      style={{
        left: `${rect.left}px`,
        top: `${rect.top}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
      }}
      onClick={(e) => e.stopPropagation()}
      className="absolute z-25 pointer-events-none select-none"
    >
      {/* crisp selection frame */}
      <div className="absolute inset-0 border-2 border-blue-600 shadow-xs" />

      {/* Live Resize Dimensions Readout */}
      {dragDims && (
        <div className="absolute -top-7 left-1/2 -translate-x-1/2 px-2 py-0.5 bg-slate-900 text-white text-[11px] font-mono tabular-nums rounded shadow-md whitespace-nowrap">
          {dragDims.w} × {dragDims.h} px
        </div>
      )}

      {/* Resize Handles (active in Resize mode) */}
      {toolMode === 'resize' &&
        handlePositions.map((h) => (
          <div
            key={h.id}
            onMouseDown={(e) => startResizeDrag(h.id, e)}
            style={{ ...h.style, cursor: HANDLE_CURSORS[h.id] }}
            className="absolute w-2.5 h-2.5 bg-white border-2 border-blue-600 rounded-[2px] pointer-events-auto shadow-xs hover:scale-125 transition-transform"
            title="Drag to resize photograph"
          />
        ))}

      {/* Inline Crop Frame directly over photo */}
      {toolMode === 'crop' && (
        <div className="absolute inset-0 pointer-events-auto">
          <div className="absolute inset-0 bg-slate-950/45" />
          <div
            onMouseDown={(e) => startCropDrag('move', e)}
            style={{
              left: `${cropNorm.x * 100}%`,
              top: `${cropNorm.y * 100}%`,
              width: `${cropNorm.w * 100}%`,
              height: `${cropNorm.h * 100}%`,
            }}
            className="absolute border-2 border-white shadow-[0_0_0_9999px_rgba(15,23,42,0.38)] cursor-move bg-transparent"
          >
            <div className="absolute inset-0 grid grid-cols-3 grid-rows-3 pointer-events-none opacity-40">
              <div className="border-r border-b border-white" />
              <div className="border-r border-b border-white" />
              <div className="border-b border-white" />
              <div className="border-r border-b border-white" />
              <div className="border-r border-b border-white" />
              <div className="border-b border-white" />
              <div className="border-r border-white" />
              <div className="border-r border-white" />
              <div />
            </div>
            {(['nw', 'ne', 'sw', 'se'] as const).map((corner) => {
              const posStyle: React.CSSProperties =
                corner === 'nw'
                  ? { top: -5, left: -5, cursor: 'nwse-resize' }
                  : corner === 'ne'
                  ? { top: -5, right: -5, cursor: 'nesw-resize' }
                  : corner === 'sw'
                  ? { bottom: -5, left: -5, cursor: 'nesw-resize' }
                  : { bottom: -5, right: -5, cursor: 'nwse-resize' };
              return (
                <div
                  key={corner}
                  onMouseDown={(e) => startCropDrag(corner, e)}
                  style={posStyle}
                  className="absolute w-3 h-3 bg-blue-600 border-2 border-white rounded-[2px]"
                />
              );
            })}
          </div>
        </div>
      )}

      {/* Inline Annotation Drawing Layer directly over photo */}
      {(toolMode === 'redact' || toolMode === 'blur' || toolMode === 'callout') && (
        <div
          onMouseDown={startAnnotationDraw}
          className="absolute inset-0 pointer-events-auto cursor-crosshair"
        >
          {annotations.map((ann) => (
            <div
              key={ann.id}
              style={{
                left: `${ann.x * 100}%`,
                top: `${ann.y * 100}%`,
                width: `${ann.w * 100}%`,
                height: `${ann.h * 100}%`,
              }}
              className={`absolute ${
                ann.type === 'redact'
                  ? 'bg-slate-900'
                  : ann.type === 'blur'
                  ? 'backdrop-blur-md bg-white/30 border border-blue-400/80'
                  : 'border-2 border-rose-500 bg-rose-500/15'
              }`}
            />
          ))}
          {draftAnn && (
            <div
              style={{
                left: `${draftAnn.x * 100}%`,
                top: `${draftAnn.y * 100}%`,
                width: `${draftAnn.w * 100}%`,
                height: `${draftAnn.h * 100}%`,
              }}
              className={`absolute ${
                toolMode === 'redact'
                  ? 'bg-slate-900/85'
                  : toolMode === 'blur'
                  ? 'backdrop-blur-md bg-white/40 border border-dashed border-blue-500'
                  : 'border-2 border-dashed border-rose-500 bg-rose-500/15'
              }`}
            />
          )}
        </div>
      )}
    </div>
  );
};
