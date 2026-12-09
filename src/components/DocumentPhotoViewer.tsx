import React, { useState, useRef, useEffect, useCallback } from 'react';
import {
  X,
  ZoomIn,
  ZoomOut,
  RotateCw,
  RotateCcw,
  FlipHorizontal,
  FlipVertical,
  Crop,
  Sliders,
  Square,
  EyeOff,
  Highlighter,
  Upload,
  Download,
  Undo2,
  Check,
  Image as ImageIcon,
  RotateCcw as ResetIcon,
} from 'lucide-react';

export interface SavedPhotoPayload {
  dataUrl: string;
  alt: string;
  width: number;
  height: number;
}

export interface DocumentPhotoViewerProps {
  isOpen: boolean;
  src: string;
  alt: string;
  caption?: string;
  preferredMime?: 'image/jpeg' | 'image/png';
  onSavePhoto?: (saved: SavedPhotoPayload) => void | Promise<void>;
  onClose: () => void;
}

interface AnnotationBox {
  type: 'redact' | 'blur' | 'highlight';
  x: number; // 0..1 normalized
  y: number;
  w: number;
  h: number;
}

interface EditorHistoryEntry {
  workingSrc: string;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
  brightness: number;
  contrast: number;
  saturation: number;
  grayscale: boolean;
  annotations: AnnotationBox[];
}

type ToolMode = 'view' | 'crop' | 'redact' | 'blur' | 'highlight';
type CropAspect = 'free' | '1:1' | '4:3' | '16:9';

export const DocumentPhotoViewer: React.FC<DocumentPhotoViewerProps> = ({
  isOpen,
  src,
  alt,
  caption,
  preferredMime = 'image/png',
  onSavePhoto,
  onClose,
}) => {
  const [workingSrc, setWorkingSrc] = useState<string>(src);
  const [editedAlt, setEditedAlt] = useState<string>(alt || 'Document Photo');
  const [rotation, setRotation] = useState<number>(0);
  const [flipH, setFlipH] = useState<boolean>(false);
  const [flipV, setFlipV] = useState<boolean>(false);
  const [brightness, setBrightness] = useState<number>(0);
  const [contrast, setContrast] = useState<number>(0);
  const [saturation, setSaturation] = useState<number>(0);
  const [grayscale, setGrayscale] = useState<boolean>(false);
  const [annotations, setAnnotations] = useState<AnnotationBox[]>([]);
  const [zoom, setZoom] = useState<number>(100);
  const [toolMode, setToolMode] = useState<ToolMode>('view');
  const [cropAspect, setCropAspect] = useState<CropAspect>('free');
  const [maxEdge, setMaxEdge] = useState<'original' | 1600 | 1200 | 800>('original');
  const [showAdjustPanel, setShowAdjustPanel] = useState<boolean>(true);
  const [isSaving, setIsSaving] = useState<boolean>(false);
  const [imageDims, setImageDims] = useState<{ w: number; h: number }>({ w: 0, h: 0 });

  // Interactive drag box (0..1 normalized relative to displayed canvas)
  const [draftBox, setDraftBox] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const [cropBox, setCropBox] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const dragStartRef = useRef<{ x: number; y: number } | null>(null);

  // Undo history inside editor
  const [undoStack, setUndoStack] = useState<EditorHistoryEntry[]>([]);

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const loadedImgRef = useRef<HTMLImageElement | null>(null);
  const replaceInputRef = useRef<HTMLInputElement>(null);

  // Reset state whenever opened with a new image
  useEffect(() => {
    if (!isOpen) return;
    setWorkingSrc(src);
    setEditedAlt(alt || 'Document Photo');
    setRotation(0);
    setFlipH(false);
    setFlipV(false);
    setBrightness(0);
    setContrast(0);
    setSaturation(0);
    setGrayscale(false);
    setAnnotations([]);
    setCropBox(null);
    setDraftBox(null);
    setZoom(100);
    setToolMode('view');
    setUndoStack([]);
  }, [isOpen, src, alt]);

  const pushUndoState = useCallback(() => {
    setUndoStack((prev) => [
      ...prev.slice(-14),
      {
        workingSrc,
        rotation,
        flipH,
        flipV,
        brightness,
        contrast,
        saturation,
        grayscale,
        annotations: annotations.map((a) => ({ ...a })),
      },
    ]);
  }, [workingSrc, rotation, flipH, flipV, brightness, contrast, saturation, grayscale, annotations]);

  const handleUndoPhotoEdit = useCallback(() => {
    setUndoStack((prev) => {
      if (prev.length === 0) return prev;
      const last = prev[prev.length - 1];
      setWorkingSrc(last.workingSrc);
      setRotation(last.rotation);
      setFlipH(last.flipH);
      setFlipV(last.flipV);
      setBrightness(last.brightness);
      setContrast(last.contrast);
      setSaturation(last.saturation);
      setGrayscale(last.grayscale);
      setAnnotations(last.annotations);
      setCropBox(null);
      return prev.slice(0, -1);
    });
  }, []);

  // Load current working image into HTMLImageElement
  const renderToCanvas = useCallback(
    (targetCanvas: HTMLCanvasElement, img: HTMLImageElement, includeUiOverlays: boolean, targetMaxEdge?: number) => {
      const rotNorm = ((rotation % 360) + 360) % 360;
      const swapAxes = rotNorm === 90 || rotNorm === 270;
      let outW = swapAxes ? img.naturalHeight : img.naturalWidth;
      let outH = swapAxes ? img.naturalWidth : img.naturalHeight;

      if (!outW || !outH) return;

      if (targetMaxEdge && Math.max(outW, outH) > targetMaxEdge) {
        const scale = targetMaxEdge / Math.max(outW, outH);
        outW = Math.max(1, Math.round(outW * scale));
        outH = Math.max(1, Math.round(outH * scale));
      }

      targetCanvas.width = outW;
      targetCanvas.height = outH;

      const ctx = targetCanvas.getContext('2d');
      if (!ctx) return;

      ctx.save();
      ctx.clearRect(0, 0, outW, outH);

      // Apply CSS-compatible color filters before drawing
      const bVal = 100 + brightness;
      const cVal = 100 + contrast;
      const sVal = grayscale ? 0 : 100 + saturation;
      ctx.filter = `brightness(${bVal}%) contrast(${cVal}%) saturate(${sVal}%)`;

      ctx.translate(outW / 2, outH / 2);
      ctx.rotate((rotNorm * Math.PI) / 180);
      ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);

      const drawW = swapAxes ? outH : outW;
      const drawH = swapAxes ? outW : outH;
      ctx.drawImage(img, -drawW / 2, -drawH / 2, drawW, drawH);
      ctx.restore();

      // Render permanent annotations / redactions / blur regions
      for (const ann of annotations) {
        const ax = Math.round(ann.x * outW);
        const ay = Math.round(ann.y * outH);
        const aw = Math.max(2, Math.round(ann.w * outW));
        const ah = Math.max(2, Math.round(ann.h * outH));

        if (ann.type === 'redact') {
          ctx.fillStyle = '#0f172a';
          ctx.fillRect(ax, ay, aw, ah);
        } else if (ann.type === 'highlight') {
          ctx.save();
          ctx.strokeStyle = '#ef4444';
          ctx.lineWidth = Math.max(3, Math.round(Math.min(outW, outH) * 0.006));
          ctx.strokeRect(ax, ay, aw, ah);
          ctx.fillStyle = 'rgba(250, 204, 21, 0.16)';
          ctx.fillRect(ax, ay, aw, ah);
          ctx.restore();
        } else if (ann.type === 'blur') {
          // Pixelate block safely without needing cross-origin filter fallback
          const pixelSize = Math.max(8, Math.round(Math.min(aw, ah) / 6));
          const tempCanvas = document.createElement('canvas');
          const smallW = Math.max(1, Math.floor(aw / pixelSize));
          const smallH = Math.max(1, Math.floor(ah / pixelSize));
          tempCanvas.width = smallW;
          tempCanvas.height = smallH;
          const tctx = tempCanvas.getContext('2d');
          if (tctx) {
            tctx.imageSmoothingEnabled = false;
            tctx.drawImage(targetCanvas, ax, ay, aw, ah, 0, 0, smallW, smallH);
            ctx.save();
            ctx.imageSmoothingEnabled = false;
            ctx.drawImage(tempCanvas, 0, 0, smallW, smallH, ax, ay, aw, ah);
            ctx.restore();
          }
        }
      }

      // Interactive Crop / Draft selection overlay (preview canvas only)
      if (includeUiOverlays) {
        const activeBox = draftBox || cropBox;
        if (activeBox && activeBox.w > 0.005 && activeBox.h > 0.005) {
          const bx = activeBox.x * outW;
          const by = activeBox.y * outH;
          const bw = activeBox.w * outW;
          const bh = activeBox.h * outH;

          if (toolMode === 'crop' || cropBox) {
            ctx.save();
            ctx.fillStyle = 'rgba(2, 6, 23, 0.58)';
            ctx.beginPath();
            ctx.rect(0, 0, outW, outH);
            ctx.rect(bx, by, bw, bh);
            ctx.fill('evenodd');

            ctx.strokeStyle = '#38bdf8';
            ctx.lineWidth = Math.max(2, Math.round(Math.min(outW, outH) * 0.004));
            ctx.strokeRect(bx, by, bw, bh);

            // Rule of thirds guide lines
            ctx.strokeStyle = 'rgba(255, 255, 255, 0.45)';
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.moveTo(bx + bw / 3, by);
            ctx.lineTo(bx + bw / 3, by + bh);
            ctx.moveTo(bx + (bw * 2) / 3, by);
            ctx.lineTo(bx + (bw * 2) / 3, by + bh);
            ctx.moveTo(bx, by + bh / 3);
            ctx.lineTo(bx + bw, by + bh / 3);
            ctx.moveTo(bx, by + (bh * 2) / 3);
            ctx.lineTo(bx + bw, by + (bh * 2) / 3);
            ctx.stroke();
            ctx.restore();
          } else {
            ctx.save();
            ctx.setLineDash([6, 4]);
            ctx.strokeStyle = toolMode === 'redact' ? '#f87171' : toolMode === 'blur' ? '#38bdf8' : '#facc15';
            ctx.lineWidth = Math.max(2, Math.round(Math.min(outW, outH) * 0.004));
            ctx.strokeRect(bx, by, bw, bh);
            ctx.restore();
          }
        }
      }
    },
    [rotation, flipH, flipV, brightness, contrast, saturation, grayscale, annotations, draftBox, cropBox, toolMode]
  );

  useEffect(() => {
    if (!isOpen || !workingSrc) return;
    const img = new Image();
    if (!workingSrc.startsWith('data:') && !workingSrc.startsWith('blob:')) {
      img.crossOrigin = 'anonymous';
    }
    img.onload = () => {
      loadedImgRef.current = img;
      const rotNorm = ((rotation % 360) + 360) % 360;
      const swapAxes = rotNorm === 90 || rotNorm === 270;
      setImageDims({
        w: swapAxes ? img.naturalHeight : img.naturalWidth,
        h: swapAxes ? img.naturalWidth : img.naturalHeight,
      });
      if (canvasRef.current) {
        renderToCanvas(canvasRef.current, img, true, 1800);
      }
    };
    img.src = workingSrc;
  }, [isOpen, workingSrc, rotation, renderToCanvas]);

  useEffect(() => {
    if (!isOpen || !loadedImgRef.current || !canvasRef.current) return;
    renderToCanvas(canvasRef.current, loadedImgRef.current, true, 1800);
  }, [isOpen, renderToCanvas]);

  // Keyboard shortcuts: Escape closes, Ctrl+Z undoes photo edit
  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        handleUndoPhotoEdit();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, onClose, handleUndoPhotoEdit]);

  if (!isOpen) return null;

  const getNormalizedCoords = (e: React.PointerEvent<HTMLCanvasElement>): { x: number; y: number } => {
    const canvas = canvasRef.current;
    if (!canvas) return { x: 0, y: 0 };
    const rect = canvas.getBoundingClientRect();
    const x = Math.min(1, Math.max(0, (e.clientX - rect.left) / Math.max(1, rect.width)));
    const y = Math.min(1, Math.max(0, (e.clientY - rect.top) / Math.max(1, rect.height)));
    return { x, y };
  };

  const handleCanvasPointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (toolMode === 'view') return;
    e.currentTarget.setPointerCapture(e.pointerId);
    const pt = getNormalizedCoords(e);
    dragStartRef.current = pt;
    setDraftBox({ x: pt.x, y: pt.y, w: 0, h: 0 });
    if (toolMode === 'crop') setCropBox(null);
  };

  const handleCanvasPointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!dragStartRef.current || toolMode === 'view') return;
    const pt = getNormalizedCoords(e);
    const start = dragStartRef.current;

    let x = Math.min(start.x, pt.x);
    let y = Math.min(start.y, pt.y);
    let w = Math.abs(pt.x - start.x);
    let h = Math.abs(pt.y - start.y);

    // Enforce aspect ratio during crop if selected
    if (toolMode === 'crop' && cropAspect !== 'free' && imageDims.w > 0 && imageDims.h > 0) {
      const targetRatio = cropAspect === '1:1' ? 1 : cropAspect === '4:3' ? 4 / 3 : 16 / 9;
      const imgAspect = imageDims.w / imageDims.h;
      const normRatio = targetRatio / imgAspect;
      h = w / normRatio;
      if (y + h > 1) {
        h = 1 - y;
        w = h * normRatio;
      }
      if (pt.x < start.x) x = Math.max(0, start.x - w);
      if (pt.y < start.y) y = Math.max(0, start.y - h);
    }

    setDraftBox({ x, y, w, h });
  };

  const handleCanvasPointerUp = () => {
    if (!dragStartRef.current || !draftBox) {
      dragStartRef.current = null;
      return;
    }
    dragStartRef.current = null;

    if (draftBox.w > 0.015 && draftBox.h > 0.015) {
      if (toolMode === 'crop') {
        setCropBox(draftBox);
      } else if (toolMode === 'redact' || toolMode === 'blur' || toolMode === 'highlight') {
        pushUndoState();
        setAnnotations((prev) => [...prev, { type: toolMode, ...draftBox }]);
      }
    }
    setDraftBox(null);
  };

  const handleApplyCrop = () => {
    if (!cropBox || !loadedImgRef.current) return;
    pushUndoState();

    // Bake current transforms + crop into a crisp offscreen canvas
    const fullCanvas = document.createElement('canvas');
    renderToCanvas(fullCanvas, loadedImgRef.current, false);

    const sx = Math.round(cropBox.x * fullCanvas.width);
    const sy = Math.round(cropBox.y * fullCanvas.height);
    const sw = Math.max(8, Math.round(cropBox.w * fullCanvas.width));
    const sh = Math.max(8, Math.round(cropBox.h * fullCanvas.height));

    const cropCanvas = document.createElement('canvas');
    cropCanvas.width = sw;
    cropCanvas.height = sh;
    const cctx = cropCanvas.getContext('2d');
    if (cctx) {
      cctx.drawImage(fullCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
      const nextUrl = cropCanvas.toDataURL('image/png');
      setWorkingSrc(nextUrl);
      setRotation(0);
      setFlipH(false);
      setFlipV(false);
      setBrightness(0);
      setContrast(0);
      setSaturation(0);
      setGrayscale(false);
      setAnnotations([]);
    }
    setCropBox(null);
    setToolMode('view');
  };

  const handleReplacePhotoFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        pushUndoState();
        setWorkingSrc(reader.result);
        setRotation(0);
        setFlipH(false);
        setFlipV(false);
        setBrightness(0);
        setContrast(0);
        setSaturation(0);
        setGrayscale(false);
        setAnnotations([]);
        setCropBox(null);
        setToolMode('view');
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const buildFinalDataUrl = (): { dataUrl: string; width: number; height: number } | null => {
    if (!loadedImgRef.current) return null;
    const exportCanvas = document.createElement('canvas');
    const edgeCap = maxEdge === 'original' ? undefined : maxEdge;
    renderToCanvas(exportCanvas, loadedImgRef.current, false, edgeCap);

    // If user still had an unapplied crop box active, apply it automatically on save
    if (cropBox && cropBox.w > 0.02 && cropBox.h > 0.02) {
      const sx = Math.round(cropBox.x * exportCanvas.width);
      const sy = Math.round(cropBox.y * exportCanvas.height);
      const sw = Math.max(8, Math.round(cropBox.w * exportCanvas.width));
      const sh = Math.max(8, Math.round(cropBox.h * exportCanvas.height));
      const cCanvas = document.createElement('canvas');
      cCanvas.width = sw;
      cCanvas.height = sh;
      const cctx = cCanvas.getContext('2d');
      if (cctx) {
        cctx.drawImage(exportCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
        return {
          dataUrl: cCanvas.toDataURL(preferredMime, preferredMime === 'image/jpeg' ? 0.92 : undefined),
          width: sw,
          height: sh,
        };
      }
    }

    return {
      dataUrl: exportCanvas.toDataURL(preferredMime, preferredMime === 'image/jpeg' ? 0.92 : undefined),
      width: exportCanvas.width,
      height: exportCanvas.height,
    };
  };

  const handleSaveToDocument = async () => {
    if (!onSavePhoto) {
      onClose();
      return;
    }
    const result = buildFinalDataUrl();
    if (!result) return;
    setIsSaving(true);
    try {
      await onSavePhoto({
        dataUrl: result.dataUrl,
        alt: editedAlt.trim() || alt || 'Document Photo',
        width: result.width,
        height: result.height,
      });
      onClose();
    } finally {
      setIsSaving(false);
    }
  };

  const handleDownloadEdited = () => {
    const result = buildFinalDataUrl();
    const url = result ? result.dataUrl : workingSrc;
    const a = document.createElement('a');
    a.href = url;
    const ext = preferredMime === 'image/jpeg' ? 'jpg' : 'png';
    a.download = `${(editedAlt || 'document_photo').replace(/[^a-zA-Z0-9_-]/g, '_')}.${ext}`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  };

  const handleResetAll = () => {
    pushUndoState();
    setWorkingSrc(src);
    setEditedAlt(alt || 'Document Photo');
    setRotation(0);
    setFlipH(false);
    setFlipV(false);
    setBrightness(0);
    setContrast(0);
    setSaturation(0);
    setGrayscale(false);
    setAnnotations([]);
    setCropBox(null);
    setToolMode('view');
    setZoom(100);
  };

  const hasChanges =
    workingSrc !== src ||
    editedAlt !== (alt || 'Document Photo') ||
    rotation !== 0 ||
    flipH ||
    flipV ||
    brightness !== 0 ||
    contrast !== 0 ||
    saturation !== 0 ||
    grayscale ||
    annotations.length > 0 ||
    Boolean(cropBox);

  return (
    <div
      className="fixed inset-0 z-[10000] bg-slate-950/90 backdrop-blur-xs flex flex-col animate-in fade-in duration-150"
      onClick={onClose}
    >
      {/* Top Studio Toolbar */}
      <div
        className="px-4 py-2.5 bg-slate-900 border-b border-slate-800 flex flex-wrap items-center justify-between gap-2 text-white shrink-0"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center gap-2 min-w-0">
          <ImageIcon className="w-4 h-4 text-blue-400 shrink-0" />
          <input
            type="text"
            value={editedAlt}
            onChange={(e) => setEditedAlt(e.target.value)}
            placeholder="Photo caption / alt text"
            className="bg-slate-800 border border-slate-700 rounded px-2.5 py-1 text-xs font-medium text-white w-48 sm:w-64 outline-none focus:border-blue-500"
            title="Edit photo caption or description"
          />
          {imageDims.w > 0 && (
            <span className="text-[11px] font-mono tabular-nums text-slate-400 hidden sm:inline">
              {imageDims.w}×{imageDims.h}px
            </span>
          )}
          {caption && <span className="text-xs text-slate-400 truncate hidden md:inline">{caption}</span>}
        </div>

        {/* Transform & Tool Strip */}
        <div className="flex items-center gap-1 flex-wrap">
          <button
            type="button"
            onClick={() => {
              pushUndoState();
              setRotation((r) => (r + 270) % 360);
            }}
            className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded transition"
            title="Rotate Left 90°"
          >
            <RotateCcw className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => {
              pushUndoState();
              setRotation((r) => (r + 90) % 360);
            }}
            className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded transition"
            title="Rotate Right 90°"
          >
            <RotateCw className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => {
              pushUndoState();
              setFlipH((f) => !f);
            }}
            className={`p-1.5 rounded transition ${flipH ? 'bg-blue-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'}`}
            title="Flip Horizontal"
          >
            <FlipHorizontal className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => {
              pushUndoState();
              setFlipV((f) => !f);
            }}
            className={`p-1.5 rounded transition ${flipV ? 'bg-blue-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'}`}
            title="Flip Vertical"
          >
            <FlipVertical className="w-3.5 h-3.5" />
          </button>

          <div className="w-px h-5 bg-slate-700 mx-1" />

          <button
            type="button"
            onClick={() => setToolMode((m) => (m === 'crop' ? 'view' : 'crop'))}
            className={`px-2 py-1.5 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap ${
              toolMode === 'crop' ? 'bg-blue-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'
            }`}
            title="Drag on photo to crop"
          >
            <Crop className="w-3.5 h-3.5" />
            <span>Crop</span>
          </button>

          <button
            type="button"
            onClick={() => setToolMode((m) => (m === 'redact' ? 'view' : 'redact'))}
            className={`px-2 py-1.5 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap ${
              toolMode === 'redact' ? 'bg-rose-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'
            }`}
            title="Draw black privacy redaction box"
          >
            <Square className="w-3.5 h-3.5 fill-current" />
            <span>Redact</span>
          </button>

          <button
            type="button"
            onClick={() => setToolMode((m) => (m === 'blur' ? 'view' : 'blur'))}
            className={`px-2 py-1.5 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap ${
              toolMode === 'blur' ? 'bg-sky-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'
            }`}
            title="Draw pixelated blur region"
          >
            <EyeOff className="w-3.5 h-3.5" />
            <span>Blur</span>
          </button>

          <button
            type="button"
            onClick={() => setToolMode((m) => (m === 'highlight' ? 'view' : 'highlight'))}
            className={`px-2 py-1.5 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap ${
              toolMode === 'highlight' ? 'bg-amber-600 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'
            }`}
            title="Draw inspection highlight callout box"
          >
            <Highlighter className="w-3.5 h-3.5" />
            <span>Callout</span>
          </button>

          <button
            type="button"
            onClick={() => setShowAdjustPanel((s) => !s)}
            className={`px-2 py-1.5 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap ${
              showAdjustPanel ? 'bg-slate-700 text-white' : 'bg-slate-800 hover:bg-slate-700 text-slate-200'
            }`}
            title="Toggle color & resize controls"
          >
            <Sliders className="w-3.5 h-3.5" />
            <span className="hidden md:inline">Adjust</span>
          </button>

          <div className="w-px h-5 bg-slate-700 mx-1" />

          <button
            type="button"
            onClick={() => replaceInputRef.current?.click()}
            className="px-2 py-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded text-xs font-medium flex items-center gap-1 transition whitespace-nowrap"
            title="Replace with another image file"
          >
            <Upload className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Replace</span>
          </button>
          <input
            ref={replaceInputRef}
            type="file"
            accept="image/*"
            onChange={handleReplacePhotoFile}
            className="hidden"
          />

          <button
            type="button"
            onClick={handleUndoPhotoEdit}
            disabled={undoStack.length === 0}
            className="p-1.5 bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-slate-200 rounded transition"
            title="Undo photo edit (Ctrl+Z)"
          >
            <Undo2 className="w-3.5 h-3.5" />
          </button>

          <button
            type="button"
            onClick={handleDownloadEdited}
            className="p-1.5 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded transition"
            title="Download edited image"
          >
            <Download className="w-3.5 h-3.5" />
          </button>

          {onSavePhoto && (
            <button
              type="button"
              onClick={handleSaveToDocument}
              disabled={isSaving}
              className="px-3 py-1.5 bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white rounded text-xs font-semibold flex items-center gap-1.5 transition whitespace-nowrap ml-1"
            >
              <Check className="w-3.5 h-3.5" />
              <span>{isSaving ? 'Saving...' : 'Save to Document'}</span>
            </button>
          )}

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 bg-slate-800 hover:bg-rose-600 text-slate-300 hover:text-white rounded transition ml-1"
            title="Close (Esc)"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Contextual Crop Action Sub-bar */}
      {(toolMode === 'crop' || cropBox) && (
        <div
          className="px-4 py-1.5 bg-slate-800/95 border-b border-slate-700 flex items-center justify-center gap-3 text-xs text-slate-200 shrink-0"
          onClick={(e) => e.stopPropagation()}
        >
          <span className="text-slate-400">Drag across the image to select crop area</span>
          <div className="flex items-center gap-1 bg-slate-900 p-0.5 rounded">
            {(['free', '1:1', '4:3', '16:9'] as CropAspect[]).map((asp) => (
              <button
                key={asp}
                type="button"
                onClick={() => setCropAspect(asp)}
                className={`px-2 py-0.5 rounded text-[11px] font-medium transition ${
                  cropAspect === asp ? 'bg-blue-600 text-white' : 'text-slate-400 hover:text-white'
                }`}
              >
                {asp === 'free' ? 'Free' : asp}
              </button>
            ))}
          </div>
          {cropBox && (
            <>
              <button
                type="button"
                onClick={handleApplyCrop}
                className="px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded font-medium flex items-center gap-1"
              >
                <Check className="w-3 h-3" />
                <span>Apply Crop</span>
              </button>
              <button
                type="button"
                onClick={() => setCropBox(null)}
                className="px-2 py-1 bg-slate-700 hover:bg-slate-600 text-slate-200 rounded"
              >
                Clear
              </button>
            </>
          )}
        </div>
      )}

      {/* Main Editor Body: Canvas + Optional Adjustments Side Panel */}
      <div className="flex-1 flex min-h-0 overflow-hidden" onClick={(e) => e.stopPropagation()}>
        {/* Interactive Canvas Stage */}
        <div className="flex-1 flex items-center justify-center p-4 sm:p-6 overflow-auto relative bg-[#0b1120]">
          <canvas
            ref={canvasRef}
            onPointerDown={handleCanvasPointerDown}
            onPointerMove={handleCanvasPointerMove}
            onPointerUp={handleCanvasPointerUp}
            style={{
              transform: `scale(${zoom / 100})`,
              transformOrigin: 'center center',
            }}
            className={`max-h-[76vh] max-w-full rounded shadow-2xl border border-slate-700/70 bg-white transition-transform duration-100 select-none touch-none ${
              toolMode === 'view' ? 'cursor-default' : 'cursor-crosshair'
            }`}
          />
        </div>

        {/* Right Adjustments Sidebar */}
        {showAdjustPanel && (
          <aside className="w-64 bg-slate-900 border-l border-slate-800 p-4 flex flex-col gap-4 text-xs text-slate-200 overflow-y-auto shrink-0">
            <div className="flex items-center justify-between">
              <span className="font-semibold text-white text-xs">Image Adjustments</span>
              {hasChanges && (
                <button
                  type="button"
                  onClick={handleResetAll}
                  className="text-[11px] text-blue-400 hover:text-blue-300 flex items-center gap-1"
                >
                  <ResetIcon className="w-3 h-3" />
                  <span>Reset</span>
                </button>
              )}
            </div>

            <label className="space-y-1">
              <div className="flex justify-between text-[11px] text-slate-400">
                <span>Brightness</span>
                <span className="font-mono tabular-nums text-slate-200">{brightness > 0 ? `+${brightness}` : brightness}%</span>
              </div>
              <input
                type="range"
                min={-50}
                max={50}
                value={brightness}
                onChange={(e) => setBrightness(Number(e.target.value))}
                className="w-full accent-blue-500"
              />
            </label>

            <label className="space-y-1">
              <div className="flex justify-between text-[11px] text-slate-400">
                <span>Contrast</span>
                <span className="font-mono tabular-nums text-slate-200">{contrast > 0 ? `+${contrast}` : contrast}%</span>
              </div>
              <input
                type="range"
                min={-50}
                max={50}
                value={contrast}
                onChange={(e) => setContrast(Number(e.target.value))}
                className="w-full accent-blue-500"
              />
            </label>

            <label className="space-y-1">
              <div className="flex justify-between text-[11px] text-slate-400">
                <span>Saturation</span>
                <span className="font-mono tabular-nums text-slate-200">{saturation > 0 ? `+${saturation}` : saturation}%</span>
              </div>
              <input
                type="range"
                min={-100}
                max={100}
                value={saturation}
                disabled={grayscale}
                onChange={(e) => setSaturation(Number(e.target.value))}
                className="w-full accent-blue-500 disabled:opacity-40"
              />
            </label>

            <label className="flex items-center justify-between py-1.5 border-y border-slate-800 cursor-pointer">
              <span className="text-slate-300 font-medium">Grayscale (B&amp;W)</span>
              <input
                type="checkbox"
                checked={grayscale}
                onChange={(e) => {
                  pushUndoState();
                  setGrayscale(e.target.checked);
                }}
                className="accent-blue-500 w-4 h-4"
              />
            </label>

            <div className="space-y-1.5">
              <span className="text-[11px] text-slate-400 block">Export Resolution</span>
              <select
                value={maxEdge}
                onChange={(e) => {
                  const v = e.target.value;
                  setMaxEdge(v === 'original' ? 'original' : (Number(v) as 1600 | 1200 | 800));
                }}
                className="w-full bg-slate-800 border border-slate-700 rounded px-2 py-1.5 text-xs text-slate-200 outline-none focus:border-blue-500"
              >
                <option value="original">Original resolution</option>
                <option value={1600}>Max 1600px (High)</option>
                <option value={1200}>Max 1200px (Document)</option>
                <option value={800}>Max 800px (Compact)</option>
              </select>
            </div>

            {annotations.length > 0 && (
              <div className="pt-2 border-t border-slate-800 flex items-center justify-between text-[11px]">
                <span className="text-slate-400">{annotations.length} markups applied</span>
                <button
                  type="button"
                  onClick={() => {
                    pushUndoState();
                    setAnnotations([]);
                  }}
                  className="text-rose-400 hover:text-rose-300"
                >
                  Clear markups
                </button>
              </div>
            )}
          </aside>
        )}
      </div>

      {/* Bottom View Zoom Bar */}
      <div
        className="py-2 px-4 bg-slate-900 border-t border-slate-800 flex items-center justify-between text-xs text-slate-300 shrink-0"
        onClick={(e) => e.stopPropagation()}
      >
        <span className="text-[11px] text-slate-400">
          {toolMode === 'view'
            ? 'Select Crop, Redact, Blur, or Callout above to edit on canvas'
            : `Active tool: ${toolMode} — drag over the photograph`}
        </span>

        <div className="flex items-center gap-1.5 bg-slate-800 rounded px-1.5 py-0.5">
          <button
            type="button"
            onClick={() => setZoom((z) => Math.max(40, z - 20))}
            className="p-1 hover:text-white rounded"
            title="Zoom out"
          >
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="font-mono tabular-nums text-[11px] px-1">{zoom}%</span>
          <button
            type="button"
            onClick={() => setZoom((z) => Math.min(240, z + 20))}
            className="p-1 hover:text-white rounded"
            title="Zoom in"
          >
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setZoom(100)}
            className="text-[11px] text-blue-400 hover:text-blue-300 ml-1 px-1"
          >
            100%
          </button>
        </div>
      </div>
    </div>
  );
};
