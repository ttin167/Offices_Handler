import React, { useMemo, useRef, useState } from 'react';
import { Link2, Plus, Trash2 } from 'lucide-react';

export interface CanvasSpecNode {
  id: string;
  title?: string;
  label?: string;
  type?: string;
  x: number;
  y: number;
  width: number;
  height: number;
  icon?: string;
}

export interface CanvasSpecEdge {
  source: string;
  target: string;
  label?: string;
  exit_port?: 'top' | 'bottom' | 'left' | 'right';
  entry_port?: 'top' | 'bottom' | 'left' | 'right';
}

export interface CanvasSpecDoc {
  canvas?: { width?: number; height?: number };
  nodes: CanvasSpecNode[];
  edges: CanvasSpecEdge[];
}

function getPortCoord(node: CanvasSpecNode, port: string = 'right'): { x: number; y: number } {
  const cx = node.x + node.width / 2;
  const cy = node.y + node.height / 2;
  if (port === 'top') return { x: cx, y: node.y };
  if (port === 'bottom') return { x: cx, y: node.y + node.height };
  if (port === 'left') return { x: node.x, y: cy };
  return { x: node.x + node.width, y: cy };
}

function nodeColors(type?: string): { fill: string; stroke: string; text: string } {
  switch (type) {
    case 'primary':
      return { fill: '#EFF6FF', stroke: '#2563EB', text: '#1E3A8A' };
    case 'decision':
      return { fill: '#FEF3C7', stroke: '#D97706', text: '#78350F' };
    case 'terminator':
      return { fill: '#ECFDF5', stroke: '#16A34A', text: '#14532D' };
    case 'actor':
      return { fill: '#F8FAFC', stroke: '#334155', text: '#0F172A' };
    case 'database':
      return { fill: '#F5F3FF', stroke: '#7C3AED', text: '#4C1D95' };
    default:
      return { fill: '#FFFFFF', stroke: '#475569', text: '#0F172A' };
  }
}

export function CanvasDiagramEditor({
  jsonCode,
  onChangeJson,
}: {
  jsonCode: string;
  onChangeJson: (nextJson: string) => void;
}) {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [dragging, setDragging] = useState<{
    id: string;
    startClientX: number;
    startClientY: number;
    origX: number;
    origY: number;
  } | null>(null);

  const [linkSource, setLinkSource] = useState('');
  const [linkTarget, setLinkTarget] = useState('');
  const [linkLabel, setLinkLabel] = useState('Tiếp theo');

  const spec = useMemo<CanvasSpecDoc>(() => {
    try {
      const parsed = JSON.parse(jsonCode) as Partial<CanvasSpecDoc>;
      return {
        canvas: {
          width: parsed.canvas?.width || 1200,
          height: parsed.canvas?.height || 640,
        },
        nodes: Array.isArray(parsed.nodes) ? parsed.nodes : [],
        edges: Array.isArray(parsed.edges) ? parsed.edges : [],
      };
    } catch {
      return { canvas: { width: 1200, height: 640 }, nodes: [], edges: [] };
    }
  }, [jsonCode]);

  const width = spec.canvas?.width || 1200;
  const height = spec.canvas?.height || 640;

  const commitSpec = (next: CanvasSpecDoc) => {
    onChangeJson(JSON.stringify(next, null, 2));
  };

  const handlePointerDownNode = (e: React.PointerEvent, node: CanvasSpecNode) => {
    e.stopPropagation();
    (e.currentTarget as Element).setPointerCapture(e.pointerId);
    setSelectedId(node.id);
    setDragging({
      id: node.id,
      startClientX: e.clientX,
      startClientY: e.clientY,
      origX: node.x,
      origY: node.y,
    });
  };

  const handlePointerMoveSvg = (e: React.PointerEvent<SVGSVGElement>) => {
    if (!dragging || !svgRef.current) return;
    const rect = svgRef.current.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const scaleX = width / rect.width;
    const scaleY = height / rect.height;
    const dx = (e.clientX - dragging.startClientX) * scaleX;
    const dy = (e.clientY - dragging.startClientY) * scaleY;
    const nextX = Math.max(10, Math.min(width - 80, Math.round((dragging.origX + dx) / 10) * 10));
    const nextY = Math.max(10, Math.min(height - 50, Math.round((dragging.origY + dy) / 10) * 10));

    const updatedNodes = spec.nodes.map((n) => (n.id === dragging.id ? { ...n, x: nextX, y: nextY } : n));
    commitSpec({ ...spec, nodes: updatedNodes });
  };

  const handlePointerUpSvg = () => {
    setDragging(null);
  };

  const handleAddNode = () => {
    const idx = spec.nodes.length + 1;
    const newId = `node_${idx}_${Date.now().toString().slice(-3)}`;
    const newNode: CanvasSpecNode = {
      id: newId,
      title: `Bước ${idx}`,
      type: 'standard',
      x: Math.min(width - 220, 80 + ((idx * 40) % 700)),
      y: Math.min(height - 100, 80 + ((idx * 30) % 400)),
      width: 180,
      height: 70,
    };
    commitSpec({ ...spec, nodes: [...spec.nodes, newNode] });
    setSelectedId(newId);
  };

  const handleAddEdge = () => {
    const src = linkSource || spec.nodes[0]?.id;
    const dst = linkTarget || spec.nodes[1]?.id;
    if (!src || !dst || src === dst) return;
    commitSpec({
      ...spec,
      edges: [
        ...spec.edges,
        {
          source: src,
          target: dst,
          label: linkLabel.trim() || undefined,
          exit_port: 'right',
          entry_port: 'left',
        },
      ],
    });
  };

  const handleDeleteSelected = () => {
    if (!selectedId) return;
    commitSpec({
      ...spec,
      nodes: spec.nodes.filter((n) => n.id !== selectedId),
      edges: spec.edges.filter((e) => e.source !== selectedId && e.target !== selectedId),
    });
    setSelectedId(null);
  };

  const selectedNode = spec.nodes.find((n) => n.id === selectedId) || null;
  const nodeMap = new Map(spec.nodes.map((n) => [n.id, n]));

  return (
    <div className="space-y-2.5 rounded-xl border border-slate-200 bg-slate-50/70 p-2.5 dark:border-slate-800 dark:bg-slate-900/60">
      <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={handleAddNode}
            className="inline-flex items-center gap-1 rounded-lg bg-indigo-600 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-indigo-700"
          >
            <Plus className="h-3 w-3" />
            <span>Thêm Node</span>
          </button>
          {selectedNode ? (
            <button
              type="button"
              onClick={handleDeleteSelected}
              className="inline-flex items-center gap-1 rounded-lg border border-red-200 bg-red-50 px-2.5 py-1 text-[11px] font-medium text-red-700 hover:bg-red-100"
            >
              <Trash2 className="h-3 w-3" />
              <span>Xóa Node</span>
            </button>
          ) : null}
        </div>
        <span className="text-[11px] text-slate-500">Kéo thả từng hộp Node để định vị tọa độ 2 chiều</span>
      </div>

      <div className="overflow-hidden rounded-lg border border-slate-200 bg-white dark:border-slate-700">
        <svg
          ref={svgRef}
          viewBox={`0 0 ${width} ${height}`}
          className="h-64 w-full select-none bg-[radial-gradient(#cbd5e1_1px,transparent_1px)] [background-size:16px_16px]"
          onPointerMove={handlePointerMoveSvg}
          onPointerUp={handlePointerUpSvg}
          onPointerLeave={handlePointerUpSvg}
        >
          <defs>
            <marker id="canvasArrow" markerWidth="10" markerHeight="7" refX="9" refY="3.5" orient="auto">
              <polygon points="0 0, 10 3.5, 0 7" fill="#475569" />
            </marker>
          </defs>

          {spec.edges.map((edge, idx) => {
            const sNode = nodeMap.get(edge.source);
            const tNode = nodeMap.get(edge.target);
            if (!sNode || !tNode) return null;
            const p1 = getPortCoord(sNode, edge.exit_port || 'right');
            const p2 = getPortCoord(tNode, edge.entry_port || 'left');
            const midX = (p1.x + p2.x) / 2;
            const pathD = `M ${p1.x} ${p1.y} L ${midX} ${p1.y} L ${midX} ${p2.y} L ${p2.x} ${p2.y}`;
            const lblX = midX;
            const lblY = (p1.y + p2.y) / 2;
            return (
              <g key={`${edge.source}-${edge.target}-${idx}`}>
                <path d={pathD} fill="none" stroke="#475569" strokeWidth="2.2" markerEnd="url(#canvasArrow)" />
                {edge.label ? (
                  <g transform={`translate(${lblX}, ${lblY})`}>
                    <rect x="-46" y="-12" width="92" height="22" rx="6" fill="#FFFFFF" stroke="#CBD5E1" />
                    <text
                      x="0"
                      y="3"
                      textAnchor="middle"
                      fontSize="12"
                      fill="#1E293B"
                      fontFamily="sans-serif"
                    >
                      {edge.label}
                    </text>
                  </g>
                ) : null}
              </g>
            );
          })}

          {spec.nodes.map((node) => {
            const c = nodeColors(node.type);
            const isSel = node.id === selectedId;
            const titleText = node.title || node.label || node.id;
            return (
              <g
                key={node.id}
                data-testid={`canvas-node-${node.id}`}
                transform={`translate(${node.x}, ${node.y})`}
                style={{ cursor: 'grab' }}
                onPointerDown={(e) => handlePointerDownNode(e, node)}
              >
                <rect
                  width={node.width}
                  height={node.height}
                  rx={node.type === 'decision' ? 4 : 10}
                  fill={c.fill}
                  stroke={isSel ? '#4F46E5' : c.stroke}
                  strokeWidth={isSel ? 3.5 : 2}
                />
                <text
                  x={node.width / 2}
                  y={node.height / 2 + 5}
                  textAnchor="middle"
                  fontSize="14"
                  fontWeight="600"
                  fill={c.text}
                  fontFamily="sans-serif"
                >
                  {titleText.length > 22 ? `${titleText.slice(0, 20)}…` : titleText}
                </text>
              </g>
            );
          })}
        </svg>
      </div>

      {selectedNode ? (
        <div className="grid grid-cols-1 gap-2 rounded-lg border border-indigo-200 bg-white p-2 text-xs sm:grid-cols-3 dark:border-indigo-900/50 dark:bg-slate-950">
          <div>
            <label className="mb-0.5 block text-[10px] text-slate-500">Nhãn Node</label>
            <input
              type="text"
              value={selectedNode.title || selectedNode.label || ''}
              onChange={(e) => {
                const next = spec.nodes.map((n) =>
                  n.id === selectedNode.id ? { ...n, title: e.target.value } : n
                );
                commitSpec({ ...spec, nodes: next });
              }}
              className="w-full rounded border border-slate-200 px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-900"
            />
          </div>
          <div>
            <label className="mb-0.5 block text-[10px] text-slate-500">Loại khối</label>
            <select
              value={selectedNode.type || 'standard'}
              onChange={(e) => {
                const next = spec.nodes.map((n) =>
                  n.id === selectedNode.id ? { ...n, type: e.target.value } : n
                );
                commitSpec({ ...spec, nodes: next });
              }}
              className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-900"
            >
              <option value="primary">Primary (Chính)</option>
              <option value="standard">Standard (Thường)</option>
              <option value="decision">Decision (Điều kiện)</option>
              <option value="actor">Actor (Tác nhân)</option>
              <option value="database">Database</option>
              <option value="terminator">Terminator (Kết thúc)</option>
            </select>
          </div>
          <div className="flex items-end text-[11px] font-mono text-slate-500">
            x:{selectedNode.x}, y:{selectedNode.y} ({selectedNode.width}×{selectedNode.height})
          </div>
        </div>
      ) : null}

      {spec.nodes.length >= 2 ? (
        <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
          <Link2 className="h-3.5 w-3.5 text-slate-400" />
          <select
            value={linkSource || spec.nodes[0]?.id || ''}
            onChange={(e) => setLinkSource(e.target.value)}
            className="rounded border border-slate-200 bg-white px-1.5 py-1 dark:border-slate-700 dark:bg-slate-900"
          >
            {spec.nodes.map((n) => (
              <option key={n.id} value={n.id}>
                {n.title || n.label || n.id}
              </option>
            ))}
          </select>
          <span>→</span>
          <select
            value={linkTarget || spec.nodes[1]?.id || ''}
            onChange={(e) => setLinkTarget(e.target.value)}
            className="rounded border border-slate-200 bg-white px-1.5 py-1 dark:border-slate-700 dark:bg-slate-900"
          >
            {spec.nodes.map((n) => (
              <option key={n.id} value={n.id}>
                {n.title || n.label || n.id}
              </option>
            ))}
          </select>
          <input
            type="text"
            value={linkLabel}
            onChange={(e) => setLinkLabel(e.target.value)}
            placeholder="Nhãn cạnh..."
            className="w-24 rounded border border-slate-200 px-1.5 py-1 dark:border-slate-700 dark:bg-slate-900"
          />
          <button
            type="button"
            onClick={handleAddEdge}
            className="rounded border border-indigo-200 bg-indigo-50 px-2 py-1 font-medium text-indigo-700 hover:bg-indigo-100"
          >
            Nối cạnh
          </button>
        </div>
      ) : null}
    </div>
  );
}
