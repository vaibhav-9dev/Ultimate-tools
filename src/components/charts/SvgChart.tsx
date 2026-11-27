import React, { useState } from 'react';
import type { ChartType } from '../../types/office';

export interface ChartSeries {
  name: string;
  values: number[];
  color: string;
}

interface SvgChartProps {
  type: ChartType;
  title: string;
  labels: string[];
  series: ChartSeries[];
  width?: number;
  height?: number;
  showLegend?: boolean;
  showGrid?: boolean;
}

const DEFAULT_PALETTE = ['#0f6cbd', '#0d9488', '#d97706', '#6366f1', '#dc2626', '#0284c7'];

export const SvgChart: React.FC<SvgChartProps> = ({
  type,
  title,
  labels,
  series,
  width = 460,
  height = 270,
  showLegend = true,
  showGrid = true,
}) => {
  const [hoverInfo, setHoverInfo] = useState<string | null>(null);

  const safeLabels = labels.length ? labels : ['A', 'B', 'C', 'D'];
  const safeSeries = series.length
    ? series.map((s, i) => ({ ...s, color: s.color || DEFAULT_PALETTE[i % DEFAULT_PALETTE.length] }))
    : [{ name: 'Series 1', values: [12, 24, 18, 32], color: DEFAULT_PALETTE[0] }];

  const padL = 52;
  const padR = 20;
  const padT = 38;
  const padB = showLegend ? 54 : 34;
  const plotW = Math.max(120, width - padL - padR);
  const plotH = Math.max(100, height - padT - padB);

  const allValues = safeSeries.flatMap((s) => s.values);
  const rawMax = Math.max(1, ...allValues, 0);
  const rawMin = Math.min(0, ...allValues);
  const span = rawMax - rawMin || 1;
  const valToY = (v: number) => padT + plotH - ((v - rawMin) / span) * plotH;

  return (
    <div className="relative select-none w-full h-full flex flex-col">
      <svg
        viewBox={`0 0 ${width} ${height}`}
        className="w-full h-full overflow-visible text-slate-700 dark:text-slate-200"
      >
        <text
          x={width / 2}
          y={20}
          textAnchor="middle"
          className="fill-slate-900 dark:fill-slate-100 text-[13px] font-semibold"
        >
          {title}
        </text>

        {(type === 'pie' || type === 'doughnut') && (() => {
          const vals = safeSeries[0].values.map((v) => Math.max(0, v));
          const total = vals.reduce((a, b) => a + b, 0) || 1;
          const cx = width * 0.4;
          const cy = padT + plotH / 2;
          const r = Math.min(plotW, plotH) * 0.42;
          let angle = -Math.PI / 2;

          return (
            <g>
              {vals.map((v, i) => {
                const slice = (v / total) * Math.PI * 2;
                const x1 = cx + r * Math.cos(angle);
                const y1 = cy + r * Math.sin(angle);
                const x2 = cx + r * Math.cos(angle + slice);
                const y2 = cy + r * Math.sin(angle + slice);
                const largeArc = slice > Math.PI ? 1 : 0;
                const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
                const color = DEFAULT_PALETTE[i % DEFAULT_PALETTE.length];
                angle += slice;
                return (
                  <path
                    key={i}
                    d={d}
                    fill={color}
                    stroke="#ffffff"
                    strokeWidth={1.5}
                    onMouseEnter={() => setHoverInfo(`${safeLabels[i] || `Item ${i + 1}`}: ${v.toLocaleString()} (${((v / total) * 100).toFixed(1)}%)`)}
                    onMouseLeave={() => setHoverInfo(null)}
                    className="cursor-pointer transition-opacity hover:opacity-85"
                  />
                );
              })}
              {type === 'doughnut' && (
                <circle cx={cx} cy={cy} r={r * 0.52} className="fill-white dark:fill-slate-900" />
              )}
              {safeLabels.map((lbl, i) => (
                <g key={i} transform={`translate(${width * 0.72}, ${padT + 14 + i * 18})`}>
                  <rect width={10} height={10} rx={2} fill={DEFAULT_PALETTE[i % DEFAULT_PALETTE.length]} />
                  <text x={16} y={9} className="fill-slate-600 dark:fill-slate-300 text-[10px]">
                    {lbl.slice(0, 14)}
                  </text>
                </g>
              ))}
            </g>
          );
        })()}

        {type === 'radar' && (() => {
          const cx = width / 2;
          const cy = padT + plotH / 2;
          const r = Math.min(plotW, plotH) * 0.4;
          const count = Math.max(3, safeLabels.length);
          const rings = [0.25, 0.5, 0.75, 1];
          return (
            <g>
              {rings.map((k, idx) => {
                const pts = Array.from({ length: count }, (_, i) => {
                  const a = (i / count) * Math.PI * 2 - Math.PI / 2;
                  return `${cx + r * k * Math.cos(a)},${cy + r * k * Math.sin(a)}`;
                }).join(' ');
                return <polygon key={idx} points={pts} fill="none" stroke="currentColor" strokeOpacity={0.18} />;
              })}
              {safeLabels.map((lbl, i) => {
                const a = (i / count) * Math.PI * 2 - Math.PI / 2;
                const lx = cx + (r + 16) * Math.cos(a);
                const ly = cy + (r + 16) * Math.sin(a);
                return (
                  <g key={i}>
                    <line x1={cx} y1={cy} x2={cx + r * Math.cos(a)} y2={cy + r * Math.sin(a)} stroke="currentColor" strokeOpacity={0.15} />
                    <text x={lx} y={ly} textAnchor="middle" className="fill-slate-500 text-[10px]">{lbl.slice(0, 10)}</text>
                  </g>
                );
              })}
              {safeSeries.map((s, sIdx) => {
                const pts = Array.from({ length: count }, (_, i) => {
                  const a = (i / count) * Math.PI * 2 - Math.PI / 2;
                  const norm = Math.max(0, (s.values[i] ?? 0) / (rawMax || 1));
                  return `${cx + r * norm * Math.cos(a)},${cy + r * norm * Math.sin(a)}`;
                }).join(' ');
                return (
                  <polygon key={sIdx} points={pts} fill={s.color} fillOpacity={0.22} stroke={s.color} strokeWidth={2} />
                );
              })}
            </g>
          );
        })()}

        {type === 'bar' && (() => {
          const rowH = plotH / safeLabels.length;
          const barH = Math.max(6, (rowH * 0.72) / safeSeries.length);
          return (
            <g>
              {showGrid &&
                [0, 0.25, 0.5, 0.75, 1].map((t, i) => {
                  const gx = padL + t * plotW;
                  const gv = rawMin + t * span;
                  return (
                    <g key={i}>
                      <line x1={gx} y1={padT} x2={gx} y2={padT + plotH} stroke="currentColor" strokeOpacity={0.12} />
                      <text x={gx} y={padT + plotH + 14} textAnchor="middle" className="fill-slate-400 text-[9px] tabular-nums">
                        {Math.round(gv)}
                      </text>
                    </g>
                  );
                })}
              {safeLabels.map((lbl, i) => (
                <g key={i}>
                  <text x={padL - 6} y={padT + i * rowH + rowH / 2 + 3} textAnchor="end" className="fill-slate-500 text-[10px]">
                    {lbl.slice(0, 8)}
                  </text>
                  {safeSeries.map((s, sIdx) => {
                    const val = s.values[i] ?? 0;
                    const bw = Math.max(2, ((val - rawMin) / span) * plotW);
                    return (
                      <rect
                        key={sIdx}
                        x={padL}
                        y={padT + i * rowH + rowH * 0.14 + sIdx * barH}
                        width={bw}
                        height={barH - 1}
                        rx={2}
                        fill={s.color}
                        onMouseEnter={() => setHoverInfo(`${lbl} · ${s.name}: ${val.toLocaleString()}`)}
                        onMouseLeave={() => setHoverInfo(null)}
                      />
                    );
                  })}
                </g>
              ))}
            </g>
          );
        })()}

        {type !== 'pie' && type !== 'doughnut' && type !== 'radar' && type !== 'bar' && (() => {
          const ticks = [0, 0.25, 0.5, 0.75, 1];
          const groupW = plotW / safeLabels.length;
          const barW = Math.max(6, Math.min(28, (groupW * 0.7) / safeSeries.length));
          const zeroY = valToY(0);

          // Waterfall cumulative tracking
          let running = 0;
          const waterfallRects =
            type === 'waterfall'
              ? safeSeries[0].values.map((v, i) => {
                  const prev = running;
                  running += v;
                  const yTop = valToY(Math.max(prev, running));
                  const yBot = valToY(Math.min(prev, running));
                  return { yTop, h: Math.max(3, yBot - yTop), val: v, positive: v >= 0, i };
                })
              : [];

          return (
            <g>
              {showGrid &&
                ticks.map((t, idx) => {
                  const gy = padT + plotH - t * plotH;
                  const gv = rawMin + t * span;
                  return (
                    <g key={idx}>
                      <line x1={padL} y1={gy} x2={padL + plotW} y2={gy} stroke="currentColor" strokeOpacity={0.12} />
                      <text x={padL - 6} y={gy + 3} textAnchor="end" className="fill-slate-400 text-[9px] tabular-nums">
                        {Math.abs(gv) >= 1000 ? `${(gv / 1000).toFixed(1)}k` : Math.round(gv)}
                      </text>
                    </g>
                  );
                })}
              <line x1={padL} y1={zeroY} x2={padL + plotW} y2={zeroY} stroke="currentColor" strokeOpacity={0.28} />

              {safeLabels.map((lbl, i) => (
                <text
                  key={i}
                  x={padL + i * groupW + groupW / 2}
                  y={padT + plotH + 15}
                  textAnchor="middle"
                  className="fill-slate-500 text-[10px]"
                >
                  {lbl.slice(0, 9)}
                </text>
              ))}

              {type === 'waterfall' &&
                waterfallRects.map((item) => (
                  <rect
                    key={item.i}
                    x={padL + item.i * groupW + groupW * 0.2}
                    y={item.yTop}
                    width={groupW * 0.6}
                    height={item.h}
                    rx={2}
                    fill={item.positive ? '#16a34a' : '#dc2626'}
                    onMouseEnter={() => setHoverInfo(`${safeLabels[item.i]}: ${item.val >= 0 ? '+' : ''}${item.val.toLocaleString()}`)}
                    onMouseLeave={() => setHoverInfo(null)}
                  />
                ))}

              {(type === 'column' || type === 'histogram' || type === 'combo') &&
                safeLabels.map((lbl, i) =>
                  safeSeries.map((s, sIdx) => {
                    if (type === 'combo' && sIdx > 0) return null;
                    const v = s.values[i] ?? 0;
                    const yPos = valToY(Math.max(0, v));
                    const yNeg = valToY(Math.min(0, v));
                    const bh = Math.max(2, yNeg - yPos);
                    const totalBarsW = (type === 'combo' ? 1 : safeSeries.length) * barW;
                    const x = padL + i * groupW + (groupW - totalBarsW) / 2 + sIdx * barW;
                    return (
                      <rect
                        key={`${i}-${sIdx}`}
                        x={x}
                        y={yPos}
                        width={type === 'histogram' ? groupW * 0.92 : barW - 1}
                        height={bh}
                        rx={2}
                        fill={s.color}
                        onMouseEnter={() => setHoverInfo(`${lbl} · ${s.name}: ${v.toLocaleString()}`)}
                        onMouseLeave={() => setHoverInfo(null)}
                      />
                    );
                  })
                )}

              {(type === 'line' || type === 'area' || (type === 'combo' && safeSeries.length > 1)) &&
                safeSeries.map((s, sIdx) => {
                  if (type === 'combo' && sIdx === 0) return null;
                  const pts = safeLabels.map((_, i) => {
                    const x = padL + i * groupW + groupW / 2;
                    const y = valToY(s.values[i] ?? 0);
                    return { x, y, v: s.values[i] ?? 0, lbl: safeLabels[i] };
                  });
                  const pathD = pts.map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x} ${p.y}`).join(' ');
                  const areaD = `${pathD} L ${pts[pts.length - 1].x} ${zeroY} L ${pts[0].x} ${zeroY} Z`;
                  return (
                    <g key={sIdx}>
                      {type === 'area' && <path d={areaD} fill={s.color} fillOpacity={0.18} />}
                      <path d={pathD} fill="none" stroke={s.color} strokeWidth={2.2} />
                      {pts.map((p, idx) => (
                        <circle
                          key={idx}
                          cx={p.x}
                          cy={p.y}
                          r={3.5}
                          fill={s.color}
                          stroke="#ffffff"
                          strokeWidth={1.2}
                          onMouseEnter={() => setHoverInfo(`${p.lbl} · ${s.name}: ${p.v.toLocaleString()}`)}
                          onMouseLeave={() => setHoverInfo(null)}
                        />
                      ))}
                    </g>
                  );
                })}

              {(type === 'scatter' || type === 'bubble') &&
                safeSeries.map((s, sIdx) =>
                  s.values.map((v, i) => {
                    const cx = padL + i * groupW + groupW / 2;
                    const cy = valToY(v);
                    const rad = type === 'bubble' ? Math.max(5, Math.min(18, (Math.abs(v) / (rawMax || 1)) * 18)) : 4.5;
                    return (
                      <circle
                        key={`${sIdx}-${i}`}
                        cx={cx}
                        cy={cy}
                        r={rad}
                        fill={s.color}
                        fillOpacity={type === 'bubble' ? 0.55 : 0.9}
                        stroke={s.color}
                        strokeWidth={1.5}
                        onMouseEnter={() => setHoverInfo(`${safeLabels[i]} · ${s.name}: ${v.toLocaleString()}`)}
                        onMouseLeave={() => setHoverInfo(null)}
                      />
                    );
                  })
                )}
            </g>
          );
        })()}

        {showLegend && type !== 'pie' && type !== 'doughnut' && (
          <g transform={`translate(${padL}, ${height - 16})`}>
            {safeSeries.map((s, idx) => (
              <g key={idx} transform={`translate(${idx * 110}, 0)`}>
                <rect width={10} height={10} rx={2} fill={s.color} />
                <text x={15} y={9} className="fill-slate-600 dark:fill-slate-300 text-[10px]">
                  {s.name.slice(0, 14)}
                </text>
              </g>
            ))}
          </g>
        )}
      </svg>

      {hoverInfo && (
        <div className="pointer-events-none absolute top-1 right-2 rounded border border-slate-200 dark:border-slate-700 bg-white/95 dark:bg-slate-900/95 px-2 py-0.5 text-[11px] font-medium text-slate-800 dark:text-slate-100 shadow-sm tabular-nums">
          {hoverInfo}
        </div>
      )}
    </div>
  );
};
