import { useMemo, useState } from 'react';
import { BarChart3, LineChart, PieChart, X } from 'lucide-react';
import { formatCellDisplay } from '../utils/numberFormat';

interface ExcelChartModalProps {
  open: boolean;
  onClose: () => void;
  title: string;
  labels: string[];
  series: { name: string; values: number[]; color: string }[];
}

const CHART_PALETTE = ['#107C41', '#185ABD', '#C43E1C', '#D97706', '#7C3AED', '#0891B2'];

export function ExcelChartModal({ open, onClose, title, labels, series }: ExcelChartModalProps) {
  const [chartType, setChartType] = useState<'bar' | 'line' | 'pie'>('bar');

  const stats = useMemo(() => {
    const allVals = series.flatMap((s) => s.values);
    const max = Math.max(1, ...allVals.map((v) => Math.max(0, v)));
    const firstSeriesSum = (series[0]?.values || []).reduce((a, b) => a + Math.max(0, b), 0) || 1;
    return { max, firstSeriesSum };
  }, [series]);

  if (!open) return null;

  const hasData = labels.length > 0 && series.length > 0 && series.some((s) => s.values.some((v) => v !== 0));

  return (
    <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4">
      <div className="w-full max-w-3xl bg-white dark:bg-[#1B1F27] border border-slate-200 dark:border-slate-700 rounded-xl shadow-xl overflow-hidden flex flex-col max-h-[90vh]">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-700 flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100 truncate">{title}</h3>
            <div className="flex items-center p-0.5 rounded-lg bg-slate-100 dark:bg-slate-800">
              {[
                { id: 'bar' as const, label: 'សសរ', Icon: BarChart3 },
                { id: 'line' as const, label: 'បន្ទាត់', Icon: LineChart },
                { id: 'pie' as const, label: 'រង្វង់', Icon: PieChart },
              ].map(({ id, label, Icon }) => (
                <button
                  key={id}
                  onClick={() => setChartType(id)}
                  className={`px-2.5 py-1 rounded-md text-xs inline-flex items-center gap-1 cursor-pointer transition-colors ${
                    chartType === id
                      ? 'bg-white dark:bg-[#252B36] text-[#107C41] dark:text-[#34D399] font-semibold shadow-xs'
                      : 'text-slate-600 dark:text-slate-400'
                  }`}
                >
                  <Icon className="w-3.5 h-3.5" />
                  <span>{label}</span>
                </button>
              ))}
            </div>
          </div>
          <button
            onClick={onClose}
            className="w-8 h-8 rounded-lg flex items-center justify-center text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-6 overflow-auto flex-1">
          {!hasData ? (
            <div className="py-16 text-center text-sm text-slate-500 dark:text-slate-400">
              សូមជ្រើសរើសជួរទិន្នន័យ (ឧ. ឈ្មោះ + លេខ) មុនពេលបង្កើតក្រាហ្វ។
            </div>
          ) : chartType === 'bar' ? (
            <div className="space-y-4">
              <div className="overflow-x-auto">
                <svg viewBox="0 0 680 300" className="w-full h-auto min-w-[420px]">
                  {[0, 0.25, 0.5, 0.75, 1].map((t) => {
                    const y = 240 - t * 200;
                    return (
                      <g key={t}>
                        <line x1="60" y1={y} x2="660" y2={y} stroke="currentColor" strokeOpacity="0.1" />
                        <text
                          x="52"
                          y={y + 4}
                          textAnchor="end"
                          className="fill-slate-400 text-[10px] font-mono tabular-nums"
                        >
                          {formatCellDisplay(Math.round(stats.max * t), '#,##0')}
                        </text>
                      </g>
                    );
                  })}
                  {labels.map((lbl, i) => {
                    const groupW = 600 / labels.length;
                    const barW = Math.max(8, Math.min(36, (groupW - 14) / Math.max(1, series.length)));
                    const gx = 60 + i * groupW + groupW / 2 - (series.length * barW) / 2;
                    return (
                      <g key={lbl + i}>
                        {series.map((s, si) => {
                          const v = Math.max(0, s.values[i] || 0);
                          const h = (v / stats.max) * 200;
                          return (
                            <rect
                              key={si}
                              x={gx + si * barW}
                              y={240 - h}
                              width={barW - 2}
                              height={Math.max(1, h)}
                              rx={3}
                              fill={s.color || CHART_PALETTE[si % CHART_PALETTE.length]}
                            >
                              <title>{`${lbl} (${s.name}): ${formatCellDisplay(v, '#,##0.##')}`}</title>
                            </rect>
                          );
                        })}
                        <text
                          x={60 + i * groupW + groupW / 2}
                          y={260}
                          textAnchor="middle"
                          className="fill-slate-600 dark:fill-slate-300 text-[10px]"
                        >
                          {lbl.length > 10 ? lbl.slice(0, 10) + '…' : lbl}
                        </text>
                      </g>
                    );
                  })}
                </svg>
              </div>
              <div className="flex flex-wrap items-center justify-center gap-4 text-xs text-slate-600 dark:text-slate-300">
                {series.map((s, i) => (
                  <div key={i} className="flex items-center gap-1.5">
                    <span className="w-3 h-3 rounded-xs" style={{ backgroundColor: s.color }} />
                    <span>{s.name}</span>
                  </div>
                ))}
              </div>
            </div>
          ) : chartType === 'line' ? (
            <div className="space-y-4">
              <svg viewBox="0 0 680 300" className="w-full h-auto min-w-[420px]">
                {[0, 0.25, 0.5, 0.75, 1].map((t) => {
                  const y = 240 - t * 200;
                  return (
                    <g key={t}>
                      <line x1="60" y1={y} x2="660" y2={y} stroke="currentColor" strokeOpacity="0.1" />
                      <text x="52" y={y + 4} textAnchor="end" className="fill-slate-400 text-[10px] font-mono tabular-nums">
                        {formatCellDisplay(Math.round(stats.max * t), '#,##0')}
                      </text>
                    </g>
                  );
                })}
                {series.map((s, si) => {
                  const pts = labels.map((_, i) => {
                    const x = labels.length === 1 ? 360 : 75 + (i / (labels.length - 1)) * 570;
                    const y = 240 - (Math.max(0, s.values[i] || 0) / stats.max) * 200;
                    return { x, y, v: s.values[i] || 0, l: labels[i] };
                  });
                  const d = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x} ${p.y}`).join(' ');
                  return (
                    <g key={si}>
                      <path d={d} fill="none" stroke={s.color} strokeWidth={2.5} strokeLinecap="round" strokeLinejoin="round" />
                      {pts.map((p, i) => (
                        <circle key={i} cx={p.x} cy={p.y} r={4} fill={s.color}>
                          <title>{`${p.l} (${s.name}): ${formatCellDisplay(p.v, '#,##0.##')}`}</title>
                        </circle>
                      ))}
                    </g>
                  );
                })}
                {labels.map((lbl, i) => {
                  const x = labels.length === 1 ? 360 : 75 + (i / (labels.length - 1)) * 570;
                  return (
                    <text key={i} x={x} y={260} textAnchor="middle" className="fill-slate-600 dark:fill-slate-300 text-[10px]">
                      {lbl.length > 10 ? lbl.slice(0, 10) + '…' : lbl}
                    </text>
                  );
                })}
              </svg>
              <div className="flex flex-wrap items-center justify-center gap-4 text-xs text-slate-600 dark:text-slate-300">
                {series.map((s, i) => (
                  <div key={i} className="flex items-center gap-1.5">
                    <span className="w-3 h-0.5 rounded-full" style={{ backgroundColor: s.color }} />
                    <span>{s.name}</span>
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div className="flex flex-col sm:flex-row items-center justify-center gap-8">
              <svg viewBox="0 0 220 220" className="w-52 h-52 shrink-0">
                {(() => {
                  let cum = 0;
                  const r = 74;
                  const circ = 2 * Math.PI * r;
                  return labels.map((lbl, i) => {
                    const v = Math.max(0, series[0]?.values[i] || 0);
                    const frac = v / stats.firstSeriesSum;
                    const dash = frac * circ;
                    const offset = -cum * circ;
                    cum += frac;
                    return (
                      <circle
                        key={i}
                        cx="110"
                        cy="110"
                        r={r}
                        fill="none"
                        stroke={CHART_PALETTE[i % CHART_PALETTE.length]}
                        strokeWidth="36"
                        strokeDasharray={`${dash} ${circ - dash}`}
                        strokeDashoffset={offset}
                        transform="rotate(-90 110 110)"
                      >
                        <title>{`${lbl}: ${formatCellDisplay(v, '#,##0.##')} (${(frac * 100).toFixed(1)}%)`}</title>
                      </circle>
                    );
                  });
                })()}
                <text x="110" y="106" textAnchor="middle" className="fill-slate-400 text-[10px]">
                  សរុប
                </text>
                <text x="110" y="122" textAnchor="middle" className="fill-slate-900 dark:fill-slate-100 text-xs font-mono font-semibold">
                  {formatCellDisplay(stats.firstSeriesSum, '#,##0')}
                </text>
              </svg>
              <div className="space-y-2 text-xs min-w-[180px]">
                {labels.map((lbl, i) => {
                  const v = Math.max(0, series[0]?.values[i] || 0);
                  const pct = ((v / stats.firstSeriesSum) * 100).toFixed(1);
                  return (
                    <div key={i} className="flex items-center justify-between gap-4">
                      <div className="flex items-center gap-2 min-w-0">
                        <span className="w-2.5 h-2.5 rounded-xs shrink-0" style={{ backgroundColor: CHART_PALETTE[i % CHART_PALETTE.length] }} />
                        <span className="truncate text-slate-700 dark:text-slate-200">{lbl}</span>
                      </div>
                      <span className="font-mono tabular-nums text-slate-500 dark:text-slate-400 shrink-0">
                        {pct}%
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
