import { useEffect, useMemo, useState } from 'react';
import {
  Calendar,
  Clock,
  Download,
  ExternalLink,
  FileSpreadsheet,
  GraduationCap,
  MapPin,
  MessageSquareText,
  UserCheck,
  UserX,
  X,
} from 'lucide-react';
import type { InasistenciaRecord } from '../types/juicios';
import { exportInasistenciasToExcel, normalizeText } from '../utils/excelParser';

export interface InasistenciasModalSubject {
  nombreCompleto: string;
  tipoDocumento?: string;
  numeroDocumento?: string;
  estadoAprendiz?: string;
  ficha?: string;
  programa?: string;
  registros: InasistenciaRecord[];
  focusedRecordId?: string;
}

interface InasistenciasModalProps {
  subject: InasistenciasModalSubject | null;
  onClose: () => void;
  onOpenInasistenciasTab?: (filterQuery?: string) => void;
}

export function formatFechaRango(inicio?: string, fin?: string): string {
  const start = (inicio || '').trim();
  const end = (fin || '').trim();
  if (start && end && end !== start) return `${start} – ${end}`;
  return start || end || 'Sin fecha';
}

export function parseSortableDate(value?: string): number {
  const raw = (value || '').trim();
  if (!raw) return 0;
  const dmy = raw.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (dmy) {
    return Date.UTC(Number(dmy[3]), Number(dmy[2]) - 1, Number(dmy[1]));
  }
  const ymd = raw.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
  if (ymd) {
    return Date.UTC(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]));
  }
  const ts = Date.parse(raw);
  return Number.isNaN(ts) ? 0 : ts;
}

export function isSinJustificacion(raw?: string): boolean {
  const norm = normalizeText(raw || '');
  if (!norm) return true;
  if (
    norm === 'NA' ||
    norm === 'N/A' ||
    norm === 'N A' ||
    norm === '-' ||
    norm === 'NINGUNO' ||
    norm === 'NINGUNA' ||
    norm === 'NO'
  ) {
    return true;
  }
  return (
    norm.includes('SIN JUSTIFIC') ||
    norm.includes('NO JUSTIFIC') ||
    norm.includes('NO TIENE') ||
    norm.includes('NINGUNA') ||
    norm.includes('SIN EXCUSA') ||
    norm.includes('NO PRESENTO SOPORTE') ||
    norm.includes('NO PRESENTA SOPORTE') ||
    norm.includes('NO SE COMUNICO') ||
    norm.includes('SIN SOPORTE')
  );
}

export function InasistenciasModal({
  subject,
  onClose,
  onOpenInasistenciasTab,
}: InasistenciasModalProps) {
  const [filterMode, setFilterMode] = useState<'ALL' | 'SIN_JUSTIFICACION' | 'CON_JUSTIFICACION'>(
    'ALL'
  );

  useEffect(() => {
    setFilterMode('ALL');
  }, [subject]);

  useEffect(() => {
    if (!subject) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [subject, onClose]);

  const sortedRegistros = useMemo(() => {
    if (!subject) return [];
    return [...subject.registros].sort((a, b) => {
      if (subject.focusedRecordId) {
        const aFocused = a.id === subject.focusedRecordId;
        const bFocused = b.id === subject.focusedRecordId;
        if (aFocused !== bFocused) return aFocused ? -1 : 1;
      }
      const diff =
        parseSortableDate(b.fechaFin || b.fechaInasistencia) -
        parseSortableDate(a.fechaFin || a.fechaInasistencia);
      if (diff !== 0) return diff;
      return (b.horas ?? 0) - (a.horas ?? 0);
    });
  }, [subject]);

  const stats = useMemo(() => {
    let totalCantidad = 0;
    let totalHoras = 0;
    let sinJustificacion = 0;
    let conJustificacion = 0;
    let ultimaFecha = '';
    let ultimaSort = 0;

    for (const r of sortedRegistros) {
      totalCantidad += r.cantidad || 1;
      totalHoras += r.horas || 0;
      if (isSinJustificacion(r.estadoJustificacion || r.motivo)) {
        sinJustificacion += 1;
      } else {
        conJustificacion += 1;
      }
      const ts = parseSortableDate(r.fechaFin || r.fechaInasistencia);
      const range = formatFechaRango(r.fechaInasistencia, r.fechaFin);
      if (ts > ultimaSort || (!ultimaFecha && range !== 'Sin fecha')) {
        ultimaSort = ts;
        ultimaFecha = range === 'Sin fecha' ? ultimaFecha : range;
      }
    }

    return { totalCantidad, totalHoras, sinJustificacion, conJustificacion, ultimaFecha };
  }, [sortedRegistros]);

  const visibleRegistros = useMemo(() => {
    if (filterMode === 'ALL') return sortedRegistros;
    if (filterMode === 'SIN_JUSTIFICACION') {
      return sortedRegistros.filter((r) => isSinJustificacion(r.estadoJustificacion || r.motivo));
    }
    return sortedRegistros.filter((r) => !isSinJustificacion(r.estadoJustificacion || r.motivo));
  }, [sortedRegistros, filterMode]);

  if (!subject) return null;

  const docDisplay = [subject.tipoDocumento, subject.numeroDocumento].filter(Boolean).join(' ');

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 sm:p-6 bg-slate-900/55 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="inasistencias-modal-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-4xl max-h-[90vh] bg-white border border-slate-200 rounded-2xl shadow-2xl flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Top institutional accent bar */}
        <div className="h-1.5 w-full bg-gradient-to-r from-[#00304D] via-[#39A900] to-[#00304D] shrink-0" />

        {/* Header */}
        <div className="px-6 py-4 border-b border-slate-200 flex items-start justify-between gap-4 bg-white shrink-0">
          <div className="min-w-0 flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-red-50 border border-red-200 text-red-700 flex items-center justify-center shrink-0 mt-0.5">
              <UserX className="w-5 h-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                Inasistencias Registradas del Aprendiz
              </div>
              <h2
                id="inasistencias-modal-title"
                className="text-lg sm:text-xl font-bold text-[#00304D] leading-tight truncate"
              >
                {subject.nombreCompleto || 'Aprendiz sin nombre'}
              </h2>
              <div className="mt-1 flex flex-wrap items-center gap-x-2.5 gap-y-1 text-xs text-slate-600">
                {docDisplay && (
                  <span className="font-mono tabular-nums font-medium text-slate-800">
                    {docDisplay}
                  </span>
                )}
                {subject.estadoAprendiz && (
                  <>
                    <span className="text-slate-300" aria-hidden="true">
                      ·
                    </span>
                    <span className="font-medium">{subject.estadoAprendiz}</span>
                  </>
                )}
                {subject.ficha && (
                  <>
                    <span className="text-slate-300" aria-hidden="true">
                      ·
                    </span>
                    <span className="font-mono tabular-nums font-semibold text-[#00304D]">
                      Ficha {subject.ficha}
                    </span>
                  </>
                )}
              </div>
              {subject.programa && (
                <div className="mt-1 flex items-center gap-1.5 text-xs text-slate-500">
                  <GraduationCap className="w-3.5 h-3.5 text-slate-400 shrink-0" aria-hidden="true" />
                  <span className="truncate" title={subject.programa}>
                    {subject.programa}
                  </span>
                </div>
              )}
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Cerrar ventana de inasistencias"
            className="p-2 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer shrink-0"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Summary KPI Strip */}
        <div className="px-6 py-3.5 bg-slate-50 border-b border-slate-200 grid grid-cols-2 sm:grid-cols-4 gap-3 shrink-0">
          <div className="bg-white border border-slate-200 rounded-xl px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-slate-500">Total Inasistencias</div>
            <div className="mt-0.5 text-xl font-bold font-mono tabular-nums text-red-600">
              {stats.totalCantidad}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-xl px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-slate-500">Horas Acumuladas</div>
            <div className="mt-0.5 text-xl font-bold font-mono tabular-nums text-[#00304D]">
              {stats.totalHoras > 0 ? `${stats.totalHoras} h` : '—'}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-xl px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-slate-500">Sin Justificación</div>
            <div className="mt-0.5 text-xl font-bold font-mono tabular-nums text-amber-700">
              {stats.sinJustificacion}
            </div>
          </div>
          <div className="bg-white border border-slate-200 rounded-xl px-3.5 py-2.5">
            <div className="text-[11px] font-medium text-slate-500">Con Soporte / Obs.</div>
            <div className="mt-0.5 text-xl font-bold font-mono tabular-nums text-emerald-700">
              {stats.conJustificacion}
            </div>
          </div>
        </div>

        {/* Filter bar when multiple records exist */}
        {sortedRegistros.length > 1 && (
          <div className="px-6 py-2.5 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2 shrink-0">
            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { id: 'ALL', label: `Todas (${sortedRegistros.length})` },
                  {
                    id: 'SIN_JUSTIFICACION',
                    label: `Sin justificación (${stats.sinJustificacion})`,
                  },
                  {
                    id: 'CON_JUSTIFICACION',
                    label: `Con soporte / obs. (${stats.conJustificacion})`,
                  },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setFilterMode(tab.id)}
                  className={`px-3 py-1.5 text-xs font-medium rounded-lg border transition-colors cursor-pointer ${
                    filterMode === tab.id
                      ? 'bg-[#00304D] text-white border-[#00304D]'
                      : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            {stats.ultimaFecha && (
              <div className="inline-flex items-center gap-1.5 text-xs text-slate-500 font-mono tabular-nums">
                <Calendar className="w-3.5 h-3.5 text-slate-400" aria-hidden="true" />
                <span>Última: {stats.ultimaFecha}</span>
              </div>
            )}
          </div>
        )}

        {/* Body: List of registered absences */}
        <div className="flex-1 overflow-y-auto px-6 py-4 space-y-3 bg-slate-50/50">
          {visibleRegistros.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-xl p-8 text-center space-y-2">
              <div className="mx-auto w-10 h-10 rounded-xl bg-slate-100 text-slate-500 flex items-center justify-center">
                <UserX className="w-5 h-5" aria-hidden="true" />
              </div>
              <p className="text-sm font-medium text-slate-800">
                {sortedRegistros.length === 0
                  ? 'No se registran inasistencias para este aprendiz'
                  : 'No hay inasistencias con el filtro seleccionado'}
              </p>
              <p className="text-xs text-slate-500">
                {sortedRegistros.length === 0
                  ? 'Este aprendiz no aparece en el archivo consolidado de inasistencias sincronizado desde Drive.'
                  : 'Prueba seleccionando "Todas" para ver los demás registros.'}
              </p>
            </div>
          ) : (
            visibleRegistros.map((rec, idx) => {
              const sinJust = isSinJustificacion(rec.estadoJustificacion || rec.motivo);
              const isFocused = Boolean(
                subject.focusedRecordId && rec.id === subject.focusedRecordId
              );
              const extras = Object.entries(rec.extraFields || {});
              const fechaRango = formatFechaRango(rec.fechaInasistencia, rec.fechaFin);

              return (
                <article
                  key={rec.id}
                  className={`bg-white rounded-xl border p-4 space-y-3 transition-shadow ${
                    isFocused
                      ? 'border-[#39A900] ring-2 ring-[#39A900]/20 shadow-sm'
                      : 'border-slate-200'
                  }`}
                >
                  {/* Top row: Date range, selected tag, counts */}
                  <div className="flex flex-wrap items-start justify-between gap-2.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#00304D]/5 border border-[#00304D]/15 text-xs font-mono font-semibold tabular-nums text-[#00304D]">
                        <Calendar className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>{fechaRango}</span>
                      </span>
                      {isFocused && (
                        <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-[11px] font-semibold text-emerald-800">
                          Registro seleccionado
                        </span>
                      )}
                      {!isFocused && visibleRegistros.length > 1 && (
                        <span className="text-[11px] font-mono tabular-nums text-slate-400">
                          #{idx + 1}
                        </span>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="inline-flex items-center px-2.5 py-1 rounded-lg bg-red-50 border border-red-200 text-xs font-mono font-bold tabular-nums text-red-700">
                        {rec.cantidad} {rec.cantidad === 1 ? 'reporte' : 'reportes'}
                      </span>
                      {rec.horas !== null && rec.horas !== undefined && (
                        <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-200 text-xs font-mono font-semibold tabular-nums text-slate-800">
                          <Clock className="w-3.5 h-3.5 text-slate-500" aria-hidden="true" />
                          <span>{rec.horas} h</span>
                        </span>
                      )}
                    </div>
                  </div>

                  {/* Justification / Observations */}
                  <div
                    className={`rounded-lg border px-3.5 py-2.5 space-y-1 ${
                      sinJust
                        ? 'bg-amber-50/70 border-amber-200/80'
                        : 'bg-emerald-50/60 border-emerald-200/80'
                    }`}
                  >
                    <div className="flex flex-wrap items-center gap-2">
                      <MessageSquareText
                        className={`w-3.5 h-3.5 shrink-0 ${
                          sinJust ? 'text-amber-700' : 'text-emerald-700'
                        }`}
                        aria-hidden="true"
                      />
                      <span
                        className={`text-[11px] font-semibold uppercase tracking-wide ${
                          sinJust ? 'text-amber-800' : 'text-emerald-800'
                        }`}
                      >
                        {sinJust ? 'Sin justificación / soporte' : 'Justificación / observación'}
                      </span>
                    </div>
                    <p className="text-xs sm:text-sm text-slate-900 font-medium leading-relaxed break-words">
                      {rec.estadoJustificacion || rec.motivo || 'Sin observaciones registradas'}
                    </p>
                    {rec.estadoJustificacion && rec.motivo && rec.motivo !== rec.estadoJustificacion && (
                      <p className="text-xs text-slate-700 leading-relaxed break-words">
                        {rec.motivo}
                      </p>
                    )}
                  </div>

                  {/* Metadata Grid */}
                  <dl className="grid grid-cols-1 sm:grid-cols-2 gap-x-6 gap-y-2 text-xs pt-1">
                    <div className="flex items-start gap-2">
                      <UserCheck className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5" aria-hidden="true" />
                      <div className="min-w-0">
                        <dt className="text-[11px] text-slate-500">Instructor que reporta</dt>
                        <dd className="font-semibold text-slate-900 break-words">
                          {rec.instructor || 'Sin registrar'}
                        </dd>
                      </div>
                    </div>

                    {(rec.ficha || rec.programa) && (
                      <div className="flex items-start gap-2">
                        <GraduationCap
                          className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5"
                          aria-hidden="true"
                        />
                        <div className="min-w-0">
                          <dt className="text-[11px] text-slate-500">Ficha / Programa</dt>
                          <dd className="text-slate-800 break-words">
                            {rec.ficha && (
                              <span className="font-mono tabular-nums font-semibold">
                                Ficha {rec.ficha}
                              </span>
                            )}
                            {rec.ficha && rec.programa && ' · '}
                            {rec.programa}
                          </dd>
                        </div>
                      </div>
                    )}

                    {(rec.competencia || rec.resultadoAprendizaje) && (
                      <div className="sm:col-span-2 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 space-y-0.5">
                        <dt className="text-[11px] text-slate-500 font-medium">
                          Competencia / Resultado de Aprendizaje
                        </dt>
                        <dd className="text-slate-800 leading-snug">
                          {rec.competencia || '—'}
                          {rec.resultadoAprendizaje && (
                            <div className="text-[11px] text-slate-600 mt-0.5">
                              {rec.resultadoAprendizaje}
                            </div>
                          )}
                        </dd>
                      </div>
                    )}

                    {(rec.jornada || rec.ambiente) && (
                      <div className="flex items-start gap-2">
                        <MapPin className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5" aria-hidden="true" />
                        <div>
                          <dt className="text-[11px] text-slate-500">Jornada / Ambiente</dt>
                          <dd className="text-slate-800">
                            {[rec.jornada, rec.ambiente].filter(Boolean).join(' · ')}
                          </dd>
                        </div>
                      </div>
                    )}

                    <div className="flex items-start gap-2">
                      <FileSpreadsheet
                        className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5"
                        aria-hidden="true"
                      />
                      <div className="min-w-0">
                        <dt className="text-[11px] text-slate-500">Archivo fuente</dt>
                        <dd className="text-slate-600 truncate" title={rec.archivoOrigen}>
                          {rec.archivoOrigen || 'Google Drive'}
                          {rec.rowNumber ? (
                            <span className="font-mono tabular-nums text-slate-400">
                              {' '}
                              · Fila {rec.rowNumber}
                            </span>
                          ) : null}
                        </dd>
                      </div>
                    </div>

                    {extras.length > 0 && (
                      <div className="sm:col-span-2 grid grid-cols-1 sm:grid-cols-2 gap-x-6 gap-y-1 pt-2 border-t border-slate-100">
                        {extras.map(([k, v]) => (
                          <div key={k} className="text-[11px]">
                            <span className="font-medium text-slate-500">{k}:</span>{' '}
                            <span className="text-slate-800">{v}</span>
                          </div>
                        ))}
                      </div>
                    )}
                  </dl>
                </article>
              );
            })
          )}
        </div>

        {/* Footer */}
        <div className="px-6 py-3.5 bg-white border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="flex flex-wrap items-center gap-2">
            {onOpenInasistenciasTab && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenInasistenciasTab(subject.numeroDocumento || subject.nombreCompleto);
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 hover:bg-emerald-100 rounded-lg transition-colors cursor-pointer"
              >
                <span>Ver en pestaña Inasistencias</span>
                <ExternalLink className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            )}
            {sortedRegistros.length > 0 && (
              <button
                type="button"
                onClick={() => exportInasistenciasToExcel(sortedRegistros)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg transition-colors cursor-pointer"
              >
                <Download className="w-3.5 h-3.5 text-slate-500" aria-hidden="true" />
                <span>Exportar Excel</span>
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#00304D] hover:bg-[#002238] rounded-lg transition-colors cursor-pointer"
          >
            Cerrar
          </button>
        </div>
      </div>
    </div>
  );
}
