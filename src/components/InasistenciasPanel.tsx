import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Calendar,
  AlertTriangle,
  Download,
  ExternalLink,
  Eye,
  FileSpreadsheet,
  FolderOpen,
  RefreshCw,
  Search,
  Upload,
  UserX,
} from 'lucide-react';
import type { AprendizResumen, InasistenciaRecord } from '../types/juicios';
import {
  canonicalDocKey,
  exportInasistenciasToExcel,
  normalizeText,
} from '../utils/excelParser';
import { GoogleSignInButton } from './GoogleSignInButton';
import {
  InasistenciasModal,
  formatFechaRango,
  isSinJustificacion,
  parseSortableDate,
  type InasistenciasModalSubject,
} from './InasistenciasModal';

interface InasistenciaSourceSummary {
  fileName: string;
  totalRegistros: number;
  totalCantidad: number;
  fechaReporte?: string;
}

interface InasistenciasPanelProps {
  driveUrl: string;
  onChangeDriveUrl: (url: string) => void;
  mainDriveUrl: string;
  isSyncing: boolean;
  syncStatusText: string | null;
  syncError: string | null;
  requiresPrivateAuth: boolean;
  onSyncDrive: () => void;
  onUploadLocalFile: (file: File) => void;
  registros: InasistenciaRecord[];
  aprendices: AprendizResumen[];
  sourceFiles: InasistenciaSourceSummary[];
  initialSearchQuery?: string;
  onClearInitialSearch?: () => void;
}

interface AprendizInasistenciaGroup {
  key: string;
  numeroDocumento: string;
  tipoDocumento: string;
  nombreCompleto: string;
  estadoAprendiz: string;
  ficha: string;
  programa: string;
  totalCantidad: number;
  totalHoras: number;
  ultimaFecha: string;
  ultimaFechaSort: number;
  registros: InasistenciaRecord[];
}

export function InasistenciasPanel({
  driveUrl,
  onChangeDriveUrl,
  mainDriveUrl,
  isSyncing,
  syncStatusText,
  syncError,
  requiresPrivateAuth,
  onSyncDrive,
  onUploadLocalFile,
  registros,
  aprendices,
  sourceFiles,
  initialSearchQuery = '',
  onClearInitialSearch,
}: InasistenciasPanelProps) {
  const localInputRef = useRef<HTMLInputElement | null>(null);
  const [viewMode, setViewMode] = useState<'aprendices' | 'detalle'>('aprendices');
  const [searchQuery, setSearchQuery] = useState(initialSearchQuery);
  const [fichaFilter, setFichaFilter] = useState<string>('ALL');
  const [justificacionFilter, setJustificacionFilter] = useState<string>('ALL');
  const [modalSubject, setModalSubject] = useState<InasistenciasModalSubject | null>(null);
  const [groupLimit, setGroupLimit] = useState<number>(100);
  const [detailLimit, setDetailLimit] = useState<number>(100);

  useEffect(() => {
    if (initialSearchQuery) {
      setSearchQuery(initialSearchQuery);
    }
  }, [initialSearchQuery]);

  const aprendizLookup = useMemo(() => {
    const byDocAndFicha = new Map<string, AprendizResumen>();
    const byDoc = new Map<string, AprendizResumen>();
    const byName = new Map<string, AprendizResumen>();
    for (const apr of aprendices) {
      const dk = canonicalDocKey(apr.numeroDocumento);
      const fk = normalizeText(apr.ficha);
      if (dk) {
        if (fk && !byDocAndFicha.has(`${dk}|${fk}`)) {
          byDocAndFicha.set(`${dk}|${fk}`, apr);
        }
        if (!byDoc.has(dk)) byDoc.set(dk, apr);
      }
      const nk = normalizeText(apr.nombreCompleto);
      if (nk && !byName.has(nk)) byName.set(nk, apr);
    }
    return { byDocAndFicha, byDoc, byName };
  }, [aprendices]);

  const enrichedRegistros = useMemo(() => {
    return registros.map((rec) => {
      const dk = rec.numeroDocumento ? canonicalDocKey(rec.numeroDocumento) : '';
      const fk = normalizeText(rec.ficha);
      const nk = normalizeText(rec.nombreCompleto);
      const matchedApr =
        (dk && fk ? aprendizLookup.byDocAndFicha.get(`${dk}|${fk}`) : undefined) ||
        (dk ? aprendizLookup.byDoc.get(dk) : undefined) ||
        (nk ? aprendizLookup.byName.get(nk) : undefined);

      return {
        ...rec,
        ficha: rec.ficha || matchedApr?.ficha || '',
        programa:
          rec.programa ||
          matchedApr?.programaFormacion ||
          matchedApr?.perfil.especialidad ||
          '',
        estadoAprendiz: matchedApr?.estadoAprendiz || '',
      };
    });
  }, [registros, aprendizLookup]);

  const availableFichas = useMemo(() => {
    const set = new Set<string>();
    for (const r of enrichedRegistros) {
      if (r.ficha) set.add(r.ficha);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'es', { numeric: true }));
  }, [enrichedRegistros]);

  const hasJustificacionData = useMemo(() => {
    return enrichedRegistros.some((r) => Boolean(r.estadoJustificacion || r.motivo));
  }, [enrichedRegistros]);

  const filteredRegistros = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return enrichedRegistros.filter((r) => {
      if (fichaFilter !== 'ALL' && r.ficha !== fichaFilter) return false;
      if (justificacionFilter === 'SIN_JUSTIFICACION') {
        if (!isSinJustificacion(r.estadoJustificacion || r.motivo)) return false;
      } else if (justificacionFilter === 'CON_JUSTIFICACION') {
        if (isSinJustificacion(r.estadoJustificacion || r.motivo)) return false;
      }
      if (!q) return true;
      return (
        r.nombreCompleto.toLowerCase().includes(q) ||
        r.numeroDocumento.toLowerCase().includes(q) ||
        r.ficha.toLowerCase().includes(q) ||
        r.programa.toLowerCase().includes(q) ||
        r.competencia.toLowerCase().includes(q) ||
        r.instructor.toLowerCase().includes(q) ||
        r.motivo.toLowerCase().includes(q) ||
        r.fechaInasistencia.toLowerCase().includes(q) ||
        (r.fechaFin || '').toLowerCase().includes(q) ||
        r.estadoJustificacion.toLowerCase().includes(q)
      );
    });
  }, [enrichedRegistros, searchQuery, fichaFilter, justificacionFilter]);

  const groupedByAprendiz = useMemo<AprendizInasistenciaGroup[]>(() => {
    const map = new Map<string, AprendizInasistenciaGroup>();
    for (const r of filteredRegistros) {
      const dk = r.numeroDocumento ? canonicalDocKey(r.numeroDocumento) : '';
      const fk = normalizeText(r.ficha);
      const baseKey = dk || `NAME:${normalizeText(r.nombreCompleto) || r.id}`;
      const key = fk ? `${baseKey}|${fk}` : baseKey;
      const sortTs = parseSortableDate(r.fechaFin || r.fechaInasistencia);
      const displayRange = formatFechaRango(r.fechaInasistencia, r.fechaFin);
      const existing = map.get(key);
      if (!existing) {
        map.set(key, {
          key,
          numeroDocumento: r.numeroDocumento,
          tipoDocumento: r.tipoDocumento,
          nombreCompleto:
            r.nombreCompleto || (r.numeroDocumento ? `Aprendiz ${r.numeroDocumento}` : 'Sin nombre'),
          estadoAprendiz: r.estadoAprendiz,
          ficha: r.ficha,
          programa: r.programa,
          totalCantidad: r.cantidad || 1,
          totalHoras: r.horas || 0,
          ultimaFecha: displayRange === 'Sin fecha' ? '' : displayRange,
          ultimaFechaSort: sortTs,
          registros: [r],
        });
      } else {
        existing.totalCantidad += r.cantidad || 1;
        existing.totalHoras += r.horas || 0;
        if (!existing.ficha && r.ficha) existing.ficha = r.ficha;
        if (!existing.programa && r.programa) existing.programa = r.programa;
        if (!existing.estadoAprendiz && r.estadoAprendiz) existing.estadoAprendiz = r.estadoAprendiz;
        if (sortTs > existing.ultimaFechaSort || (!existing.ultimaFecha && displayRange !== 'Sin fecha')) {
          existing.ultimaFechaSort = sortTs;
          existing.ultimaFecha = displayRange === 'Sin fecha' ? existing.ultimaFecha : displayRange;
        }
        existing.registros.push(r);
      }
    }

    return Array.from(map.values()).sort(
      (a, b) =>
        b.totalCantidad - a.totalCantidad ||
        b.totalHoras - a.totalHoras ||
        a.nombreCompleto.localeCompare(b.nombreCompleto, 'es')
    );
  }, [filteredRegistros]);

  const stats = useMemo(() => {
    const totalCantidad = filteredRegistros.reduce((sum, r) => sum + (r.cantidad || 1), 0);
    const totalHoras = filteredRegistros.reduce((sum, r) => sum + (r.horas || 0), 0);
    const fichasSet = new Set(filteredRegistros.map((r) => r.ficha).filter(Boolean));
    return {
      totalCantidad,
      totalAprendices: groupedByAprendiz.length,
      totalFichas: fichasSet.size,
      totalHoras,
    };
  }, [filteredRegistros, groupedByAprendiz.length]);

  const openRecordInModal = (rec: (typeof enrichedRegistros)[number]) => {
    const dk = rec.numeroDocumento ? canonicalDocKey(rec.numeroDocumento) : '';
    const fk = normalizeText(rec.ficha);
    const matching = enrichedRegistros.filter((item) => {
      if (dk) {
        const itemDk = item.numeroDocumento ? canonicalDocKey(item.numeroDocumento) : '';
        if (itemDk !== dk) return false;
        if (fk && item.ficha && normalizeText(item.ficha) !== fk) return false;
        return true;
      }
      return normalizeText(item.nombreCompleto) === normalizeText(rec.nombreCompleto);
    });
    setModalSubject({
      nombreCompleto:
        rec.nombreCompleto || (rec.numeroDocumento ? `Aprendiz ${rec.numeroDocumento}` : 'Sin nombre'),
      tipoDocumento: rec.tipoDocumento,
      numeroDocumento: rec.numeroDocumento,
      estadoAprendiz: rec.estadoAprendiz,
      ficha: rec.ficha,
      programa: rec.programa,
      registros: matching.length > 0 ? matching : [rec],
      focusedRecordId: rec.id,
    });
  };

  useEffect(() => {
    setGroupLimit(100);
    setDetailLimit(100);
  }, [searchQuery, fichaFilter, justificacionFilter, viewMode]);

  const effectiveHref = driveUrl.trim() || mainDriveUrl;

  return (
    <div className="space-y-6">
      <input
        ref={localInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) onUploadLocalFile(file);
          e.target.value = '';
        }}
      />

      {/* Drive Sync Header */}
      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-3">
          <div>
            <h1 className="text-xl font-bold tracking-tight text-slate-900">
              Inasistencias Reportadas por Aprendiz
            </h1>
            <p className="mt-1 text-xs text-slate-600 leading-relaxed max-w-3xl">
              Sincroniza reportes de inasistencias desde una carpeta de Google Drive, una Hoja de cálculo de Google (Google Sheets) o automáticamente dentro de la carpeta principal de Drive, y crúzalos por documento con cada aprendiz.
            </p>
          </div>
          {filteredRegistros.length > 0 && (
            <button
              type="button"
              onClick={() => exportInasistenciasToExcel(filteredRegistros)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5 text-slate-500" aria-hidden="true" />
              <span>Exportar Inasistencias</span>
            </button>
          )}
        </div>

        <div className="flex flex-col lg:flex-row items-stretch lg:items-end gap-3">
          <label className="flex-1 block space-y-1.5">
            <span className="text-xs font-medium text-slate-700">
              Enlace de Google Drive o Google Sheets (Inasistencias)
            </span>
            <div className="relative">
              <FolderOpen
                className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
                aria-hidden="true"
              />
              <input
                type="url"
                value={driveUrl}
                onChange={(e) => onChangeDriveUrl(e.target.value)}
                placeholder={mainDriveUrl}
                className="w-full pl-9 pr-3 py-2 text-xs font-mono bg-white border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-slate-900"
              />
            </div>
          </label>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <a
              href={effectiveHref}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg transition-colors whitespace-nowrap"
            >
              <span>Abrir enlace</span>
              <ExternalLink className="w-3.5 h-3.5 text-slate-400" aria-hidden="true" />
            </a>

            {requiresPrivateAuth ? (
              <GoogleSignInButton
                onClick={onSyncDrive}
                disabled={isSyncing}
                label={isSyncing ? 'Sincronizando...' : 'Sincronizar con Google'}
              />
            ) : (
              <button
                type="button"
                onClick={onSyncDrive}
                disabled={isSyncing}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-60 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
              >
                <RefreshCw
                  className={`w-3.5 h-3.5 ${isSyncing ? 'animate-spin' : ''}`}
                  aria-hidden="true"
                />
                <span>{isSyncing ? 'Sincronizando...' : 'Sincronizar con Drive'}</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => localInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5 text-slate-500" aria-hidden="true" />
              <span>Subir Excel local</span>
            </button>
          </div>
        </div>

        {isSyncing && syncStatusText && (
          <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 text-xs text-slate-700 font-medium">
            {syncStatusText}
          </div>
        )}

        {syncError && (
          <div
            role="alert"
            className="p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-800 flex items-start gap-2.5"
          >
            <AlertTriangle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" aria-hidden="true" />
            <span>{syncError}</span>
          </div>
        )}

        {sourceFiles.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 pt-1 text-xs text-slate-600">
            <span className="font-medium text-slate-700">Fuentes sincronizadas:</span>
            {sourceFiles.map((sf) => (
              <span
                key={sf.fileName}
                className="inline-flex items-center gap-1.5 px-2.5 py-1 bg-slate-100 border border-slate-200 rounded-md text-[11px] font-medium text-slate-800"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-amber-600 shrink-0" aria-hidden="true" />
                <span className="truncate max-w-[220px]" title={sf.fileName}>
                  {sf.fileName}
                </span>
                <span className="font-mono tabular-nums text-slate-500">
                  ({sf.totalCantidad})
                </span>
              </span>
            ))}
          </div>
        )}
      </section>

      {registros.length === 0 ? (
        <section className="bg-white border border-slate-200 rounded-xl p-10 text-center space-y-3">
          <div className="mx-auto w-12 h-12 rounded-xl bg-amber-50 border border-amber-200 text-amber-700 flex items-center justify-center">
            <UserX className="w-6 h-6" aria-hidden="true" />
          </div>
          <h2 className="text-base font-semibold text-slate-900">
            No hay reportes de inasistencias cargados todavía
          </h2>
          <p className="text-xs text-slate-600 max-w-xl mx-auto leading-relaxed">
            Para visualizar las inasistencias por aprendiz, agrega el archivo Excel o Hoja de Google de Inasistencias dentro de la carpeta sincronizada de Drive, pega el enlace directo de Google Drive / Google Sheets arriba y pulsa <strong>Sincronizar con Drive</strong>, o sube un archivo Excel local.
          </p>
        </section>
      ) : (
        <>
          {/* KPI Summary */}
          <section className="grid grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white border border-slate-200 rounded-xl p-5">
              <div className="text-xs font-medium text-slate-500">
                Cantidad Total de Inasistencias
              </div>
              <div className="mt-1 text-2xl font-bold font-mono tabular-nums text-red-600">
                {stats.totalCantidad}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5">
              <div className="text-xs font-medium text-slate-500">
                Aprendices con Inasistencias
              </div>
              <div className="mt-1 text-2xl font-bold font-mono tabular-nums text-slate-900">
                {stats.totalAprendices}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5">
              <div className="text-xs font-medium text-slate-500">
                Fichas con Reportes
              </div>
              <div className="mt-1 text-2xl font-bold font-mono tabular-nums text-slate-900">
                {stats.totalFichas}
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5">
              <div className="text-xs font-medium text-slate-500">
                {stats.totalHoras > 0 ? 'Total Horas Reportadas' : 'Registros Detallados'}
              </div>
              <div className="mt-1 text-2xl font-bold font-mono tabular-nums text-amber-700">
                {stats.totalHoras > 0 ? stats.totalHoras : filteredRegistros.length}
              </div>
            </div>
          </section>

          {/* Filters & View Switcher */}
          <section className="space-y-4">
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
              <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5 flex-1">
                <div className="relative flex-1 max-w-md">
                  <Search
                    className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
                    aria-hidden="true"
                  />
                  <input
                    type="search"
                    value={searchQuery}
                    onChange={(e) => {
                      setSearchQuery(e.target.value);
                      if (!e.target.value && onClearInitialSearch) {
                        onClearInitialSearch();
                      }
                    }}
                    placeholder="Buscar por aprendiz, documento, ficha, instructor o motivo..."
                    className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-200 rounded-lg text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-slate-900"
                  />
                </div>

                {availableFichas.length > 1 && (
                  <select
                    aria-label="Filtrar por ficha"
                    value={fichaFilter}
                    onChange={(e) => setFichaFilter(e.target.value)}
                    className="px-3 py-2 text-sm bg-white border border-slate-200 rounded-lg text-slate-700 focus:outline-none focus:border-slate-900"
                  >
                    <option value="ALL">Todas las fichas ({availableFichas.length})</option>
                    {availableFichas.map((f) => (
                      <option key={f} value={f}>
                        Ficha {f}
                      </option>
                    ))}
                  </select>
                )}

                {hasJustificacionData && (
                  <select
                    aria-label="Filtrar por justificación"
                    value={justificacionFilter}
                    onChange={(e) => setJustificacionFilter(e.target.value)}
                    className="px-3 py-2 text-sm bg-white border border-slate-200 rounded-lg text-slate-700 focus:outline-none focus:border-slate-900"
                  >
                    <option value="ALL">Todas las justificaciones</option>
                    <option value="SIN_JUSTIFICACION">Sin justificación / soporte</option>
                    <option value="CON_JUSTIFICACION">Con justificación / observación</option>
                  </select>
                )}

                {(searchQuery || fichaFilter !== 'ALL' || justificacionFilter !== 'ALL') && (
                  <button
                    type="button"
                    onClick={() => {
                      setSearchQuery('');
                      setFichaFilter('ALL');
                      setJustificacionFilter('ALL');
                      onClearInitialSearch?.();
                    }}
                    className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg cursor-pointer whitespace-nowrap"
                  >
                    Limpiar filtros
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg shrink-0 self-start lg:self-auto">
                <button
                  type="button"
                  onClick={() => setViewMode('aprendices')}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'aprendices'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Por Aprendiz ({groupedByAprendiz.length})
                </button>
                <button
                  type="button"
                  onClick={() => setViewMode('detalle')}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    viewMode === 'detalle'
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Detalle de Reportes ({filteredRegistros.length})
                </button>
              </div>
            </div>

            {filteredRegistros.length === 0 ? (
              <div className="bg-white border border-slate-200 rounded-xl p-8 text-center text-sm text-slate-500">
                No se encontraron registros de inasistencias con los filtros actuales.
              </div>
            ) : viewMode === 'aprendices' ? (
              <div className="bg-white border border-slate-200 rounded-xl overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 text-xs font-medium text-slate-500 bg-slate-50/70">
                      <th className="py-3 px-4">Aprendiz</th>
                      <th className="py-3 px-4 whitespace-nowrap">Ficha / Programa</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">
                        Cantidad de Inasistencias
                      </th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">Horas</th>
                      <th className="py-3 px-4 whitespace-nowrap">Última Fecha Reportada</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {groupedByAprendiz.slice(0, groupLimit).map((grp) => (
                      <AprendizInasistenciaRow
                        key={grp.key}
                        group={grp}
                        onOpen={() =>
                          setModalSubject({
                            nombreCompleto: grp.nombreCompleto,
                            tipoDocumento: grp.tipoDocumento,
                            numeroDocumento: grp.numeroDocumento,
                            estadoAprendiz: grp.estadoAprendiz,
                            ficha: grp.ficha,
                            programa: grp.programa,
                            registros: grp.registros,
                          })
                        }
                      />
                    ))}
                  </tbody>
                </table>
                {groupedByAprendiz.length > groupLimit && (
                  <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs">
                    <span className="text-slate-500 font-mono tabular-nums">
                      Mostrando {groupLimit} de {groupedByAprendiz.length} aprendices
                    </span>
                    <button
                      type="button"
                      onClick={() => setGroupLimit((prev) => prev + 100)}
                      className="px-3 py-1.5 font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-100 rounded-lg cursor-pointer"
                    >
                      Mostrar 100 más
                    </button>
                  </div>
                )}
              </div>
            ) : (
              <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                <div className="overflow-x-auto max-h-[600px]">
                  <table className="w-full text-left border-separate border-spacing-0">
                    <thead>
                      <tr className="text-xs font-medium text-slate-600">
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4 whitespace-nowrap">
                          Fecha
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4">
                          Aprendiz
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4">
                          Ficha / Programa
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4">
                          Competencia / Temática
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4">
                          Instructor
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4 text-right whitespace-nowrap">
                          Cant. / Horas
                        </th>
                        <th className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 py-3 px-4">
                          Información Pertinente / Motivo
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {filteredRegistros.slice(0, detailLimit).map((rec) => (
                        <tr
                          key={rec.id}
                          onClick={() => openRecordInModal(rec)}
                          className="hover:bg-emerald-50/40 transition-colors align-top cursor-pointer"
                          title="Clic para abrir la información de la inasistencia en ventana emergente"
                        >
                          <td className="py-3 px-4 font-mono tabular-nums text-slate-900 font-medium whitespace-nowrap">
                            {formatFechaRango(rec.fechaInasistencia, rec.fechaFin)}
                          </td>
                          <td className="py-3 px-4 whitespace-nowrap">
                            <div className="font-semibold text-slate-900">
                              {rec.nombreCompleto || 'Sin nombre'}
                            </div>
                            {rec.numeroDocumento && (
                              <div className="text-[11px] font-mono tabular-nums text-slate-500">
                                {rec.tipoDocumento ? `${rec.tipoDocumento} ` : ''}
                                {rec.numeroDocumento}
                              </div>
                            )}
                            {rec.estadoAprendiz && (
                              <div className="text-[11px] text-slate-600">{rec.estadoAprendiz}</div>
                            )}
                          </td>
                          <td className="py-3 px-4 max-w-xs">
                            <div className="font-mono tabular-nums font-semibold text-slate-800">
                              {rec.ficha ? `Ficha ${rec.ficha}` : 'Sin ficha'}
                            </div>
                            {rec.programa && (
                              <div className="text-[11px] text-slate-600 leading-snug mt-0.5">
                                {rec.programa}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-4 max-w-xs text-slate-700">
                            <div>{rec.competencia || '—'}</div>
                            {rec.resultadoAprendizaje && (
                              <div className="mt-0.5 text-[11px] text-slate-500">
                                {rec.resultadoAprendizaje}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-4 text-slate-700">
                            {rec.instructor || 'Sin registrar'}
                          </td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums whitespace-nowrap">
                            <span className="inline-flex items-center px-2 py-0.5 rounded bg-red-50 text-red-700 border border-red-200 font-semibold">
                              {rec.cantidad}
                            </span>
                            {rec.horas !== null && (
                              <div className="mt-1 text-[11px] text-slate-500">
                                {rec.horas} h
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-4 max-w-sm space-y-1">
                            {rec.estadoJustificacion && (
                              <div>
                                <span className="inline-block px-2 py-0.5 text-[11px] font-medium rounded bg-slate-100 text-slate-800 border border-slate-200">
                                  {rec.estadoJustificacion}
                                </span>
                              </div>
                            )}
                            {rec.motivo && (
                              <div className="text-slate-700 leading-snug">{rec.motivo}</div>
                            )}
                            {(rec.jornada || rec.ambiente) && (
                              <div className="text-[11px] text-slate-500">
                                {[rec.jornada, rec.ambiente].filter(Boolean).join(' · ')}
                              </div>
                            )}
                            {Object.entries(rec.extraFields).length > 0 && (
                              <div className="text-[11px] text-slate-500 space-y-0.5 pt-0.5">
                                {Object.entries(rec.extraFields)
                                  .slice(0, 4)
                                  .map(([k, v]) => (
                                    <div key={k}>
                                      <span className="font-medium text-slate-600">{k}:</span> {v}
                                    </div>
                                  ))}
                              </div>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {filteredRegistros.length > detailLimit && (
                  <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs">
                    <span className="text-slate-500 font-mono tabular-nums">
                      Mostrando {detailLimit} de {filteredRegistros.length} registros
                    </span>
                    <button
                      type="button"
                      onClick={() => setDetailLimit((prev) => prev + 100)}
                      className="px-3 py-1.5 font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-100 rounded-lg cursor-pointer"
                    >
                      Mostrar 100 más
                    </button>
                  </div>
                )}
              </div>
            )}
          </section>
        </>
      )}

      <InasistenciasModal
        subject={modalSubject}
        onClose={() => setModalSubject(null)}
      />
    </div>
  );
}

function AprendizInasistenciaRow({
  group,
  onOpen,
}: {
  group: AprendizInasistenciaGroup;
  onOpen: () => void;
}) {
  return (
    <tr
      onClick={onOpen}
      className="hover:bg-slate-50/90 transition-colors align-top cursor-pointer group"
    >
      <td className="py-3 px-4">
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            onOpen();
          }}
          className="flex items-start gap-2.5 text-left cursor-pointer w-full"
        >
          <span className="mt-0.5 w-7 h-7 rounded-lg bg-red-50 border border-red-200 text-red-700 group-hover:bg-red-100 flex items-center justify-center shrink-0 transition-colors">
            <Eye className="w-3.5 h-3.5" aria-hidden="true" />
          </span>
          <div className="min-w-0">
            <div className="font-semibold text-slate-900 group-hover:text-[#00304D] transition-colors">
              {group.nombreCompleto}
            </div>
            <div className="mt-0.5 text-xs text-slate-500 flex flex-wrap items-center gap-x-2">
              {group.numeroDocumento && (
                <span className="font-mono tabular-nums">
                  {group.tipoDocumento ? `${group.tipoDocumento} ` : ''}
                  {group.numeroDocumento}
                </span>
              )}
              {group.estadoAprendiz && (
                <>
                  <span aria-hidden="true">·</span>
                  <span>{group.estadoAprendiz}</span>
                </>
              )}
            </div>
            <div className="mt-0.5 text-[11px] font-medium text-emerald-700 group-hover:underline">
              Ver inasistencias registradas
            </div>
          </div>
        </button>
      </td>
      <td className="py-3 px-4 max-w-sm">
        <div className="text-xs font-mono tabular-nums font-semibold text-slate-800">
          {group.ficha ? `Ficha ${group.ficha}` : 'Sin ficha'}
        </div>
        {group.programa && (
          <div className="text-xs text-slate-600 leading-snug mt-0.5">{group.programa}</div>
        )}
      </td>
      <td className="py-3 px-4 text-right whitespace-nowrap">
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            onOpen();
          }}
          className="inline-flex items-center px-2.5 py-1 rounded-md text-xs font-mono font-bold tabular-nums bg-red-50 text-red-700 border border-red-200 hover:bg-red-100 cursor-pointer"
          title="Abrir ventana con el detalle de las inasistencias"
        >
          {group.totalCantidad}
        </button>
      </td>
      <td className="py-3 px-4 text-right font-mono tabular-nums text-xs text-slate-700 whitespace-nowrap">
        {group.totalHoras > 0 ? `${group.totalHoras} h` : '—'}
      </td>
      <td className="py-3 px-4 font-mono tabular-nums text-xs text-slate-700 whitespace-nowrap">
        <div className="inline-flex items-center gap-1.5">
          <Calendar className="w-3.5 h-3.5 text-slate-400" aria-hidden="true" />
          <span>{group.ultimaFecha || 'Sin fecha'}</span>
        </div>
      </td>
    </tr>
  );
}

