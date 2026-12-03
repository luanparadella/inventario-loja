'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  collection,
  addDoc,
  deleteDoc,
  doc,
  onSnapshot,
  query,
  where,
  writeBatch,
  getDocs,
  serverTimestamp,
  limit,
} from 'firebase/firestore';
import {
  Upload,
  Barcode,
  Trash2,
  Undo2,
  RotateCcw,
  FileText,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  Users,
  Layers,
  Search,
  ChevronLeft,
  ChevronRight,
  ClipboardCheck,
  MapPin,
  Eye,
  X,
  FolderArchive,
  Eraser,
} from 'lucide-react';
import { db } from '@/lib/firebase';

interface ExpectedProduct {
  ean: string;
  codigoInterno: string;
  referencia: string;
  marca: string;
  preco: number;
  expectedQty: number;
}

interface CompactProduct {
  e: string;
  i: string;
  r: string;
  m: string;
  p: number;
  q: number;
}

interface ScanRecord {
  id: string;
  ean: string;
  scannedBy: string;
  nicheName: string;
  createdAtMs: number;
}

interface CompletedNicheRecord {
  id: string;
  nicheName: string;
  completedBy: string;
  countedScanned: number;
  manualTarget: number | null;
  diff: number | null;
  completedAtMs: number;
}

interface ZipEntryInput {
  path: string;
  data: Uint8Array | string;
}

const SESSION_ID = 'sessao-ativa-loja';
const CHUNK_SIZE = 75;
const BATCH_LIMIT = 3;
const MAX_BATCH_SCAN_QTY = 5000;
const TARGET_CODE_LENGTH = 13;

// --- Gerador de arquivo ZIP sem dependência externa ---
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function toArrayBufferUint8(source: Uint8Array): Uint8Array<ArrayBuffer> {
  const ab = new ArrayBuffer(source.byteLength);
  const view = new Uint8Array(ab);
  view.set(source);
  return view;
}

function createZipBlob(entries: ZipEntryInput[]): Blob {
  const encoder = new TextEncoder();
  const parts: BlobPart[] = [];
  const centralParts: Uint8Array<ArrayBuffer>[] = [];
  let offset = 0;

  for (const entry of entries) {
    const normalizedPath = entry.path.replace(/^\/+/, '');
    const nameBytes = encoder.encode(normalizedPath);
    const rawData =
      typeof entry.data === 'string'
        ? encoder.encode(entry.data)
        : new Uint8Array(entry.data);
    const dataBytes = toArrayBufferUint8(rawData);

    const dataLen = dataBytes.length >>> 0;
    const nameLen = nameBytes.length >>> 0;
    const checksum = crc32(dataBytes) >>> 0;

    // Local file header (30 bytes + name)
    const localHeader = toArrayBufferUint8(new Uint8Array(30 + nameLen));
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8
    lv.setUint16(8, 0, true); // STORE (sem compressão)
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x0021, true);
    lv.setUint32(14, checksum, true);
    lv.setUint32(18, dataLen, true);
    lv.setUint32(22, dataLen, true);
    lv.setUint16(26, nameLen, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    parts.push(localHeader, dataBytes);

    // Central directory header (46 bytes + name)
    const centralHeader = toArrayBufferUint8(new Uint8Array(46 + nameLen));
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x0021, true);
    cv.setUint32(16, checksum, true);
    cv.setUint32(20, dataLen, true);
    cv.setUint32(24, dataLen, true);
    cv.setUint16(28, nameLen, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset >>> 0, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += 30 + nameLen + dataLen;
  }

  const centralSize = centralParts.reduce((acc, p) => acc + p.length, 0) >>> 0;
  const eocd = toArrayBufferUint8(new Uint8Array(22));
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset >>> 0, true);
  ev.setUint16(20, 0, true);

  parts.push(...centralParts, eocd);

  return new Blob(parts, { type: 'application/zip' });
}

function sanitizeFolderName(name: string) {
  const cleaned = String(name || 'Geral')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_');
  return cleaned || 'Geral';
}

function triggerBlobDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function normalizeHeader(h: string) {
  return String(h || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function normalizeCode(val: string) {
  const cleaned = String(val || '').trim();
  const withoutZeros = cleaned.replace(/^0+/, '');
  return withoutZeros || (cleaned ? '0' : '');
}

function standardizeTo13Digits(rawCode: string, matchedProduct?: ExpectedProduct) {
  const cleaned = String(rawCode || '').trim();
  const erpCandidate =
    matchedProduct?.codigoInterno?.trim() || matchedProduct?.ean?.trim() || '';

  if (erpCandidate.length === TARGET_CODE_LENGTH && /^\d+$/.test(erpCandidate)) {
    return erpCandidate;
  }

  return cleaned.padStart(TARGET_CODE_LENGTH, '0');
}

function parseNumberBR(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const cleaned = String(val || '')
    .replace(/\s/g, '')
    .replace('R$', '')
    .replace(/\.(?=\d{3}(?:,|$))/g, '')
    .replace(',', '.');
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function playTone(type: 'ok' | 'error') {
  try {
    const AudioCtx =
      window.AudioContext ||
      (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
    if (!AudioCtx) return;
    const ctx = new AudioCtx();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);
    if (type === 'ok') {
      osc.frequency.value = 880;
      gain.gain.value = 0.08;
      osc.start();
      osc.stop(ctx.currentTime + 0.08);
    } else {
      osc.type = 'sawtooth';
      osc.frequency.value = 210;
      gain.gain.value = 0.14;
      osc.start();
      osc.stop(ctx.currentTime + 0.28);
    }
  } catch {
    // ignora bloqueio de áudio do navegador
  }
}

export default function InventoryPage() {
  const [step, setStep] = useState<'upload' | 'scan' | 'report'>('upload');
  const [expectedList, setExpectedList] = useState<ExpectedProduct[]>([]);
  const [scans, setScans] = useState<ScanRecord[]>([]);
  const [completedNiches, setCompletedNiches] = useState<CompletedNicheRecord[]>([]);
  const [uploading, setUploading] = useState(false);
  const [savingScan, setSavingScan] = useState(false);
  const [resettingInventory, setResettingInventory] = useState(false);
  const [uploadProgress, setUploadProgress] = useState('');
  const [mappedInfo, setMappedInfo] = useState('');

  const [operatorName, setOperatorName] = useState('Operador 1');
  const [currentNiche, setCurrentNiche] = useState('Nicho A');
  const [nicheTargetInput, setNicheTargetInput] = useState('');
  const [nicheTarget, setNicheTarget] = useState<number | null>(null);
  const [nicheCount, setNicheCount] = useState(0);

  const [eanInput, setEanInput] = useState('');
  const [scanQtyInput, setScanQtyInput] = useState('1');
  const [alertMsg, setAlertMsg] = useState<{
    type: 'error' | 'warning' | 'success';
    text: string;
  } | null>(null);

  // Filtros e paginação do relatório
  const [brandSearch, setBrandSearch] = useState('');
  const [selectedBrand, setSelectedBrand] = useState('TODAS');
  const [selectedOperator, setSelectedOperator] = useState('TODOS');
  const [itemSearch, setItemSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState<
    'all' | 'diff' | 'missing' | 'surplus' | 'ok'
  >('all');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);

  // Rastreador de código por nicho
  const [traceCodeInput, setTraceCodeInput] = useState('');

  // Detalhes dos códigos bipados de um nicho específico
  const [selectedNicheDetail, setSelectedNicheDetail] = useState<string | null>(null);

  // Modal de reset completo do inventário
  const [showResetModal, setShowResetModal] = useState(false);
  const [removeActiveSheet, setRemoveActiveSheet] = useState(false);
  const [saveAllReports, setSaveAllReports] = useState(true);

  const scanInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const qBlocks = query(
      collection(db, 'inventory_expected_blocks'),
      where('sessionId', '==', SESSION_ID)
    );
    const unsubExpected = onSnapshot(
      qBlocks,
      (snap) => {
        const blocks: { blockIndex: number; items: ExpectedProduct[] }[] = [];
        snap.docs.forEach((d) => {
          const data = d.data();
          if (Array.isArray(data.items)) {
            const expanded: ExpectedProduct[] = (data.items as CompactProduct[]).map((c) => ({
              ean: String(c.e || ''),
              codigoInterno: String(c.i || ''),
              referencia: String(c.r || ''),
              marca: String(c.m || 'Sem Marca'),
              preco: Number(c.p || 0),
              expectedQty: Number(c.q || 0),
            }));
            blocks.push({
              blockIndex: Number(data.blockIndex ?? 0),
              items: expanded,
            });
          }
        });
        blocks.sort((a, b) => a.blockIndex - b.blockIndex);
        setExpectedList(blocks.flatMap((b) => b.items));
      },
      (err) => {
        console.error('Erro no listener de blocos ERP:', err);
        setAlertMsg({
          type: 'error',
          text: `Erro ao ler base ERP no Firestore: ${err.message}`,
        });
      }
    );

    const qScans = query(
      collection(db, 'inventory_scans'),
      where('sessionId', '==', SESSION_ID),
      limit(5000)
    );
    const unsubScans = onSnapshot(
      qScans,
      (snap) => {
        const list: ScanRecord[] = snap.docs
          .map((d) => {
            const data = d.data();
            return {
              id: d.id,
              ean: String(data.ean || ''),
              scannedBy: String(data.scannedBy || ''),
              nicheName: String(data.nicheName || 'Geral'),
              createdAtMs: Number(data.createdAtMs || 0),
            };
          })
          .sort((a, b) => b.createdAtMs - a.createdAtMs);
        setScans(list);
      },
      (err) => {
        console.error('Erro no listener de scans:', err);
        setAlertMsg({
          type: 'error',
          text: `Falha ao ler bipes no Firestore: ${err.message}`,
        });
      }
    );

    const qNiches = query(
      collection(db, 'inventory_niches'),
      where('sessionId', '==', SESSION_ID),
      limit(1000)
    );
    const unsubNiches = onSnapshot(
      qNiches,
      (snap) => {
        const list: CompletedNicheRecord[] = snap.docs
          .map((d) => {
            const data = d.data();
            return {
              id: d.id,
              nicheName: String(data.nicheName || 'Nicho'),
              completedBy: String(data.completedBy || 'Operador'),
              countedScanned: Number(data.countedScanned || 0),
              manualTarget:
                data.manualTarget === null || data.manualTarget === undefined
                  ? null
                  : Number(data.manualTarget),
              diff:
                data.diff === null || data.diff === undefined ? null : Number(data.diff),
              completedAtMs: Number(data.completedAtMs || 0),
            };
          })
          .sort((a, b) => b.completedAtMs - a.completedAtMs);
        setCompletedNiches(list);
      },
      (err) => {
        console.error('Erro no listener de nichos:', err);
      }
    );

    return () => {
      unsubExpected();
      unsubScans();
      unsubNiches();
    };
  }, []);

  useEffect(() => {
    if (step === 'scan') {
      scanInputRef.current?.focus();
    }
  }, [step, nicheCount]);

  useEffect(() => {
    setCurrentPage(1);
  }, [brandSearch, selectedBrand, selectedOperator, itemSearch, statusFilter, pageSize]);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploading(true);
    setUploadProgress('Lendo arquivo da planilha...');
    setAlertMsg(null);

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: 'array', raw: false });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const aoa = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        raw: false,
        defval: '',
      }) as string[][];

      if (!aoa || aoa.length < 2) {
        setAlertMsg({ type: 'error', text: 'Planilha vazia ou sem dados.' });
        return;
      }

      const headers = aoa[0].map((h, idx) => String(h || '').trim() || `Col_${idx + 1}`);
      const normHeaders = headers.map((h) => normalizeHeader(h));

      const findCol = (exactCandidates: string[], partialCandidates: string[], fallbackIdx: number) => {
        const exactIdx = normHeaders.findIndex((nh) => exactCandidates.includes(nh));
        if (exactIdx !== -1) return exactIdx;
        const partialIdx = normHeaders.findIndex((nh) =>
          partialCandidates.some((pc) => nh.includes(pc))
        );
        if (partialIdx !== -1) return partialIdx;
        return fallbackIdx < headers.length ? fallbackIdx : 0;
      };

      const idxRef = findCol(
        ['referenciamodelo', 'referencia', 'ref', 'modelo'],
        ['referencia', 'modelo'],
        0
      );
      const idxMarca = findCol(
        ['marca', 'brand', 'fabricante', 'grife'],
        ['marca', 'brand', 'fabricante', 'grife'],
        1
      );
      const idxInterno = findCol(
        ['codigointerno', 'codigo', 'codigoproduto', 'sku'],
        ['interno', 'sku'],
        2
      );
      const idxQtd = findCol(
        ['saldodisponivel', 'quantidade', 'qtd', 'estoque', 'saldo'],
        ['saldo', 'qtd', 'estoque'],
        3
      );
      const idxPreco = findCol(
        ['precovenda', 'preco', 'precovendainicial', 'valor'],
        ['precovenda', 'preco', 'valor'],
        5
      );
      const idxEan = findCol(
        ['codigoean', 'ean', 'codigobarras', 'barcode', 'gtin'],
        ['ean', 'barra', 'barcode'],
        6
      );

      setMappedInfo(
        `Colunas detectadas — Ref: "${headers[idxRef]}" | Marca: "${headers[idxMarca]}" | Cód. Interno: "${headers[idxInterno]}" | Saldo: "${headers[idxQtd]}" | Preço: "${headers[idxPreco]}" | EAN: "${headers[idxEan]}"`
      );

      const consolidated = new Map<string, ExpectedProduct>();
      for (let i = 1; i < aoa.length; i++) {
        const row = aoa[i];
        if (!row || row.every((c) => String(c || '').trim() === '')) continue;

        const codigoInterno = String(row[idxInterno] ?? '').replace(/\s+/g, '').trim();
        const ean = String(row[idxEan] ?? '').replace(/\s+/g, '').trim();
        const key = normalizeCode(codigoInterno) || normalizeCode(ean) || `linha_${i + 1}`;

        const referencia = String(row[idxRef] ?? '').trim();
        const marca = String(row[idxMarca] ?? '').trim() || 'Sem Marca';
        const preco = parseNumberBR(row[idxPreco]);
        const qty = Math.trunc(parseNumberBR(row[idxQtd]));

        if (consolidated.has(key)) {
          const prev = consolidated.get(key)!;
          consolidated.set(key, {
            ...prev,
            expectedQty: prev.expectedQty + qty,
            ean: prev.ean || ean,
            codigoInterno: prev.codigoInterno || codigoInterno,
            referencia: prev.referencia || referencia,
            marca: prev.marca !== 'Sem Marca' ? prev.marca : marca,
            preco: prev.preco || preco,
          });
        } else {
          consolidated.set(key, {
            ean,
            codigoInterno,
            referencia,
            marca,
            preco,
            expectedQty: qty,
          });
        }
      }

      const entries = Array.from(consolidated.values());
      const compactEntries: CompactProduct[] = entries.map((item) => ({
        e: item.ean,
        i: item.codigoInterno,
        r: item.referencia,
        m: item.marca,
        p: item.preco,
        q: item.expectedQty,
      }));

      const chunks: CompactProduct[][] = [];
      for (let i = 0; i < compactEntries.length; i += CHUNK_SIZE) {
        chunks.push(compactEntries.slice(i, i + CHUNK_SIZE));
      }

      const oldSnap = await getDocs(
        query(collection(db, 'inventory_expected_blocks'), where('sessionId', '==', SESSION_ID))
      );
      const oldDocs = oldSnap.docs;
      for (let i = 0; i < oldDocs.length; i += 400) {
        const batch = writeBatch(db);
        oldDocs.slice(i, i + 400).forEach((d) => batch.delete(d.ref));
        await batch.commit();
      }

      for (let i = 0; i < chunks.length; i += BATCH_LIMIT) {
        const subChunks = chunks.slice(i, i + BATCH_LIMIT);
        const batch = writeBatch(db);

        subChunks.forEach((items, offset) => {
          const blockIndex = i + offset;
          const docId = `${SESSION_ID}_block_${String(blockIndex).padStart(4, '0')}`;
          const refDoc = doc(db, 'inventory_expected_blocks', docId);
          batch.set(refDoc, {
            sessionId: SESSION_ID,
            blockIndex,
            items,
          });
        });

        await batch.commit();
        const doneCount = Math.min(entries.length, (i + BATCH_LIMIT) * CHUNK_SIZE);
        setUploadProgress(`Sincronizando na nuvem: ${doneCount} de ${entries.length} produtos...`);
      }

      setExpectedList(entries);
      setAlertMsg({
        type: 'success',
        text: `Planilha carregada! ${entries.length} produtos importados em ${chunks.length} blocos.`,
      });
      setStep('scan');
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      console.error('Erro ao importar planilha:', err);
      setAlertMsg({
        type: 'error',
        text: `Erro ao importar planilha: ${msg}`,
      });
    } finally {
      setUploading(false);
      setUploadProgress('');
      e.target.value = '';
    }
  };

  const handleScanSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (savingScan) return;

    const code = eanInput.trim();
    if (!code) return;

    const parsedQty = parseInt(scanQtyInput.trim(), 10);
    if (!Number.isFinite(parsedQty) || parsedQty < 1 || parsedQty > MAX_BATCH_SCAN_QTY) {
      playTone('error');
      setAlertMsg({
        type: 'error',
        text: `Quantidade inválida! Informe um número inteiro entre 1 e ${MAX_BATCH_SCAN_QTY}.`,
      });
      return;
    }

    if (!/^\d{1,13}$/.test(code)) {
      playTone('error');
      setAlertMsg({
        type: 'error',
        text: `Código inválido ("${code}")! Informe apenas dígitos numéricos (até 13 caracteres). Não foi contabilizado.`,
      });
      setEanInput('');
      scanInputRef.current?.focus();
      return;
    }

    const normalizedCode = normalizeCode(code);
    const matchedProduct = expectedList.find(
      (p) =>
        normalizeCode(p.ean) === normalizedCode ||
        normalizeCode(p.codigoInterno) === normalizedCode
    );
    const existsInErp = Boolean(matchedProduct);
    const standardizedCode = standardizeTo13Digits(code, matchedProduct);

    const baseTimeMs = Date.now();
    const nicheLabel = (currentNiche || 'Geral').trim();
    const actor = (operatorName || 'Operador').trim();

    setSavingScan(true);
    try {
      if (parsedQty === 1) {
        await addDoc(collection(db, 'inventory_scans'), {
          sessionId: SESSION_ID,
          ean: standardizedCode,
          scannedBy: actor,
          nicheName: nicheLabel,
          createdAtMs: baseTimeMs,
          createdAt: serverTimestamp(),
        });
      } else {
        for (let i = 0; i < parsedQty; i += 400) {
          const batch = writeBatch(db);
          const end = Math.min(parsedQty, i + 400);
          for (let j = i; j < end; j++) {
            const refDoc = doc(collection(db, 'inventory_scans'));
            batch.set(refDoc, {
              sessionId: SESSION_ID,
              ean: standardizedCode,
              scannedBy: actor,
              nicheName: nicheLabel,
              createdAtMs: baseTimeMs + j,
              createdAt: serverTimestamp(),
            });
          }
          await batch.commit();
        }
      }

      setNicheCount((c) => c + parsedQty);
      playTone('ok');

      const qtdLabel = parsedQty > 1 ? `${parsedQty}x ` : '';
      const paddedNote =
        standardizedCode !== code ? ` (padronizado: ${standardizedCode})` : '';
      setAlertMsg(
        existsInErp
          ? {
              type: 'success',
              text: `Bipado ${qtdLabel}código ${code}${paddedNote} em ${nicheLabel}.`,
            }
          : {
              type: 'warning',
              text: `${qtdLabel}código válido (${code}${paddedNote}) bipado em ${nicheLabel}, mas NÃO consta na planilha do ERP.`,
            }
      );
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      console.error('Erro ao salvar bipe:', err);
      playTone('error');
      setAlertMsg({
        type: 'error',
        text: `Não foi possível salvar no Firestore: ${msg}`,
      });
    } finally {
      setSavingScan(false);
      setEanInput('');
      setScanQtyInput('1');
      scanInputRef.current?.focus();
    }
  };

  const handleDeleteLastScan = async () => {
    const myLast = scans.find((s) => s.scannedBy === operatorName.trim());
    if (!myLast) {
      setAlertMsg({
        type: 'warning',
        text: 'Nenhum bipe recente encontrado para este operador.',
      });
      return;
    }
    await deleteDoc(doc(db, 'inventory_scans', myLast.id));
    if (myLast.nicheName === currentNiche.trim() && nicheCount > 0) {
      setNicheCount((c) => c - 1);
    }
    setAlertMsg({ type: 'success', text: `Último bipe (${myLast.ean}) excluído.` });
    scanInputRef.current?.focus();
  };

  const handleDeleteSingleScan = async (scan: ScanRecord) => {
    await deleteDoc(doc(db, 'inventory_scans', scan.id));
    if (
      scan.scannedBy === operatorName.trim() &&
      scan.nicheName === currentNiche.trim() &&
      nicheCount > 0
    ) {
      setNicheCount((c) => c - 1);
    }
    setAlertMsg({ type: 'success', text: `Bipe ${scan.ean} removido.` });
    scanInputRef.current?.focus();
  };

  const handleDeleteCompletedNiche = async (nicheId: string, nicheName: string) => {
    const cleanNiche = nicheName.trim();
    const scansToDelete = scans.filter(
      (s) => (s.nicheName || 'Geral').trim() === cleanNiche
    );

    const ok = window.confirm(
      `Excluir o nicho "${cleanNiche}" também removerá ${scansToDelete.length} código(s) bipado(s) desse nicho e reduzirá o total do relatório. Deseja continuar?`
    );
    if (!ok) return;

    try {
      for (let i = 0; i < scansToDelete.length; i += 400) {
        const batch = writeBatch(db);
        scansToDelete.slice(i, i + 400).forEach((s) => {
          batch.delete(doc(db, 'inventory_scans', s.id));
        });
        await batch.commit();
      }

      await deleteDoc(doc(db, 'inventory_niches', nicheId));

      if (currentNiche.trim() === cleanNiche) {
        setNicheCount(0);
      }

      if (selectedNicheDetail?.trim() === cleanNiche) {
        setSelectedNicheDetail(null);
      }

      setAlertMsg({
        type: 'success',
        text: `Nicho "${cleanNiche}" e ${scansToDelete.length} código(s) bipado(s) removidos. Relatório atualizado.`,
      });
    } catch (err) {
      console.error('Erro ao excluir nicho e bipes:', err);
      setAlertMsg({
        type: 'error',
        text: 'Erro ao excluir o nicho e seus bipes no Firestore.',
      });
    }
  };

  const handleFinishAndNextNiche = async () => {
    const nicheLabel = (currentNiche || 'Nicho sem nome').trim();
    const actor = (operatorName || 'Operador').trim();
    const targetNum = nicheTargetInput.trim()
      ? Math.max(0, parseInt(nicheTargetInput, 10) || 0)
      : nicheTarget;

    if (targetNum !== null && nicheCount !== targetNum) {
      const diff = nicheCount - targetNum;
      const ok = window.confirm(
        `No ${nicheLabel} você contou ${targetNum} itens e bipou ${nicheCount} (diferença de ${
          diff > 0 ? `+${diff}` : diff
        }). Deseja fechar este nicho e salvar mesmo assim?`
      );
      if (!ok) return;
    }

    const completedAtMs = Date.now();
    const diffVal = targetNum !== null ? nicheCount - targetNum : null;

    try {
      await addDoc(collection(db, 'inventory_niches'), {
        sessionId: SESSION_ID,
        nicheName: nicheLabel,
        completedBy: actor,
        countedScanned: nicheCount,
        manualTarget: targetNum,
        diff: diffVal,
        completedAtMs,
        completedAt: serverTimestamp(),
      });
    } catch (err) {
      console.error('Erro ao salvar nicho concluído:', err);
      setAlertMsg({
        type: 'error',
        text: 'Atenção: o nicho avançou na tela, mas houve falha ao gravar o registro na nuvem.',
      });
    }

    const matchLetter = nicheLabel.match(/^(.*?)([A-Za-z])$/);
    if (matchLetter) {
      const prefix = matchLetter[1];
      const charCode = matchLetter[2].charCodeAt(0);
      const nextChar = String.fromCharCode(charCode + 1);
      setCurrentNiche(`${prefix}${nextChar}`);
    } else {
      setCurrentNiche('');
    }

    setNicheCount(0);
    setNicheTarget(null);
    setNicheTargetInput('');
    scanInputRef.current?.focus();
  };

  const totalExpectedQty = useMemo(
    () => expectedList.reduce((acc, item) => acc + item.expectedQty, 0),
    [expectedList]
  );

  const totalScannedQty = scans.length;
  const progressPct =
    totalExpectedQty > 0 ? Math.min(100, (totalScannedQty / totalExpectedQty) * 100) : 0;

  const allOperators = useMemo(() => {
    const set = new Set<string>();
    scans.forEach((s) => {
      if (s.scannedBy.trim()) set.add(s.scannedBy.trim());
    });
    completedNiches.forEach((n) => {
      if (n.completedBy.trim()) set.add(n.completedBy.trim());
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }, [scans, completedNiches]);

  const scansForReport = useMemo(() => {
    if (selectedOperator === 'TODOS') return scans;
    return scans.filter((s) => s.scannedBy.trim() === selectedOperator);
  }, [scans, selectedOperator]);

  const scanCountByNormCode = useMemo(() => {
    const map = new Map<string, number>();
    for (const s of scansForReport) {
      const key = normalizeCode(s.ean);
      if (!key) continue;
      map.set(key, (map.get(key) || 0) + 1);
    }
    return map;
  }, [scansForReport]);

  const scanCountByNiche = useMemo(() => {
    const map = new Map<string, number>();
    for (const s of scans) {
      const key = (s.nicheName || 'Geral').trim();
      map.set(key, (map.get(key) || 0) + 1);
    }
    return map;
  }, [scans]);

  const consolidatedReport = useMemo(() => {
    const map = new Map<
      string,
      {
        key: string;
        ean: string;
        codigoInterno: string;
        referencia: string;
        marca: string;
        preco: number;
        expectedQty: number;
        scannedQty: number;
      }
    >();

    for (const exp of expectedList) {
      const normInterno = normalizeCode(exp.codigoInterno);
      const normEan = normalizeCode(exp.ean);
      const key = normInterno || normEan || `${exp.referencia}_${exp.marca}`;

      const existing = map.get(key);
      if (existing) {
        existing.expectedQty += exp.expectedQty;
        if (!existing.ean && exp.ean) existing.ean = exp.ean;
        if (!existing.codigoInterno && exp.codigoInterno) existing.codigoInterno = exp.codigoInterno;
      } else {
        const scannedQty =
          (normInterno ? scanCountByNormCode.get(normInterno) || 0 : 0) +
          (normEan && normEan !== normInterno ? scanCountByNormCode.get(normEan) || 0 : 0);

        map.set(key, {
          key,
          ean: exp.ean,
          codigoInterno: exp.codigoInterno,
          referencia: exp.referencia,
          marca: exp.marca,
          preco: exp.preco,
          expectedQty: exp.expectedQty,
          scannedQty,
        });
      }
    }

    for (const [normCode, scannedQty] of scanCountByNormCode.entries()) {
      const alreadyMatched = Array.from(map.values()).some(
        (item) =>
          normalizeCode(item.codigoInterno) === normCode || normalizeCode(item.ean) === normCode
      );
      if (!alreadyMatched) {
        const originalSample =
          scansForReport.find((s) => normalizeCode(s.ean) === normCode)?.ean ||
          normCode.padStart(TARGET_CODE_LENGTH, '0');
        map.set(`unlisted_${normCode}`, {
          key: `unlisted_${normCode}`,
          ean: originalSample,
          codigoInterno: '-',
          referencia: 'NÃO CADASTRADO NO ERP',
          marca: 'Sem Marca',
          preco: 0,
          expectedQty: 0,
          scannedQty,
        });
      }
    }

    return Array.from(map.values()).map((r) => {
      const diff = r.scannedQty - r.expectedQty;
      return {
        ...r,
        diff,
        financialDiff: diff * r.preco,
      };
    });
  }, [expectedList, scansForReport, scanCountByNormCode]);

  const allBrands = useMemo(() => {
    const set = new Set(consolidatedReport.map((r) => r.marca));
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  }, [consolidatedReport]);

  const searchableBrands = useMemo(() => {
    const q = brandSearch.trim().toLowerCase();
    if (!q) return allBrands;
    return allBrands.filter((b) => b.toLowerCase().includes(q));
  }, [allBrands, brandSearch]);

  const filteredReport = useMemo(() => {
    const bQuery = brandSearch.trim().toLowerCase();
    const iQuery = itemSearch.trim().toLowerCase();

    return consolidatedReport.filter((r) => {
      if (selectedOperator !== 'TODOS' && r.scannedQty === 0) return false;

      if (selectedBrand !== 'TODAS' && r.marca !== selectedBrand) return false;
      if (bQuery && !r.marca.toLowerCase().includes(bQuery)) return false;

      if (iQuery) {
        const matchCode =
          r.codigoInterno.toLowerCase().includes(iQuery) ||
          normalizeCode(r.codigoInterno).toLowerCase().includes(iQuery) ||
          r.ean.toLowerCase().includes(iQuery) ||
          normalizeCode(r.ean).toLowerCase().includes(iQuery) ||
          r.referencia.toLowerCase().includes(iQuery);
        if (!matchCode) return false;
      }

      if (statusFilter === 'diff') return r.diff !== 0;
      if (statusFilter === 'missing') return r.diff < 0;
      if (statusFilter === 'surplus') return r.diff > 0;
      if (statusFilter === 'ok') return r.diff === 0 && r.expectedQty > 0;
      return true;
    });
  }, [
    consolidatedReport,
    selectedOperator,
    selectedBrand,
    brandSearch,
    itemSearch,
    statusFilter,
  ]);

  const filteredCompletedNiches = useMemo(() => {
    if (selectedOperator === 'TODOS') return completedNiches;
    return completedNiches.filter((n) => n.completedBy.trim() === selectedOperator);
  }, [completedNiches, selectedOperator]);

  const selectedNicheScans = useMemo(() => {
    if (!selectedNicheDetail) return [];
    const target = selectedNicheDetail.trim();
    return scans.filter((s) => (s.nicheName || 'Geral').trim() === target);
  }, [scans, selectedNicheDetail]);

  const tracedScans = useMemo(() => {
    const q = traceCodeInput.trim();
    if (!q) return [];
    const normQ = normalizeCode(q);
    return scans.filter(
      (s) => s.ean.includes(q) || (normQ !== '' && normalizeCode(s.ean) === normQ)
    );
  }, [scans, traceCodeInput]);

  const totalPages = Math.max(1, Math.ceil(filteredReport.length / pageSize));
  const safeCurrentPage = Math.min(currentPage, totalPages);

  const paginatedReport = useMemo(() => {
    const startIdx = (safeCurrentPage - 1) * pageSize;
    return filteredReport.slice(startIdx, startIdx + pageSize);
  }, [filteredReport, safeCurrentPage, pageSize]);

  const handleDownloadTxt = () => {
    const chronological = [...scans].reverse();
    const content = chronological.map((s) => s.ean).join('\n');
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    triggerBlobDownload(blob, `codigos-bipados-${new Date().toISOString().slice(0, 10)}.txt`);
  };

  const handleDownloadNicheTxt = (nicheName: string, nicheScans: ScanRecord[]) => {
    const chronological = [...nicheScans].reverse();
    const content = chronological.map((s) => s.ean).join('\n');
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const safeName = sanitizeFolderName(nicheName);
    triggerBlobDownload(blob, `nicho-${safeName}-${new Date().toISOString().slice(0, 10)}.txt`);
  };

  const buildNichesZipEntries = (): ZipEntryInput[] => {
    const grouped = new Map<string, { displayName: string; list: ScanRecord[] }>();

    for (const s of scans) {
      const displayName = (s.nicheName || 'Geral').trim() || 'Geral';
      const folderKey = sanitizeFolderName(displayName);
      const current = grouped.get(folderKey) || { displayName, list: [] };
      current.list.push(s);
      grouped.set(folderKey, current);
    }

    for (const n of completedNiches) {
      const displayName = (n.nicheName || 'Nicho').trim() || 'Nicho';
      const folderKey = sanitizeFolderName(displayName);
      if (!grouped.has(folderKey)) {
        grouped.set(folderKey, { displayName, list: [] });
      }
    }

    const entries: ZipEntryInput[] = [];
    for (const [folderKey, { list }] of grouped.entries()) {
      const chronological = [...list].reverse();
      const txtContent = chronological.map((item) => item.ean).join('\n');
      entries.push({
        path: `${folderKey}/${folderKey}.txt`,
        data: txtContent,
      });
    }

    return entries;
  };

  const handleDownloadAllNichesZip = () => {
    const entries = buildNichesZipEntries();
    if (entries.length === 0) {
      setAlertMsg({
        type: 'warning',
        text: 'Não há nichos ou códigos bipados para gerar o arquivo ZIP.',
      });
      return;
    }

    const zipBlob = createZipBlob(entries);
    triggerBlobDownload(zipBlob, `nichos-separados-${new Date().toISOString().slice(0, 10)}.zip`);
  };

  const buildFullInventoryZipBlob = (): Blob => {
    const today = new Date().toISOString().slice(0, 10);
    const entries: ZipEntryInput[] = [];

    // 1. TXT geral com todos os códigos bipados
    const chronologicalScans = [...scans].reverse();
    entries.push({
      path: `codigos-bipados-${today}.txt`,
      data: chronologicalScans.map((s) => s.ean).join('\n'),
    });

    // 2. Relatório geral em XLSX
    const reportRows = consolidatedReport.map((r) => ({
      Codigo_Interno: r.codigoInterno,
      EAN: r.ean,
      Referencia: r.referencia,
      Marca: r.marca,
      Preco: r.preco,
      Qtd_ERP: r.expectedQty,
      Qtd_Bipada: r.scannedQty,
      Divergencia: r.diff,
      Impacto_Financeiro: Number(r.financialDiff.toFixed(2)),
    }));
    const wsReport = XLSX.utils.json_to_sheet(reportRows);
    const wbReport = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbReport, wsReport, 'Inventario');
    const reportXlsxRaw = XLSX.write(wbReport, { bookType: 'xlsx', type: 'array' });
    const reportXlsxBytes = new Uint8Array(reportXlsxRaw as ArrayBuffer);
    entries.push({
      path: `relatorio-inventario-${today}.xlsx`,
      data: reportXlsxBytes,
    });

    // 3. Relatório de nichos concluídos em XLSX
    const nicheRows = completedNiches.map((n) => {
      const currentNicheScans = scanCountByNiche.get(n.nicheName.trim()) || 0;
      const currentDiff = n.manualTarget !== null ? currentNicheScans - n.manualTarget : '';
      return {
        Nicho: n.nicheName,
        Responsavel: n.completedBy,
        Bipados_Atuais: currentNicheScans,
        Bipados_Fechamento: n.countedScanned,
        Contado_Manual: n.manualTarget ?? '',
        Diferenca_Atual: currentDiff,
        Data_Hora: new Date(n.completedAtMs).toLocaleString('pt-BR'),
      };
    });
    const wsNiches = XLSX.utils.json_to_sheet(nicheRows);
    const wbNiches = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wbNiches, wsNiches, 'Nichos_Concluidos');
    const nichesXlsxRaw = XLSX.write(wbNiches, { bookType: 'xlsx', type: 'array' });
    const nichesXlsxBytes = new Uint8Array(nichesXlsxRaw as ArrayBuffer);
    entries.push({
      path: `nichos-concluidos-${today}.xlsx`,
      data: nichesXlsxBytes,
    });

    // 4. Cada nicho em sua própria pasta com seu TXT
    for (const nicheEntry of buildNichesZipEntries()) {
      entries.push({
        path: `nichos/${nicheEntry.path}`,
        data: nicheEntry.data,
      });
    }

    return createZipBlob(entries);
  };

  const handleDownloadExcel = () => {
    const rows = filteredReport.map((r) => ({
      Codigo_Interno: r.codigoInterno,
      EAN: r.ean,
      Referencia: r.referencia,
      Marca: r.marca,
      Preco: r.preco,
      Qtd_ERP: r.expectedQty,
      Qtd_Bipada: r.scannedQty,
      Divergencia: r.diff,
      Impacto_Financeiro: Number(r.financialDiff.toFixed(2)),
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Inventario');
    XLSX.writeFile(wb, `relatorio-inventario-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleDownloadNichesExcel = () => {
    const rows = filteredCompletedNiches.map((n) => {
      const currentNicheScans = scanCountByNiche.get(n.nicheName.trim()) || 0;
      const currentDiff = n.manualTarget !== null ? currentNicheScans - n.manualTarget : '';
      return {
        Nicho: n.nicheName,
        Responsavel: n.completedBy,
        Bipados_Atuais: currentNicheScans,
        Bipados_Fechamento: n.countedScanned,
        Contado_Manual: n.manualTarget ?? '',
        Diferenca_Atual: currentDiff,
        Data_Hora: new Date(n.completedAtMs).toLocaleString('pt-BR'),
      };
    });
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Nichos_Concluidos');
    XLSX.writeFile(wb, `nichos-concluidos-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const deleteDocsInBatches = async (collectionName: string) => {
    const snap = await getDocs(
      query(collection(db, collectionName), where('sessionId', '==', SESSION_ID))
    );
    const docsList = snap.docs;
    for (let i = 0; i < docsList.length; i += 400) {
      const batch = writeBatch(db);
      docsList.slice(i, i + 400).forEach((d) => batch.delete(d.ref));
      await batch.commit();
    }
  };

  const handleConfirmResetInventory = async () => {
    if (resettingInventory) return;
    setResettingInventory(true);
    setAlertMsg(null);

    try {
      if (saveAllReports) {
        const zipBlob = buildFullInventoryZipBlob();
        triggerBlobDownload(
          zipBlob,
          `backup-inventario-completo-${new Date().toISOString().slice(0, 10)}.zip`
        );
      }

      await deleteDocsInBatches('inventory_scans');
      await deleteDocsInBatches('inventory_niches');

      if (removeActiveSheet) {
        await deleteDocsInBatches('inventory_expected_blocks');
        setExpectedList([]);
        setMappedInfo('');
        setStep('upload');
      } else {
        setStep('scan');
      }

      setNicheCount(0);
      setNicheTarget(null);
      setNicheTargetInput('');
      setSelectedNicheDetail(null);
      setTraceCodeInput('');
      setShowResetModal(false);

      setAlertMsg({
        type: 'success',
        text: removeActiveSheet
          ? 'Inventário zerado e planilha ativa removida.'
          : 'Inventário zerado do zero, mantendo a planilha ERP ativa.',
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      console.error('Erro ao zerar inventário:', err);
      setAlertMsg({
        type: 'error',
        text: `Erro ao zerar o inventário: ${msg}`,
      });
    } finally {
      setResettingInventory(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-950 text-slate-100 p-4 md:p-8">
      <div className="max-w-7xl mx-auto space-y-6">
        <header className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 border-b border-slate-800 pb-5">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-white">
              Inventário de Loja — Colaborativo Online
            </h1>
            <p className="text-sm text-slate-400">
              Carga ERP, bipagem ao vivo, controle por nicho, relatório paginado e exportação TXT/ZIP.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              onClick={() => setStep('upload')}
              className={`px-4 py-2 rounded-lg text-sm font-medium transition ${
                step === 'upload'
                  ? 'bg-emerald-600 text-white'
                  : 'bg-slate-800 text-slate-300 hover:bg-slate-700'
              }`}
            >
              1. Planilha ERP
            </button>
            <button
              onClick={() => setStep('scan')}
              className={`px-4 py-2 rounded-lg text-sm font-medium transition ${
                step === 'scan'
                  ? 'bg-emerald-600 text-white'
                  : 'bg-slate-800 text-slate-300 hover:bg-slate-700'
              }`}
            >
              2. Bipagem ({totalScannedQty})
            </button>
            <button
              onClick={() => setStep('report')}
              className={`px-4 py-2 rounded-lg text-sm font-medium transition ${
                step === 'report'
                  ? 'bg-emerald-600 text-white'
                  : 'bg-slate-800 text-slate-300 hover:bg-slate-700'
              }`}
            >
              3. Relatório & TXT
            </button>
            <button
              type="button"
              onClick={() => setShowResetModal(true)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-rose-950/80 hover:bg-rose-900 border border-rose-700/70 text-rose-200 text-sm font-medium transition"
            >
              <Eraser className="w-4 h-4" />
              Zerar Inventário
            </button>
          </div>
        </header>

        <section className="bg-slate-900 border border-slate-800 rounded-xl p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2 text-sm">
            <div className="flex flex-wrap items-center gap-4">
              <span>
                Produtos na Lista ERP: <strong className="text-white">{expectedList.length}</strong> SKUs /{' '}
                <strong className="text-white">{totalExpectedQty}</strong> un.
              </span>
              <span>
                Total Bipado (Equipe): <strong className="text-emerald-400">{totalScannedQty}</strong> un.
              </span>
              <span>
                Nichos Concluídos: <strong className="text-sky-400">{completedNiches.length}</strong>
              </span>
            </div>
            <span className="font-semibold text-emerald-400">{progressPct.toFixed(1)}%</span>
          </div>
          <div className="w-full h-3 bg-slate-800 rounded-full overflow-hidden">
            <div
              className="h-full bg-emerald-500 transition-all duration-300"
              style={{ width: `${progressPct}%` }}
            />
          </div>
          {mappedInfo && <p className="text-xs text-slate-400">{mappedInfo}</p>}
        </section>

        {alertMsg && (
          <div
            className={`p-4 rounded-xl border flex items-center gap-3 text-sm ${
              alertMsg.type === 'error'
                ? 'bg-red-950/70 border-red-700 text-red-200'
                : alertMsg.type === 'warning'
                ? 'bg-amber-950/70 border-amber-700 text-amber-200'
                : 'bg-emerald-950/60 border-emerald-700 text-emerald-200'
            }`}
          >
            {alertMsg.type === 'error' ? (
              <AlertTriangle className="w-5 h-5 shrink-0 text-red-400" />
            ) : (
              <CheckCircle2 className="w-5 h-5 shrink-0 text-emerald-400" />
            )}
            <span>{alertMsg.text}</span>
          </div>
        )}

        {step === 'upload' && (
          <section className="bg-slate-900 border border-slate-800 rounded-xl p-8 text-center space-y-4">
            <div className="w-14 h-14 rounded-full bg-emerald-500/10 text-emerald-400 flex items-center justify-center mx-auto">
              <Upload className="w-7 h-7" />
            </div>
            <h2 className="text-xl font-semibold">Passo 1: Enviar Planilha de Produtos do ERP</h2>
            <p className="text-sm text-slate-400 max-w-xl mx-auto">
              Selecione o arquivo (.xlsx ou .csv) contendo Referência/Modelo, Marca, CodigoInterno, SaldoDisponivel,
              Preço Venda e Código EAN.
            </p>

            {uploadProgress && (
              <p className="text-sm font-medium text-emerald-400">{uploadProgress}</p>
            )}

            <div className="pt-2">
              <label className="inline-flex items-center gap-2 px-6 py-3 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white font-medium cursor-pointer transition">
                <Upload className="w-4 h-4" />
                <span>{uploading ? 'Importando...' : 'Selecionar Planilha (.xlsx / .csv)'}</span>
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={handleFileUpload}
                  disabled={uploading}
                  className="hidden"
                />
              </label>
            </div>
          </section>
        )}

        {step === 'scan' && (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
            <div className="lg:col-span-2 space-y-6">
              <section className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-5">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div className="flex items-center gap-2 text-sm text-slate-300">
                    <Users className="w-4 h-4 text-emerald-400" />
                    <input
                      type="text"
                      value={operatorName}
                      onChange={(e) => setOperatorName(e.target.value)}
                      placeholder="Operador ou Dupla (ex: Dupla 1 - João/Ana)"
                      className="bg-slate-800 border border-slate-700 rounded-lg px-3 py-1.5 text-white text-sm min-w-[220px]"
                    />
                  </div>

                  <div className="flex gap-2">
                    <button
                      type="button"
                      onClick={handleDeleteLastScan}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-rose-950/80 hover:bg-rose-900 border border-rose-700/60 text-rose-200 text-xs font-medium transition"
                    >
                      <Undo2 className="w-3.5 h-3.5" />
                      Excluir Último Código
                    </button>
                  </div>
                </div>

                {/* Bloco de Nicho e Contagem logo acima do campo de bipar */}
                <div className="bg-slate-950/90 border border-slate-800 rounded-xl p-4 space-y-3">
                  <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-sky-400">
                    <Layers className="w-4 h-4" />
                    <span>Defina o nicho e a contagem antes de bipar</span>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
                    <div className="sm:col-span-2">
                      <label className="block text-xs text-slate-400 mb-1">
                        Nome do Nicho / Estante
                      </label>
                      <input
                        type="text"
                        value={currentNiche}
                        onChange={(e) => setCurrentNiche(e.target.value)}
                        placeholder="Ex: Nicho A"
                        className="w-full px-3 py-2 bg-slate-900 border border-slate-700 focus:border-sky-500 rounded-lg text-sm font-medium text-white outline-none"
                      />
                    </div>

                    <div>
                      <label className="block text-xs text-slate-400 mb-1">
                        Contagem do Nicho
                      </label>
                      <div className="flex items-center gap-2">
                        <span className="px-3 py-2 rounded-lg bg-slate-900 border border-slate-800 text-sm font-bold text-emerald-400 whitespace-nowrap">
                          {nicheCount} bip.
                        </span>
                        <input
                          type="number"
                          min={0}
                          value={nicheTargetInput}
                          onChange={(e) => {
                            setNicheTargetInput(e.target.value);
                            const v = parseInt(e.target.value, 10);
                            setNicheTarget(Number.isFinite(v) ? v : null);
                          }}
                          placeholder="Meta"
                          title="Quantidade contada manualmente no nicho"
                          className="w-full px-2.5 py-2 bg-slate-900 border border-slate-700 focus:border-sky-500 rounded-lg text-sm text-white outline-none"
                        />
                      </div>
                    </div>
                  </div>
                </div>

                <form onSubmit={handleScanSubmit} className="space-y-3">
                  <div className="flex items-end gap-2">
                    <div className="flex-1 space-y-1.5">
                      <label className="block text-sm font-medium text-slate-300">
                        Bipar ou digitar código (completa com zeros até 13 dígitos)
                      </label>
                      <div className="relative">
                        <Barcode className="w-5 h-5 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                        <input
                          ref={scanInputRef}
                          type="text"
                          value={eanInput}
                          onChange={(e) => setEanInput(e.target.value)}
                          placeholder="Ex: 7891234567890 ou 1671216"
                          autoFocus
                          disabled={savingScan}
                          className="w-full pl-11 pr-4 py-3 bg-slate-950 border border-slate-700 focus:border-emerald-500 rounded-xl text-white text-lg tracking-wider outline-none"
                        />
                      </div>
                    </div>

                    <div className="w-24 sm:w-28 space-y-1.5">
                      <label htmlFor="scan-qty-input" className="block text-sm font-medium text-slate-300">
                        Qtd.
                      </label>
                      <input
                        id="scan-qty-input"
                        type="number"
                        min={1}
                        max={MAX_BATCH_SCAN_QTY}
                        value={scanQtyInput}
                        onChange={(e) => setScanQtyInput(e.target.value)}
                        disabled={savingScan}
                        className="w-full px-3 py-3 bg-slate-950 border border-slate-700 focus:border-emerald-500 rounded-xl text-white text-lg text-center font-semibold outline-none"
                      />
                    </div>

                    <button
                      type="submit"
                      disabled={savingScan}
                      className="px-6 py-3 rounded-xl bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-semibold transition shrink-0"
                    >
                      {savingScan ? 'Salvando...' : 'Registrar'}
                    </button>
                  </div>
                </form>
              </section>

              <section className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-4">
                <h3 className="text-base font-semibold text-white">Últimos Códigos Bipados</h3>
                <div className="max-h-96 overflow-y-auto divide-y divide-slate-800">
                  {scans.slice(0, 50).map((s) => (
                    <div key={s.id} className="py-2.5 flex items-center justify-between text-sm">
                      <div className="space-x-3">
                        <span className="font-mono font-semibold text-emerald-400">{s.ean}</span>
                        <span className="text-slate-400">• {s.nicheName}</span>
                        <span className="text-slate-500">({s.scannedBy})</span>
                      </div>
                      <button
                        type="button"
                        onClick={() => handleDeleteSingleScan(s)}
                        title="Excluir este bipe"
                        className="p-1.5 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-950/50 transition"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))}
                  {scans.length === 0 && (
                    <p className="py-6 text-center text-slate-500 text-sm">
                      Nenhum código bipado ainda.
                    </p>
                  )}
                </div>
              </section>
            </div>

            <aside className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-5 h-fit">
              <div className="flex items-center gap-2">
                <Layers className="w-5 h-5 text-emerald-400" />
                <h2 className="text-lg font-semibold">Resumo do Nicho</h2>
              </div>

              <div className="bg-slate-950 border border-slate-800 rounded-xl p-4 text-center space-y-1">
                <p className="text-xs uppercase tracking-wider text-slate-400">
                  {currentNiche || 'Nicho Atual'}
                </p>
                <p className="text-4xl font-bold text-emerald-400">
                  {nicheCount}
                  {nicheTarget !== null && (
                    <span className="text-lg font-normal text-slate-400"> / {nicheTarget}</span>
                  )}
                </p>
                {nicheTarget !== null && (
                  <p
                    className={`text-xs font-medium ${
                      nicheCount === nicheTarget ? 'text-emerald-400' : 'text-amber-400'
                    }`}
                  >
                    {nicheCount === nicheTarget
                      ? 'Quantidade conferida e batendo!'
                      : `Diferença no nicho: ${nicheCount - nicheTarget}`}
                  </p>
                )}
              </div>

              <button
                type="button"
                onClick={handleFinishAndNextNiche}
                className="w-full inline-flex items-center justify-center gap-2 py-2.5 px-4 rounded-xl bg-slate-800 hover:bg-slate-700 text-white text-sm font-semibold transition"
              >
                <RotateCcw className="w-4 h-4" />
                Zerar e Próximo Nicho
              </button>

              {completedNiches.length > 0 && (
                <div className="border-t border-slate-800 pt-3 space-y-2">
                  <p className="text-xs font-semibold text-slate-400">
                    Nichos concluídos (sincronizado)
                  </p>
                  <ul className="space-y-1.5 text-xs max-h-48 overflow-y-auto">
                    {completedNiches.slice(0, 15).map((h) => {
                      const currentScansInNiche = scanCountByNiche.get(h.nicheName.trim()) || 0;
                      return (
                        <li key={h.id} className="flex justify-between gap-2 text-slate-300">
                          <span className="truncate">
                            <strong className="text-white">{h.nicheName}</strong> • {h.completedBy}
                          </span>
                          <span className="shrink-0 text-emerald-400 font-medium">
                            {currentScansInNiche} un.
                          </span>
                        </li>
                      );
                    })}
                  </ul>
                </div>
              )}
            </aside>
          </div>
        )}

        {step === 'report' && (
          <div className="space-y-6">
            <section className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-6">
              <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4">
                <div>
                  <h2 className="text-xl font-semibold text-white">
                    Relatório de Inventário e Divergências
                  </h2>
                  <p className="text-sm text-slate-400">
                    Total de linhas bipadas no TXT:{' '}
                    <strong className="text-emerald-400">{scans.length}</strong> • Itens filtrados:{' '}
                    <strong className="text-white">{filteredReport.length}</strong>
                  </p>
                </div>

                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={handleDownloadTxt}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 text-white text-sm font-semibold transition"
                  >
                    <FileText className="w-4 h-4" />
                    Baixar TXT (Geral)
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadAllNichesZip}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-sky-600 hover:bg-sky-500 text-white text-sm font-semibold transition"
                  >
                    <FolderArchive className="w-4 h-4" />
                    Baixar ZIP dos Nichos
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadExcel}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-white text-sm font-semibold transition"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    Baixar Relatório (.xlsx)
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={brandSearch}
                    onChange={(e) => {
                      setBrandSearch(e.target.value);
                      if (selectedBrand !== 'TODAS') setSelectedBrand('TODAS');
                    }}
                    placeholder="Pesquisar marca..."
                    className="w-full pl-9 pr-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-sm text-white outline-none focus:border-emerald-500"
                  />
                </div>

                <select
                  value={selectedBrand}
                  onChange={(e) => setSelectedBrand(e.target.value)}
                  className="bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-sm text-white outline-none focus:border-emerald-500"
                >
                  <option value="TODAS">
                    Todas as marcas ({searchableBrands.length})
                  </option>
                  {searchableBrands.map((b) => (
                    <option key={b} value={b}>
                      {b}
                    </option>
                  ))}
                </select>

                <select
                  value={selectedOperator}
                  onChange={(e) => setSelectedOperator(e.target.value)}
                  className="bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-sm text-white outline-none focus:border-emerald-500"
                >
                  <option value="TODOS">
                    Todos os operadores/duplas ({allOperators.length})
                  </option>
                  {allOperators.map((op) => (
                    <option key={op} value={op}>
                      {op}
                    </option>
                  ))}
                </select>

                <div className="relative">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={itemSearch}
                    onChange={(e) => setItemSearch(e.target.value)}
                    placeholder="Buscar código ou referência..."
                    className="w-full pl-9 pr-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-sm text-white outline-none focus:border-emerald-500"
                  />
                </div>

                <select
                  value={statusFilter}
                  onChange={(e) =>
                    setStatusFilter(e.target.value as 'all' | 'diff' | 'missing' | 'surplus' | 'ok')
                  }
                  className="bg-slate-950 border border-slate-700 rounded-lg px-3 py-2 text-sm text-white outline-none focus:border-emerald-500"
                >
                  <option value="all">Todos os itens</option>
                  <option value="diff">Com divergência</option>
                  <option value="missing">Faltando no físico (Bipado &lt; ERP)</option>
                  <option value="surplus">Sobrando no físico (Bipado &gt; ERP)</option>
                  <option value="ok">Conferidos (Sem diferença)</option>
                </select>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-3 text-xs text-slate-400 border-y border-slate-800 py-3">
                <div className="flex items-center gap-2">
                  <span>Exibir</span>
                  <select
                    value={pageSize}
                    onChange={(e) => setPageSize(Number(e.target.value))}
                    className="bg-slate-950 border border-slate-700 rounded-md px-2 py-1 text-white"
                  >
                    <option value={25}>25</option>
                    <option value={50}>50</option>
                    <option value={100}>100</option>
                  </select>
                  <span>
                    por página • Página <strong className="text-white">{safeCurrentPage}</strong> de{' '}
                    <strong className="text-white">{totalPages}</strong>
                  </span>
                </div>

                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={safeCurrentPage <= 1}
                    onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-medium transition"
                  >
                    <ChevronLeft className="w-4 h-4" />
                    Anterior
                  </button>
                  <button
                    type="button"
                    disabled={safeCurrentPage >= totalPages}
                    onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-medium transition"
                  >
                    Próxima
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-sm">
                  <thead>
                    <tr className="border-b border-slate-800 text-slate-400">
                      <th className="py-2.5 px-3">Cód. Interno</th>
                      <th className="py-2.5 px-3">EAN</th>
                      <th className="py-2.5 px-3">Referência</th>
                      <th className="py-2.5 px-3">Marca</th>
                      <th className="py-2.5 px-3 text-right">Preço</th>
                      <th className="py-2.5 px-3 text-right">Qtd. ERP</th>
                      <th className="py-2.5 px-3 text-right">Qtd. Bipada</th>
                      <th className="py-2.5 px-3 text-right">Divergência</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {paginatedReport.map((r) => (
                      <tr key={r.key} className="hover:bg-slate-800/30">
                        <td className="py-2 px-3 font-mono text-xs text-slate-300">
                          {r.codigoInterno}
                        </td>
                        <td className="py-2 px-3 font-mono">{r.ean || '-'}</td>
                        <td className="py-2 px-3">{r.referencia}</td>
                        <td className="py-2 px-3">{r.marca}</td>
                        <td className="py-2 px-3 text-right">R$ {r.preco.toFixed(2)}</td>
                        <td className="py-2 px-3 text-right">{r.expectedQty}</td>
                        <td className="py-2 px-3 text-right font-semibold text-emerald-400">
                          {r.scannedQty}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-bold ${
                            r.diff === 0
                              ? 'text-slate-400'
                              : r.diff < 0
                              ? 'text-rose-400'
                              : 'text-amber-400'
                          }`}
                        >
                          {r.diff > 0 ? `+${r.diff}` : r.diff}
                        </td>
                      </tr>
                    ))}
                    {paginatedReport.length === 0 && (
                      <tr>
                        <td colSpan={8} className="py-8 text-center text-slate-500">
                          Nenhum item encontrado para os filtros selecionados.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              <div className="flex items-center justify-between text-xs text-slate-400 pt-2">
                <span>
                  Mostrando {paginatedReport.length} de {filteredReport.length} itens
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={safeCurrentPage <= 1}
                    onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-medium transition"
                  >
                    <ChevronLeft className="w-4 h-4" />
                    Anterior
                  </button>
                  <button
                    type="button"
                    disabled={safeCurrentPage >= totalPages}
                    onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 disabled:opacity-40 text-white font-medium transition"
                  >
                    Próxima
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>
            </section>

            {/* Rastreador de Código por Nicho e Operador */}
            <section className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-4">
              <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
                <div className="flex items-center gap-2">
                  <MapPin className="w-5 h-5 text-amber-400" />
                  <div>
                    <h3 className="text-lg font-semibold text-white">
                      Rastreador de Código (Onde foi bipado?)
                    </h3>
                    <p className="text-xs text-slate-400">
                      Cole aqui um código inválido apontado pelo ERP para descobrir exatamente em qual nicho e por qual dupla ele foi bipado.
                    </p>
                  </div>
                </div>
              </div>

              <div className="relative max-w-md">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={traceCodeInput}
                  onChange={(e) => setTraceCodeInput(e.target.value)}
                  placeholder="Digite ou cole o código para rastrear..."
                  className="w-full pl-9 pr-3 py-2 bg-slate-950 border border-slate-700 rounded-lg text-sm text-white outline-none focus:border-amber-500"
                />
              </div>

              {traceCodeInput.trim() !== '' && (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-sm">
                    <thead>
                      <tr className="border-b border-slate-800 text-slate-400">
                        <th className="py-2 px-3">Código Bipado</th>
                        <th className="py-2 px-3">Nicho</th>
                        <th className="py-2 px-3">Operador / Dupla</th>
                        <th className="py-2 px-3 text-right">Data / Hora</th>
                        <th className="py-2 px-3 text-right">Ação</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/70">
                      {tracedScans.slice(0, 100).map((s) => (
                        <tr key={s.id} className="hover:bg-slate-800/30">
                          <td className="py-2 px-3 font-mono font-semibold text-amber-400">{s.ean}</td>
                          <td className="py-2 px-3 text-white font-medium">{s.nicheName}</td>
                          <td className="py-2 px-3 text-slate-300">{s.scannedBy}</td>
                          <td className="py-2 px-3 text-right text-xs text-slate-400">
                            {new Date(s.createdAtMs).toLocaleString('pt-BR')}
                          </td>
                          <td className="py-2 px-3 text-right">
                            <button
                              type="button"
                              onClick={() => handleDeleteSingleScan(s)}
                              title="Excluir este bipe"
                              className="p-1.5 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-950/50 transition"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </td>
                        </tr>
                      ))}
                      {tracedScans.length === 0 && (
                        <tr>
                          <td colSpan={5} className="py-6 text-center text-slate-500 text-sm">
                            Nenhuma bipagem encontrada para &quot;{traceCodeInput}&quot;.
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              )}
            </section>

            {/* Nichos Concluídos pela Equipe */}
            <section className="bg-slate-900 border border-slate-800 rounded-xl p-6 space-y-4">
              <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
                <div className="flex items-center gap-2">
                  <ClipboardCheck className="w-5 h-5 text-sky-400" />
                  <div>
                    <h3 className="text-lg font-semibold text-white">
                      Nichos Concluídos pela Equipe
                    </h3>
                    <p className="text-xs text-slate-400">
                      Clique em &quot;Ver códigos&quot; para inspecionar todos os itens bipados dentro de um nicho.
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap gap-2 self-start sm:self-auto">
                  {filteredCompletedNiches.length > 0 && (
                    <>
                      <button
                        type="button"
                        onClick={handleDownloadAllNichesZip}
                        className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-xs font-semibold transition"
                      >
                        <FolderArchive className="w-4 h-4" />
                        Baixar ZIP (Pastas por Nicho)
                      </button>
                      <button
                        type="button"
                        onClick={handleDownloadNichesExcel}
                        className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-white text-xs font-semibold transition"
                      >
                        <FileSpreadsheet className="w-4 h-4" />
                        Exportar Nichos (.xlsx)
                      </button>
                    </>
                  )}
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-sm">
                  <thead>
                    <tr className="border-b border-slate-800 text-slate-400">
                      <th className="py-2.5 px-3">Nicho</th>
                      <th className="py-2.5 px-3">Quem Concluiu</th>
                      <th className="py-2.5 px-3 text-right">Bipados (Atual / Fechamento)</th>
                      <th className="py-2.5 px-3 text-right">Contado Manual</th>
                      <th className="py-2.5 px-3 text-right">Diferença Atual</th>
                      <th className="py-2.5 px-3 text-right">Concluído em</th>
                      <th className="py-2.5 px-3 text-right">Ações</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {filteredCompletedNiches.map((n) => {
                      const currentNicheScans = scanCountByNiche.get(n.nicheName.trim()) || 0;
                      const currentDiff =
                        n.manualTarget !== null ? currentNicheScans - n.manualTarget : null;
                      const isSelected = selectedNicheDetail?.trim() === n.nicheName.trim();

                      return (
                        <tr
                          key={n.id}
                          className={`hover:bg-slate-800/30 ${
                            isSelected ? 'bg-sky-950/30' : ''
                          }`}
                        >
                          <td className="py-2 px-3 font-semibold text-white">
                            <button
                              type="button"
                              onClick={() =>
                                setSelectedNicheDetail(isSelected ? null : n.nicheName.trim())
                              }
                              className="hover:text-sky-400 underline-offset-2 hover:underline text-left"
                            >
                              {n.nicheName}
                            </button>
                          </td>
                          <td className="py-2 px-3 text-slate-300">{n.completedBy}</td>
                          <td className="py-2 px-3 text-right font-semibold text-emerald-400">
                            {currentNicheScans}{' '}
                            <span className="text-xs font-normal text-slate-500">
                              (fechou com {n.countedScanned})
                            </span>
                          </td>
                          <td className="py-2 px-3 text-right text-slate-300">
                            {n.manualTarget !== null ? n.manualTarget : '-'}
                          </td>
                          <td
                            className={`py-2 px-3 text-right font-bold ${
                              currentDiff === null
                                ? 'text-slate-500'
                                : currentDiff === 0
                                ? 'text-emerald-400'
                                : 'text-amber-400'
                            }`}
                          >
                            {currentDiff === null
                              ? '-'
                              : currentDiff > 0
                              ? `+${currentDiff}`
                              : currentDiff}
                          </td>
                          <td className="py-2 px-3 text-right text-xs text-slate-400">
                            {new Date(n.completedAtMs).toLocaleString('pt-BR')}
                          </td>
                          <td className="py-2 px-3 text-right">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() =>
                                  setSelectedNicheDetail(isSelected ? null : n.nicheName.trim())
                                }
                                title="Ver códigos bipados neste nicho"
                                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium transition ${
                                  isSelected
                                    ? 'bg-sky-600 text-white'
                                    : 'bg-slate-800 text-sky-300 hover:bg-slate-700'
                                }`}
                              >
                                <Eye className="w-3.5 h-3.5" />
                                {isSelected ? 'Ocultar' : 'Ver códigos'}
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteCompletedNiche(n.id, n.nicheName)}
                                title="Excluir nicho e seus códigos bipados"
                                className="p-1.5 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-950/50 transition"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                    {filteredCompletedNiches.length === 0 && (
                      <tr>
                        <td colSpan={7} className="py-6 text-center text-slate-500 text-sm">
                          Nenhum nicho concluído encontrado.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {selectedNicheDetail && (
                <div className="mt-4 bg-slate-950 border border-sky-800/60 rounded-xl p-5 space-y-4">
                  <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 border-b border-slate-800 pb-3">
                    <div>
                      <h4 className="text-base font-semibold text-white">
                        Códigos Bipados no Nicho:{' '}
                        <span className="text-sky-400">{selectedNicheDetail}</span>
                      </h4>
                      <p className="text-xs text-slate-400">
                        Total encontrado neste nicho:{' '}
                        <strong className="text-emerald-400">{selectedNicheScans.length}</strong>{' '}
                        código(s)
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      {selectedNicheScans.length > 0 && (
                        <button
                          type="button"
                          onClick={() =>
                            handleDownloadNicheTxt(selectedNicheDetail, selectedNicheScans)
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-semibold transition"
                        >
                          <FileText className="w-3.5 h-3.5" />
                          Baixar TXT do Nicho
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => setSelectedNicheDetail(null)}
                        className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-medium transition"
                      >
                        <X className="w-3.5 h-3.5" />
                        Fechar
                      </button>
                    </div>
                  </div>

                  <div className="max-h-80 overflow-y-auto overflow-x-auto">
                    <table className="w-full text-left border-collapse text-sm">
                      <thead>
                        <tr className="border-b border-slate-800 text-slate-400 text-xs">
                          <th className="py-2 px-3">#</th>
                          <th className="py-2 px-3">Código Bipado</th>
                          <th className="py-2 px-3">Operador / Dupla</th>
                          <th className="py-2 px-3 text-right">Data / Hora</th>
                          <th className="py-2 px-3 text-right">Ação</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-800/60">
                        {selectedNicheScans.map((s, idx) => (
                          <tr key={s.id} className="hover:bg-slate-900/60">
                            <td className="py-2 px-3 text-xs text-slate-500">{idx + 1}</td>
                            <td className="py-2 px-3 font-mono font-semibold text-emerald-400">
                              {s.ean}
                            </td>
                            <td className="py-2 px-3 text-slate-300">{s.scannedBy}</td>
                            <td className="py-2 px-3 text-right text-xs text-slate-400">
                              {new Date(s.createdAtMs).toLocaleString('pt-BR')}
                            </td>
                            <td className="py-2 px-3 text-right">
                              <button
                                type="button"
                                onClick={() => handleDeleteSingleScan(s)}
                                title="Excluir este bipe"
                                className="p-1.5 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-950/50 transition"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </td>
                          </tr>
                        ))}
                        {selectedNicheScans.length === 0 && (
                          <tr>
                            <td colSpan={5} className="py-6 text-center text-slate-500 text-sm">
                              Nenhum código bipado encontrado neste nicho.
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </section>
          </div>
        )}

        {/* Modal de Confirmação para Zerar Inventário */}
        {showResetModal && (
          <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
            <div className="bg-slate-900 border border-slate-700 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
              <div className="flex items-start justify-between gap-3">
                <div>
                  <h3 className="text-lg font-bold text-white">Zerar Inventário</h3>
                  <p className="text-xs text-slate-400 mt-0.5">
                    Escolha como deseja limpar os dados antes de iniciar um novo inventário.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setShowResetModal(false)}
                  disabled={resettingInventory}
                  className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800 transition"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="space-y-4 text-sm">
                <div className="bg-slate-950 border border-slate-800 rounded-xl p-3.5 space-y-2.5">
                  <p className="font-medium text-slate-200">
                    Gostaria de remover a planilha ativa:
                  </p>
                  <div className="flex items-center gap-6">
                    <label className="inline-flex items-center gap-2 cursor-pointer text-slate-300">
                      <input
                        type="checkbox"
                        checked={removeActiveSheet}
                        onChange={(e) => setRemoveActiveSheet(e.target.checked)}
                        className="w-4 h-4 accent-rose-500 rounded"
                      />
                      <span>Sim</span>
                    </label>
                    <label className="inline-flex items-center gap-2 cursor-pointer text-slate-300">
                      <input
                        type="checkbox"
                        checked={!removeActiveSheet}
                        onChange={(e) => setRemoveActiveSheet(!e.target.checked)}
                        className="w-4 h-4 accent-emerald-500 rounded"
                      />
                      <span>Não</span>
                    </label>
                  </div>
                </div>

                <div className="bg-slate-950 border border-slate-800 rounded-xl p-3.5 space-y-2.5">
                  <p className="font-medium text-slate-200">
                    Gostaria de salvar todos os relatório:
                  </p>
                  <div className="flex items-center gap-6">
                    <label className="inline-flex items-center gap-2 cursor-pointer text-slate-300">
                      <input
                        type="checkbox"
                        checked={saveAllReports}
                        onChange={(e) => setSaveAllReports(e.target.checked)}
                        className="w-4 h-4 accent-emerald-500 rounded"
                      />
                      <span>Sim</span>
                    </label>
                    <label className="inline-flex items-center gap-2 cursor-pointer text-slate-300">
                      <input
                        type="checkbox"
                        checked={!saveAllReports}
                        onChange={(e) => setSaveAllReports(!e.target.checked)}
                        className="w-4 h-4 accent-rose-500 rounded"
                      />
                      <span>Não</span>
                    </label>
                  </div>
                </div>
              </div>

              <div className="flex items-center justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowResetModal(false)}
                  disabled={resettingInventory}
                  className="px-4 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-200 text-sm font-medium transition"
                >
                  Cancelar
                </button>
                <button
                  type="button"
                  onClick={handleConfirmResetInventory}
                  disabled={resettingInventory}
                  className="px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-500 disabled:opacity-50 text-white text-sm font-semibold transition"
                >
                  {resettingInventory ? 'Zerando...' : 'Confirmar e Zerar'}
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
