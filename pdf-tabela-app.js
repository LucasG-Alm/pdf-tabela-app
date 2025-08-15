import React, { useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Slider } from "@/components/ui/slider";
// Lucide: ícones amplamente disponíveis
import { Download, Upload, MousePointer, Table } from "lucide-react";

// PDF.js (ESM)
import * as pdfjsLib from "pdfjs-dist";
import "pdfjs-dist/web/pdf_viewer.css";

// SheetJS para XLSX
import * as XLSX from "xlsx";

/**
 * ✅ FIX CRÍTICO: Versão do Worker do PDF.js deve bater com a versão do API.
 * O erro visto foi: "The API version \"5.4.54\" does not match the Worker version \"3.11.174\"".
 * Solução: usar a MESMA versão do worker que a API carregada via ESM.
 */
(() => {
  const v = (pdfjsLib as any)?.version || "5.4.54"; // fallback
  const workerUrl = `https://cdn.jsdelivr.net/npm/pdfjs-dist@${v}/build/pdf.worker.min.mjs`;
  (pdfjsLib as any).GlobalWorkerOptions.workerSrc = workerUrl;
})();

// ------------------------
// Pequena suíte de testes
// ------------------------
function __test_decideColumns() {
  const mk = (x:number,y:number,str:string)=>({ transform:[1,0,0,1,x,y], str });
  const row1 = [mk(48, 700, "A1"), mk(152, 700, "B1"), mk(303, 700, "C1")];
  const row2 = [mk(51, 680, "A2"), mk(149, 680, "B2"), mk(298, 680, "C2")];
  const rows = [row1, row2];
  const centers = decideColumns(rows, null);
  console.assert(centers.length >= 3, "[TEST] decideColumns >=3", centers);
}
function __test_clusterRows() {
  const mk = (x:number,y:number,str:string)=>({ transform:[1,0,0,1,x,y], str });
  const items = [mk(10, 700, "x"), mk(20, 700, "y"), mk(15, 680, "z")];
  const rows = clusterRows(items, 6);
  console.assert(rows.length >= 2, "[TEST] clusterRows >=2", rows.length);
}
function __test_parsePageSpec(){
  const pages = parsePageSpec("4-7, 9, 12-13", 20);
  console.assert(JSON.stringify(pages) === JSON.stringify([4,5,6,7,9,12,13]), "[TEST] parsePageSpec básico", pages);
  const clipped = parsePageSpec("0-3, 100", 10);
  console.assert(JSON.stringify(clipped) === JSON.stringify([1,2,3,10]), "[TEST] parsePageSpec clip", clipped);
}
(function __run_tests__(){
  try { __test_decideColumns(); __test_clusterRows(); __test_parsePageSpec(); console.info("[TEST] smoke tests OK"); } catch(e) { console.warn("[TEST] falhou", e); }
})();

export default function App() {
  const [pdfDoc, setPdfDoc] = useState<any>(null);
  const [pageNumber, setPageNumber] = useState(1);
  const [numPages, setNumPages] = useState(0);
  const [periodo, setPeriodo] = useState("Jan/2025");
  const [columns, setColumns] = useState<number | null>(null); // null = auto
  const [scale, setScale] = useState(1.2);
  const [tableData, setTableData] = useState<string[][]>([]);
  const [pageSpec, setPageSpec] = useState<string>(""); // ex: "4-75" ou "4-7,9,12"
  const [consolidar, setConsolidar] = useState<boolean>(true); // baixar em uma aba só

  const canvasRef = useRef<HTMLCanvasElement>(null);
  const overlayRef = useRef<HTMLDivElement>(null);

  // seleção
  const [rect, setRect] = useState<{x:number;y:number;w:number;h:number} | null>(null);
  const [dragging, setDragging] = useState(false);
  const [startPt, setStartPt] = useState<{x:number;y:number}|null>(null);

  // Upload e carregamento do PDF
  const onFile = async (f: File) => {
    const buf = await f.arrayBuffer();
    const doc = await (pdfjsLib as any).getDocument({ data: buf }).promise;
    setPdfDoc(doc);
    setNumPages(doc.numPages);
    setPageNumber(1);
    setRect(null);
    setTableData([]);
  };

  // Render da página
  useEffect(() => {
    (async () => {
      if (!pdfDoc || !canvasRef.current) return;
      const page = await pdfDoc.getPage(pageNumber);
      const viewport = page.getViewport({ scale });
      const canvas = canvasRef.current;
      const ctx = canvas.getContext("2d")!;
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await page.render({ canvasContext: ctx, viewport }).promise;
    })();
  }, [pdfDoc, pageNumber, scale]);

  // Desenho do retângulo
  const onMouseDown = (e: React.MouseEvent) => {
    if (!overlayRef.current) return;
    const r = overlayRef.current.getBoundingClientRect();
    setStartPt({ x: e.clientX - r.left, y: e.clientY - r.top });
    setDragging(true);
  };
  const onMouseMove = (e: React.MouseEvent) => {
    if (!dragging || !overlayRef.current || !startPt) return;
    const r = overlayRef.current.getBoundingClientRect();
    const x = e.clientX - r.left;
    const y = e.clientY - r.top;
    const w = x - startPt.x;
    const h = y - startPt.y;
    const rect = {
      x: w >= 0 ? startPt.x : x,
      y: h >= 0 ? startPt.y : y,
      w: Math.abs(w),
      h: Math.abs(h)
    };
    setRect(rect);
  };
  const onMouseUp = () => setDragging(false);

  // Util: agrupar por Y em "linhas"
  function clusterRows(items: any[], yTolPx: number) {
    items.sort((a,b)=> b.transform[5]-a.transform[5]); // y desc (PDF.js space)
    const rows: any[][] = [];
    for (const it of items) {
      const y = it.transform[5];
      let placed = false;
      for (const row of rows) {
        const y0 = row[0].transform[5];
        if (Math.abs(y - y0) <= yTolPx) { row.push(it); placed = true; break; }
      }
      if (!placed) rows.push([it]);
    }
    return rows;
  }

  // Util: decidir colunas por X globais
  function decideColumns(rows: any[][], desired: number | null) {
    const xs: number[] = [];
    rows.forEach(r=> r.forEach(it=> xs.push(it.transform[4])));
    xs.sort((a,b)=>a-b);
    if (xs.length === 0) return [] as number[];

    let K = desired ?? 0;
    if (!K) {
      K = Math.min(8, Math.max(2, Math.ceil(Math.log2(xs.length))));
    }

    const minX = xs[0], maxX = xs[xs.length-1];
    let centers = new Array(K).fill(0).map((_,i)=> minX + (i*(maxX-minX))/(K-1||1));
    for (let iter=0; iter<12; iter++) {
      const buckets: number[][] = centers.map(()=>[]);
      for (const x of xs) {
        let bi=0,bd=Infinity; centers.forEach((c,i)=>{const d=Math.abs(x-c); if(d<bd){bd=d;bi=i;}});
        buckets[bi].push(x);
      }
      centers = buckets.map(b => b.length? b.reduce((s,v)=>s+v,0)/b.length: 0);
    }
    return centers.sort((a,b)=>a-b);
  }

  // Parse do input de páginas: "4-7,9,12-13"
  function parsePageSpec(spec: string, maxPages: number): number[] {
    const set = new Set<number>();
    const parts = (spec || "").split(/[,;\s]+/).filter(Boolean);
    for (const p of parts) {
      const m = p.match(/^\s*(\d+)\s*[-–]\s*(\d+)\s*$/); // intervalo
      if (m) {
        let a = parseInt(m[1],10), b = parseInt(m[2],10);
        if (a > b) [a,b] = [b,a];
        for (let i=a;i<=b;i++) if (i>=1 && i<=maxPages) set.add(i);
        continue;
      }
      const s = p.match(/^\s*(\d+)\s*$/); // único número
      if (s) {
        const v = parseInt(s[1],10);
        if (v>=1 && v<=maxPages) set.add(v);
      }
    }
    return Array.from(set).sort((a,b)=>a-b);
  }

  // Extração de UMA página (auxiliar)
  const extractOnePage = async (pageIdx: number, rectPx: {x:number;y:number;w:number;h:number}) => {
    const page = await pdfDoc.getPage(pageIdx);
    const viewport = page.getViewport({ scale });
    const textContent = await page.getTextContent();

    const { x, y, w, h } = rectPx;
    const X1 = x, X2 = x + w;
    const Y1 = y, Y2 = y + h; // canvas top-left origin

    const items = textContent.items.filter((it:any) => {
      const tx = it.transform[4];
      const ty = viewport.height - it.transform[5];
      const within = tx >= X1 && tx <= X2 && ty >= Y1 && ty <= Y2;
      return within && (it.str || "").trim() !== "";
    });

    if (!items.length) return [] as string[][];

    const yTol = 6; // px
    const rows = clusterRows(items, yTol).map(r => r.sort((a,b)=> a.transform[4]-b.transform[4]));
    const centers = decideColumns(rows, columns);
    const K = centers.length || 1;

    const out: string[][] = [];
    for (const r of rows) {
      const cells = new Array(K).fill("");
      for (const it of r) {
        let ci=0,bd=Infinity; centers.forEach((c,i)=>{const d=Math.abs(it.transform[4]-c); if(d<bd){bd=d;ci=i;}});
        cells[ci] = (cells[ci] ? cells[ci] + " " : "") + it.str;
      }
      if (cells.join("").trim() !== "") out.push(cells);
    }
    // adiciona colunas finais
    return out.map(row => ([...row, String(pageIdx), periodo]));
  };

  // Extração (página atual)
  const extract = async () => {
    if (!pdfDoc || !canvasRef.current || !rect) return;
    const body = await extractOnePage(pageNumber, rect);
    if (!body.length) { setTableData([]); return; }
    const K = body[0].length - 2; // sem Pagina/Periodo
    const header = [ ...new Array(K).fill("") , "Pagina", "Periodo" ];
    setTableData([header, ...body]);
  };

  // Extração (intervalo)
  const extractRange = async () => {
    if (!pdfDoc || !canvasRef.current || !rect) return;
    const pages = parsePageSpec(pageSpec, numPages);
    if (!pages.length) { alert("Informe um intervalo válido, ex: 4-75 ou 4-7,9"); return; }

    const allRows: string[][] = [];
    for (const p of pages) {
      const rows = await extractOnePage(p, rect);
      allRows.push(...rows);
    }
    if (!allRows.length) { setTableData([]); return; }
    const K = allRows[0].length - 2;
    const header = [ ...new Array(K).fill("") , "Pagina", "Periodo" ];
    setTableData([header, ...allRows]);
  };

  // Download Excel (tabelaData consolidada ou uma aba por página)
  const downloadXLSX = () => {
    if (!tableData.length) return;
    const [header, ...rows] = tableData;

    if (consolidar) {
      const cols = header.map((c,i)=> c && c.trim()? c : `col_${i+1}`);
      const ws = XLSX.utils.aoa_to_sheet([cols, ...rows]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, `extracao`);
      const wbout = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `tabelas_intervalo.xlsx`;
      a.click();
      URL.revokeObjectURL(a.href);
    } else {
      // Quebra em abas por página
      const wb = XLSX.utils.book_new();
      // Descobre K
      const K = header.length - 2;
      // Agrupa por página (última coluna antes do Periodo está em header? aqui é conteudo)
      const pageIdx = header.indexOf("Pagina");
      const groups: Record<string, string[][]> = {};
      for (const r of rows) {
        const p = r[pageIdx >=0 ? pageIdx : K] || "?";
        if (!groups[p]) groups[p] = [];
        groups[p].push(r);
      }
      const cols = header.map((c,i)=> c && c.trim()? c : `col_${i+1}`);
      for (const p of Object.keys(groups).sort((a,b)=> Number(a)-Number(b))) {
        const ws = XLSX.utils.aoa_to_sheet([cols, ...groups[p]]);
        XLSX.utils.book_append_sheet(wb, ws, `p${p}`.slice(0,31));
      }
      const wbout = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `tabelas_por_pagina.xlsx`;
      a.click();
      URL.revokeObjectURL(a.href);
    }
  };

  return (
    <div className="p-4 grid grid-cols-1 xl:grid-cols-2 gap-4">
      <Card className="shadow-xl">
        <CardHeader>
          <CardTitle className="flex items-center gap-2"><Upload className="w-5 h-5"/>PDF & Página</CardTitle>
        </CardHeader>
        <CardContent>
          <div className="flex flex-col md:flex-row gap-3 items-center">
            <Input type="file" accept="application/pdf" onChange={(e)=> e.target.files && onFile(e.target.files[0])} />
            <div className="flex items-center gap-2">
              <span>Página</span>
              <Input className="w-20" type="number" min={1} max={numPages||1} value={pageNumber}
                     onChange={e=> setPageNumber(Math.min(Math.max(1, Number(e.target.value||1)), numPages||1))}/>
              <span className="ml-3">Zoom</span>
              <div className="w-40"><Slider value={[scale]} min={0.6} max={2.0} step={0.1} onValueChange={(v)=> setScale(v[0])} /></div>
            </div>
          </div>
          <div className="mt-3 flex flex-wrap items-center gap-3">
            <Input className="w-40" value={periodo} onChange={(e)=> setPeriodo(e.target.value)} placeholder="Periodo (ex. Jan/2025)" />
            <Input className="w-36" type="number" placeholder="Cols (auto)" value={columns ?? ''}
                   onChange={(e)=> setColumns(e.target.value? Number(e.target.value): null)} />
            <Input className="w-56" value={pageSpec} onChange={(e)=> setPageSpec(e.target.value)} placeholder="Intervalo (ex. 4-75 ou 4-7,9,12)" />
            <label className="flex items-center gap-2 text-sm">
              <input type="checkbox" checked={consolidar} onChange={(e)=> setConsolidar(e.target.checked)} /> Consolidar em 1 aba
            </label>
          </div>

          <div className="relative mt-4 border rounded-2xl overflow-hidden">
            <canvas ref={canvasRef} className="block mx-auto" />
            <div ref={overlayRef}
                 className="absolute inset-0 cursor-crosshair"
                 onMouseDown={onMouseDown}
                 onMouseMove={onMouseMove}
                 onMouseUp={onMouseUp}
            >
              {rect && (
                <div style={{left:rect.x, top:rect.y, width:rect.w, height:rect.h}} className="absolute border-2 border-blue-500 bg-blue-300/10 rounded-md" />
              )}
            </div>
          </div>

          <div className="mt-3 flex flex-wrap gap-2">
            <Button onClick={extract} className="gap-2"><MousePointer className="w-4 h-4"/>Extrair página atual</Button>
            <Button onClick={extractRange} variant="secondary" className="gap-2"><MousePointer className="w-4 h-4"/>Extrair intervalo</Button>
          </div>
        </CardContent>
      </Card>

      <Card className="shadow-xl">
        <CardHeader>
          <CardTitle className="flex items-center gap-2"><Table className="w-5 h-5"/>Pré-visualização</CardTitle>
        </CardHeader>
        <CardContent>
          {!tableData.length && (<div className="text-slate-500">Selecione/desenhe a região e clique em <b>Extrair</b>.</div>)}
          {tableData.length>0 && (
            <div>
              <div className="max-h-[60vh] overflow-auto rounded-xl border">
                <table className="w-full text-sm">
                  <tbody>
                    {tableData.map((r,ri)=> (
                      <tr key={ri} className={ri===0? 'bg-slate-100 sticky top-0' : ''}>
                        {r.map((c,ci)=> (
                          <td key={ci} className={`p-2 border ${ri===0? 'font-semibold' : ''}`}>{c}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div className="mt-3 flex gap-2">
                <Button onClick={downloadXLSX} className="gap-2"><Download className="w-4 h-4"/>Baixar XLSX</Button>
              </div>
              <div className="text-xs text-slate-500 mt-2">Dica: para intervalo, desenhe a região uma única vez (layout fixo) e informe páginas (ex.: 4-75). Se as tabelas mudarem de posição entre páginas, use extração por página.</div>
            </div>
          )}
        </CardContent>
      </Card>
    </div>
  );
}
