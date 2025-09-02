import { useMemo, useState } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Progress } from "@/components/ui/progress";
import { motion, AnimatePresence } from "framer-motion";
import * as XLSX from "xlsx";

/**
 * Disease & Drug Quiz App — Upload your Excel workbook once, then
 * quiz on either DISEASE SHEETS or DRUG SHEETS.
 *
 * Every option is a real mapping from the sheet, so distractors are
 * always true for another disease/drug.
 */

type DatasetKind = "diseases" | "drugs";

// ---------------- Header Aliases ----------------
const DISEASE_ALIASES: Record<string, string[]> = {
  NAME: ["name", "disease", "condition"],
  ETIOLOGY: ["etiology", "cause"],
  MECHANISM: ["mechanism/\npathophysiology", "mechanism", "pathophysiology", "mechanism/ pathophysiology", "mechanism\\npathophysiology"],
  PRESENTATION: ["presentation", "clinical presentation", "symptoms", "signs", "presentation/\nsx"],
  DIAGNOSTICS: ["diagnostics", "diagnosis", "dx"],
  TREATMENT: ["treatment", "tx", "management"],
  EXTRA: ["extra", "notes", "pearls"],
};

const DRUG_ALIASES: Record<string, string[]> = {
  NAME: ["name", "drug", "generic", "medication"],
  CLASS: ["class", "drug class", "category"],
  MOA: ["moa", "mechanism", "mechanism of action"],
  INDICATIONS: ["indications", "indication", "use", "uses"],
  ADVERSE: ["adverse effects", "adverse", "side effects", "aes", "toxicity"],
  CONTRA: ["contraindications", "contra", "warnings"],
  INTERACTIONS: ["interactions", "ddi"],
  MONITORING: ["monitoring", "labs"],
  EXTRA: ["pearls", "notes", "extra"],
};

const QUIZ_COLS_BY_DATASET: Record<DatasetKind, readonly string[]> = {
  diseases: ["ETIOLOGY", "MECHANISM", "PRESENTATION", "DIAGNOSTICS", "TREATMENT", "EXTRA"],
  drugs: ["CLASS", "MOA", "INDICATIONS", "ADVERSE", "CONTRA", "INTERACTIONS", "MONITORING", "EXTRA"],
};

// ---------------- Types ----------------

type Row = Record<string, string> & { NAME: string };

type Question = {
  id: string;
  kind: DatasetKind;
  mode: "fact-to-name" | "name-to-fact";
  column: string;
  prompt: string; // shown text
  correctName: string; // disease or drug name
  correctFact: string; // source cell text
  options: { label: string; name: string; fact: string; correct: boolean }[];
};

// ---------------- utils ----------------

function normalizeHeader(h: string): string {
  return h?.toString().trim().toLowerCase().replace(/\s+/g, " ");
}

function pick<T>(arr: T[], n: number): T[] {
  const a = [...arr];
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a.slice(0, n);
}

function clean(v?: any): string {
  return (v ?? "").toString().replace(/\r/g, "\n").replace(/\u000b/g, " ").replace(/\n{3,}/g, "\n\n").trim();
}

function buildHeaderMap(rawHeaders: string[], aliases: Record<string, string[]>): Record<string, string> {
  const lower = rawHeaders.map(normalizeHeader);
  const byLower: Record<string, string> = {};
  rawHeaders.forEach((h) => (byLower[normalizeHeader(h)] = h));
  const map: Record<string, string> = {};
  for (const key of Object.keys(aliases)) {
    const found = aliases[key].find((a) => lower.includes(a));
    if (found) map[key] = byLower[found];
  }
  return map;
}

function sheetToRows(sheet: XLSX.Sheet, kind: DatasetKind): Row[] {
  const json = XLSX.utils.sheet_to_json<Record<string, any>>(sheet, { defval: "" });
  if (!json.length) return [];
  const headers = Object.keys(json[0]);
  const alias = kind === "diseases" ? DISEASE_ALIASES : DRUG_ALIASES;
  const map = buildHeaderMap(headers, alias);
  const nameKey = map.NAME ?? headers.find((h) => normalizeHeader(h) === "name") ?? headers[0];
  const out: Row[] = [];
  for (const r of json) {
    const NAME = clean(r[nameKey]);
    if (!NAME) continue;
    const row: Row = { NAME } as any;
    for (const k of Object.keys(map)) {
      (row as any)[k] = clean(r[map[k]]);
    }
    out.push(row);
  }
  return out;
}

function makeQuestions(rows: Row[], kind: DatasetKind, column: string, mode: Question["mode"], k = 4): Question[] {
  const pool = rows.filter((r) => clean((r as any)[column]));
  const questions: Question[] = [];
  for (const r of pool) {
    const correctName = r.NAME;
    const correctFact = clean((r as any)[column]);
    const others = pool.filter((x) => x.NAME !== correctName);
    const sampled = pick(others, Math.max(1, k - 1));

    if (mode === "fact-to-name") {
      const opts = [
        { label: correctName, name: correctName, fact: correctFact, correct: true },
        ...sampled.map((o) => ({ label: o.NAME, name: o.NAME, fact: clean((o as any)[column]), correct: false })),
      ];
      questions.push({ id: `${kind}:${column}:${correctName}`,
        kind, mode, column, prompt: correctFact, correctName, correctFact,
        options: pick(opts.filter((o) => o.label), Math.min(k, opts.length)),
      });
    } else {
      const opts = [
        { label: correctFact, name: correctName, fact: correctFact, correct: true },
        ...sampled.map((o) => ({ label: clean((o as any)[column]), name: o.NAME, fact: clean((o as any)[column]), correct: false })),
      ];
      questions.push({ id: `${kind}:${column}:${correctName}`,
        kind, mode, column, prompt: correctName, correctName, correctFact,
        options: pick(opts.filter((o) => o.label), Math.min(k, opts.length)),
      });
    }
  }
  return pick(questions, questions.length);
}

// ---------------- Component ----------------

export default function DiseaseDrugQuizApp() {
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [kind, setKind] = useState<DatasetKind>("diseases");
  const [rowsDiseases, setRowsDiseases] = useState<Row[]>([]);
  const [rowsDrugs, setRowsDrugs] = useState<Row[]>([]);
  const [sheetUsed, setSheetUsed] = useState<string>("");

  const [mode, setMode] = useState<Question["mode"]>("fact-to-name");
  const quizCols = QUIZ_COLS_BY_DATASET[kind];
  const [column, setColumn] = useState<string>(quizCols[0]);
  const [count, setCount] = useState<number>(4);

  const rows = kind === "diseases" ? rowsDiseases : rowsDrugs;

  const bank = useMemo(() => {
    if (!rows.length) return [] as Question[];
    return makeQuestions(rows, kind, column, mode, count);
  }, [rows, kind, column, mode, count]);

  const [index, setIndex] = useState(0);
  const [score, setScore] = useState(0);
  const [picked, setPicked] = useState<null | number>(null);

  async function onFile(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf);
    setWorkbook(wb);

    // Prefer ALL sheets, fallback to weekly
    const diseasePref = ["ALL F1 Diseases", "W1 Diseases", "W2 Diseases", "W3 Diseases", "W4 Diseases", "W5 Diseases"]; 
    const drugPref = ["ALL F1 Drugs", "W1 Drugs", "W2 Drugs", "W3 Drugs", "W4 Drugs", "W5 Drugs"]; 

    // DISEASES
    const diseaseSheetName = diseasePref.find((n) => wb.SheetNames.includes(n)) || wb.SheetNames.find((n) => /diseases/i.test(n));
    let used = "";
    if (diseaseSheetName) {
      used = diseaseSheetName;
      const sheet = wb.Sheets[diseaseSheetName];
      setRowsDiseases(sheetToRows(sheet, "diseases"));
    } else {
      setRowsDiseases([]);
    }

    // DRUGS
    const drugSheetName = drugPref.find((n) => wb.SheetNames.includes(n)) || wb.SheetNames.find((n) => /drugs?/i.test(n));
    if (drugSheetName) {
      used = used || drugSheetName;
      const sheet = wb.Sheets[drugSheetName];
      setRowsDrugs(sheetToRows(sheet, "drugs"));
    } else {
      setRowsDrugs([]);
    }

    setSheetUsed(used);
    setIndex(0);
    setScore(0);
    setPicked(null);
  }

  const q = bank[index];
  const total = bank.length;

  function answer(i: number) {
    if (picked !== null) return;
    setPicked(i);
    if (q?.options[i]?.correct) setScore((s) => s + 1);
  }

  function next() {
    setPicked(null);
    setIndex((i) => (i + 1 < total ? i + 1 : 0));
  }

  return (
    <div className="min-h-screen bg-gray-50 p-6">
      <div className="mx-auto max-w-4xl grid gap-4">
        <header className="flex flex-col sm:flex-row items-center justify-between gap-3">
          <h1 className="text-2xl font-bold">Disease & Drug Quiz Builder</h1>
          <Input type="file" accept=".xlsx,.xls" onChange={onFile} className="cursor-pointer w-full sm:w-auto" />
        </header>

        <Card className="p-4">
          <CardContent className="grid gap-3">
            <div className="text-sm text-gray-600 flex flex-wrap items-center gap-2">
              <span className="font-medium">Loaded:</span>
              <span className="px-2 py-1 rounded-full bg-gray-100 text-xs">{sheetUsed || "—"}</span>
              <span className="px-2 py-1 rounded-full bg-gray-100 text-xs">{rowsDiseases.length} diseases</span>
              <span className="px-2 py-1 rounded-full bg-gray-100 text-xs">{rowsDrugs.length} drugs</span>
            </div>

            <div className="grid sm:grid-cols-4 gap-3">
              <div>
                <label className="text-xs text-gray-500">Dataset</label>
                <Select value={kind} onValueChange={(v) => { setKind(v as DatasetKind); setIndex(0); setPicked(null); }}>
                  <SelectTrigger className="w-full"><SelectValue /></SelectTrigger>
                  <SelectContent>
                    <SelectItem value="diseases">Diseases</SelectItem>
                    <SelectItem value="drugs">Drugs</SelectItem>
                  </SelectContent>
                </Select>
              </div>
              <div>
                <label className="text-xs text-gray-500">Quiz mode</label>
                <Select value={mode} onValueChange={(v) => { setMode(v as any); setIndex(0); setPicked(null); }}>
                  <SelectTrigger className="w-full"><SelectValue /></SelectTrigger>
                  <SelectContent>
                    <SelectItem value="fact-to-name">Fact → Name</SelectItem>
                    <SelectItem value="name-to-fact">Name → Fact</SelectItem>
                  </SelectContent>
                </Select>
              </div>
              <div>
                <label className="text-xs text-gray-500">Column</label>
                <Select value={column} onValueChange={(v) => { setColumn(v); setIndex(0); setPicked(null); }}>
                  <SelectTrigger className="w-full"><SelectValue /></SelectTrigger>
                  <SelectContent>
                    {quizCols.map((c) => (
                      <SelectItem key={c} value={c}>{c}</SelectItem>
                    ))}
                  </SelectContent>
                </Select>
              </div>
              <div>
                <label className="text-xs text-gray-500">Options per question</label>
                <Select value={String(count)} onValueChange={(v) => { setCount(Number(v)); setIndex(0); setPicked(null); }}>
                  <SelectTrigger className="w-full"><SelectValue /></SelectTrigger>
                  <SelectContent>
                    {[3,4,5,6].map((n) => (<SelectItem key={n} value={String(n)}>{n}</SelectItem>))}
                  </SelectContent>
                </Select>
              </div>
            </div>

            <div className="flex items-center gap-3 mt-2">
              <Progress value={total ? ((index+1)/total)*100 : 0} className="h-2" />
              <div className="text-xs text-gray-500">{total ? `${index+1} / ${total}` : "0 / 0"}</div>
              <div className="text-xs text-gray-500 ml-auto">Score: {score}</div>
            </div>
          </CardContent>
        </Card>

        <AnimatePresence mode="popLayout">
          {q ? (
            <motion.div key={q.id} initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0, y: -8 }}>
              <Card className="p-5">
                <CardContent className="grid gap-4">
                  <div className="text-sm uppercase tracking-wide text-gray-500">{q.mode === "fact-to-name" ? `${q.column} → ${kind === "diseases" ? "DISEASE" : "DRUG"}` : `${kind === "diseases" ? "DISEASE" : "DRUG"} → ${q.column}`}</div>
                  <div className="text-xl font-semibold whitespace-pre-wrap">{q.prompt}</div>

                  <div className="grid gap-2">
                    {q.options.map((opt, i) => {
                      const isPicked = picked === i;
                      const showCorrect = picked !== null && opt.correct;
                      const cls = [
                        "w-full justify-start text-left",
                        isPicked && !opt.correct ? "ring-2 ring-red-300" : "",
                        showCorrect ? "ring-2 ring-green-400" : "",
                      ].join(" ");
                      return (
                        <Button key={i} variant="outline" className={cls} onClick={() => answer(i)}>
                          <div className="flex flex-col items-start">
                            <span className="font-medium">{opt.label || "(blank)"}</span>
                            {picked !== null && (
                              <span className="text-xs text-gray-500">{opt.name}</span>
                            )}
                          </div>
                        </Button>
                      );
                    })}
                  </div>

                  {picked !== null && (
                    <div className="rounded-xl bg-gray-50 p-3 text-sm text-gray-700">
                      <div className="font-medium mb-1">Explanation</div>
                      <div className="grid sm:grid-cols-2 gap-2 text-xs">
                        <div>
                          <div className="text-gray-500">Correct name</div>
                          <div className="font-semibold">{q.correctName}</div>
                        </div>
                        <div>
                          <div className="text-gray-500">From column</div>
                          <div className="font-semibold">{q.column}</div>
                        </div>
                        <div className="sm:col-span-2">
                          <div className="text-gray-500">Source text</div>
                          <div className="whitespace-pre-wrap">{q.correctFact}</div>
                        </div>
                      </div>
                      <div className="mt-3 flex gap-2">
                        <Button onClick={next}>Next</Button>
                        <Button variant="ghost" onClick={() => { setIndex(0); setScore(0); setPicked(null); }}>Restart Set</Button>
                      </div>
                    </div>
                  )}

                  {picked === null && (
                    <div className="flex gap-2">
                      <Button onClick={() => answer(-1)} disabled={picked !== null}>Skip</Button>
                    </div>
                  )}
                </CardContent>
              </Card>
            </motion.div>
          ) : (
            <Card className="p-5">
              <CardContent>
                <div>No questions yet. Upload your Excel and pick a dataset/column.</div>
              </CardContent>
            </Card>
          )}
        </AnimatePresence>

        <footer className="text-center text-xs text-gray-500 mt-4">
          Automatically detects sheets like "ALL F1 Diseases" and "ALL F1 Drugs" (also W1–W5). Columns are matched case-insensitively.
        </footer>
      </div>
    </div>
  );
}
