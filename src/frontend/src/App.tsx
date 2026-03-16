import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
  AlertDialogTrigger,
} from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Toaster } from "@/components/ui/sonner";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import {
  ArrowDown,
  ArrowUp,
  ChevronRight,
  ClipboardList,
  Database,
  Download,
  FileDown,
  FileUp,
  LayoutList,
  Plus,
  Save,
  Trash2,
} from "lucide-react";
import { AnimatePresence, motion } from "motion/react";
import { useEffect, useRef, useState } from "react";
import { toast } from "sonner";
import * as XLSX from "xlsx";

type FieldConfig = { id: string; name: string };
type Entry = { id: string; fields: Record<string, string>; timestamp: number };

type View = "configure" | "entry";

const TEMPLATE_KEY = "field-template";

function loadTemplate(): FieldConfig[] | null {
  try {
    const raw = localStorage.getItem(TEMPLATE_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

function saveTemplate(fields: FieldConfig[]) {
  localStorage.setItem(TEMPLATE_KEY, JSON.stringify(fields));
}

export default function App() {
  const [view, setView] = useState<View>("configure");
  const [fields, setFields] = useState<FieldConfig[]>(() => {
    const tpl = loadTemplate();
    return tpl ?? [];
  });
  const [entries, setEntries] = useState<Entry[]>([]);
  const [formValues, setFormValues] = useState<Record<string, string>>({});
  const [hasTemplate, setHasTemplate] = useState(() => loadTemplate() !== null);

  useEffect(() => {
    setFormValues((existing) => {
      const next: Record<string, string> = {};
      for (const f of fields) {
        next[f.id] = existing[f.id] ?? "";
      }
      return next;
    });
  }, [fields]);

  const addField = () => {
    setFields((prev) => [...prev, { id: crypto.randomUUID(), name: "" }]);
  };

  const removeField = (id: string) => {
    setFields((prev) => prev.filter((f) => f.id !== id));
  };

  const renameField = (id: string, name: string) => {
    setFields((prev) => prev.map((f) => (f.id === id ? { ...f, name } : f)));
  };

  const moveField = (index: number, dir: -1 | 1) => {
    setFields((prev) => {
      const arr = [...prev];
      const target = index + dir;
      if (target < 0 || target >= arr.length) return prev;
      [arr[index], arr[target]] = [arr[target], arr[index]];
      return arr;
    });
  };

  const handleSaveTemplate = () => {
    saveTemplate(fields);
    setHasTemplate(true);
    toast.success("Template saved!", {
      description: `${fields.length} field${fields.length !== 1 ? "s" : ""} saved to your browser.`,
    });
  };

  const handleLoadTemplate = () => {
    const tpl = loadTemplate();
    if (!tpl) return;
    setFields(tpl);
    toast("Template loaded", {
      description: `${tpl.length} field${tpl.length !== 1 ? "s" : ""} restored.`,
    });
  };

  const canStart =
    fields.length > 0 && fields.every((f) => f.name.trim() !== "");

  const handleStartEntry = () => {
    setEntries([]);
    setView("entry");
  };

  const handleBackToConfigure = () => {
    setView("configure");
  };

  const handleSubmitEntry = (e: React.FormEvent) => {
    e.preventDefault();
    const snapshot: Record<string, string> = {};
    for (const f of fields) {
      snapshot[f.id] = formValues[f.id] ?? "";
    }
    const entry: Entry = {
      id: crypto.randomUUID(),
      fields: snapshot,
      timestamp: Date.now(),
    };
    setEntries((prev) => [entry, ...prev]);
    const cleared: Record<string, string> = {};
    for (const f of fields) cleared[f.id] = "";
    setFormValues(cleared);
    toast.success("Entry added!");
  };

  const handleDeleteEntry = (id: string, index: number) => {
    setEntries((prev) => prev.filter((e) => e.id !== id));
    toast("Entry removed", { description: `Row ${index + 1} deleted.` });
  };

  const handleImportEntries = (newEntries: Entry[]) => {
    setEntries((prev) => [...prev, ...newEntries]);
    toast.success(
      `${newEntries.length} row${newEntries.length !== 1 ? "s" : ""} imported`,
      { description: "Entries appended to the current session." },
    );
  };

  const handleExportExcel = () => {
    const fmtDate = (ts: number) =>
      new Date(ts).toLocaleString("en-US", {
        month: "short",
        day: "numeric",
        year: "numeric",
        hour: "2-digit",
        minute: "2-digit",
      });

    const sheetData = entries.map((entry) => {
      const row: Record<string, string> = {};
      for (const f of fields) {
        row[f.name] = entry.fields[f.id] ?? "";
      }
      row.Timestamp = fmtDate(entry.timestamp);
      return row;
    });

    const ws = XLSX.utils.json_to_sheet(sheetData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Entries");
    XLSX.writeFile(wb, "entries.xlsx");
    toast.success("Excel file downloaded", {
      description: `${entries.length} row${entries.length !== 1 ? "s" : ""} exported.`,
    });
  };

  const formatDate = (ts: number) =>
    new Date(ts).toLocaleString("en-US", {
      month: "short",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit",
    });

  const year = new Date().getFullYear();

  return (
    <div className="min-h-screen bg-background flex flex-col">
      <Toaster richColors position="top-right" />

      <header className="border-b border-border bg-card shadow-xs">
        <div className="max-w-3xl mx-auto px-6 py-5 flex items-center gap-3">
          <div className="w-9 h-9 rounded-lg bg-primary flex items-center justify-center flex-shrink-0">
            <Database className="w-4 h-4 text-primary-foreground" />
          </div>
          <div className="flex-1">
            <h1 className="font-display text-xl font-bold tracking-tight text-foreground leading-none">
              DataEntry
            </h1>
            <p className="text-xs text-muted-foreground mt-0.5">
              {view === "configure"
                ? "Configure your fields"
                : "Enter & review data"}
            </p>
          </div>
          <div className="flex items-center gap-1.5 text-xs text-muted-foreground select-none">
            <span
              className={`px-2.5 py-1 rounded-full font-medium transition-colors ${
                view === "configure"
                  ? "bg-primary text-primary-foreground"
                  : "bg-muted text-muted-foreground"
              }`}
            >
              1 Configure
            </span>
            <ChevronRight className="w-3 h-3" />
            <span
              className={`px-2.5 py-1 rounded-full font-medium transition-colors ${
                view === "entry"
                  ? "bg-primary text-primary-foreground"
                  : "bg-muted text-muted-foreground"
              }`}
            >
              2 Enter Data
            </span>
          </div>
        </div>
      </header>

      <main className="flex-1 max-w-3xl mx-auto w-full px-6 py-10">
        <AnimatePresence mode="wait">
          {view === "configure" ? (
            <motion.div
              key="configure"
              initial={{ opacity: 0, x: -24 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -24 }}
              transition={{ duration: 0.28, ease: "easeOut" }}
            >
              <ConfigureView
                fields={fields}
                hasTemplate={hasTemplate}
                canStart={canStart}
                onAdd={addField}
                onRemove={removeField}
                onRename={renameField}
                onMove={moveField}
                onSaveTemplate={handleSaveTemplate}
                onLoadTemplate={handleLoadTemplate}
                onStart={handleStartEntry}
              />
            </motion.div>
          ) : (
            <motion.div
              key="entry"
              initial={{ opacity: 0, x: 24 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: 24 }}
              transition={{ duration: 0.28, ease: "easeOut" }}
            >
              <EntryView
                fields={fields}
                entries={entries}
                formValues={formValues}
                onFieldChange={(id, val) =>
                  setFormValues((prev) => ({ ...prev, [id]: val }))
                }
                onSubmit={handleSubmitEntry}
                onDeleteEntry={handleDeleteEntry}
                onBack={handleBackToConfigure}
                onImport={handleImportEntries}
                onExport={handleExportExcel}
                formatDate={formatDate}
              />
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      <footer className="border-t border-border mt-auto">
        <div className="max-w-3xl mx-auto px-6 py-5 text-center">
          <p className="text-xs text-muted-foreground">
            &copy; {year}. Built with{" "}
            <span className="text-destructive">&hearts;</span> using{" "}
            <a
              href={`https://caffeine.ai?utm_source=caffeine-footer&utm_medium=referral&utm_content=${encodeURIComponent(window.location.hostname)}`}
              target="_blank"
              rel="noopener noreferrer"
              className="text-primary hover:underline"
            >
              caffeine.ai
            </a>
          </p>
        </div>
      </footer>
    </div>
  );
}

/* ─── Configure View ─────────────────────────────────────────────────────── */

interface ConfigureViewProps {
  fields: FieldConfig[];
  hasTemplate: boolean;
  canStart: boolean;
  onAdd: () => void;
  onRemove: (id: string) => void;
  onRename: (id: string, name: string) => void;
  onMove: (index: number, dir: -1 | 1) => void;
  onSaveTemplate: () => void;
  onLoadTemplate: () => void;
  onStart: () => void;
}

function ConfigureView({
  fields,
  hasTemplate,
  canStart,
  onAdd,
  onRemove,
  onRename,
  onMove,
  onSaveTemplate,
  onLoadTemplate,
  onStart,
}: ConfigureViewProps) {
  return (
    <div className="space-y-8">
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-2">
          <LayoutList className="w-4 h-4 text-primary" />
          <h2 className="font-display text-lg font-bold text-foreground">
            Field Configuration
          </h2>
        </div>
        <div className="flex items-center gap-2">
          {hasTemplate && (
            <Button
              variant="outline"
              size="sm"
              data-ocid="configurator.load_button"
              onClick={onLoadTemplate}
              className="gap-1.5"
            >
              <Download className="w-3.5 h-3.5" />
              Load Template
            </Button>
          )}
          <Button
            variant="outline"
            size="sm"
            data-ocid="configurator.save_button"
            onClick={onSaveTemplate}
            disabled={fields.length === 0}
            className="gap-1.5"
          >
            <Save className="w-3.5 h-3.5" />
            Save as Template
          </Button>
        </div>
      </div>

      <div className="bg-card border border-border rounded-xl shadow-card overflow-hidden">
        {fields.length === 0 ? (
          <div
            data-ocid="configurator.empty_state"
            className="flex flex-col items-center justify-center py-16 px-6 text-center gap-3"
          >
            <div className="w-12 h-12 rounded-xl bg-muted flex items-center justify-center">
              <LayoutList className="w-5 h-5 text-muted-foreground" />
            </div>
            <div>
              <p className="font-medium text-foreground text-sm">
                No fields yet
              </p>
              <p className="text-xs text-muted-foreground mt-0.5">
                Click &ldquo;Add Field&rdquo; to start building your form.
              </p>
            </div>
          </div>
        ) : (
          <ul className="divide-y divide-border">
            <AnimatePresence initial={false}>
              {fields.map((field, index) => (
                <motion.li
                  key={field.id}
                  layout
                  initial={{ opacity: 0, height: 0 }}
                  animate={{ opacity: 1, height: "auto" }}
                  exit={{ opacity: 0, height: 0 }}
                  transition={{ duration: 0.18 }}
                  data-ocid={`field.item.${index + 1}`}
                  className="flex items-center gap-3 px-5 py-3.5 bg-card hover:bg-muted/20 transition-colors"
                >
                  <span className="w-6 h-6 rounded-md bg-muted flex items-center justify-center text-xs font-semibold text-muted-foreground flex-shrink-0">
                    {index + 1}
                  </span>
                  <div className="flex-1 min-w-0">
                    <Input
                      data-ocid={`field.input.${index + 1}`}
                      value={field.name}
                      onChange={(e) => onRename(field.id, e.target.value)}
                      placeholder={`Field ${index + 1} name…`}
                      className="h-8 text-sm"
                    />
                  </div>
                  <div className="flex gap-1 flex-shrink-0">
                    <Button
                      variant="ghost"
                      size="icon"
                      data-ocid={`field.up_button.${index + 1}`}
                      disabled={index === 0}
                      onClick={() => onMove(index, -1)}
                      className="h-8 w-8"
                      title="Move up"
                    >
                      <ArrowUp className="w-3.5 h-3.5" />
                    </Button>
                    <Button
                      variant="ghost"
                      size="icon"
                      data-ocid={`field.down_button.${index + 1}`}
                      disabled={index === fields.length - 1}
                      onClick={() => onMove(index, 1)}
                      className="h-8 w-8"
                      title="Move down"
                    >
                      <ArrowDown className="w-3.5 h-3.5" />
                    </Button>
                  </div>
                  <Button
                    variant="ghost"
                    size="icon"
                    data-ocid={`field.delete_button.${index + 1}`}
                    onClick={() => onRemove(field.id)}
                    className="h-8 w-8 text-muted-foreground hover:text-destructive hover:bg-destructive/10 flex-shrink-0"
                    title="Remove field"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </Button>
                </motion.li>
              ))}
            </AnimatePresence>
          </ul>
        )}
      </div>

      <div className="flex items-center justify-between gap-3">
        <Button
          variant="outline"
          data-ocid="configurator.add_button"
          onClick={onAdd}
          className="gap-2"
        >
          <Plus className="w-4 h-4" />
          Add Field
        </Button>
        <Button
          data-ocid="configurator.submit_button"
          disabled={!canStart}
          onClick={onStart}
          className="gap-2"
        >
          Start Entering Data
          <ChevronRight className="w-4 h-4" />
        </Button>
      </div>

      {!canStart && fields.length > 0 && (
        <p className="text-xs text-muted-foreground -mt-4">
          All fields must have a name before you can continue.
        </p>
      )}
    </div>
  );
}

/* ─── Entry View ─────────────────────────────────────────────────────────── */

interface EntryViewProps {
  fields: FieldConfig[];
  entries: Entry[];
  formValues: Record<string, string>;
  onFieldChange: (id: string, value: string) => void;
  onSubmit: (e: React.FormEvent) => void;
  onDeleteEntry: (id: string, index: number) => void;
  onBack: () => void;
  onImport: (entries: Entry[]) => void;
  onExport: () => void;
  formatDate: (ts: number) => string;
}

function EntryView({
  fields,
  entries,
  formValues,
  onFieldChange,
  onSubmit,
  onDeleteEntry,
  onBack,
  onImport,
  onExport,
  formatDate,
}: EntryViewProps) {
  const [confirmOpen, setConfirmOpen] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const inputRefs = useRef<(HTMLInputElement | null)[]>([]);
  const submitBtnRef = useRef<HTMLButtonElement>(null);

  const handleBackClick = () => {
    if (entries.length > 0) {
      setConfirmOpen(true);
    } else {
      onBack();
    }
  };

  const handleFieldKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    index: number,
  ) => {
    if (e.key !== "Enter") return;
    e.preventDefault();
    const next = inputRefs.current[index + 1];
    if (next) {
      next.focus();
    } else {
      submitBtnRef.current?.focus();
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target?.result;
      const wb = XLSX.read(data, { type: "array" });
      const sheetName = wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json<string[]>(ws, { header: 1 });

      if (rows.length < 2) {
        toast.error("No data rows found in the file.");
        return;
      }

      const rawHeaders = rows[0] as string[];
      const headers = rawHeaders.map((h) =>
        String(h ?? "")
          .trim()
          .toLowerCase(),
      );

      const headerToField: Record<number, FieldConfig> = {};
      const skipped: string[] = [];

      for (let colIdx = 0; colIdx < headers.length; colIdx++) {
        const h = headers[colIdx];
        const match = fields.find((f) => f.name.trim().toLowerCase() === h);
        if (match) {
          headerToField[colIdx] = match;
        } else if (h !== "" && h !== "timestamp") {
          skipped.push(rawHeaders[colIdx]);
        }
      }

      const newEntries: Entry[] = [];
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i] as string[];
        if (!row || row.length === 0) continue;
        const fieldValues: Record<string, string> = {};
        for (const f of fields) fieldValues[f.id] = "";
        for (const [colIdxStr, field] of Object.entries(headerToField)) {
          const colIdx = Number(colIdxStr);
          fieldValues[field.id] = String(row[colIdx] ?? "");
        }
        newEntries.push({
          id: crypto.randomUUID(),
          fields: fieldValues,
          timestamp: Date.now(),
        });
      }

      if (skipped.length > 0) {
        toast(`Some columns skipped: ${skipped.join(", ")}`, {
          description:
            "These column headers didn't match any configured field.",
        });
      }

      onImport(newEntries);
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  return (
    <div className="space-y-10">
      {/* Top bar */}
      <div className="flex items-center justify-between gap-3 flex-wrap">
        <div className="flex items-center gap-2">
          <ClipboardList className="w-4 h-4 text-primary" />
          <h2 className="font-display text-lg font-bold text-foreground">
            Data Entry
          </h2>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={handleFileChange}
          />

          <Button
            variant="outline"
            size="sm"
            data-ocid="entry.upload_button"
            onClick={() => fileInputRef.current?.click()}
            className="gap-1.5"
          >
            <FileUp className="w-3.5 h-3.5" />
            Upload Excel
          </Button>

          <Button
            variant="outline"
            size="sm"
            data-ocid="entry.download_button"
            onClick={onExport}
            disabled={entries.length === 0}
            className="gap-1.5"
          >
            <FileDown className="w-3.5 h-3.5" />
            Download as Excel
          </Button>

          <AlertDialog open={confirmOpen} onOpenChange={setConfirmOpen}>
            <AlertDialogTrigger asChild>
              <Button
                variant="outline"
                size="sm"
                data-ocid="entry.reconfigure_button"
                onClick={handleBackClick}
                className="gap-1.5"
              >
                &larr; Reconfigure Fields
              </Button>
            </AlertDialogTrigger>
            <AlertDialogContent data-ocid="entry.dialog">
              <AlertDialogHeader>
                <AlertDialogTitle>Discard session entries?</AlertDialogTitle>
                <AlertDialogDescription>
                  Going back will clear the {entries.length} entr
                  {entries.length === 1 ? "y" : "ies"} recorded this session.
                  This cannot be undone.
                </AlertDialogDescription>
              </AlertDialogHeader>
              <AlertDialogFooter>
                <AlertDialogCancel data-ocid="entry.cancel_button">
                  Stay here
                </AlertDialogCancel>
                <AlertDialogAction
                  data-ocid="entry.confirm_button"
                  onClick={onBack}
                  className="bg-destructive text-destructive-foreground hover:bg-destructive/90"
                >
                  Discard &amp; go back
                </AlertDialogAction>
              </AlertDialogFooter>
            </AlertDialogContent>
          </AlertDialog>
        </div>
      </div>

      {/* Form card */}
      <section
        className="bg-card border border-border rounded-xl shadow-card p-7"
        aria-label="Entry form"
      >
        <form onSubmit={onSubmit} noValidate>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-5">
            {fields.map((field, index) => (
              <div key={field.id} className="space-y-1.5">
                <Label
                  htmlFor={`entry-${field.id}`}
                  className="text-sm font-medium"
                >
                  {field.name}
                </Label>
                <Input
                  id={`entry-${field.id}`}
                  data-ocid={`entry.form.input.${index + 1}`}
                  ref={(el) => {
                    inputRefs.current[index] = el;
                  }}
                  value={formValues[field.id] ?? ""}
                  onChange={(e) => onFieldChange(field.id, e.target.value)}
                  onKeyDown={(e) => handleFieldKeyDown(e, index)}
                  placeholder={`Enter ${field.name}…`}
                  className="h-9"
                />
              </div>
            ))}
          </div>
          <div className="mt-6">
            <Button
              ref={submitBtnRef}
              type="submit"
              data-ocid="entry.form.submit_button"
              className="gap-2"
            >
              <Plus className="w-4 h-4" />
              Add Entry
            </Button>
          </div>
        </form>
      </section>

      {/* Entries table */}
      <section aria-label="Recorded entries">
        <div className="flex items-center justify-between mb-4">
          <h3 className="font-display text-base font-bold text-foreground">
            Recorded Entries
          </h3>
          {entries.length > 0 && (
            <span className="text-sm text-muted-foreground">
              {entries.length} row{entries.length !== 1 ? "s" : ""}
            </span>
          )}
        </div>

        <div className="bg-card border border-border rounded-xl shadow-card overflow-hidden">
          {entries.length === 0 ? (
            <div
              data-ocid="entries.empty_state"
              className="flex flex-col items-center justify-center py-16 px-6 text-center gap-3"
            >
              <div className="w-12 h-12 rounded-xl bg-muted flex items-center justify-center">
                <Database className="w-5 h-5 text-muted-foreground" />
              </div>
              <div>
                <p className="font-medium text-foreground text-sm">
                  No entries yet
                </p>
                <p className="text-xs text-muted-foreground mt-0.5">
                  Fill in the form above and click Add Entry.
                </p>
              </div>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <Table data-ocid="entries.table">
                <TableHeader>
                  <TableRow className="bg-muted/40">
                    {fields.map((f) => (
                      <TableHead
                        key={f.id}
                        className="font-semibold text-foreground whitespace-nowrap"
                      >
                        {f.name}
                      </TableHead>
                    ))}
                    <TableHead className="font-semibold text-foreground whitespace-nowrap">
                      Time
                    </TableHead>
                    <TableHead className="w-10" />
                  </TableRow>
                </TableHeader>
                <TableBody>
                  <AnimatePresence initial={false}>
                    {entries.map((entry, index) => (
                      <motion.tr
                        key={entry.id}
                        layout
                        initial={{ opacity: 0, y: -6 }}
                        animate={{ opacity: 1, y: 0 }}
                        exit={{ opacity: 0, x: 20 }}
                        transition={{ duration: 0.2 }}
                        data-ocid={`entries.item.${index + 1}`}
                        className="border-b border-border last:border-0 hover:bg-muted/20 transition-colors"
                      >
                        {fields.map((f) => (
                          <TableCell key={f.id} className="text-sm">
                            {entry.fields[f.id] || (
                              <span className="italic text-muted-foreground opacity-50">
                                &mdash;
                              </span>
                            )}
                          </TableCell>
                        ))}
                        <TableCell className="text-xs text-muted-foreground whitespace-nowrap">
                          {formatDate(entry.timestamp)}
                        </TableCell>
                        <TableCell>
                          <Button
                            variant="ghost"
                            size="icon"
                            data-ocid={`entries.delete_button.${index + 1}`}
                            onClick={() => onDeleteEntry(entry.id, index)}
                            className="h-8 w-8 text-muted-foreground hover:text-destructive hover:bg-destructive/10"
                            title="Delete entry"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </Button>
                        </TableCell>
                      </motion.tr>
                    ))}
                  </AnimatePresence>
                </TableBody>
              </Table>
            </div>
          )}
        </div>
      </section>
    </div>
  );
}
