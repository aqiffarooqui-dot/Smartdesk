import { useEffect, useMemo, useRef, useState } from 'react';
import { openDB, type IDBPDatabase } from 'idb';
import * as XLSX from 'xlsx';
import {
  Activity, Archive, ArrowDownToLine, ArrowUpFromLine, Bell, BookOpen,
  Check, ChevronDown, CircleHelp, Cloud, Command, Database, FileSpreadsheet,
  Folder, FolderPlus, HardDrive, LayoutDashboard, ListFilter, LockKeyhole,
  Menu, MoreHorizontal, Plus, Search, Settings2, ShieldCheck, Sparkles,
  Table2, Trash2, Users, X, Zap
} from 'lucide-react';

type FieldType = 'text' | 'number' | 'date' | 'select' | 'checkbox';
type Field = { id: string; name: string; type: FieldType; options?: string[] };
type Category = { id: string; name: string; icon: string; color: string; fields: Field[]; createdAt: string };
type RecordRow = { id: string; categoryId: string; values: Record<string, unknown>; createdAt: string; updatedAt: string };
type Workspace = { version: 1; exportedAt: string; categories: Category[]; records: RecordRow[] };
const DB_NAME = 'smartdesk-local';
const DB_VERSION = 2;
let dbPromise: Promise<IDBPDatabase> | undefined;
function database() {
  if (!dbPromise) dbPromise = openDB(DB_NAME, DB_VERSION, {
    upgrade(db) {
      if (!db.objectStoreNames.contains('categories')) db.createObjectStore('categories', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta');
      if (!db.objectStoreNames.contains('records')) {
        const store = db.createObjectStore('records', { keyPath: 'id' });
        store.createIndex('categoryId', 'categoryId');
      }
    },
  });
  return dbPromise;
}
const uid = () => crypto.randomUUID();
const starter: Category[] = [
  { id: 'cat-projects', name: 'Projects', icon: '◈', color: '#6478e8', createdAt: new Date().toISOString(), fields: [
    { id: 'f-name', name: 'Project name', type: 'text' }, { id: 'f-status', name: 'Status', type: 'select', options: ['Not started', 'In progress', 'On hold', 'Completed'] }, { id: 'f-owner', name: 'Owner', type: 'text' }, { id: 'f-due', name: 'Due date', type: 'date' }
  ]},
  { id: 'cat-tasks', name: 'Tasks', icon: '✓', color: '#21a68a', createdAt: new Date().toISOString(), fields: [
    { id: 't-title', name: 'Task', type: 'text' }, { id: 't-priority', name: 'Priority', type: 'select', options: ['Low', 'Medium', 'High'] }, { id: 't-done', name: 'Completed', type: 'checkbox' }
  ]},
  { id: 'cat-contacts', name: 'Contacts', icon: '◎', color: '#d69b42', createdAt: new Date().toISOString(), fields: [
    { id: 'c-name', name: 'Name', type: 'text' }, { id: 'c-email', name: 'Email', type: 'text' }, { id: 'c-company', name: 'Company', type: 'text' }
  ]},
];
const sampleRecords: RecordRow[] = [
  { id: 'r1', categoryId: 'cat-projects', values: { 'f-name': 'Operations dashboard', 'f-status': 'In progress', 'f-owner': 'Me', 'f-due': '' }, createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() },
  { id: 'r2', categoryId: 'cat-projects', values: { 'f-name': 'Quarterly review', 'f-status': 'Not started', 'f-owner': 'Team', 'f-due': '' }, createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() },
  { id: 'r3', categoryId: 'cat-tasks', values: { 't-title': 'Prepare weekly report', 't-priority': 'High', 't-done': false }, createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() },
];
const palette = ['#6478e8', '#21a68a', '#d69b42', '#9873d8', '#df7890', '#4b9bc2'];
function download(name: string, content: BlobPart, type: string) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = document.createElement('a'); a.href = url; a.download = name; a.click(); URL.revokeObjectURL(url);
}
function App() {
  const [categories, setCategories] = useState<Category[]>([]);
  const [records, setRecords] = useState<RecordRow[]>([]);
  const [active, setActive] = useState('all');
  const [query, setQuery] = useState('');
  const [modal, setModal] = useState<'record' | 'category' | null>(null);
  const [editing, setEditing] = useState<RecordRow | null>(null);
  const [recordValues, setRecordValues] = useState<Record<string, unknown>>({});
  const [categoryName, setCategoryName] = useState('');
  const [categoryFields, setCategoryFields] = useState<Field[]>([{ id: uid(), name: 'Name', type: 'text' }]);
  const [loading, setLoading] = useState(true);
  const [notice, setNotice] = useState('');
  const [mobileNav, setMobileNav] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);
  const excelRef = useRef<HTMLInputElement>(null);

  async function refresh() {
    const db = await database();
    let cats = await db.getAll('categories');
    let rows = await db.getAll('records');
    const seeded = await db.get('meta', 'seeded');
    if (!seeded) {
      const tx = db.transaction(['categories', 'records'], 'readwrite');
      for (const c of starter) await tx.objectStore('categories').put(c);
      for (const r of sampleRecords) await tx.objectStore('records').put(r);
      await tx.done;
      await db.put('meta', true, 'seeded');
      cats = starter; rows = sampleRecords;
    }
    setCategories(cats); setRecords(rows); setLoading(false);
  }
  useEffect(() => { refresh().catch(() => { setNotice('Local database could not be opened.'); setLoading(false); }); }, []);
  const activeCategory = categories.find(c => c.id === active);
  const filtered = useMemo(() => records.filter(r => (active === 'all' || r.categoryId === active) &&
    (query.trim() === '' || JSON.stringify([r.values, categories.find(c => c.id === r.categoryId)?.name]).toLowerCase().includes(query.toLowerCase()))), [records, active, query, categories]);
  const recent = [...records].sort((a,b) => b.updatedAt.localeCompare(a.updatedAt)).slice(0,5);
  const total = records.length;
  const completed = records.filter(r => Object.entries(r.values).some(([k,v]) => k.toLowerCase().includes('done') && v === true) || Object.values(r.values).some(v => v === 'Completed')).length;

  async function saveRecord() {
    if (!activeCategory) return;
    const now = new Date().toISOString();
    const row: RecordRow = editing ? { ...editing, values: recordValues, updatedAt: now } : { id: uid(), categoryId: activeCategory.id, values: recordValues, createdAt: now, updatedAt: now };
    const db = await database(); await db.put('records', row); await refresh(); setModal(null); setEditing(null); setNotice(editing ? 'Record updated' : 'Record added');
  }
  async function deleteRecord(row: RecordRow) {
    if (!confirm('Delete this record? This cannot be undone unless you have a backup.')) return;
    await (await database()).delete('records', row.id); await refresh(); setNotice('Record deleted');
  }
  async function createCategory() {
    const name = categoryName.trim(); if (!name || !categoryFields.some(f => f.name.trim())) return;
    const category: Category = { id: uid(), name, icon: '▦', color: palette[categories.length % palette.length], fields: categoryFields.filter(f => f.name.trim()), createdAt: new Date().toISOString() };
    await (await database()).put('categories', category); await refresh(); setActive(category.id); setModal(null); setCategoryName(''); setCategoryFields([{ id: uid(), name: 'Name', type: 'text' }]); setNotice('Category created');
  }
  function openRecord(row?: RecordRow) {
    if (!activeCategory) { setNotice('Choose a category before adding a record'); return; }
    setEditing(row || null); setRecordValues(row ? { ...row.values } : Object.fromEntries(activeCategory.fields.map(f => [f.id, f.type === 'checkbox' ? false : '']))); setModal('record');
  }
  function exportXlsx() {
    const wb = XLSX.utils.book_new();
    const cats = active === 'all' ? categories : categories.filter(c => c.id === active);
    for (const c of cats) {
      const rows = records.filter(r => r.categoryId === c.id).map(r => Object.fromEntries(c.fields.map(f => [f.name, r.values[f.id] ?? ''])));
      const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [Object.fromEntries(c.fields.map(f => [f.name, '']))]);
      XLSX.utils.book_append_sheet(wb, ws, c.name.slice(0,31));
    }
    if (!cats.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['No categories']]), 'SmartDesk');
    XLSX.writeFile(wb, 'SmartDesk-Export.xlsx'); setNotice('Excel workbook exported');
  }
  function exportCsv() {
    const cats = active === 'all' ? categories : categories.filter(c => c.id === active);
    for (const c of cats) {
      const rows = records.filter(r => r.categoryId === c.id).map(r => Object.fromEntries(c.fields.map(f => [f.name, r.values[f.id] ?? ''])));
      const ws = XLSX.utils.json_to_sheet(rows); download(c.name.replace(/[^a-z0-9-_]/gi,'_')+'.csv', XLSX.utils.sheet_to_csv(ws), 'text/csv;charset=utf-8');
    }
    setNotice('CSV export started');
  }
  async function importExcel(file?: File) {
    if (!file) return;
    try {
      const bytes = await file.arrayBuffer();
      const workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
      if (!workbook.SheetNames.length) throw new Error('This workbook has no worksheets.');

      const normalize = (value: string) => value.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      const singleSheetTarget = workbook.SheetNames.length === 1 ? activeCategory : undefined;
      const plans: { category: Category; fields: Field[]; rows: RecordRow[]; sheetName: string; found: number; duplicates: number; newFields: number }[] = [];
      let skippedSheets = 0;
      const now = new Date().toISOString();

      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '', raw: false });
        if (!rawRows.length) { skippedSheets++; continue; }
        const headers = Object.keys(rawRows[0]).filter(h => h.trim());
        if (!headers.length) { skippedSheets++; continue; }

        const existingByName = categories.find(c => normalize(c.name) === normalize(sheetName));
        const target = singleSheetTarget || existingByName;
        const category: Category = target || {
          id: uid(), name: sheetName.slice(0, 60) || file.name.replace(/\\.(xlsx|xls|csv)$/i, ''),
          icon: '▦', color: palette[(categories.length + plans.length) % palette.length],
          createdAt: now,
          fields: headers.map((name, i) => ({ id: uid(), name: name.trim() || `Column ${i + 1}`, type: 'text' as FieldType }))
        };
        const fields = [...category.fields];
        const headerFieldIds = new Map<string, string>();
        const mappingLines: string[] = [];
        for (const header of headers) {
          const matched = fields.find(f => normalize(f.name) === normalize(header));
          const choices = fields.map((f, i) => `${i + 1}. ${f.name} (${f.type})`).join('\\n');
          const choice = window.prompt(
            `Map Excel column "${header}" to a SmartDesk field.\\nEnter a field number, or leave blank to create a new field.\\n\\n${choices || 'No existing fields'}`,
            matched ? String(fields.indexOf(matched) + 1) : ''
          );
          if (choice === null) throw new Error('Import cancelled during column mapping.');
          const selectedIndex = Number(choice.trim()) - 1;
          let field = Number.isInteger(selectedIndex) && selectedIndex >= 0 && selectedIndex < fields.length
            ? fields[selectedIndex]
            : undefined;
          if (!field) {
            const typeChoice = window.prompt(
              `Choose data type for "${header}": text, number, date, select, checkbox`,
              'text'
            );
            if (typeChoice === null) throw new Error('Import cancelled during column mapping.');
            const allowed: FieldType[] = ['text', 'number', 'date', 'select', 'checkbox'];
            const selectedType = allowed.includes(typeChoice.trim().toLowerCase() as FieldType)
              ? typeChoice.trim().toLowerCase() as FieldType
              : 'text';
            field = { id: uid(), name: header.trim() || `Column ${fields.length + 1}`, type: selectedType };
            if (selectedType === 'select') field.options = [];
            fields.push(field);
          }
          headerFieldIds.set(header, field.id);
          mappingLines.push(`${header} → ${field.name} (${field.type})`);
        }

        const existingKeys = new Set(records.filter(r => r.categoryId === category.id).map(r => JSON.stringify(r.values)));
        const imported: RecordRow[] = [];
        let duplicates = 0;
        for (const source of rawRows) {
          const values: Record<string, unknown> = {};
          for (const header of headers) {
            const field = fields.find(f => f.id === headerFieldIds.get(header))!;
            const raw = source[header];
            let value: unknown = raw ?? '';
            if (field.type === 'checkbox') {
              const text = String(raw).trim().toLowerCase();
              value = raw === true || ['true', 'yes', 'y', '1', 'checked'].includes(text);
            } else if (field.type === 'number' && raw !== '') {
              const number = Number(raw);
              value = Number.isFinite(number) ? number : raw;
            } else if (raw instanceof Date) {
              value = raw.toISOString().slice(0, 10);
            }
            values[field.id] = value;
          }
          const key = JSON.stringify(values);
          if (existingKeys.has(key)) { duplicates++; continue; }
          existingKeys.add(key);
          imported.push({ id: uid(), categoryId: category.id, values, createdAt: now, updatedAt: now });
        }
        plans.push({ category, fields, rows: imported, sheetName, found: rawRows.length, duplicates, newFields: fields.length - category.fields.length });
      }

      if (!plans.length) throw new Error('No worksheets with header rows and data were found.');
      const totalRows = plans.reduce((sum, plan) => sum + plan.rows.length, 0);
      const totalDuplicates = plans.reduce((sum, plan) => sum + plan.duplicates, 0);
      const summary = plans.map(plan => `• ${plan.sheetName}: ${plan.found} found, ${plan.rows.length} new, ${plan.duplicates} duplicates, ${plan.newFields} new fields`).join('\\n');
      if (!totalRows) {
        setNotice(`No new rows to import. ${totalDuplicates} duplicate rows were skipped.`);
        return;
      }
      const confirmed = confirm(`Import preview\\n\\nWorksheets: ${plans.length}\\nNew rows: ${totalRows}\\nDuplicates skipped: ${totalDuplicates}\\nEmpty sheets skipped: ${skippedSheets}\\n\\n${summary}\\n\\nImport each worksheet as its own collection? A single-sheet file will use the selected collection when one is open.`);
      if (!confirmed) return;

      const db = await database();
      const tx = db.transaction(['categories', 'records'], 'readwrite');
      for (const plan of plans) {
        await tx.objectStore('categories').put({ ...plan.category, fields: plan.fields });
        for (const row of plan.rows) await tx.objectStore('records').put(row);
      }
      await tx.done;
      await refresh();
      setActive(plans[plans.length - 1].category.id);
      setNotice(`Imported ${totalRows} rows across ${plans.length} worksheets. ${totalDuplicates} duplicates skipped.`);
    } catch (error) {
      setNotice(error instanceof Error ? error.message : 'Excel import failed.');
    } finally {
      if (excelRef.current) excelRef.current.value = '';
    }
  }

  async function backup() {
    const archive: Workspace = { version: 1, exportedAt: new Date().toISOString(), categories, records };
    download('SmartDesk-Backup-'+new Date().toISOString().slice(0,10)+'.json', JSON.stringify(archive, null, 2), 'application/json');
    setNotice('Portable JSON backup created');
  }
  async function restore(file?: File) {
    if (!file) return;
    try {
      const data = JSON.parse(await file.text()) as Workspace;
      if (data.version !== 1 || !Array.isArray(data.categories) || !Array.isArray(data.records)) throw new Error('Unsupported backup format');
      if (!confirm('Restore this backup? Existing local SmartDesk data will be replaced. Export a backup first if needed.')) return;
      const db = await database(); const tx = db.transaction(['categories','records'], 'readwrite');
      await tx.objectStore('categories').clear(); await tx.objectStore('records').clear();
      for (const c of data.categories) await tx.objectStore('categories').put(c);
      for (const r of data.records) await tx.objectStore('records').put(r);
      await tx.done; await refresh(); setActive('all'); setNotice('Backup restored successfully');
    } catch (e) { setNotice(e instanceof Error ? e.message : 'Could not restore backup'); }
    finally { if (fileRef.current) fileRef.current.value = ''; }
  }
  async function removeCategory(c: Category) {
    if (!confirm('Delete this category and all its records? Export a backup first if you need them.')) return;
    const db = await database(); const tx = db.transaction(['categories','records'], 'readwrite');
    await tx.objectStore('categories').delete(c.id);
    for (const r of records.filter(x => x.categoryId === c.id)) await tx.objectStore('records').delete(r.id);
    await tx.done; setActive('all'); await refresh(); setNotice('Category deleted');
  }

  if (loading) return <div className="loading-screen"><div className="brand-mark">S</div><span>Preparing your workspace…</span></div>;
  return <div className="app-shell">
    <aside className={'sidebar '+(mobileNav ? 'sidebar-open' : '')}>
      <div className="brand"><div className="brand-mark">S</div><div><strong>smartdesk</strong><small>WORKSPACE</small></div><button className="icon-btn mobile-close" onClick={()=>setMobileNav(false)}><X size={18}/></button></div>
      <div className="workspace-switch"><div className="workspace-avatar">A</div><div><b>My workspace</b><small>Personal space · Local</small></div><ChevronDown size={15}/></div>
      <div className="nav-label">WORKSPACE</div>
      <button className={'nav-item '+(active==='all'?'selected':'')} onClick={()=>{setActive('all');setMobileNav(false)}}><LayoutDashboard size={18}/> Overview <span className="nav-count">{total}</span></button>
      <div className="nav-label category-heading">YOUR CATEGORIES <button className="tiny-icon" onClick={()=>setModal('category')} title="Create category"><Plus size={15}/></button></div>
      <div className="category-list">{categories.map(c=><div className="category-nav-row" key={c.id}><button className={'nav-item '+(active===c.id?'selected':'')} onClick={()=>{setActive(c.id);setMobileNav(false)}}><span className="category-dot" style={{background:c.color}}>{c.icon}</span><span className="category-name">{c.name}</span><span className="nav-count">{records.filter(r=>r.categoryId===c.id).length}</span></button><button className="tiny-icon category-delete" title={'Delete '+c.name} onClick={()=>removeCategory(c)}><MoreHorizontal size={16}/></button></div>)}</div>
      <div className="sidebar-bottom">
        <div className="storage-card"><div className="storage-icon"><HardDrive size={16}/></div><div><b>Local storage</b><small>Your data stays on this device</small></div><span className="online-dot"/></div>
        <div className="nav-label">PREFERENCES</div>
        <button className="nav-item" onClick={()=>excelRef.current?.click()}><FileSpreadsheet size={18}/> Import Excel</button><button className="nav-item" onClick={backup}><ShieldCheck size={18}/> Export backup</button><button className="nav-item" onClick={()=>fileRef.current?.click()}><ArrowUpFromLine size={18}/> Restore backup</button>
        <button className="nav-item" onClick={()=>setNotice('Team accounts and cloud sync are planned for Phase 3.')}><Users size={18}/> Team & sharing <span className="soon">SOON</span></button>
        <div className="profile-row"><div className="profile-avatar">A</div><div><b>Workspace owner</b><small>Local account</small></div><Settings2 size={17}/></div>
      </div>
    </aside>
    {mobileNav && <button className="mobile-scrim" onClick={()=>setMobileNav(false)} aria-label="Close navigation"/>}
    <main className="main-area">
      <header className="topbar"><div className="top-left"><button className="icon-btn mobile-menu" onClick={()=>setMobileNav(true)}><Menu size={20}/></button><div className="breadcrumb">Workspace <span>/</span> <b>{activeCategory?.name || 'Overview'}</b></div></div><div className="top-actions"><div className="global-search"><Search size={17}/><input value={query} onChange={e=>setQuery(e.target.value)} placeholder="Search anything…"/><kbd>⌘ K</kbd></div><button className="icon-btn" title="Local-only mode"><Cloud size={18}/><span className="status-dot"/></button><button className="icon-btn" title="Data safety"><LockKeyhole size={17}/></button></div></header>
      <div className="content">
        <div className="welcome-row"><div><div className="eyebrow"><Sparkles size={14}/> YOUR WORK, IN ONE PLACE</div><h1>{activeCategory ? activeCategory.name : 'Good to see you.'}</h1><p>{activeCategory ? 'Keep this collection tidy, searchable and exportable.' : 'A calmer space for everything you need to keep track of.'}</p></div><div className="welcome-actions"><button className="btn btn-secondary" onClick={()=>excelRef.current?.click()}><ArrowUpFromLine size={16}/> Import Excel</button><button className="btn btn-secondary" onClick={exportXlsx}><ArrowDownToLine size={16}/> Export Excel</button><button className="btn btn-primary" onClick={()=>activeCategory ? openRecord() : setModal('category')}><Plus size={17}/> {activeCategory ? 'Add record' : 'New category'}</button></div></div>
        {!activeCategory && <div className="stats-grid"><div className="stat-card"><div className="stat-top"><span>Total records</span><div className="stat-icon purple"><Database size={17}/></div></div><strong>{total}</strong><small>Across all categories</small></div><div className="stat-card"><div className="stat-top"><span>Categories</span><div className="stat-icon green"><Folder size={17}/></div></div><strong>{categories.length}</strong><small>Your custom collections</small></div><div className="stat-card"><div className="stat-top"><span>Completed items</span><div className="stat-icon amber"><Check size={17}/></div></div><strong>{completed}</strong><small>Based on status fields</small></div><div className="stat-card"><div className="stat-top"><span>Data protection</span><div className="stat-icon blue"><ShieldCheck size={17}/></div></div><strong className="stat-word">Local-first</strong><small>Exportable at any time</small></div></div>}
        {!activeCategory && <div className="section-heading"><div><h2>Your collections</h2><p>Everything organized into simple, searchable spaces.</p></div><button className="text-btn" onClick={()=>setModal('category')}><FolderPlus size={16}/> Create category</button></div>}
        {!activeCategory && <div className="collection-grid">{categories.map(c=><button className="collection-card" key={c.id} onClick={()=>setActive(c.id)}><div className="collection-top"><div className="collection-icon" style={{background:c.color+'18',color:c.color}}>{c.icon}</div><MoreHorizontal size={18} className="muted-icon"/></div><b>{c.name}</b><span>{records.filter(r=>r.categoryId===c.id).length} records · {c.fields.length} fields</span><div className="collection-footer"><span>Open collection</span><span className="arrow">↗</span></div></button>)}
          <button className="add-collection-card" onClick={()=>setModal('category')}><div className="add-circle"><Plus size={19}/></div><b>Create a collection</b><span>Build a space that fits your workflow</span></button></div>}
        <div className="section-heading table-heading"><div><h2>{activeCategory ? 'All records' : 'Recently updated'}</h2><p>{activeCategory ? 'Your records, ready to update or export.' : 'The latest changes across your workspace.'}</p></div><div className="table-tools"><span className="result-count">{filtered.length} {filtered.length===1?'item':'items'}</span><button className="btn btn-secondary btn-small" onClick={exportCsv}><FileSpreadsheet size={15}/> CSV</button></div></div>
        <div className="data-panel"><div className="table-toolbar"><div className="table-title"><Table2 size={17}/><b>{activeCategory?.name || 'All workspace records'}</b><span className="table-pill">LIVE LOCAL DATA</span></div><div className="table-tools"><button className="icon-btn" title="Filter (coming soon)" onClick={()=>setNotice('Advanced filters are planned for Phase 2.')}><ListFilter size={17}/></button><button className="icon-btn" title="Export Excel" onClick={exportXlsx}><ArrowDownToLine size={17}/></button>{activeCategory && <button className="btn btn-primary btn-small" onClick={()=>openRecord()}><Plus size={15}/> Add</button>}</div></div>
          {filtered.length===0 ? <div className="empty-state"><div className="empty-icon"><Search size={22}/></div><b>{query ? 'No matching records' : 'Nothing here yet'}</b><p>{query ? 'Try another keyword or clear your search.' : 'Add your first record to get this collection started.'}</p>{!query && activeCategory && <button className="btn btn-primary" onClick={()=>openRecord()}><Plus size={16}/> Add first record</button>}</div> : <div className="table-scroll"><table><thead><tr><th>RECORD</th>{(activeCategory ? activeCategory.fields.slice(1,4) : []).map(f=><th key={f.id}>{f.name.toUpperCase()}</th>)}<th>LAST UPDATED</th><th></th></tr></thead><tbody>{(activeCategory ? filtered : recent).map(row=>{const c=categories.find(x=>x.id===row.categoryId);const fields=(activeCategory?.fields || c?.fields || []).filter(f=>f.id!==(c?.fields[0]?.id)).slice(0,3);const first=c?.fields[0];return <tr key={row.id}><td><div className="record-name"><span className="record-mark" style={{background:(c?.color||'#6478e8')+'18',color:c?.color||'#6478e8'}}>{c?.icon||'•'}</span><div><b>{String(first ? row.values[first.id] || 'Untitled record' : c?.name || 'Record')}</b><small>{c?.name}</small></div></div></td>{fields.map(f=><td key={f.id}>{f.type==='checkbox' ? <span className={'check-cell '+(row.values[f.id]?'checked':'')}>{row.values[f.id]?'✓':'—'}</span> : <span className="cell-value">{String(row.values[f.id] ?? '—') || '—'}</span>}</td>)}<td><span className="date-cell">{new Date(row.updatedAt).toLocaleDateString(undefined,{month:'short',day:'numeric',year:'numeric'})}</span></td><td><div className="row-actions"><button className="tiny-icon" title="Edit record" onClick={()=>{setActive(row.categoryId);setEditing(row);setRecordValues({...row.values});setModal('record')}}><Settings2 size={15}/></button><button className="tiny-icon danger-hover" title="Delete record" onClick={()=>deleteRecord(row)}><Trash2 size={15}/></button></div></td></tr>})}</tbody></table></div>}
          <div className="table-footer"><span><span className="online-dot"/> Changes saved on this device</span><span>Excel-compatible · You own your data</span></div>
        </div>
        <div className="safety-banner"><div className="safety-symbol"><ShieldCheck size={19}/></div><div><b>Your data belongs to you.</b><p>Export a portable Excel workbook or full JSON backup whenever you like. No cloud account required.</p></div><div className="safety-actions"><button className="text-btn" onClick={backup}>Back up now <ArrowDownToLine size={15}/></button><button className="text-btn" onClick={()=>fileRef.current?.click()}>Restore <ArrowUpFromLine size={15}/></button></div></div>
        <footer className="footer"><span>SMARTDESK <span>·</span> PHASE 1</span><span><span className="online-dot"/> Local database ready</span><span>Built for clarity. Designed for ownership.</span></footer>
      </div>
    </main>
    {notice && <div className="toast"><Check size={16}/>{notice}<button onClick={()=>setNotice('')}><X size={15}/></button></div>}
    {modal && <div className="modal-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget)setModal(null)}}><div className="modal">
      <div className="modal-head"><div><span className="eyebrow">SMARTDESK WORKSPACE</span><h3>{modal==='category'?'Create a collection':editing?'Edit record':'Add a record'}</h3></div><button className="icon-btn" onClick={()=>setModal(null)}><X size={18}/></button></div>
      {modal==='category' ? <div className="modal-body"><label>Collection name<input autoFocus value={categoryName} onChange={e=>setCategoryName(e.target.value)} placeholder="e.g. Monthly reports"/></label><div className="field-builder-head"><b>Fields</b><span>Choose the information you want to store.</span></div>{categoryFields.map((f,i)=><div className="field-builder" key={f.id}><input value={f.name} onChange={e=>setCategoryFields(old=>old.map(x=>x.id===f.id?{...x,name:e.target.value}:x))} placeholder="Field name"/><select value={f.type} onChange={e=>setCategoryFields(old=>old.map(x=>x.id===f.id?{...x,type:e.target.value as FieldType}:x))}><option value="text">Text</option><option value="number">Number</option><option value="date">Date</option><option value="select">Dropdown</option><option value="checkbox">Checkbox</option></select><button className="tiny-icon" onClick={()=>setCategoryFields(old=>old.length>1?old.filter(x=>x.id!==f.id):old)}><Trash2 size={15}/></button></div>)}<button className="text-btn add-field" onClick={()=>setCategoryFields(old=>[...old,{id:uid(),name:'',type:'text'}])}><Plus size={15}/> Add field</button></div> : <div className="modal-body">{activeCategory?.fields.map(f=><label key={f.id}>{f.name}{f.type==='checkbox'?<span className="checkbox-line"><input type="checkbox" checked={Boolean(recordValues[f.id])} onChange={e=>setRecordValues(v=>({...v,[f.id]:e.target.checked}))}/> Yes</span>:f.type==='select'?<select value={String(recordValues[f.id]??'')} onChange={e=>setRecordValues(v=>({...v,[f.id]:e.target.value}))}><option value="">Select…</option>{(f.options||['Not started','In progress','Completed']).map(o=><option key={o}>{o}</option>)}</select>:<input type={f.type==='number'?'number':f.type==='date'?'date':'text'} value={String(recordValues[f.id]??'')} onChange={e=>setRecordValues(v=>({...v,[f.id]:e.target.value}))} placeholder={'Enter '+f.name.toLowerCase()}/>}</label>)}</div>}
      <div className="modal-actions"><button className="btn btn-secondary" onClick={()=>setModal(null)}>Cancel</button><button className="btn btn-primary" onClick={modal==='category'?createCategory:saveRecord}>{modal==='category'?'Create collection':editing?'Save changes':'Add record'}</button></div>
    </div></div>}
    <input ref={fileRef} type="file" accept="application/json,.json" hidden onChange={e=>restore(e.target.files?.[0])}/><input ref={excelRef} type="file" accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv" hidden onChange={e=>importExcel(e.target.files?.[0])}/>
  </div>;
}
export default App;
