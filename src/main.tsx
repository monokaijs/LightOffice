import { render } from 'preact';
import { useEffect, useRef, useState } from 'preact/hooks';
import {
  Check, ChevronRight, Clock3, FilePlus2, FileText, FolderOpen,
  House, LayoutTemplate, LoaderCircle, Monitor, Plus, Presentation, Search, ShieldCheck,
  Table2, Trash2, Upload, WifiOff, X,
} from 'lucide-preact';
import { offlineStatus, prepareOffline, type OfflineStatus } from './offline';
import './workspace.css';

const editors = {
  quire: { title: 'Document', plural: 'Docs', format: 'DOCX', tone: 'blue', Icon: FileText },
  ledger: { title: 'Workbook', plural: 'Sheets', format: 'XLSX', tone: 'green', Icon: Table2 },
  lectern: { title: 'Presentation', plural: 'Slides', format: 'PPTX', tone: 'orange', Icon: Presentation },
} as const;
type Editor = keyof typeof editors;
type View = 'workspace' | 'recent' | 'templates';
type Entry = { key: string; app: Editor; name: string; size: number; time: number; draft?: { name?: string } };
type Template = { id: string; name: string; img: string };
type Picker = (options: { multiple: false }) => Promise<Array<FileSystemFileHandle>>;
type InstallPrompt = Event & { prompt(): Promise<{ outcome: 'accepted' | 'dismissed' }> };

declare global {
  interface Window {
    showOpenFilePicker?: Picker;
    launchQueue?: { setConsumer(callback: (launch: { files: FileSystemFileHandle[] }) => void): void };
    VO: {
      appFor(name: string): Editor | null;
      url(editor: Editor, params: Record<string, string | boolean>): string;
      handoff(file: File, handle?: FileSystemFileHandle): Promise<boolean>;
    onRecentChange(callback: () => void): () => void;
    recent: { list(): Promise<Entry[]>; remove(key: string): Promise<void> };
    };
  }
}

const app = document.documentElement.dataset.editor as Editor;
const { plural: appName, title: fileKind, format, tone } = editors[app];
const slug = appName.toLowerCase();
const accepted = {
  quire: '.docx,.docm,.dotx,.dotm,.doc,.rtf,.txt,.md',
  ledger: '.xlsx,.xlsm,.xltx,.xltm,.xls,.csv,.tsv',
  lectern: '.pptx,.pptm,.ppsx,.ppsm,.potx,.potm,.ppt',
}[app];
const views: { id: View; label: string; Icon: typeof House }[] = [
  { id: 'workspace', label: 'Workspace', Icon: House },
  { id: 'recent', label: 'Recent files', Icon: Clock3 },
  { id: 'templates', label: 'Templates', Icon: LayoutTemplate },
];

function FileArt({ editor }: { editor: Editor }) {
  return <div class={`file-art ${editors[editor].tone}`} aria-hidden="true">
    <div class="art-paper">
      <span class="art-title" />
      <div class="art-content"><i /><i /><i /><i /><i /><i /></div>
    </div>
  </div>;
}

function App() {
  const [view, setView] = useState<View>('workspace');
  const [query, setQuery] = useState('');
  const [entries, setEntries] = useState<Entry[]>([]);
  const [templates, setTemplates] = useState<Partial<Record<Editor, Template[]>>>({});
  const [offline, setOffline] = useState<OfflineStatus>('available');
  const [installPrompt, setInstallPrompt] = useState<InstallPrompt | null>(null);
  const [dragging, setDragging] = useState(false);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [remove, setRemove] = useState<Entry | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  const search = useRef<HTMLInputElement>(null);
  const dialog = useRef<HTMLDialogElement>(null);
  const dragDepth = useRef(0);
  const opening = useRef(false);
  const visibleEntries = entries.filter(entry => entry.name.toLowerCase().includes(query.toLowerCase()));
  const availableTemplates = (templates[app] || []).filter(template => template.id);
  const templateCards = view === 'workspace' ? availableTemplates.slice(0, 3) : availableTemplates;

  useEffect(() => {
    let active = true;
    const update = () => window.VO.recent.list().then(data => {
      if (active) setEntries(data.filter(entry => entry.app === app));
    }).catch(() => { if (active) setMessage('Recent files are unavailable in this browser session.'); });
    void update();
    const unsubscribe = window.VO.onRecentChange(update);
    fetch('../common/templates.json').then(response => response.json()).then(data => {
      if (active) setTemplates(data);
    }).catch(() => {});
    offlineStatus().then(status => { if (active) setOffline(status); })
      .catch(() => { if (active) setOffline('unavailable'); });
    const shortcut = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'k') {
        event.preventDefault();
        search.current?.focus();
      }
    };
    const installOffered = (event: Event) => {
      event.preventDefault();
      setInstallPrompt(event as InstallPrompt);
    };
    const installed = () => setInstallPrompt(null);
    window.launchQueue?.setConsumer(({ files }) => {
      const [handle] = files;
      if (handle) void handle.getFile().then(file => open(file, handle))
        .catch(() => setMessage('The file could not be opened.'));
    });
    window.addEventListener('beforeinstallprompt', installOffered);
    window.addEventListener('appinstalled', installed);
    window.addEventListener('keydown', shortcut);
    return () => {
      active = false;
      unsubscribe();
      window.removeEventListener('beforeinstallprompt', installOffered);
      window.removeEventListener('appinstalled', installed);
      window.removeEventListener('keydown', shortcut);
    };
  }, []);

  useEffect(() => {
    if (remove) dialog.current?.showModal();
    else dialog.current?.close();
  }, [remove]);

  function navigate(next: View) {
    setView(next);
    setQuery('');
  }

  async function open(file: File, handle?: FileSystemFileHandle) {
    if (opening.current) return;
    if (window.VO.appFor(file.name) !== app) {
      setMessage('Choose a file supported by ' + appName + '.');
      return;
    }
    opening.current = true;
    setMessage('');
    setBusy(true);
    try {
      if (!await window.VO.handoff(file, handle)) throw new Error('The file format is unsupported.');
    } catch (error) {
      setMessage(error instanceof Error ? error.message : 'The file could not be opened.');
    } finally {
      opening.current = false;
      setBusy(false);
    }
  }

  async function pick() {
    const picker = window.showOpenFilePicker;
    if (!picker) { fileInput.current?.click(); return; }
    try {
      const [handle] = await picker({ multiple: false });
      if (handle) await open(await handle.getFile(), handle);
    } catch (error) {
      if (error instanceof DOMException && error.name === 'AbortError') return;
      fileInput.current?.click();
    }
  }

  async function cacheEditors() {
    setOffline('preparing');
    try {
      await prepareOffline();
      setOffline('ready');
    } catch {
      setOffline('failed');
      setMessage('Offline setup stopped. Check your connection and browser storage, then try again.');
    }
  }

  async function removeEntry() {
    if (!remove) return;
    try { await window.VO.recent.remove(remove.key); }
    catch { setMessage('The recent file could not be removed.'); }
    finally { setRemove(null); }
  }

  const date = (time: number) => new Intl.DateTimeFormat(undefined, { month: 'short', day: 'numeric', year: 'numeric' }).format(time);
  return <div class="shell"
    onDragEnter={event => {
      if (!event.dataTransfer?.types.includes('Files')) return;
      event.preventDefault();
      dragDepth.current += 1;
      setDragging(true);
    }}
    onDragOver={event => { if (event.dataTransfer?.types.includes('Files')) event.preventDefault(); }}
    onDragLeave={() => { if (--dragDepth.current <= 0) { dragDepth.current = 0; setDragging(false); } }}
    onDrop={event => {
      event.preventDefault();
      dragDepth.current = 0;
      setDragging(false);
      const file = event.dataTransfer?.files[0];
      if (file) void open(file);
    }}>
    <aside class="sidebar">
      <button class="brand" onClick={() => navigate('workspace')} aria-label={appName + ' files'}>
        <img src={'../icons/' + slug + '.svg'} width="32" height="32" alt="" />
        <span>{appName}</span>
      </button>
      <nav aria-label="Workspace">
        <p class="nav-title">Workspace</p>
        {views.map(({ id, label, Icon }) => <button key={id} aria-label={label} class={view === id ? 'active' : ''} onClick={() => navigate(id)} aria-current={view === id ? 'page' : undefined}>
          <Icon size={18} /><span>{label}</span>
        </button>)}
      </nav>
      <div class="sidebar-bottom">
        <div class="privacy"><ShieldCheck size={17} /><span>Files stay on this device</span></div>
        <a href="../oss-licenses.html">Open source licenses</a>
      </div>
    </aside>

    <div class="main-layout">
      <header class="topbar">
        <div class="breadcrumb"><span>{appName}</span><ChevronRight size={14} /><strong>{views.find(item => item.id === view)?.label}</strong></div>
        <div class="header-actions">
          <label class="search"><Search size={17} /><input ref={search} type="search" aria-label="Search recent files" placeholder="Search recent files" value={query} onInput={event => {
            const value = event.currentTarget.value;
            setQuery(value);
            if (value) setView('recent');
          }} /><kbd>Ctrl K</kbd></label>
          <a class="outline" href="./preview.html">Preview file</a>
          <button class="outline open-top" onClick={() => void pick()} disabled={busy}><FolderOpen size={17} /> <span>Open file</span></button>
        </div>
      </header>

      <main class="content">
        {view === 'workspace' && <section aria-labelledby="workspace-title">
          <div class="intro">
            <div><h1 id="workspace-title">{appName} files</h1><p>Create something new or pick up where you left off.</p></div>
            <div class="intro-actions">
              <button class="outline offline" disabled={offline === 'preparing' || offline === 'ready' || offline === 'unavailable'} onClick={() => void cacheEditors()}>
                {offline === 'ready' ? <Check size={16} /> : offline === 'preparing' ? <LoaderCircle class="spin" size={16} /> : <WifiOff size={16} />}
                {offline === 'ready' ? 'Ready offline' : offline === 'preparing' ? 'Preparing offline…' : offline === 'failed' ? 'Retry offline setup' : 'Make available offline'}
              </button>
              {installPrompt && offline === 'ready' && <button class="primary" onClick={() => {
                void installPrompt.prompt().catch(() => setMessage('Use your browser menu to install ' + appName + '.'));
                setInstallPrompt(null);
              }}><Monitor size={16} /> Install app</button>}
            </div>
          </div>
          <div class="section-title"><h2>Start a new file</h2></div>
          <div class="create-grid">
            <a class={`create-card ${tone}`} href={window.VO.url(app, { new: true })}>
              <FileArt editor={app} />
              <div class="card-info"><img width="28" src={`../icons/${slug}.svg`} alt="" /><span><strong>Blank {fileKind.toLowerCase()}</strong><small>{format}</small></span><Plus class="add" size={18} /></div>
            </a>
          </div>
        </section>}

        {view !== 'recent' && <section class="templates" aria-labelledby="templates-title">
          {view === 'workspace'
            ? <div class="section-title"><h2 id="templates-title">Templates</h2><button class="text-button" onClick={() => navigate('templates')}>Browse templates <ChevronRight size={15} /></button></div>
            : <div class="intro"><div><h1 id="templates-title">Templates</h1><p>Start with a layout you can make your own.</p></div><a class="primary" href={window.VO.url(app, { new: true })}><Plus size={17} /> New {fileKind.toLowerCase()}</a></div>}
          <div class="template-grid">
            {templateCards.map(template => {
              const editor = app;
              const { id, name: label } = template;
              const { Icon, tone, title } = editors[editor];
              return <a class={`template-card ${tone}`} href={window.VO.url(editor, { template: id })} key={`${editor}/${id}`}>
                <div class="template-preview"><img src={'../' + template.img} alt="" loading="lazy" /></div>
                <div><strong>{label}</strong><small><Icon size={13} />{title}</small></div>
                <ChevronRight class="template-arrow" size={16} />
              </a>;
            })}
          </div>
        </section>}

        {view !== 'templates' && <section class="recent" aria-labelledby="recent-title">
          {view === 'workspace'
            ? <div class="section-title"><h2 id="recent-title">Recent files</h2>{entries.length > 4 && <button class="text-button" onClick={() => navigate('recent')}>View all <ChevronRight size={15} /></button>}</div>
            : <div class="intro"><div><h1 id="recent-title">Recent files</h1><p>Open a saved file or recover an editing draft.</p></div></div>}
          {visibleEntries.length ? <ul class="recent-list">
            {visibleEntries.slice(0, view === 'workspace' ? 4 : undefined).map(entry => {
              const { Icon, tone } = editors[entry.app];
              return <li key={entry.key}>
                <a href={window.VO.url(entry.app, { recent: entry.key, ...(entry.draft ? { draft: true } : {}) })} class={tone}>
                  <span class="file-icon"><Icon size={18} /></span><strong>{entry.draft?.name || entry.name}</strong>
                  {Boolean(entry.draft) && <span class="draft">Recovery draft</span>}
                  <time dateTime={new Date(entry.time).toISOString()}>{date(entry.time)}</time>
                </a>
                <button class="icon-button" type="button" aria-label={`Remove ${entry.name} from recent files`} onClick={() => setRemove(entry)}><Trash2 size={16} /></button>
              </li>;
            })}
          </ul> : <div class="empty">
            <span class="empty-icon">{query ? <Search size={21} /> : <FilePlus2 size={22} />}</span>
            <div><strong>{query ? 'No matching files' : 'No recent files yet'}</strong><p>{query ? 'Try a different file name.' : 'Open a local file and it will appear here.'}</p></div>
            {!query && <button class="outline" onClick={() => void pick()} disabled={busy}><FolderOpen size={16} /> Open file</button>}
          </div>}
        </section>}

        <footer><span><Monitor size={15} /> Local workspace</span><span>{format}</span></footer>
      </main>
    </div>

    <input type="file" ref={fileInput} aria-label="Select an Office file" accept={accepted} hidden onChange={event => {
      const file = event.currentTarget.files?.[0];
      event.currentTarget.value = '';
      if (file) void open(file);
    }} />
    {dragging && <div class="drop-zone"><Upload size={34} /><strong>Drop an Office file to open it</strong></div>}
    {message && <div class="notice" role="status">{message}<button class="icon-button" onClick={() => setMessage('')} aria-label="Dismiss message"><X size={17} /></button></div>}
    <dialog ref={dialog} aria-labelledby="remove-title" onCancel={() => setRemove(null)}>
      <h2 id="remove-title">Remove from recent files?</h2>
      <p>{remove?.draft ? 'This also deletes the recovery draft stored by LightOffice.' : 'This removes the local history entry.'} The original file stays on your device.</p>
      <div class="dialog-actions"><button class="outline" onClick={() => setRemove(null)}>Cancel</button><button class="primary" onClick={() => void removeEntry()}>Remove</button></div>
    </dialog>
  </div>;
}

render(<App />, document.getElementById('root')!);
