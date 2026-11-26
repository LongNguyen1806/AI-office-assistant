import { ChevronDown, File, FilePlus, Folder, FolderPlus, FolderX, Search, X } from 'lucide-react';
import { useMemo, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useChatStore } from '../../store/useChatStore';
import { useSessionStore } from '../../store/useSessionStore';

type ExtKind = 'x' | 'w' | 'p' | 'f' | 'o';

function fileKind(name: string): { kind: ExtKind; label: string } {
  const ext = (name.split('.').pop() || '').toLowerCase();
  if (['xlsx', 'xls', 'xlsm', 'xlsb', 'csv'].includes(ext)) return { kind: 'x', label: 'XLS' };
  if (['docx', 'doc', 'docm', 'rtf'].includes(ext)) return { kind: 'w', label: 'DOC' };
  if (['pptx', 'ppt', 'pptm'].includes(ext)) return { kind: 'p', label: 'PPT' };
  if (ext === 'pdf') return { kind: 'f', label: 'PDF' };
  return { kind: 'o', label: (ext || 'FILE').slice(0, 4).toUpperCase() };
}

function baseName(path: string): string {
  const parts = path.replace(/[\\/]+$/, '').split(/[\\/]/);
  return parts[parts.length - 1] || path;
}

/** Linked folders/files are stored as one string joined with '|' (a character Windows never allows in a path). */
function splitLinked(value: string | null | undefined): string[] {
  return (value || '')
    .split('|')
    .map((p) => p.trim())
    .filter(Boolean);
}

/** A file has an extension in its last segment; a folder (usually) does not. Used only for the icon. */
function looksLikeFile(path: string): boolean {
  return /\.[^\\/.]{1,8}$/.test(baseName(path));
}

const VISIBLE_CHIPS = 8;

export function FolderBar() {
  const linkedFolderPath = useSessionStore((s) => s.linkedFolderPath);
  const linkedFiles = useSessionStore((s) => s.linkedFiles);
  const useFolderContext = useSessionStore((s) => s.useFolderContext);
  const setUseFolderContext = useSessionStore((s) => s.setUseFolderContext);
  const insertMention = useChatStore((s) => s.insertMention);

  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [showAll, setShowAll] = useState(false);

  const items = useMemo(() => splitLinked(linkedFolderPath), [linkedFolderPath]);
  const summary =
    items.length === 0 ? '' : items.length === 1 ? baseName(items[0]) : `${items.length} mục liên kết`;
  const visibleFiles = useMemo(() => {
    const q = query.trim().toLowerCase();
    return q ? linkedFiles.filter((f) => f.toLowerCase().includes(q)) : linkedFiles;
  }, [linkedFiles, query]);
  const shown = showAll ? visibleFiles : visibleFiles.slice(0, VISIBLE_CHIPS);

  const unlink = (path?: string) => {
    setQuery('');
    setShowAll(false);
    postToHost('unlinkFolder', path ? { path } : {});
  };

  return (
    <section className={'o-ctx' + (open ? ' open' : '')} aria-label="Thư mục và file liên kết">
      <div className="o-ctx-row">
        <button
          type="button"
          className="o-ctx-sum"
          aria-expanded={open}
          title={items.length ? items.join('\n') : 'Chưa liên kết thư mục/file — bấm để thêm'}
          onClick={() => setOpen((v) => !v)}
        >
          <Folder size={16} className="fold-ic" />
          <span id="folderPathText" className={'o-ctx-name' + (summary ? '' : ' empty')}>
            {summary || 'Chưa liên kết thư mục/file'}
          </span>
          {items.length > 0 && (
            <span id="folderCountText" className="o-count">
              {linkedFiles.length} file
            </span>
          )}
          <ChevronDown size={14} className="o-chev" />
        </button>
        {items.length > 0 && (
          <button
            id="btnUnlinkFolder"
            type="button"
            className="o-iconbtn sm"
            title={items.length > 1 ? 'Gỡ tất cả liên kết (AI không dùng nữa)' : 'Gỡ liên kết (AI không dùng nữa)'}
            aria-label="Gỡ tất cả liên kết"
            onClick={() => unlink()}
          >
            <FolderX size={15} />
          </button>
        )}
        <label className="o-switch" title="Cho AI đọc các thư mục/file liên kết">
          <input
            type="checkbox"
            id="toggleFolderCtx"
            checked={useFolderContext}
            onChange={(e) => {
              const enabled = e.target.checked;
              setUseFolderContext(enabled);
              postToHost('toggleFolderContext', { enabled });
            }}
          />
          <span className="track" aria-hidden="true" />
          <span className="lbl">Ngữ cảnh</span>
        </label>
      </div>

      {open && (
        <div className="o-ctx-body">
          {items.length > 0 && (
            <ul className="o-links" aria-label="Các mục đã liên kết">
              {items.map((path) => (
                <li key={path} className="o-link" title={path}>
                  {looksLikeFile(path) ? <File size={14} /> : <Folder size={14} className="fold-ic" />}
                  <code>{path}</code>
                  <button
                    type="button"
                    className="o-iconbtn sm"
                    title="Gỡ mục này"
                    aria-label={`Gỡ ${baseName(path)}`}
                    onClick={() => unlink(path)}
                  >
                    <X size={13} />
                  </button>
                </li>
              ))}
            </ul>
          )}

          <div className="o-link-actions">
            <button
              id="btnPickFolder"
              type="button"
              className="o-btn"
              title="Thêm một thư mục liên kết"
              onClick={() => postToHost('pickFolder')}
            >
              <FolderPlus size={14} /> Thêm thư mục
            </button>
            <button
              id="btnPickFile"
              type="button"
              className="o-btn"
              title="Thêm file liên kết (mọi loại file, chọn được nhiều file)"
              onClick={() => postToHost('pickFile')}
            >
              <FilePlus size={14} /> Thêm file
            </button>
          </div>

          {linkedFiles.length > 0 && (
            <>
              {linkedFiles.length > VISIBLE_CHIPS && (
                <div className="o-filter">
                  <Search size={14} />
                  <input
                    value={query}
                    onChange={(e) => setQuery(e.target.value)}
                    placeholder="Lọc file…"
                    aria-label="Lọc file"
                  />
                </div>
              )}
              <div className="o-files" id="folderFilesList">
                {shown.map((file) => {
                  const { kind, label } = fileKind(file);
                  return (
                    <button
                      key={file}
                      type="button"
                      className="o-file"
                      title={`@${file}`}
                      onClick={() => insertMention(file)}
                    >
                      <span className={'o-ext ' + kind}>{label}</span>
                      <span>{file}</span>
                    </button>
                  );
                })}
                {!showAll && visibleFiles.length > VISIBLE_CHIPS && (
                  <button type="button" className="o-file more" onClick={() => setShowAll(true)}>
                    +{visibleFiles.length - VISIBLE_CHIPS} file
                  </button>
                )}
                {visibleFiles.length === 0 && <span className="o-hint">Không có file khớp “{query}”.</span>}
              </div>
              <div className="o-hint">
                Bấm vào file để chèn <b>@tên</b> vào câu hỏi.
              </div>
            </>
          )}
        </div>
      )}
    </section>
  );
}
