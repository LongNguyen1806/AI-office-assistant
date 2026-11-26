import { useEffect, useMemo, useRef, useState } from 'react';
import { postToHost } from '../../bridge/hostBridge';
import { useLibraryStore } from '../../store/useLibraryStore';
import { useUiStore } from '../../store/useUiStore';
import type { SkillContentPayload } from '../../types/models';
import { ModalBackdrop } from './ModalBackdrop';

export function SkillsModal() {
  const activeModal = useUiStore((s) => s.activeModal);
  const closeModal = useUiStore((s) => s.closeModal);

  const skills = useLibraryStore((s) => s.skills);
  const appType = useLibraryStore((s) => s.skillsAppType);
  const enabledCount = useLibraryStore((s) => s.skillsEnabledCount);
  const enabledBytes = useLibraryStore((s) => s.skillsEnabledBytes);
  const filter = useLibraryStore((s) => s.skillsFilter);
  const search = useLibraryStore((s) => s.skillsSearch);
  const skillContents = useLibraryStore((s) => s.skillContents);
  const openSkillIds = useLibraryStore((s) => s.openSkillIds);
  const notice = useLibraryStore((s) => s.skillsNotice);
  const pendingEditSkillId = useLibraryStore((s) => s.pendingEditSkillId);

  const setFilter = useLibraryStore((s) => s.setSkillsFilter);
  const setSearch = useLibraryStore((s) => s.setSkillsSearch);
  const toggleSkillPreview = useLibraryStore((s) => s.toggleSkillPreview);
  const removeCachedSkill = useLibraryStore((s) => s.removeCachedSkill);
  const setPendingEditSkillId = useLibraryStore((s) => s.setPendingEditSkillId);

  const isOpen = activeModal === 'skills';

  const [formOpen, setFormOpen] = useState(false);
  const [editingSkillId, setEditingSkillId] = useState<string | null>(null);
  const [formName, setFormName] = useState('');
  const [formSummary, setFormSummary] = useState('');
  const [formScope, setFormScope] = useState<'current' | 'shared'>('current');
  const [formContent, setFormContent] = useState('');

  const [pendingDeleteId, setPendingDeleteId] = useState<string | null>(null);
  const deleteTimerRef = useRef<number | null>(null);

  useEffect(() => {
    if (!isOpen) {
      setFormOpen(false);
      setPendingDeleteId(null);
      setPendingEditSkillId(null);
      if (deleteTimerRef.current !== null) {
        window.clearTimeout(deleteTimerRef.current);
        deleteTimerRef.current = null;
      }
    }
  }, [isOpen, setPendingEditSkillId]);

  const openEditor = (data: SkillContentPayload | null) => {
    if (data) {
      setEditingSkillId(data.skillId);
      setFormName(data.displayName || '');
      setFormSummary(data.summary || '');
      setFormScope(data.scope === 'shared' ? 'shared' : 'current');
      setFormContent(data.content || '');
    } else {
      setEditingSkillId(null);
      setFormName('');
      setFormSummary('');
      setFormScope('current');
      setFormContent('');
    }
    setFormOpen(true);
  };

  useEffect(() => {
    if (!isOpen || !pendingEditSkillId) return;
    const cached = skillContents[pendingEditSkillId];
    if (cached && cached.found && !cached.isBuiltIn) {
      openEditor(cached);
      setPendingEditSkillId(null);
    }
  }, [isOpen, pendingEditSkillId, skillContents, setPendingEditSkillId]);

  const filteredSkills = useMemo(() => {
    const q = search.trim().toLowerCase();
    return skills.filter((s) => {
      if (filter === 'enabled' && !s.enabled) return false;
      if (filter === 'core' && s.tier !== 'core') return false;
      if (filter === 'optional' && s.tier === 'core') return false;
      if (q) {
        const hay = `${s.skillId} ${s.displayName} ${s.summary}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [skills, filter, search]);

  const handleSaveCustomSkill = () => {
    const scope = formScope === 'shared' ? 'shared' : (appType || 'word').toLowerCase();
    postToHost('saveCustomSkill', {
      skillId: editingSkillId,
      scope,
      displayName: formName.trim(),
      summary: formSummary.trim(),
      content: formContent,
      enabled: true
    });
    setEditingSkillId(null);
    setFormOpen(false);
  };

  const handleDeleteClick = (skillId: string) => {
    if (pendingDeleteId === skillId) {
      if (deleteTimerRef.current !== null) {
        window.clearTimeout(deleteTimerRef.current);
        deleteTimerRef.current = null;
      }
      setPendingDeleteId(null);
      removeCachedSkill(skillId);
      postToHost('deleteCustomSkill', { skillId });
      return;
    }

    if (deleteTimerRef.current !== null) {
      window.clearTimeout(deleteTimerRef.current);
    }
    setPendingDeleteId(skillId);
    deleteTimerRef.current = window.setTimeout(() => {
      deleteTimerRef.current = null;
      setPendingDeleteId(null);
    }, 3500);
  };

  return (
    <ModalBackdrop
      id="skillsModal"
      isOpen={isOpen}
      onClose={closeModal}
      ariaLabelledBy="skillsModalHeading"
      wide
    >
      <h3 id="skillsModalHeading" className="modal-title">
        Kho Skill AI · <span id="skillsModalApp">{appType}</span>
      </h3>
      <p className="tools-subtitle">
        Skill đang Tắt được lưu kho với <strong>0 token</strong>. Bật skill chuyên ngành khi cần để AI làm đúng chuẩn ngay từ đầu.
      </p>

      {notice && (
        <div id="skillsNotice" className={'tools-notice show ' + (notice.ok ? 'ok' : 'err')} role="status">
          {notice.message}
        </div>
      )}

      <div id="skillsStatsRow" className="skills-stats-row">
        <span id="skillsStatsText">
          {`Đang bật ${enabledCount}/${skills.length} skill (~${(enabledBytes / 1024).toFixed(1)} KB khi kích hoạt · Skill tắt = 0 token)`}
        </span>
        <button
          id="btnToggleCustomSkillForm"
          type="button"
          className="btn-xs"
          onClick={() => {
            if (formOpen && editingSkillId === null) {
              setFormOpen(false);
            } else {
              openEditor(null);
            }
          }}
        >
          + Tạo Skill
        </button>
      </div>

      <div id="customSkillForm" className={'custom-skill-form' + (formOpen ? ' show' : '')}>
        <div id="customSkillFormTitle" style={{ fontSize: '11.5px', fontWeight: 700, color: 'var(--text-heading)' }}>
          {editingSkillId ? 'Chỉnh sửa Skill tùy chỉnh' : 'Thêm Skill tùy chỉnh mới'}
        </div>
        <input
          id="customSkillNameInput"
          type="text"
          placeholder="Tên hiển thị tiếng Việt (vd: Chuẩn báo cáo nội bộ)"
          value={formName}
          onChange={(e) => setFormName(e.target.value)}
        />
        <input
          id="customSkillSummaryInput"
          type="text"
          placeholder="Mô tả ngắn gọn khi nào dùng skill này"
          value={formSummary}
          onChange={(e) => setFormSummary(e.target.value)}
        />
        <select
          id="customSkillScopeSelect"
          aria-label="Phạm vi áp dụng skill"
          value={formScope}
          onChange={(e) => setFormScope(e.target.value === 'shared' ? 'shared' : 'current')}
        >
          <option value="current">Chỉ dùng cho ứng dụng hiện tại</option>
          <option value="shared">Dùng chung (Word, Excel, PowerPoint)</option>
        </select>
        <textarea
          id="customSkillContentInput"
          placeholder="Nội dung hướng dẫn (Markdown / tiếng Anh hoặc tiếng Việt)..."
          value={formContent}
          onChange={(e) => setFormContent(e.target.value)}
        />
        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '6px' }}>
          <button
            id="btnCancelCustomSkill"
            type="button"
            className="btn-xs"
            onClick={() => {
              setEditingSkillId(null);
              setFormOpen(false);
            }}
          >
            Hủy
          </button>
          <button
            id="btnSaveCustomSkill"
            type="button"
            className="btn-xs"
            style={{ background: 'var(--btn-blue-bottom)', color: '#fff' }}
            onClick={handleSaveCustomSkill}
          >
            Lưu &amp; Bật
          </button>
        </div>
      </div>

      <div className="tools-toolbar">
        <input
          id="skillsSearchInput"
          className="tools-search-input"
          type="text"
          placeholder="Tìm theo tên hoặc mô tả skill..."
          value={search}
          onChange={(e) => setSearch(e.target.value)}
        />
        <div className="tools-filter-row" id="skillsFilterRow">
          {(
            [
              ['all', 'Tất cả'],
              ['enabled', 'Đang bật'],
              ['core', 'Cốt lõi'],
              ['optional', 'Chờ / Tự thêm']
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={'tools-filter-btn' + (filter === key ? ' active' : '')}
              onClick={() => setFilter(key)}
            >
              {label}
            </button>
          ))}
        </div>
      </div>

      <div id="skillsList" className="tools-list">
        {!filteredSkills.length ? (
          <div style={{ fontSize: '11.5px', color: 'var(--text-secondary)', padding: '12px 4px', textAlign: 'center' }}>
            {skills.length ? 'Không tìm thấy skill nào khớp bộ lọc.' : 'Chưa có skill nào.'}
          </div>
        ) : (
          filteredSkills.map((s) => {
            const isPreviewOpen = !!openSkillIds[s.skillId];
            const cached = skillContents[s.skillId];
            const tierClass =
              s.tier === 'core' ? 'tier-core' : s.tier === 'optional' ? 'tier-optional' : 'tier-custom';
            const tierLabel = s.tier === 'core' ? 'Cốt lõi' : s.tier === 'optional' ? 'Chuyên ngành' : 'Tự thêm';

            return (
              <div key={s.skillId} className={'tool-card' + (s.enabled ? '' : ' disabled')}>
                <div className="tool-card-head">
                  <div className="tool-name">{s.displayName || s.skillId}</div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '4px', flexShrink: 0 }}>
                    <button
                      type="button"
                      className={'skill-toggle-btn ' + (s.enabled ? 'on' : 'off')}
                      title={s.enabled ? 'Bấm để tắt (0 token)' : 'Bấm để bật skill này'}
                      onClick={() =>
                        postToHost('toggleSkillEnabled', { skillId: s.skillId, enabled: !s.enabled })
                      }
                    >
                      {s.enabled ? 'Đang bật' : 'Đang tắt'}
                    </button>
                  </div>
                </div>

                <div className="tool-badges" style={{ justifyContent: 'flex-start' }}>
                  <span className={`tool-badge ${tierClass}`}>{tierLabel}</span>
                  {s.scope === 'shared' && <span className="tool-badge kind-read">Dùng chung</span>}
                  <span className="tool-meta">
                    {`${s.skillId} · ${((s.contentBytes || 0) / 1024).toFixed(1)} KB`}
                  </span>
                </div>

                {s.summary && <div className="tool-desc">{s.summary}</div>}

                <div className="tool-actions">
                  <button
                    type="button"
                    className="btn-xs"
                    onClick={() => {
                      const nextOpen = toggleSkillPreview(s.skillId);
                      if (nextOpen && !skillContents[s.skillId]) {
                        postToHost('getSkillContent', { skillId: s.skillId });
                      }
                    }}
                  >
                    {isPreviewOpen ? 'Ẩn SKILL.md' : 'Xem SKILL.md'}
                  </button>

                  {!s.isBuiltIn && (
                    <>
                      <button
                        type="button"
                        className="btn-xs"
                        onClick={() => {
                          if (cached && cached.found) {
                            openEditor(cached);
                          } else {
                            setPendingEditSkillId(s.skillId);
                            postToHost('getSkillContent', { skillId: s.skillId });
                          }
                        }}
                      >
                        Sửa
                      </button>
                      <button
                        type="button"
                        className="btn-xs"
                        style={{ color: '#B91C1C' }}
                        onClick={() => handleDeleteClick(s.skillId)}
                      >
                        {pendingDeleteId === s.skillId ? 'Xác nhận xóa?' : 'Xóa'}
                      </button>
                    </>
                  )}
                </div>

                {isPreviewOpen && (
                  <pre className="tool-code-preview">
                    {cached
                      ? cached.found
                        ? cached.content
                        : '(Không đọc được file SKILL.md)'
                      : 'Đang tải nội dung SKILL.md...'}
                  </pre>
                )}
              </div>
            );
          })
        )}
      </div>

      <div className="tools-footer">
        <div className="tools-footer-left">
          <button
            id="btnImportSkill"
            type="button"
            className="btn-xs"
            onClick={() => postToHost('importSkillFile')}
          >
            Nhập .md
          </button>
          <button
            id="btnResetDefaultSkills"
            type="button"
            className="btn-xs"
            onClick={() => postToHost('resetDefaultSkills')}
          >
            Khôi phục mặc định
          </button>
        </div>
        <button id="btnCloseSkills" type="button" className="btn-secondary" onClick={closeModal}>
          Đóng
        </button>
      </div>
    </ModalBackdrop>
  );
}
