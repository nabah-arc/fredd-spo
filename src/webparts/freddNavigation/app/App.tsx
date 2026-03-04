import * as React from 'react';
import {
  DefaultButton,
  Dialog,
  DialogType,
  IconButton,
  MessageBar,
  MessageBarType,
  Panel,
  PanelType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
} from '@fluentui/react';
import { getTermSetTree, findNodeByPath, type ITreeNode } from '../services/TaxonomyService';
import { getDocuments, uploadDocument, checkFileExists, type IFreddDocument } from '../services/FreddDocumentService';
import TaxonomyTree from './components/TaxonomyTree';
import styles from './App.module.scss';

export interface IFreddNavigationProps {
  description: string;
  documentLibraryTitle: string;
  termGroupId: string;
  termSetId: string;
  rootTermId?: string;
  metadataColumnInternalName: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}

interface IToast {
  message: string;
  type: MessageBarType;
}

export default function FreddNavigation(props: IFreddNavigationProps): React.ReactElement {
  const {
    description,
    documentLibraryTitle,
    termGroupId,
    termSetId,
    rootTermId,
    metadataColumnInternalName
  } = props;

  const [treeNodes, setTreeNodes] = React.useState<ITreeNode[]>([]);
  const [treeLoading, setTreeLoading] = React.useState(true);
  const [treeError, setTreeError] = React.useState<string | null>(null);

  const [selectedPath, setSelectedPath] = React.useState<string | undefined>(undefined);
  const [appliedPath, setAppliedPath] = React.useState<string | undefined>(undefined);
  const [appliedTermId, setAppliedTermId] = React.useState<string | undefined>(undefined);

  const [documents, setDocuments] = React.useState<IFreddDocument[]>([]);
  const [docsLoading, setDocsLoading] = React.useState(false);
  const [docsError, setDocsError] = React.useState<string | null>(null);

  const [uploading, setUploading] = React.useState(false);
  const [uploadError, setUploadError] = React.useState<string | null>(null);
  const [showUploadDialog, setShowUploadDialog] = React.useState(false);
  const [showMetadataDrawer, setShowMetadataDrawer] = React.useState(false);
  const [uploadDrawerSelectedPath, setUploadDrawerSelectedPath] = React.useState<string | undefined>(undefined);
  const [uploadTermId, setUploadTermId] = React.useState<string | undefined>(undefined);
  const [uploadTermLabel, setUploadTermLabel] = React.useState<string | undefined>(undefined);
  const [uploadDocumentDate, setUploadDocumentDate] = React.useState('');
  const [uploadExpirationDate, setUploadExpirationDate] = React.useState('');
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const uploadFileRef = React.useRef<File | null>(null);
  const [uploadFileName, setUploadFileName] = React.useState('');
  const [isDragOver, setIsDragOver] = React.useState(false);
  const [toast, setToast] = React.useState<IToast | null>(null);
  const toastTimerRef = React.useRef<number | null>(null);

  const hasTermConfig = termGroupId && termSetId;

  const showToast = (message: string, type: MessageBarType = MessageBarType.success): void => {
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    setToast({ message, type });
    toastTimerRef.current = window.setTimeout(() => setToast(null), 4500);
  };

  // Load term tree
  React.useEffect(() => {
    if (!hasTermConfig) { setTreeNodes([]); setTreeLoading(false); setTreeError(null); return; }
    let cancelled = false;
    setTreeLoading(true);
    setTreeError(null);
    getTermSetTree(termGroupId, termSetId, true, rootTermId || undefined)
      .then(nodes => { if (!cancelled) { setTreeNodes(nodes); setTreeError(null); } })
      .catch(err => { if (!cancelled) { setTreeError(err instanceof Error ? err.message : 'Failed to load term tree'); setTreeNodes([]); } })
      .then(() => { if (!cancelled) setTreeLoading(false); })
      .catch(() => { /* */ });
    return () => { cancelled = true; };
  }, [termGroupId, termSetId, hasTermConfig, rootTermId]);

  // Load documents
  React.useEffect(() => {
    if (!documentLibraryTitle || !metadataColumnInternalName) { setDocuments([]); return; }
    let cancelled = false;
    setDocsLoading(true);
    setDocsError(null);
    getDocuments(documentLibraryTitle, metadataColumnInternalName, appliedPath, 200, appliedTermId)
      .then(items => { if (!cancelled) { setDocuments(items); setDocsError(null); } })
      .catch(err => { if (!cancelled) { setDocsError(err instanceof Error ? err.message : 'Failed to load documents'); setDocuments([]); } })
      .then(() => { if (!cancelled) setDocsLoading(false); })
      .catch(() => { /* */ });
    return () => { cancelled = true; };
  }, [documentLibraryTitle, metadataColumnInternalName, appliedPath, appliedTermId]);

  const handleSelectPath = (path: string | undefined): void => {
    setSelectedPath(path);
    setAppliedPath(path);
    if (path) {
      const node = findNodeByPath(treeNodes, path);
      setAppliedTermId(node ? node.id : undefined);
    } else {
      setAppliedTermId(undefined);
    }
  };

  const handleClear = (): void => {
    setSelectedPath(undefined);
    setAppliedPath(undefined);
    setAppliedTermId(undefined);
  };

  const resetUploadForm = (): void => {
    uploadFileRef.current = null;
    setUploadFileName('');
    setUploadTermId(undefined);
    setUploadTermLabel(undefined);
    setUploadDrawerSelectedPath(undefined);
    setUploadDocumentDate('');
    setUploadExpirationDate('');
    setUploadError(null);
    setIsDragOver(false);
  };

  const applyFile = (file: File): void => {
    uploadFileRef.current = file;
    setUploadFileName(file.name);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (file) applyFile(file);
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    setIsDragOver(false);
    const file = e.dataTransfer.files?.[0];
    if (file) applyFile(file);
  };

  const handleDrawerSelectPath = (path: string | undefined): void => {
    setUploadDrawerSelectedPath(path);
    if (!path) return;
    const node = findNodeByPath(treeNodes, path);
    if (!node) return;
    setUploadError(null);
    setUploadTermId(node.id);
    setUploadTermLabel(node.path);
    setShowMetadataDrawer(false);
  };

  const handleUploadSubmit = async (): Promise<void> => {
    const file = uploadFileRef.current;
    if (!file) { setUploadError('A file is required.'); return; }
    if (!uploadTermId || !uploadTermLabel) { setUploadError('Metadata Navigation is required.'); return; }
    if (!documentLibraryTitle || !metadataColumnInternalName) return;
    setUploadError(null);
    setUploading(true);
    try {
      const exists = await checkFileExists(documentLibraryTitle, file.name);
      if (exists) {
        setUploadError(`"${file.name}" already exists in the library. Rename the file or choose a different one.`);
        setUploading(false);
        return;
      }
      await uploadDocument(
        documentLibraryTitle, file, undefined,
        uploadDocumentDate || undefined,
        uploadExpirationDate || undefined,
        uploadTermId, uploadTermLabel, metadataColumnInternalName
      );
      const uploadedName = file.name;
      setShowUploadDialog(false);
      resetUploadForm();
      showToast(`"${uploadedName}" uploaded successfully.`, MessageBarType.success);
      getDocuments(documentLibraryTitle, metadataColumnInternalName, appliedPath, 200, appliedTermId)
        .then(setDocuments).catch(() => { /* */ });
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Upload failed. Please try again.');
    } finally {
      setUploading(false);
    }
  };

  const handleUploadCancel = (): void => {
    setShowUploadDialog(false);
    setShowMetadataDrawer(false);
    resetUploadForm();
  };

  const formatDate = (s: string | undefined): string => {
    if (!s) return '';
    try {
      const d = new Date(s);
      return isNaN(d.getTime()) ? s : d.toLocaleDateString();
    } catch { return s ?? ''; }
  };

  const leafLabel = (path: string): string =>
    path.indexOf(':') >= 0 ? path.substring(path.lastIndexOf(':') + 1) : path;

  return (
    <section className={styles.freddNavigationDoclib}>

      {/* â”€â”€ Toast â”€â”€ */}
      {toast && (
        <div className={styles.freddToast}>
          <MessageBar
            messageBarType={toast.type}
            isMultiline={false}
            onDismiss={() => setToast(null)}
            dismissButtonAriaLabel="Close"
          >
            {toast.message}
          </MessageBar>
        </div>
      )}

      <div className={styles.freddLayout}>

        {/* â”€â”€ Left tree â”€â”€ */}
        <aside className={styles.freddAside}>
          {!hasTermConfig ? (
            <div className={styles.freddTreeMessage}>
              Configure Term group ID and Term set ID in the web part properties to show the navigation tree.
            </div>
          ) : treeError ? (
            <MessageBar messageBarType={MessageBarType.error}>{treeError}</MessageBar>
          ) : (
            <TaxonomyTree
              nodes={treeNodes}
              selectedPath={selectedPath}
              onSelectPath={handleSelectPath}
              appliedPath={appliedPath}
              onApply={() => setAppliedPath(selectedPath)}
              onClear={handleClear}
              showApplyButton={false}
              loading={treeLoading}
              title="Select Filter"
              classNames={styles}
            />
          )}
        </aside>

        {/* â”€â”€ Main content â”€â”€ */}
        <main className={styles.freddMain}>
          <header className={styles.freddMainHeader}>
            <h2 className={styles.freddTitle}>
              {(description && description !== 'fredd-navigation') ? description : 'FREDD'}
            </h2>
            <PrimaryButton
              iconProps={{ iconName: 'Upload' }}
              text="Upload"
              onClick={() => { resetUploadForm(); setShowUploadDialog(true); }}
              disabled={uploading || !documentLibraryTitle}
              className={styles.freddUploadBtn}
            />
          </header>

          {docsError && (
            <MessageBar
              messageBarType={MessageBarType.error}
              isMultiline={false}
              onDismiss={() => setDocsError(null)}
              className={styles.freddMsgBar}
            >
              {docsError}
            </MessageBar>
          )}

          {docsLoading ? (
            <div className={styles.freddDocsLoading}>
              <Spinner size={SpinnerSize.medium} label="Loading documents" />
            </div>
          ) : (
            <>
              <div className={styles.freddCount}>{documents.length} item{documents.length !== 1 ? 's' : ''}</div>
              <div className={styles.freddTableWrap}>
                <table className={styles.freddDocTable}>
                  <thead>
                    <tr>
                      <th>Name</th>
                      <th>Document Date</th>
                      <th>Metadata Navigation</th>
                      <th>Created</th>
                      <th>Created By</th>
                      <th>Expiration Date</th>
                      <th>Approval Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {documents.map(doc => (
                      <tr key={doc.id} className={styles.freddDocRow}>
                        <td className={styles.freddNameCell}>
                          {doc.serverRelativeUrl ? (
                            <a href={doc.serverRelativeUrl} target="_blank" rel="noopener noreferrer">
                              {doc.name || doc.title}
                            </a>
                          ) : (doc.name || doc.title)}
                        </td>
                        <td>{formatDate(doc.documentDate)}</td>
                        <td className={styles.freddMetaCol}>{doc.metadataNavigation ?? '-'}</td>
                        <td>{formatDate(doc.created)}</td>
                        <td>{doc.createdBy ?? '-'}</td>
                        <td>{formatDate(doc.expirationDate)}</td>
                        <td>
                          {doc.approvalStatus ? (
                            <span className={`${styles.freddBadge} ${doc.approvalStatus === 'Approved' ? styles.freddBadgeApproved : styles.freddBadgePending}`}>
                              {doc.approvalStatus}
                            </span>
                          ) : '-'}
                        </td>
                      </tr>
                    ))}
                    {documents.length === 0 && (
                      <tr>
                        <td colSpan={7} className={styles.freddEmptyRow}>No documents found.</td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </main>
      </div>

      {/* ── Upload Dialog ────────────────────────────────────────────────────── */}
      <Dialog
        hidden={!showUploadDialog}
        onDismiss={handleUploadCancel}
        dialogContentProps={{ type: DialogType.normal, title: 'Upload Document' }}
        minWidth={580}
        maxWidth={640}
      >
        <div className={styles.freddUploadBody}>

          {uploadError && (
            <MessageBar
              messageBarType={MessageBarType.error}
              isMultiline
              onDismiss={() => setUploadError(null)}
              className={styles.freddUploadErrorBar}
            >
              {uploadError}
            </MessageBar>
          )}

          {/* Drop zone */}
          <input ref={fileInputRef} type="file" style={{ display: 'none' }} onChange={handleFileChange} />
          <div
            className={`${styles.freddDropZone} ${isDragOver ? styles.freddDropZoneOver : ''} ${uploadFileName ? styles.freddDropZoneSelected : ''}`}
            onDragOver={e => { e.preventDefault(); setIsDragOver(true); }}
            onDragLeave={() => setIsDragOver(false)}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            role="button"
            aria-label="Select or drop a file"
          >
            {uploadFileName ? (
              <>
                {/* <div className={styles.freddDropIconWrap}>ðŸ“„</div> */}
                <div className={styles.freddDropFileName}>{uploadFileName}</div>
                <div className={styles.freddDropSub}>Click to change file</div>
              </>
            ) : (
              <>
                {/* <div className={styles.freddDropIconWrap}>â˜ï¸</div> */}
                <div className={styles.freddDropText}>Drag &amp; drop a file here</div>
                <div className={styles.freddDropSub}>or <span className={styles.freddDropLink}>browse files</span></div>
              </>
            )}
          </div>

          {/* Metadata Navigation */}
          <div className={styles.freddFormField}>
            <label className={styles.freddFormLabel}>
              Metadata Navigation <span className={styles.freddRequired}>*</span>
            </label>
            <div className={styles.freddMetaPickerRow}>
              <div
                className={`${styles.freddMetaPickerInput} ${uploadTermLabel ? styles.freddMetaPickerInputFilled : ''}`}
                onClick={() => setShowMetadataDrawer(true)}
                role="button"
              >
                {uploadTermLabel
                  ? <span title={uploadTermLabel}>{leafLabel(uploadTermLabel)}</span>
                  : <span className={styles.freddPlaceholder}>Click to select a term</span>
                }
              </div>
              <IconButton
                iconProps={{ iconName: 'Tag' }}
                title="Browse terms"
                ariaLabel="Browse terms"
                onClick={() => setShowMetadataDrawer(true)}
              />
            </div>
            {uploadTermLabel && (
              <div className={styles.freddMetaPath}>{uploadTermLabel}</div>
            )}
          </div>

          {/* Dates - side by side */}
          <div className={styles.freddFormRow2}>
            <div className={styles.freddFormField}>
              <label className={styles.freddFormLabel}>Document Date</label>
              <input
                type="date"
                value={uploadDocumentDate}
                onChange={e => setUploadDocumentDate(e.target.value)}
                className={styles.freddDateInput}
              />
            </div>
            <div className={styles.freddFormField}>
              <label className={styles.freddFormLabel}>Expiration Date</label>
              <input
                type="date"
                value={uploadExpirationDate}
                onChange={e => setUploadExpirationDate(e.target.value)}
                className={styles.freddDateInput}
              />
            </div>
          </div>

          {/* Actions */}
          <div className={styles.freddUploadActions}>
            <PrimaryButton
              iconProps={uploading ? undefined : { iconName: 'Upload' }}
              text={uploading ? 'Uploading' : 'Upload'}
              onClick={handleUploadSubmit}
              disabled={uploading || !uploadFileRef.current || !uploadTermId}
              onRenderIcon={uploading
                ? () => <Spinner size={SpinnerSize.xSmall} styles={{ root: { marginRight: 6 } }} />
                : undefined}
            />
            <DefaultButton text="Cancel" onClick={handleUploadCancel} disabled={uploading} />
          </div>
        </div>
      </Dialog>

      {/* Metadata Picker Panel */}
      <Panel
        isOpen={showMetadataDrawer}
        onDismiss={() => setShowMetadataDrawer(false)}
        type={PanelType.medium}
        headerText="Select Metadata Navigation"
        closeButtonAriaLabel="Close"
      >
        <div className={styles.freddDrawerBody}>
          <div className={styles.freddDrawerHint}>Click a term to select it</div>
          <TaxonomyTree
            nodes={treeNodes}
            selectedPath={uploadDrawerSelectedPath}
            onSelectPath={handleDrawerSelectPath}
            appliedPath={uploadTermLabel}
            onApply={() => { /* */ }}
            onClear={() => setUploadDrawerSelectedPath(undefined)}
            showApplyButton={false}
            showClearButton={false}
            loading={treeLoading}
            title=""
            classNames={styles}
          />
          <div className={styles.freddDrawerActions}>
            <DefaultButton text="Cancel" onClick={() => setShowMetadataDrawer(false)} />
          </div>
        </div>
      </Panel>
    </section>
  );
}

