import * as React from 'react';
import {
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  IconButton,
  Panel,
  PanelType,
  PrimaryButton
} from '@fluentui/react';
import { getTermSetTree, findNodeByPath, type ITreeNode } from '../services/TaxonomyService';
import { getDocuments, uploadDocument, type IFreddDocument } from '../services/FreddDocumentService';
import TaxonomyTree from './components/TaxonomyTree';
import styles from './App.module.scss';

export interface IFreddNavigationProps {
  description: string;
  documentLibraryTitle: string;
  termGroupId: string;
  termSetId: string;
  metadataColumnInternalName: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}

export default function FreddNavigation(props: IFreddNavigationProps): React.ReactElement {
  const {
    description,
    documentLibraryTitle,
    termGroupId,
    termSetId,
    metadataColumnInternalName
  } = props;

  const [treeNodes, setTreeNodes] = React.useState<ITreeNode[]>([]);
  const [treeLoading, setTreeLoading] = React.useState(true);
  const [treeError, setTreeError] = React.useState<string | null>(null);

  const [selectedPath, setSelectedPath] = React.useState<string | undefined>(undefined);
  const [appliedPath, setAppliedPath] = React.useState<string | undefined>(undefined);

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

  const hasTermConfig = termGroupId && termSetId;

  // Load term tree when group/set are configured
  React.useEffect(() => {
    if (!hasTermConfig) {
      setTreeNodes([]);
      setTreeLoading(false);
      setTreeError(null);
      return;
    }
    let cancelled = false;
    setTreeLoading(true);
    setTreeError(null);
    getTermSetTree(termGroupId, termSetId, true)
      .then(nodes => {
        if (!cancelled) {
          setTreeNodes(nodes);
          setTreeError(null);
        }
      })
      .catch(err => {
        if (!cancelled) {
          setTreeError(err instanceof Error ? err.message : 'Failed to load term tree');
          setTreeNodes([]);
        }
      })
      .then(() => { if (!cancelled) setTreeLoading(false); })
      .catch(() => { /* ignore */ });
    return () => { cancelled = true; };
  }, [termGroupId, termSetId, hasTermConfig]);

  // Load documents when library or applied path changes
  React.useEffect(() => {
    if (!documentLibraryTitle || !metadataColumnInternalName) {
      setDocuments([]);
      return;
    }
    let cancelled = false;
    setDocsLoading(true);
    setDocsError(null);
    getDocuments(documentLibraryTitle, metadataColumnInternalName, appliedPath, 200)
      .then(items => {
        if (!cancelled) {
          setDocuments(items);
          setDocsError(null);
        }
      })
      .catch(err => {
        if (!cancelled) {
          setDocsError(err instanceof Error ? err.message : 'Failed to load documents');
          setDocuments([]);
        }
      })
      .then(() => { if (!cancelled) setDocsLoading(false); })
      .catch(() => { /* ignore */ });
    return () => { cancelled = true; };
  }, [documentLibraryTitle, metadataColumnInternalName, appliedPath]);

  const applySelection = (path: string | undefined): void => {
    setAppliedPath(path);
  };

  const handleSelectPath = (path: string | undefined): void => {
    setSelectedPath(path);
    // Auto-apply filter on node click
    applySelection(path);
  };

  const handleApply = (): void => {
    applySelection(selectedPath);
  };

  const handleClear = (): void => {
    setSelectedPath(undefined);
    setAppliedPath(undefined);
  };

  const handleUploadClick = (): void => {
    setUploadError(null);
    setShowUploadDialog(true);
    uploadFileRef.current = null;
    setUploadFileName('');
    setUploadTermId(undefined);
    setUploadTermLabel(undefined);
    setUploadDrawerSelectedPath(undefined);
    setUploadDocumentDate('');
    setUploadExpirationDate('');
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (file) {
      uploadFileRef.current = file;
      setUploadFileName(file.name);
    }
  };

  const handleOpenMetadataDrawer = (): void => {
    setUploadDrawerSelectedPath(uploadTermLabel);
    setShowMetadataDrawer(true);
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
    if (!file || !documentLibraryTitle || !uploadTermId || !uploadTermLabel || !metadataColumnInternalName) return;
    const docDate = uploadDocumentDate.trim();
    const expDate = uploadExpirationDate.trim();
    if (!file) {
      setUploadError('File is required.');
      return;
    }
    if (!uploadTermId || !uploadTermLabel) {
      setUploadError('Metadata Navigation is required.');
      return;
    }
    setUploadError(null);
    setUploading(true);
    try {
      await uploadDocument(
        documentLibraryTitle,
        file,
        undefined,
        docDate || undefined,
        expDate || undefined,
        uploadTermId,
        uploadTermLabel,
        metadataColumnInternalName
      );
      setShowUploadDialog(false);
      uploadFileRef.current = null;
      setUploadFileName('');
      getDocuments(documentLibraryTitle, metadataColumnInternalName, appliedPath, 200)
        .then(setDocuments)
        .catch(() => {});
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Upload failed');
    } finally {
      setUploading(false);
    }
  };

  const handleUploadCancel = (): void => {
    setShowUploadDialog(false);
    setShowMetadataDrawer(false);
    uploadFileRef.current = null;
    setUploadFileName('');
    setUploadError(null);
  };

  const formatDate = (s: string | undefined): string => {
    if (!s) return '';
    try {
      const d = new Date(s);
      return isNaN(d.getTime()) ? s : d.toLocaleDateString();
    } catch {
      return s ?? '';
    }
  };

  return (
    <section className={styles.freddNavigationDoclib}>
      <div className={styles.freddLayout}>
        <aside className={styles.freddAside}>
          {!hasTermConfig ? (
            <div className={styles.freddTreeMessage}>
              Configure Term group ID and Term set ID in the web part properties to show the navigation tree.
            </div>
          ) : treeError ? (
            <div className={`${styles.freddTreeMessage} ${styles.freddError}`}>{treeError}</div>
          ) : (
            <TaxonomyTree
              nodes={treeNodes}
              selectedPath={selectedPath}
              onSelectPath={handleSelectPath}
              appliedPath={appliedPath}
              onApply={handleApply}
              onClear={handleClear}
              showApplyButton={false}
              loading={treeLoading}
              title="Select Filter"
              classNames={styles}
            />
          )}
        </aside>
        <main className={styles.freddMain}>
          <header className={styles.freddMainHeader}>
            <h2 className={styles.freddTitle}>{(description && description !== 'fredd-navigation') ? description : 'FREDD'}</h2>
            <div className={styles.freddActions}>
              <button
                type="button"
                className={`${styles.freddBtn} ${styles.freddBtnUpload}`}
                onClick={handleUploadClick}
                disabled={uploading || !documentLibraryTitle}
              >
                {uploading ? 'Uploading…' : 'Upload'}
              </button>
            </div>
          </header>
          {uploadError && <div className={styles.freddError}>{uploadError}</div>}
          <Dialog
            hidden={!showUploadDialog}
            onDismiss={handleUploadCancel}
            dialogContentProps={{
              type: DialogType.normal,
              title: 'Upload document'
            }}
            minWidth={540}
          >
            <div className={styles.freddUploadForm}>
              <input
                ref={fileInputRef}
                type="file"
                style={{ display: 'none' }}
                onChange={handleFileChange}
                disabled={uploading || !documentLibraryTitle}
              />
              <div className={styles.freddUploadFormRow}>
                <label>File (required)</label>
                <button type="button" className={styles.freddBtn} onClick={() => fileInputRef.current?.click()}>
                  {uploadFileName || 'Select file'}
                </button>
              </div>
              <div className={styles.freddUploadFormRow}>
                <label>Metadata Navigation (required)</label>
                <div className={styles.freddMetadataPickerRow}>
                  <input
                    className={uploadTermLabel ? `${styles.freddUploadInput} ${styles.freddUploadInputSelected}` : styles.freddUploadInput}
                    value={uploadTermLabel ?? ''}
                    readOnly
                    placeholder="Type term to tag"
                  />
                  <IconButton
                    iconProps={{ iconName: 'Tag' }}
                    title="Add Tag"
                    ariaLabel="Add Tag"
                    onClick={handleOpenMetadataDrawer}
                  />
                </div>
              </div>
              <div className={styles.freddUploadFormRow}>
                <label>Document Date</label>
                <input
                  type="date"
                  value={uploadDocumentDate}
                  onChange={e => setUploadDocumentDate(e.target.value)}
                  className={styles.freddUploadInput}
                />
              </div>
              <div className={styles.freddUploadFormRow}>
                <label>Expiration Date</label>
                <input
                  type="date"
                  value={uploadExpirationDate}
                  onChange={e => setUploadExpirationDate(e.target.value)}
                  className={styles.freddUploadInput}
                />
              </div>
            </div>
            <DialogFooter>
              <PrimaryButton
                text={uploading ? 'Uploading...' : 'Submit'}
                onClick={handleUploadSubmit}
                disabled={uploading || !uploadFileRef.current || !uploadTermId}
              />
              <DefaultButton text="Cancel" onClick={handleUploadCancel} disabled={uploading} />
            </DialogFooter>
          </Dialog>
          <Panel
            isOpen={showMetadataDrawer}
            onDismiss={() => setShowMetadataDrawer(false)}
            type={PanelType.medium}
            headerText="Metadata Navigation"
            closeButtonAriaLabel="Close"
          >
            <div className={styles.freddDrawerBody}>
              <div className={styles.freddDrawerHint}>Select a tag (click to choose)</div>
              <TaxonomyTree
                nodes={treeNodes}
                selectedPath={uploadDrawerSelectedPath}
                onSelectPath={handleDrawerSelectPath}
                appliedPath={uploadTermLabel}
                onApply={() => {}}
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
          {docsError && <div className={styles.freddError}>{docsError}</div>}
          {docsLoading ? (
            <div className={styles.freddDocsLoading}>Loading documents…</div>
          ) : (
            <>
              <div className={styles.freddCount}>Count = {documents.length}</div>
              <div className={styles.freddTableWrap}>
                <table className={styles.freddDocTable}>
                  <thead>
                    <tr>
                      <th>Name</th>
                      <th>Document Date</th>
                      <th>Metadata Navigation</th>
                      <th>Created</th>
                      <th>Created By</th>
                    </tr>
                  </thead>
                  <tbody>
                    {documents.map(doc => (
                      <tr key={doc.id}>
                        <td>
                          {doc.serverRelativeUrl ? (
                            <a href={doc.serverRelativeUrl} target="_blank" rel="noopener noreferrer">{doc.name || doc.title}</a>
                          ) : (
                            doc.name || doc.title
                          )}
                        </td>
                        <td>{formatDate(doc.documentDate)}</td>
                        <td className={styles.freddMetaCol}>{doc.metadataNavigation ?? '—'}</td>
                        <td>{formatDate(doc.created)}</td>
                        <td>{doc.createdBy ?? '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </main>
      </div>
    </section>
  );
}
