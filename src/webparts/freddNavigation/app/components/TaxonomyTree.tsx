import * as React from 'react';
import type { ITreeNode } from '../../services/TaxonomyService';

export interface ITaxonomyTreeClassNames {
  freddTreeContainer?: string;
  freddTreeHeader?: string;
  freddTreeList?: string;
  freddTreeNode?: string;
  freddTreeNodeInner?: string;
  freddTreeNodeSelected?: string;
  freddTreeNodeApplied?: string;
  freddTreeExpand?: string;
  freddTreeLabel?: string;
  freddKeyFilters?: string;
  freddBtnApply?: string;
  freddBtnClear?: string;
}

export interface ITaxonomyTreeProps {
  nodes: ITreeNode[];
  selectedPath: string | undefined;
  onSelectPath: (path: string | undefined) => void;
  appliedPath: string | undefined;
  onApply: () => void;
  onClear: () => void;
  showApplyButton?: boolean;
  showClearButton?: boolean;
  loading?: boolean;
  title?: string;
  classNames?: ITaxonomyTreeClassNames;
}

function treeNodeClasses(
  c: ITaxonomyTreeClassNames | undefined,
  isSelected: boolean,
  isApplied: boolean
): string {
  const parts = [c?.freddTreeNodeInner ?? ''];
  if (isSelected && c?.freddTreeNodeSelected) parts.push(c.freddTreeNodeSelected);
  if (isApplied && c?.freddTreeNodeApplied) parts.push(c.freddTreeNodeApplied);
  return parts.filter(Boolean).join(' ');
}

function TreeNode(
  props: {
    node: ITreeNode;
    level: number;
    selectedPath: string | undefined;
    appliedPath: string | undefined;
    onSelect: (path: string) => void;
    classNames?: ITaxonomyTreeClassNames;
  }
): React.ReactElement {
  const { node, level, selectedPath, appliedPath, onSelect, classNames: c } = props;
  const [expanded, setExpanded] = React.useState(false);
  const hasChildren = node.children && node.children.length > 0;
  const isSelected = selectedPath === node.path;
  const isApplied = appliedPath !== undefined && node.path === appliedPath;

  return (
    <li className={c?.freddTreeNode ?? ''} data-level={level}>
      <div
        className={treeNodeClasses(c, isSelected, isApplied)}
        style={{ paddingLeft: `${level * 12 + 4}px` }}
      >
        <span
          className={c?.freddTreeExpand ?? ''}
          onClick={() => hasChildren && setExpanded(e => !e)}
          role="button"
          aria-expanded={expanded}
        >
          {hasChildren ? (expanded ? '▼' : '▶') : ' '}
        </span>
        <span
          className={c?.freddTreeLabel ?? ''}
          onClick={() => onSelect(node.path)}
          role="button"
        >
          {node.label}
        </span>
      </div>
      {hasChildren && expanded && (
        <ul className={c?.freddTreeList ?? ''}>
          {node.children.map(child => (
            <TreeNode
              key={child.id}
              node={child}
              level={level + 1}
              selectedPath={selectedPath}
              appliedPath={appliedPath}
              onSelect={onSelect}
              classNames={c}
            />
          ))}
        </ul>
      )}
    </li>
  );
}

export default function TaxonomyTree(props: ITaxonomyTreeProps): React.ReactElement {
  const {
    nodes,
    selectedPath,
    onSelectPath,
    appliedPath,
    onApply,
    onClear,
    showApplyButton = true,
    showClearButton = true,
    loading,
    title = 'Property / Tenant',
    classNames: c
  } = props;

  if (loading) {
    return (
      <div className={c?.freddTreeContainer ?? ''}>
        <div className={c?.freddTreeHeader ?? ''}>{title}</div>
        <div>Loading tree…</div>
      </div>
    );
  }

  return (
    <div className={c?.freddTreeContainer ?? ''}>
      {title ? <div className={c?.freddTreeHeader ?? ''}>{title}</div> : null}
      <ul className={c?.freddTreeList ?? ''}>
        {nodes.map(node => (
          <TreeNode
            key={node.id}
            node={node}
            level={0}
            selectedPath={selectedPath}
            appliedPath={appliedPath}
            onSelect={onSelectPath}
            classNames={c}
          />
        ))}
      </ul>
      <div className={c?.freddKeyFilters ?? ''}>
        {showApplyButton ? <button type="button" className={c?.freddBtnApply ?? ''} onClick={onApply}>Apply</button> : null}
        {showClearButton ? <button type="button" className={c?.freddBtnClear ?? ''} onClick={onClear}>Clear</button> : null}
      </div>
    </div>
  );
}
