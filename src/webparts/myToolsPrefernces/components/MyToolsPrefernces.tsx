import * as React from 'react';
import { Icon, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './MyToolsPrefernces.module.scss';
import type { IMyToolsPreferncesProps } from './IMyToolsPreferncesProps';
import { IToolItem } from '../../../models/IToolItem';
import { IPersonalizedTool } from '../../../models/IPersonalizedTool';
import { ToolsService } from '../../../services/ToolsService';
import { UserProfileService } from '../../../services/UserProfileService';

interface IState {
  loading: boolean;
  loadError: string;
  personalizationLoaded: boolean;
  personalizationError: string;
  defaultToolsError: string;
  defaultToolsLoaded: boolean;
  saveStatus: 'idle' | 'saving' | 'saved' | 'error';
  saveError: string;
  searchText: string;
  tools: IToolItem[];
  defaultTools: IToolItem[];
  selections: IPersonalizedTool[];
  existingItemId?: number;
  draggedItemId?: number;
  dropTargetItemId?: number;
}

// eslint-disable-next-line @typescript-eslint/no-var-requires
const fallbackImage: string = require('../assets/DefaultToolImage.svg');

export default class MyToolsPrefernces extends React.Component<IMyToolsPreferncesProps, IState> {
  private toolsService: ToolsService;
  private profileService: UserProfileService;
  private existingItemId?: number;
  private saveQueue: Promise<void> = Promise.resolve();
  private latestSelections: IPersonalizedTool[] = [];

  public constructor(props: IMyToolsPreferncesProps) {
    super(props);
    this.toolsService = new ToolsService(props.context);
    this.profileService = new UserProfileService(props.context);
    this.state = {
      loading: true,
      loadError: '',
      personalizationLoaded: false,
      personalizationError: '',
      defaultToolsError: '',
      defaultToolsLoaded: false,
      saveStatus: 'idle',
      saveError: '',
      searchText: '',
      tools: [],
      defaultTools: [],
      selections: []
    };
  }

  public componentDidMount(): void {
    this.loadData().catch(() => undefined);
  }

  public render(): React.ReactElement<IMyToolsPreferncesProps> {
    if (this.state.loading) {
      return (
        <section className={`${styles.myToolsPrefernces} ${this.props.hasTeamsContext ? styles.teams : ''}`}>
          <Spinner size={SpinnerSize.large} label="Loading tools..." />
        </section>
      );
    }

    if (this.state.loadError) {
      return (
        <section className={`${styles.myToolsPrefernces} ${this.props.hasTeamsContext ? styles.teams : ''}`}>
          <div className={styles.errorCard} role="alert">{this.state.loadError}</div>
        </section>
      );
    }

    const defaultTools: IToolItem[] = this.state.defaultTools;
    const allTools: IToolItem[] = this.state.tools.slice();
    const allNonDefaults: IToolItem[] = this.state.tools.filter((tool: IToolItem) => !tool.isDefault);
    const search: string = this.state.searchText.trim().toLowerCase();
    const filteredTools: IToolItem[] = search
      ? allTools.filter((tool: IToolItem) =>
          tool.title.toLowerCase().indexOf(search) !== -1 ||
          tool.description.toLowerCase().indexOf(search) !== -1)
      : allTools;
    const selectedById: { [itemId: number]: boolean } = {};
    this.state.selections.forEach((selection: IPersonalizedTool) => {
      selectedById[selection.itemId] = true;
    });
    const selectedTools: IToolItem[] = this.state.selections
      .map((selection: IPersonalizedTool) =>
        allNonDefaults.filter((tool: IToolItem) => tool.itemId === selection.itemId)[0])
      .filter((tool: IToolItem | undefined): tool is IToolItem => !!tool);
    const maximum: number = Math.max(1, this.props.maximumPersonalizedTools);
    const limitReached: boolean = this.state.selections.length >= maximum;
    const preferencesDisabled: boolean =
      !this.state.personalizationLoaded || !!this.state.personalizationError;

    return (
      <section className={`${styles.myToolsPrefernces} ${this.props.hasTeamsContext ? styles.teams : ''}`}>
        <section className={styles.sectionCard}>
          <h2>{this.props.defaultToolsTitle || 'Default Tools'}</h2>
          <p className={styles.description}>Essential tools provided by your organization. They&apos;re always available and can&apos;t be removed or reordered.</p>
          {this.state.defaultToolsError && (
            <div className={styles.errorCard} role="alert">{this.state.defaultToolsError}</div>
          )}
          {!this.state.defaultToolsLoaded ? (
            <p className={styles.emptyState}>Loading default tools...</p>
          ) : defaultTools.length > 0 ? (
            <div className={styles.defaultGrid}>
              {defaultTools.map((tool: IToolItem) => this.renderDefaultTool(tool))}
            </div>
          ) : (
            <p className={styles.emptyState}>No default tools are available.</p>
          )}
        </section>

        <div className={styles.lowerLayout}>
          <section className={styles.sectionCard}>
            <div className={styles.sectionHeading}>
              <div>
                <h2>{this.props.myToolsTitle || 'My Tools'}</h2>
                <p className={styles.description}>Add up to {maximum} tools for quick access from your homepage. Drag the arrows to reorder the tools.</p>
              </div>
              <div className={styles.saveArea} aria-live="polite">
                {this.state.saveStatus === 'saving' && <span className={styles.saving}>Saving...</span>}
                {this.state.saveStatus === 'saved' && <span className={styles.saved}><Icon iconName="CheckMark" /> Saved</span>}
                {this.state.saveStatus === 'error' && (
                  <span className={styles.saveFailure}>
                    {this.state.saveError}
                    <button type="button" className={styles.retryButton} onClick={this.retrySave}>Retry</button>
                  </span>
                )}
              </div>
            </div>
            <div className={styles.selectionCount}>
              {this.state.personalizationLoaded
                ? `${this.state.selections.length} of ${maximum} tools selected`
                : this.state.personalizationError ? 'Selection count unavailable' : 'Loading selection count...'}
            </div>
            {this.state.personalizationError && (
              <div className={styles.errorCard} role="alert">{this.state.personalizationError}</div>
            )}
            {limitReached && <div className={styles.limitMessage}>Maximum selection reached. Remove a tool to add another.</div>}
            {selectedTools.length > 0 ? (
              <div className={styles.myToolsList}>
                {selectedTools.map((tool: IToolItem, index: number) =>
                  this.renderSelectedTool(tool, index, selectedTools.length, preferencesDisabled))}
              </div>
            ) : this.state.personalizationLoaded ? (
              <p className={styles.emptyState}>You haven&apos;t selected any tools yet. Add tools from the All Tools section.</p>
            ) : !this.state.personalizationError ? (
              <p className={styles.emptyState}>Loading your saved preferences...</p>
            ) : null}
          </section>

          <section className={styles.sectionCard}>
            <div className={styles.allHeading}>
              <h2>{this.props.allToolsTitle || 'All Tools'}</h2>
              <SearchBox
                className={styles.searchBox}
                placeholder="Search tools"
                value={this.state.searchText}
                onChange={(_event?: React.ChangeEvent<HTMLInputElement>, newValue?: string) =>
                  this.setState({ searchText: newValue || '' })}
              />
            </div>
            {filteredTools.length > 0 ? (
              <div className={styles.allToolsGrid}>
                {filteredTools.map((tool: IToolItem) =>
                  this.renderAllTool(tool, !!selectedById[tool.itemId], limitReached, preferencesDisabled))}
              </div>
            ) : (
              <p className={styles.emptyState}>No tools match your search.</p>
            )}
          </section>
        </div>
      </section>
    );
  }

  private loadData = async (): Promise<void> => {
    let eligibleTools: IToolItem[];
    let userCountry: string = '';
    try {
      userCountry = await this.profileService.getCountry(this.props.sourceSiteUrl);
      const tools: IToolItem[] = await this.toolsService.getMasterTools(this.props.sourceSiteUrl, this.props.masterListName);
      eligibleTools = this.toolsService.filterEligibleTools(
        tools, userCountry, this.props.enableCountryFiltering, this.props.enableDateFiltering
      );
      console.table(eligibleTools.map((tool: IToolItem) => ({
        ID: tool.itemId,
        Title: tool.title,
        Sequence: tool.sequence,
        IsDefault: tool.isDefault,
        IsVisible: tool.isVisible
      })));
      this.setState({
        loading: false,
        tools: eligibleTools
      });
    } catch (error) {
      const detail: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
      console.error('[MyToolsPreferences] Master tools load failed:', detail);
      this.setState({
        loading: false,
        loadError: `Unable to load master tools. ${detail}`
      });
      return;
    }

    let defaultTools: IToolItem[] = [];
    let defaultToolsError: string = '';
    try {
      const defaultMasterTools: IToolItem[] = await this.toolsService.getDefaultTools(
        this.props.sourceSiteUrl,
        this.props.masterListName
      );
      defaultTools = this.toolsService.filterEligibleTools(
        defaultMasterTools,
        userCountry,
        this.props.enableCountryFiltering,
        this.props.enableDateFiltering
      ).filter((tool: IToolItem) => tool.isDefault === true && tool.isVisible === true);
    } catch (error) {
      const detail: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
      defaultToolsError = `Unable to load default tools from SharePoint. ${detail}`;
      console.error('[MyToolsPreferences] Default tools request failed:', detail);
    }
    this.setState({
      defaultTools: defaultTools,
      defaultToolsError: defaultToolsError,
      defaultToolsLoaded: true
    });
    console.log('Default Tools Count:', defaultTools.length);
    console.log('All Tools Count:', eligibleTools.length);

    try {
      const preferenceRecord: {
        itemId?: number;
        selections: IPersonalizedTool[];
        parseError?: string;
      } = await this.toolsService.getPreferences(
        this.props.sourceSiteUrl,
        this.props.personalizationListName,
        this.props.personalizationColumnName
      );
      if (preferenceRecord.parseError) {
        this.setState({
          personalizationLoaded: false,
          personalizationError: preferenceRecord.parseError,
          existingItemId: preferenceRecord.itemId
        });
        return;
      }
      const availableIds: { [itemId: number]: boolean } = {};
      eligibleTools.forEach((tool: IToolItem) => {
        if (!tool.isDefault) availableIds[tool.itemId] = true;
      });
      const maximum: number = Math.max(1, this.props.maximumPersonalizedTools);
      const validSelections: IPersonalizedTool[] = preferenceRecord.selections
        .filter((selection: IPersonalizedTool) => selection.isSelected && availableIds[selection.itemId])
        .sort((a: IPersonalizedTool, b: IPersonalizedTool) => a.order - b.order)
        .slice(0, maximum)
        .map((selection: IPersonalizedTool, index: number) => ({
          itemId: selection.itemId,
          isSelected: true,
          order: index + 1
        }));
      console.log('Selected Tools Count:', validSelections.length);
      this.latestSelections = validSelections;
      this.setState({
        personalizationLoaded: true,
        selections: validSelections,
        existingItemId: preferenceRecord.itemId
      });
      this.existingItemId = preferenceRecord.itemId;
    } catch (error) {
      const detail: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
      console.error('[MyToolsPreferences] Personalization load failed:', detail);
      this.setState({
        personalizationLoaded: false,
        personalizationError: this.getPersonalizationErrorMessage(error)
      });
    }
  };

  private renderDefaultTool = (tool: IToolItem): React.ReactElement => (
    <a
      key={tool.itemId}
      className={styles.defaultTool}
      href={tool.linkUrl || undefined}
      target={tool.linkUrl ? '_blank' : undefined}
      rel={tool.linkUrl ? 'noopener noreferrer' : undefined}
      aria-label={tool.title}
      title={tool.description || tool.title}
      onClick={!tool.linkUrl ? (event: React.MouseEvent<HTMLAnchorElement>) => event.preventDefault() : undefined}
    >
      <img className={styles.defaultIcon} src={tool.imageUrl || fallbackImage} alt="" onError={this.handleImageError} />
      <span className={styles.toolTitle}>{tool.title}</span>
    </a>
  );

  private renderSelectedTool = (
    tool: IToolItem,
    index: number,
    count: number,
    preferencesDisabled: boolean
  ): React.ReactElement => (
    <div
      key={tool.itemId}
      className={`${styles.myToolRow} ${this.state.dropTargetItemId === tool.itemId ? styles.dropTarget : ''}`}
      draggable={!preferencesDisabled}
      onDragStart={(event: React.DragEvent<HTMLDivElement>) => this.handleDragStart(event, tool.itemId)}
      onDragOver={(event: React.DragEvent<HTMLDivElement>) => this.handleDragOver(event, tool.itemId)}
      onDrop={(event: React.DragEvent<HTMLDivElement>) => this.handleDrop(event, tool.itemId)}
      onDragEnd={this.handleDragEnd}
    >
      <button type="button" className={styles.dragHandle} title="Drag or use the move buttons" aria-label={`Reorder ${tool.title}`}>
        <Icon iconName="MoreVertical" />
      </button>
      <img className={styles.rowIcon} src={tool.imageUrl || fallbackImage} alt="" onError={this.handleImageError} />
      <div className={styles.rowText}>
        {tool.linkUrl ? (
          <a className={styles.rowTitle} href={tool.linkUrl} target="_blank" rel="noopener noreferrer">{tool.title}</a>
        ) : (
          <span className={styles.rowTitle}>{tool.title}</span>
        )}
        <span className={styles.rowDescription} title={tool.description}>{tool.description}</span>
      </div>
      <div className={styles.rowActions}>
        <button type="button" className={styles.moveButton} disabled={preferencesDisabled || index === 0}
          aria-label={`Move ${tool.title} up`} title="Move up" onClick={() => this.moveTool(index, index - 1)}>
          <Icon iconName="ChevronUp" />
        </button>
        <button type="button" className={styles.moveButton}
          disabled={preferencesDisabled || index === count - 1}
          aria-label={`Move ${tool.title} down`} title="Move down" onClick={() => this.moveTool(index, index + 1)}>
          <Icon iconName="ChevronDown" />
        </button>
        <button type="button" className={styles.removeButton} disabled={preferencesDisabled}
          aria-label={`Remove ${tool.title}`}
          title="Remove" onClick={() => this.removeTool(tool.itemId)}>
          <Icon iconName="Cancel" />
        </button>
      </div>
    </div>
  );

  private renderAllTool = (
    tool: IToolItem,
    selected: boolean,
    limitReached: boolean,
    preferencesDisabled: boolean
  ): React.ReactElement => (
    <div key={tool.itemId} className={styles.allToolRow}>
      <img className={styles.rowIcon} src={tool.imageUrl || fallbackImage} alt="" onError={this.handleImageError} />
      <div className={styles.rowText}>
        {tool.linkUrl ? (
          <a className={styles.rowTitle} href={tool.linkUrl} target="_blank" rel="noopener noreferrer">{tool.title}</a>
        ) : (
          <span className={styles.rowTitle}>{tool.title}</span>
        )}
        <span className={styles.rowDescription} title={tool.description}>{tool.description}</span>
        {tool.isDefault && <span className={styles.defaultLabel}>Default tool</span>}
      </div>
      {!tool.isDefault && (
        <button
          type="button"
          className={selected ? styles.removeButton : styles.addButton}
          disabled={preferencesDisabled || (!selected && limitReached)}
          aria-label={selected ? `Remove ${tool.title}` : `Add ${tool.title}`}
          title={selected ? 'Remove' : limitReached ? 'Maximum tools selected' : 'Add'}
          onClick={() => selected ? this.removeTool(tool.itemId) : this.addTool(tool)}
        >
          <Icon iconName={selected ? 'Cancel' : 'Add'} />
        </button>
      )}
    </div>
  );

  private handleImageError = (event: React.SyntheticEvent<HTMLImageElement>): void => {
    event.currentTarget.onerror = null;
    event.currentTarget.src = fallbackImage;
  };

  private addTool = (tool: IToolItem): void => {
    if (!this.state.personalizationLoaded || this.state.personalizationError) return;
    if (tool.isDefault || !tool.isVisible) return;
    const masterTool: IToolItem | undefined = this.state.tools.filter(
      (candidate: IToolItem) => candidate.itemId === tool.itemId
    )[0];
    if (!masterTool || masterTool.isDefault || !masterTool.isVisible) return;
    if (this.state.selections.some((selection: IPersonalizedTool) => selection.itemId === tool.itemId)) return;
    const maximum: number = Math.max(1, this.props.maximumPersonalizedTools);
    if (this.state.selections.length >= maximum) return;
    const selections: IPersonalizedTool[] = this.state.selections.concat([{
      itemId: tool.itemId,
      isSelected: true,
      order: this.state.selections.length + 1
    }]);
    this.commitSelections(selections);
  };

  private removeTool = (itemId: number): void => {
    if (!this.state.personalizationLoaded || this.state.personalizationError) return;
    const selections: IPersonalizedTool[] = this.state.selections
      .filter((selection: IPersonalizedTool) => selection.itemId !== itemId)
      .map((selection: IPersonalizedTool, index: number) => ({
        itemId: selection.itemId,
        isSelected: true,
        order: index + 1
      }));
    this.commitSelections(selections);
  };

  private moveTool = (fromIndex: number, toIndex: number): void => {
    if (!this.state.personalizationLoaded || this.state.personalizationError) return;
    if (toIndex < 0 || toIndex >= this.state.selections.length) return;
    const selections: IPersonalizedTool[] = this.state.selections.slice();
    const moved: IPersonalizedTool[] = selections.splice(fromIndex, 1);
    selections.splice(toIndex, 0, moved[0]);
    this.commitSelections(selections.map((selection: IPersonalizedTool, index: number) => ({
      itemId: selection.itemId,
      isSelected: true,
      order: index + 1
    })));
  };

  private handleDragStart = (event: React.DragEvent<HTMLDivElement>, itemId: number): void => {
    if (!this.state.personalizationLoaded || this.state.personalizationError) {
      event.preventDefault();
      return;
    }
    event.dataTransfer.effectAllowed = 'move';
    event.dataTransfer.setData('text/plain', String(itemId));
    this.setState({ draggedItemId: itemId });
  };

  private handleDragOver = (event: React.DragEvent<HTMLDivElement>, targetItemId: number): void => {
    event.preventDefault();
    event.dataTransfer.dropEffect = 'move';
    if (this.state.dropTargetItemId !== targetItemId) {
      this.setState({ dropTargetItemId: targetItemId });
    }
  };

  private handleDrop = (event: React.DragEvent<HTMLDivElement>, targetItemId: number): void => {
    event.preventDefault();
    const dataItemId: number = Number(event.dataTransfer.getData('text/plain'));
    const sourceItemId: number = dataItemId || this.state.draggedItemId || 0;
    this.setState({ draggedItemId: undefined, dropTargetItemId: undefined });
    this.reorderByDrop(sourceItemId, targetItemId);
  };

  private handleDragEnd = (): void => {
    this.setState({ draggedItemId: undefined, dropTargetItemId: undefined });
  };

  private reorderByDrop = (sourceItemId: number, targetItemId: number): void => {
    if (!this.state.personalizationLoaded || this.state.personalizationError ||
        !sourceItemId || sourceItemId === targetItemId) return;
    const selections: IPersonalizedTool[] = this.state.selections.slice();
    let fromIndex: number = -1;
    let toIndex: number = -1;
    selections.forEach((selection: IPersonalizedTool, index: number) => {
      if (selection.itemId === sourceItemId) fromIndex = index;
      if (selection.itemId === targetItemId) toIndex = index;
    });
    if (fromIndex < 0 || toIndex < 0) return;
    const moved: IPersonalizedTool[] = selections.splice(fromIndex, 1);
    selections.splice(toIndex, 0, moved[0]);
    this.commitSelections(selections.map((selection: IPersonalizedTool, index: number) => ({
      itemId: selection.itemId,
      isSelected: true,
      order: index + 1
    })));
  };

  private commitSelections = (selections: IPersonalizedTool[]): void => {
    this.latestSelections = selections;
    this.setState({ selections: selections }, () => this.queueSave(selections));
  };

  private queueSave = (selections: IPersonalizedTool[]): void => {
    this.setState({ saveStatus: 'saving', saveError: '' });
    this.saveQueue = this.saveQueue
      .catch(() => undefined)
      .then(() => this.toolsService.savePreferences(
        this.props.sourceSiteUrl,
        this.props.personalizationListName,
        this.props.personalizationColumnName,
        selections,
        this.existingItemId
      ))
      .then((itemId: number) => {
        this.existingItemId = itemId;
        this.setState({ existingItemId: itemId });
        this.setState({ saveStatus: 'saved', saveError: '' });
      })
      .catch((error: Error) => {
        this.setState({
          saveStatus: 'error',
          saveError: error.message || 'Your changes could not be saved.'
        });
      });
  };

  private retrySave = (): void => {
    this.queueSave(this.latestSelections);
  };

  private getPersonalizationErrorMessage = (error: unknown): string => {
    const message: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
    if (message.indexOf('(HTTP 403)') !== -1) {
      return `You do not have permission to read your saved preferences. ${message}`;
    }
    if (message.indexOf('(HTTP 400)') !== -1) {
      return `The personalization REST query or column configuration is invalid. ${message}`;
    }
    if (message.indexOf('(HTTP 404)') !== -1) {
      return `The personalization list or source site could not be found. ${message}`;
    }
    return `Unable to load saved preferences. Personalization changes are disabled. ${message}`;
  };
}
