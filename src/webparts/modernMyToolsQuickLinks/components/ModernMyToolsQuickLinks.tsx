import * as React from 'react';
import { Icon, Spinner, SpinnerSize } from '@fluentui/react';
import * as strings from 'ModernMyToolsQuickLinksWebPartStrings';

import { IToolItem } from '../../../models/IToolItem';
import { IPersonalizedTool } from '../../../models/IPersonalizedTool';
import { ToolsService } from '../../../services/ToolsService';
import { UserProfileService } from '../../../services/UserProfileService';
import { IModernMyToolsQuickLinksProps } from './IModernMyToolsQuickLinksProps';
import { IModernMyToolsQuickLinksState } from './IModernMyToolsQuickLinksState';
import styles from './ModernMyToolsQuickLinks.module.scss';

// eslint-disable-next-line @typescript-eslint/no-var-requires
const fallbackImage: string = require('../../myToolsPrefernces/assets/DefaultToolImage.svg');

export default class ModernMyToolsQuickLinks extends React.Component<
  IModernMyToolsQuickLinksProps,
  IModernMyToolsQuickLinksState
> {
  private toolsService: ToolsService;
  private profileService: UserProfileService;
  private loadRequestId: number = 0;

  public constructor(props: IModernMyToolsQuickLinksProps) {
    super(props);
    this.toolsService = new ToolsService(props.context);
    this.profileService = new UserProfileService(props.context);
    this.state = {
      masterLoading: true,
      masterError: '',
      personalizationLoading: true,
      personalizationError: '',
      defaultTools: [],
      selectedTools: []
    };
  }

  public componentDidMount(): void {
    this.loadData().catch(this.handleUnexpectedLoadFailure);
  }

  public componentDidUpdate(previousProps: IModernMyToolsQuickLinksProps): void {
    if (
      previousProps.sourceSiteUrl !== this.props.sourceSiteUrl ||
      previousProps.masterListName !== this.props.masterListName ||
      previousProps.personalizationListName !== this.props.personalizationListName ||
      previousProps.personalizationColumnName !== this.props.personalizationColumnName ||
      previousProps.maximumPersonalizedTools !== this.props.maximumPersonalizedTools ||
      previousProps.enableCountryFiltering !== this.props.enableCountryFiltering ||
      previousProps.enableDateFiltering !== this.props.enableDateFiltering
    ) {
      this.loadData().catch(this.handleUnexpectedLoadFailure);
    }
  }

  public componentWillUnmount(): void {
    this.loadRequestId += 1;
  }

  public render(): React.ReactElement<IModernMyToolsQuickLinksProps> {
    const visibleTools: IToolItem[] = this.state.defaultTools.concat(this.state.selectedTools);
    const preferencesUrl: string = this.getSafePreferencesUrl(this.props.preferencesPageUrl);

    return (
      <section className={styles.quickLinks}>
        <header className={styles.header}>
          <h2 className={styles.webpartTitle}>{this.props.title || strings.DefaultTitle}</h2>
          {preferencesUrl ? (
            <a className={styles.editLink} href={preferencesUrl}>
              <Icon iconName="Edit" aria-hidden="true" />
              <span>{strings.EditPreferences}</span>
            </a>
          ) : (
            <span className={styles.configurationWarning}>{strings.ConfigurePreferencesUrl}</span>
          )}
        </header>

        {this.state.masterLoading ? (
          <div className={styles.loadingContainer}>
            <Spinner size={SpinnerSize.medium} label={strings.LoadingTools} />
          </div>
        ) : this.state.masterError ? (
          <div className={styles.errorMessage} role="alert">{this.state.masterError}</div>
        ) : (
          <div>
            {this.state.personalizationError && (
              <div className={styles.errorMessage} role="alert">{this.state.personalizationError}</div>
            )}

            {visibleTools.length > 0 && (
              <div className={styles.toolsGrid}>
                {visibleTools.map((tool: IToolItem) => this.renderTool(tool))}
              </div>
            )}

            {this.state.personalizationLoading && (
              <div className={styles.loadingContainer}>
                <Spinner size={SpinnerSize.small} label={strings.LoadingPersonalization} />
              </div>
            )}

            {!this.state.personalizationLoading &&
              !this.state.personalizationError &&
              visibleTools.length === 0 && (
                <p className={styles.noDataAvailable}>{strings.EmptyTools}</p>
              )}
          </div>
        )}
      </section>
    );
  }

  private loadData = async (): Promise<void> => {
    const requestId: number = ++this.loadRequestId;
    this.setState({
      masterLoading: true,
      masterError: '',
      personalizationLoading: true,
      personalizationError: '',
      defaultTools: [],
      selectedTools: []
    });

    let eligibleTools: IToolItem[];
    try {
      const country: string = await this.profileService.getCountry(this.props.sourceSiteUrl);
      const masterTools: IToolItem[] = await this.toolsService.getMasterTools(
        this.props.sourceSiteUrl,
        this.props.masterListName
      );
      eligibleTools = this.toolsService.filterEligibleTools(
        masterTools,
        country,
        this.props.enableCountryFiltering,
        this.props.enableDateFiltering
      );
      if (requestId !== this.loadRequestId) {
        return;
      }
      this.setState({
        masterLoading: false,
        defaultTools: eligibleTools.filter((tool: IToolItem) => tool.isDefault && tool.isVisible)
      });
    } catch (error) {
      if (requestId !== this.loadRequestId) {
        return;
      }
      const detail: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
      console.error('[ModernMyToolsQuickLinks] Master tools load failed:', detail);
      this.setState({
        masterLoading: false,
        masterError: `Unable to load tools from SharePoint. ${detail}`,
        personalizationLoading: false
      });
      return;
    }

    try {
      const record: {
        itemId?: number;
        selections: IPersonalizedTool[];
        parseError?: string;
      } = await this.toolsService.getPreferences(
        this.props.sourceSiteUrl,
        this.props.personalizationListName,
        this.props.personalizationColumnName
      );
      if (requestId !== this.loadRequestId) {
        return;
      }
      if (record.parseError) {
        this.setState({
          personalizationLoading: false,
          personalizationError: record.parseError
        });
        return;
      }

      const availableNonDefaultTools: IToolItem[] =
        eligibleTools.filter((tool: IToolItem) => !tool.isDefault);
      const availableById: { [itemId: number]: IToolItem } = {};
      availableNonDefaultTools.forEach((tool: IToolItem) => {
        availableById[tool.itemId] = tool;
      });

      const maximum: number = Math.max(1, this.props.maximumPersonalizedTools);
      const seenIds: { [itemId: number]: boolean } = {};
      const selectedTools: IToolItem[] = [];
      record.selections
        .filter((selection: IPersonalizedTool) => selection.isSelected)
        .sort((a: IPersonalizedTool, b: IPersonalizedTool) => a.order - b.order)
        .forEach((selection: IPersonalizedTool) => {
          const tool: IToolItem | undefined = availableById[selection.itemId];
          if (tool && !seenIds[tool.itemId] && selectedTools.length < maximum) {
            seenIds[tool.itemId] = true;
            selectedTools.push(tool);
          }
        });

      this.setState({
        personalizationLoading: false,
        selectedTools: selectedTools
      });
    } catch (error) {
      if (requestId !== this.loadRequestId) {
        return;
      }
      const detail: string = error instanceof Error ? error.message : 'Unknown SharePoint error.';
      console.error('[ModernMyToolsQuickLinks] Personalization load failed:', detail);
      this.setState({
        personalizationLoading: false,
        personalizationError: `Unable to load your saved tools. ${detail}`
      });
    }
  };

  private renderTool = (tool: IToolItem): React.ReactElement => (
    <a
      key={tool.itemId}
      className={styles.toolCard}
      href={tool.linkUrl || undefined}
      target={tool.linkUrl ? '_blank' : undefined}
      rel={tool.linkUrl ? 'noopener noreferrer' : undefined}
      aria-label={tool.title}
      title={tool.description || tool.title}
      onClick={!tool.linkUrl ? (event: React.MouseEvent<HTMLAnchorElement>) => event.preventDefault() : undefined}
    >
      <span className={styles.box}>
        <img src={tool.imageUrl || fallbackImage} alt="" onError={this.handleImageError} />
      </span>
      <span className={styles.lineClamp}>{tool.title}</span>
    </a>
  );

  private handleImageError = (event: React.SyntheticEvent<HTMLImageElement>): void => {
    event.currentTarget.onerror = null;
    event.currentTarget.src = fallbackImage;
  };

  private handleUnexpectedLoadFailure = (error: unknown): void => {
    const detail: string = error instanceof Error ? error.message : 'Unknown loading error.';
    console.error('[ModernMyToolsQuickLinks] Unexpected load failure:', detail);
    this.setState({
      masterLoading: false,
      masterError: `Unable to load tools. ${detail}`,
      personalizationLoading: false
    });
  };

  private getSafePreferencesUrl(url: string): string {
    const value: string = (url || '').trim();
    return /^https?:\/\//i.test(value) || /^\//.test(value) ? value : '';
  }
}
