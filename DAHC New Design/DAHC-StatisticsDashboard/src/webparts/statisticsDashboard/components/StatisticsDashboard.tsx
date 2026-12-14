import * as React from 'react';
import * as ReactDOM from 'react-dom';
import styles from './StatisticsDashboard.module.scss';
import type { IStatisticsDashboardProps } from './IStatisticsDashboardProps';
import { getSP } from '../pnpjsConfig';
import { DataService } from '../services/DataService';
import { IDataSourceConfig, IChartConfig, IFilterConfig } from '../models/IDataSourceConfig';
import { PieChartComponent } from './charts/PieChartComponent';
import { BarChartComponent } from './charts/BarChartComponent';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { DatePicker } from '@fluentui/react/lib/DatePicker';
import { TextField } from '@fluentui/react/lib/TextField';

interface IStatisticsDashboardState {
  loading: boolean;
  error: string | null;
  data: { [key: string]: any[] };
  chartFilters: { [chartIndex: number]: { [key: string]: any } };
  processedData: { [key: string]: any };
  dropdownOpen: { [k: string]: boolean };
}

export default class StatisticsDashboard extends React.Component<IStatisticsDashboardProps, IStatisticsDashboardState> {
  private dataService: DataService;
  private refreshTimer: any;
  private dropdownRefs: { [k: string]: HTMLDivElement | null } = {};
  private _handleDocumentMouseDown: ((e: MouseEvent) => void) | null = null;

  constructor(props: IStatisticsDashboardProps) {
    super(props);
    this.state = {
      loading: true,
      error: null,
      data: {},
      chartFilters: {},
      processedData: {},
      dropdownOpen: {}
    };

    const sp = getSP(this.props.context, this.props.siteRoot);
    this.dataService = new DataService(sp, this.props.context, this.props.context.pageContext.web.absoluteUrl);
  }

  public async componentDidMount(): Promise<void> {
    await this.loadData();
    this.setupAutoRefresh();
    this.injectCustomCss();

    this._handleDocumentMouseDown = (event: MouseEvent) => {
      const target = event.target as Node;
      const keys = Object.keys(this.dropdownRefs || {});
      if (keys.length === 0) return;
      const hit = keys.some((k) => {
        const el = this.dropdownRefs[k];
        return el ? el.contains(target) : false;
      });
      if (!hit) {
        this.setState({ dropdownOpen: {} });
      }
    };
    document.addEventListener('mousedown', this._handleDocumentMouseDown);
  }

  public componentWillUnmount(): void {
    if (this.refreshTimer) {
      clearInterval(this.refreshTimer);
    }

    if (this._handleDocumentMouseDown) {
      document.removeEventListener('mousedown', this._handleDocumentMouseDown);
      this._handleDocumentMouseDown = null;
    }
  }

  public async componentDidUpdate(prevProps: IStatisticsDashboardProps): Promise<void> {
    if (
      prevProps.dataSourcesJson !== this.props.dataSourcesJson ||
      prevProps.chartsConfigJson !== this.props.chartsConfigJson ||
      prevProps.filtersConfigJson !== this.props.filtersConfigJson ||
      prevProps.siteRoot !== this.props.siteRoot
    ) {
      await this.loadData();
    }

    if (prevProps.customCss !== this.props.customCss) {
      this.injectCustomCss();
    }

    if (prevProps.refreshInterval !== this.props.refreshInterval) {
      this.setupAutoRefresh();
    }

    // When using customTemplate, charts are rendered into placeholders via ReactDOM.
    // Re-render them on updates so dropdown selections actually affect the UI.
    const hasCustomTemplate = Boolean(this.props.customTemplate && this.props.customTemplate.trim().length > 0);
    if (hasCustomTemplate && !this.state.loading) {
      setTimeout(() => {
        this.renderChartsIntoTemplatePlaceholders();
      }, 0);
    }
  }

  private renderChartsIntoTemplatePlaceholders(): void {
    const charts = this.parseCharts();
    charts.forEach((chart, index) => {
      const placeholder = document.getElementById(`chart-placeholder-${index}`);
      if (!placeholder) return;

      const titleText = String(chart.title || '').trim();

      ReactDOM.render(
        <div className="statisticsdashboard__chart-slot">
          {titleText ? <div className="statisticsdashboard__chart-title">{titleText}</div> : null}
          {this.renderChartFilters(chart, index)}
          {this.renderChart(chart, index, true)}
        </div>,
        placeholder
      );
    });
  }

  private setupAutoRefresh(): void {
    if (this.refreshTimer) {
      clearInterval(this.refreshTimer);
    }

    if (this.props.refreshInterval && this.props.refreshInterval > 0) {
      this.refreshTimer = setInterval(() => {
        void this.loadData();
      }, this.props.refreshInterval * 1000);
    }
  }

  private injectCustomCss(): void {
    const existingStyle = document.getElementById('statistics-dashboard-custom-css');
    if (existingStyle) {
      existingStyle.remove();
    }

    if (this.props.customCss) {
      const style = document.createElement('style');
      style.id = 'statistics-dashboard-custom-css';
      style.textContent = this.props.customCss;
      document.head.appendChild(style);
    }
  }

  private async loadData(): Promise<void> {
    try {
      this.setState({ loading: true, error: null });

      const dataSources = this.parseDataSources();
      if (Object.keys(dataSources).length === 0) {
        this.setState({ 
          loading: false, 
          error: 'No data sources configured. Please configure data sources in the web part settings.' 
        });
        return;
      }

      const data = await this.dataService.fetchMultipleSources(dataSources);
      console.log('[StatisticsDashboard] loadData: fetched data sources', {
        keys: Object.keys(dataSources),
        counts: Object.keys(data).reduce((acc: any, k) => {
          acc[k] = (data[k] || []).length;
          return acc;
        }, {})
      });

      const processedData = this.processData(data);
      console.log('[StatisticsDashboard] loadData: processed chart data', processedData);

      this.setState({ data, processedData, loading: false });
    } catch (error: any) {
      console.error('Error loading data:', error);
      this.setState({ 
        loading: false, 
        error: `Error loading data: ${error.message || 'Unknown error'}` 
      });
    }
  }

  private parseDataSources(): { [key: string]: IDataSourceConfig } {
    if (!this.props.dataSourcesJson) return {};
    try {
      return JSON.parse(this.props.dataSourcesJson);
    } catch (error) {
      console.error('Error parsing data sources:', error);
      return {};
    }
  }

  private parseCharts(): IChartConfig[] {
    if (!this.props.chartsConfigJson) return [];
    try {
      return JSON.parse(this.props.chartsConfigJson);
    } catch (error) {
      console.error('Error parsing charts config:', error);
      return [];
    }
  }

  private processData(data: { [key: string]: any[] }): { [key: string]: any } {
    const processed: { [key: string]: any } = {};
    const charts = this.parseCharts();

    charts.forEach((chart, index) => {
      const sourceData = data[chart.dataSourceKey] || [];
      const chartFilters = this.state.chartFilters[index] || {};

      // Derived filter support: allow filtering applications (Employee Job) by a Category dropdown
      // that comes from Vacancies.CategoryId and maps through Vacancies.JobTitleId -> EmployeeJob.JobIDId.
      const rawCategoryId = chartFilters.CategoryId ?? chartFilters.CategoryID;
      const categoryId = rawCategoryId !== undefined && rawCategoryId !== null && String(rawCategoryId) !== '' ? String(rawCategoryId) : '';
      const filtersWithoutCategory: { [key: string]: any } = { ...chartFilters };
      delete (filtersWithoutCategory as any).CategoryId;
      delete (filtersWithoutCategory as any).CategoryID;

      let filteredData = this.dataService.filterData(sourceData, filtersWithoutCategory);

      if (chart.dataSourceKey === 'applications' && categoryId) {
        const vacancies = data.vacancies || [];
        const matchingVacancies = vacancies.filter(v => String(v?.CategoryId ?? '') === categoryId);
        const jobIds = new Set(
          matchingVacancies
            // Employee Job list uses JobID lookup to the Vacancies list (Vacancies.ID).
            // So we must map Category -> Vacancies.ID set, then filter applications by JobIDId.
            .map(v => v?.ID ?? v?.Id)
            .filter((v: any) => v !== undefined && v !== null && String(v) !== '')
            .map((v: any) => String(v))
        );

        filteredData = filteredData.filter(app => {
          const appJobId = app?.JobIDId ?? app?.JobId ?? app?.JobIDId;
          if (appJobId === undefined || appJobId === null) return false;
          return jobIds.has(String(appJobId));
        });
      }
      const aggregated = this.dataService.aggregateData(filteredData, chart.labelField, chart.valueField);
      processed[`chart_${index}`] = aggregated;

      console.log('[StatisticsDashboard] processData chart', {
        index,
        dataSourceKey: chart.dataSourceKey,
        sourceCount: sourceData.length,
        filters: chartFilters,
        filteredCount: filteredData.length,
        labelField: chart.labelField,
        valueField: chart.valueField,
        aggregated
      });
    });

    return processed;
  }

  private handleFilterChange = (chartIndex: number, field: string, value: any): void => {
    this.setState(
      (prevState) => ({
        chartFilters: {
          ...prevState.chartFilters,
          [chartIndex]: {
            ...(prevState.chartFilters[chartIndex] || {}),
            [field]: value
          }
        },
      }),
      () => {
        const processedData = this.processData(this.state.data);
        this.setState({ processedData });
      }
    );
  };

  private toggleDropdown = (key: string): void => {
    this.setState((prev) => {
      const next: { [k: string]: boolean } = {};
      Object.keys(prev.dropdownOpen || {}).forEach((k) => {
        next[k] = false;
      });
      next[key] = !prev.dropdownOpen?.[key];
      return { dropdownOpen: next } as any;
    });
  };

  private getFilterOptions(filter: IFilterConfig): IDropdownOption[] {
    if (filter.dataSourceKey) {
      const sourceData = this.state.data[filter.dataSourceKey] || [];
      const textField = filter.optionTextField || 'Title';
      const valueField = filter.optionValueField || 'ID';
      
      return sourceData.map(item => ({
        key: String(item[valueField] || item.ID || ''),
        text: String(item[textField] || item.Title || '')
      }));
    }
    
    return (filter.options || []).map(opt => ({
      key: opt,
      text: opt
    }));
  }

  private renderChartFilters(chart: IChartConfig, chartIndex: number): JSX.Element | null {
    const filters = chart.filters || [];
    if (filters.length === 0) return null;

    const chartFilters = this.state.chartFilters[chartIndex] || {};

    const chartTypeClass = chart.type === 'bar'
      ? 'statisticsdashboard__filters--bar'
      : (chart.type === 'pie' || chart.type === 'doughnut')
        ? 'statisticsdashboard__filters--pie'
        : 'statisticsdashboard__filters--other';

    return (
      <div className={`${styles.filtersContainer} statisticsdashboard__filters ${chartTypeClass}`} style={{ marginBottom: '16px' }}>
        {filters.map((filter, filterIndex) => {
          switch (filter.type) {
            case 'dropdown':
              {
                const options = this.getFilterOptions(filter);
                const dropdownKey = `chart_${chartIndex}__${filter.field}`;
                const selected = chartFilters[filter.field] || '';
                const isOpen = Boolean(this.state.dropdownOpen[dropdownKey]);
                const selectedText = (() => {
                  if (selected === '' || selected === null || selected === undefined) return '';
                  const match = options.find((o) => String(o.key) === String(selected));
                  return match ? String(match.text) : String(selected);
                })();

                return (
                  <div
                    key={filterIndex}
                    className="statisticsdashboard__filter statisticsdashboard__filter--dropdown"
                    ref={(el) => {
                      this.dropdownRefs[dropdownKey] = el;
                    }}
                    style={{ minWidth: 200 }}
                  >
                    <label className="statisticsdashboard__filter-label">{filter.label}</label>
                    <div className={`custom-dropdown statisticsdashboard__dropdown ${isOpen ? 'custom-dropdown--open' : ''}`}>
                      <button
                        type="button"
                        className="custom-dropdown__button statisticsdashboard__dropdown-button"
                        onClick={() => this.toggleDropdown(dropdownKey)}
                        aria-expanded={isOpen}
                        aria-haspopup="listbox"
                      >
                        <span className={`custom-dropdown__value statisticsdashboard__dropdown-value ${selectedText ? '' : 'custom-dropdown__value--placeholder'}`}>
                          {selectedText || 'Selected option'}
                        </span>
                        <span className="custom-dropdown__arrow statisticsdashboard__dropdown-arrow">
                          <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                            <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </span>
                      </button>

                      {isOpen && (
                        <div className="custom-dropdown__menu statisticsdashboard__dropdown-menu">
                          <ul className="custom-dropdown__list statisticsdashboard__dropdown-list" role="listbox">
                            <li
                              className={`custom-dropdown__item statisticsdashboard__dropdown-item ${!selected ? 'custom-dropdown__item--selected' : ''}`}
                              onClick={() => {
                                this.handleFilterChange(chartIndex, filter.field, '');
                                this.setState((prev) => ({ dropdownOpen: { ...prev.dropdownOpen, [dropdownKey]: false } }));
                              }}
                              role="option"
                              aria-selected={!selected}
                            >
                              All
                            </li>
                            {options.map((opt, idx) => (
                              <li
                                key={idx}
                                className={`custom-dropdown__item statisticsdashboard__dropdown-item ${String(selected) === String(opt.key) ? 'custom-dropdown__item--selected' : ''}`}
                                onClick={() => {
                                  this.handleFilterChange(chartIndex, filter.field, opt.key);
                                  this.setState((prev) => ({ dropdownOpen: { ...prev.dropdownOpen, [dropdownKey]: false } }));
                                }}
                                role="option"
                                aria-selected={String(selected) === String(opt.key)}
                              >
                                {String(opt.text)}
                              </li>
                            ))}
                          </ul>
                        </div>
                      )}
                    </div>
                  </div>
                );
              }
            case 'text':
              return (
                <TextField
                  key={filterIndex}
                  label={filter.label}
                  value={chartFilters[filter.field] || ''}
                  onChange={(e, value) => this.handleFilterChange(chartIndex, filter.field, value)}
                  styles={{ root: { marginRight: 16, minWidth: 200 } }}
                />
            	);
            case 'date':
              return (
                <DatePicker
                  key={filterIndex}
                  label={filter.label}
                  value={chartFilters[filter.field]}
                  onSelectDate={(date) => this.handleFilterChange(chartIndex, filter.field, date)}
                  styles={{ root: { marginRight: 16, minWidth: 200 } }}
                />
              );
            default:
              return null;
          }
        })}
      </div>
    );
  }

  private renderChart(chart: IChartConfig, index: number, hideTitle?: boolean): JSX.Element {
    const chartData = this.state.processedData[`chart_${index}`] || {};
    if (!chartData || Object.keys(chartData).length === 0) {
      const isPieLike = chart.type === 'pie' || chart.type === 'doughnut';
      return (
        <div className="statisticsdashboard__empty statisticsdashboard__empty--chart" role="status" aria-live="polite">
          <div className="statisticsdashboard__empty-figure" aria-hidden="true">
            {isPieLike ? (
              <svg width="120" height="90" viewBox="0 0 120 90" fill="none" xmlns="http://www.w3.org/2000/svg">
                <circle cx="60" cy="45" r="28" stroke="#D0D6DC" strokeWidth="12" />
                <path d="M60 17C75.464 17 88 29.536 88 45" stroke="#B6BEC6" strokeWidth="12" strokeLinecap="round" />
              </svg>
            ) : (
              <svg width="120" height="90" viewBox="0 0 120 90" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M24 72V18" stroke="#B6BEC6" strokeWidth="3" strokeLinecap="round" />
                <path d="M24 72H104" stroke="#B6BEC6" strokeWidth="3" strokeLinecap="round" />
                <rect x="36" y="44" width="14" height="28" fill="#D0D6DC" rx="2" />
                <rect x="58" y="30" width="14" height="42" fill="#B6BEC6" rx="2" />
                <rect x="80" y="38" width="14" height="34" fill="#D0D6DC" rx="2" />
              </svg>
            )}
          </div>
          <div className="statisticsdashboard__empty-title">No data to display</div>
          <div className="statisticsdashboard__empty-subtitle">Try changing filters or check back later.</div>
        </div>
      );
    }

    const chartInner = (() => {
      switch (chart.type) {
        case 'pie':
        case 'doughnut':
          return (
            <PieChartComponent
              data={chartData}
              title={''}
              colors={chart.colors}
              type={chart.type}
              legend={chart.legend as any}
            />
          );
        case 'bar':
          return (
            <BarChartComponent
              data={chartData}
              title={''}
              colors={chart.colors}
              horizontal={false}
              legend={chart.legend as any}
            />
          );
        default:
          return <div>Unsupported chart type: {chart.type}</div>;
      }
    })();

    const chartWrapperTypeClass = chart.type === 'bar'
      ? 'statisticsdashboard__chart-wrapper--bar'
      : (chart.type === 'pie' || chart.type === 'doughnut')
        ? 'statisticsdashboard__chart-wrapper--pie'
        : 'statisticsdashboard__chart-wrapper--other';

    return (
      <div className={`statisticsdashboard__chart-wrapper ${chartWrapperTypeClass}`}>
        {!hideTitle && String(chart.title || '').trim() ? (
          <div className="statisticsdashboard__chart-title">{String(chart.title || '').trim()}</div>
        ) : null}
        {chartInner}
      </div>
    );
  }

  private renderCustomTemplate(): JSX.Element {
    let template = this.props.customTemplate || '';

    const tokenRegex = /\{\{([^}]+)\}\}/g;
    const matches = template.match(tokenRegex);

    if (matches) {
      matches.forEach((match) => {
        const token = match.replace(/[{}]/g, '');

        if (token.startsWith('Chart:')) {
          const chartIndex = parseInt(token.split(':')[1], 10);
          const chartPlaceholder = `<div id="chart-placeholder-${chartIndex}" class="chart-placeholder"></div>`;
          template = template.replace(match, chartPlaceholder);
        } else {
          const [dataSourceKey, fieldName] = token.split('.');
          const sourceData = this.state.data[dataSourceKey] || [];
          if (fieldName === 'length') {
            template = template.replace(match, String(sourceData.length));
          } else {
            const value = sourceData.length > 0 ? sourceData[0][fieldName] : '';
            template = template.replace(match, String(value || ''));
          }
        }
      });
    }

    return (
      <div>
        <div 
          ref={(el) => {
            if (el) {
              setTimeout(() => {
                // Initial render into placeholders after the template HTML has been added to the DOM
                this.renderChartsIntoTemplatePlaceholders();
              }, 0);
            }
          }}
          dangerouslySetInnerHTML={{ __html: template }} 
        />
      </div>
    );
  }

  private renderDefaultView(): JSX.Element {
    const charts = this.parseCharts();

    return (
      <div className={`${styles.defaultView} statisticsdashboard__default-view`}>
        <div className={styles.statsGrid}>
          {Object.keys(this.state.data).map((key) => {
            const items = this.state.data[key] || [];
            return (
              <div key={key} className={styles.statCard}>
                <div className={styles.statValue}>{items.length}</div>
                <div className={styles.statLabel}>{key}</div>
              </div>
            );
          })}
        </div>

        <div className={`${styles.chartsGrid} statisticsdashboard__charts-grid`}>
          {charts.map((chart, index) => (
            <div key={index} className={`${styles.chartCard} statisticsdashboard__chart-card`}>
              {String(chart.title || '').trim() ? (
                <div className="statisticsdashboard__chart-title">{String(chart.title || '').trim()}</div>
              ) : null}
              {this.renderChartFilters(chart, index)}
              {this.renderChart(chart, index, true)}
            </div>
          ))}
        </div>
      </div>
    );
  }

  public render(): React.ReactElement<IStatisticsDashboardProps> {
    const { loading, error } = this.state;
    const hasCustomTemplate = Boolean(this.props.customTemplate && this.props.customTemplate.trim().length > 0);

    return (
      <section className={styles.statisticsDashboard}>
        <style>{`
          .statisticsdashboard__loaderContainer{display:flex;flex-direction:column;align-items:center;justify-content:center;padding:2rem;}
          .statisticsdashboard__loader{border:4px solid #f3f3f3;border-top:4px solid #002F70;border-radius:50%;width:36px;height:36px;animation:statisticsdashboard_spin 1s linear infinite;}
          .statisticsdashboard__loaderText{margin-top:8px;color:#666;}
          @keyframes statisticsdashboard_spin{0%{transform:rotate(0deg);}100%{transform:rotate(360deg);}}
          .statisticsdashboard__empty--chart{display:flex;flex-direction:column;align-items:center;justify-content:center;min-height:240px;padding:18px 12px;color:#4E7095;text-align:center;}
          .statisticsdashboard__empty-figure{margin-bottom:10px;opacity:.9;}
          .statisticsdashboard__empty-title{font-size:18px;font-weight:600;color:#2F3A45;line-height:1.2;}
          .statisticsdashboard__empty-subtitle{margin-top:6px;font-size:13px;font-weight:400;color:#6B7C8F;}
        `}</style>
        {error && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline={false}>
            {error}
          </MessageBar>
        )}

        {loading ? (
          <div className="statisticsdashboard__loaderContainer">
            <div className="statisticsdashboard__loader" />
            <div className="statisticsdashboard__loaderText">Loading items...</div>
          </div>
        ) : (
          (hasCustomTemplate ? this.renderCustomTemplate() : this.renderDefaultView())
        )}
      </section>
    );
  }
}
