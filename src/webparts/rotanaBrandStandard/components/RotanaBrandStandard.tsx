import * as React from 'react';
import styles from './RotanaBrandStandard.module.scss';
import { IRotanaBrandStandardProps } from './IRotanaBrandStandardProps';
import { LogDetails } from '../../../models/LogDetails';
import { LandingPageConstants } from '../../../models/SPConstants';
import { ConfigItem } from '../../../models/ConfigModel';
import { IRotanaBrandStandardState } from './IRotanaBrandStandardState';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react';
import BannerSection from './banner/BannerSection';
import { Utility } from '../../../services/Utility';

export default class RotanaBrandStandard extends React.Component<IRotanaBrandStandardProps, IRotanaBrandStandardState> {
  private readonly LOG_SOURCE: string = "📝 RotanaBrandStandard";
  private readonly bannerId: string = `banner_${Math.random().toString(36).substring(2, 15)}`;
  constructor(props: IRotanaBrandStandardProps) {
    super(props);
    // Initialize state with default values
    this.state = {
      configItems: [],
      brandListItems: [],
      departMentListItems: [],
      standardListItems: [],
      bannerTitle: '',
      bannerDescription: '',
      hotelsTitle: '',
      hotelsDescription: '',
      loading: true
    };
  }
  // Fetch data when component mounts
  async componentDidMount(): Promise<void> {
    try {
      const { spHelper, webpartContext, configListName, brands, departments, standards } = this.props;
      const baseUrl = webpartContext.pageContext.web.absoluteUrl;

      // Prepare API endpoints for fetching list data
      const endpoints = [
        `/_api/web/lists/getbytitle('${configListName}')/items?$top=4999&$select=Title,ConfigValue`,
        `/_api/web/lists/getbytitle('${brands}')/items?$top=4999&$select=Title,*`,
        `/_api/web/lists/getbytitle('${departments}')/items?$top=4999&$select=Title,*`,
        `/_api/web/lists/getbytitle('${standards}')/items?$top=4999&$select=Title,*`
      ];

      // Fetch all required data in parallel
      const [configRes, brandsRes, departmentsRes, standardsRes] = await Promise.all(
        endpoints.map(endpoint => spHelper.getListData(baseUrl + endpoint))
      );

      const configItems: Array<ConfigItem> = configRes.value || [];
      // Helper to get config value by key
      const getConfigValue = (key: string): string =>
        configItems.find((item: ConfigItem) => item.Title === key)?.ConfigValue || '';

      console.log(Utility.getQueryParams(window.location.href));

      // Update state with fetched data
      this.setState({
        configItems,
        brandListItems: brandsRes.value || [],
        departMentListItems: departmentsRes.value || [],
        standardListItems: standardsRes.value || [],
        bannerTitle: getConfigValue(LandingPageConstants.LandingPageBannerTitle),
        bannerDescription: getConfigValue(LandingPageConstants.LandingPageBannerDescription),
        hotelsTitle: getConfigValue(LandingPageConstants.LandingPageHotelsTitle),
        hotelsDescription: getConfigValue(LandingPageConstants.LandingPageHotelsDescription),
        loading: false
      });
    } catch (error) {
      // Log any errors encountered during data fetch
      await this.logExceptions(error, 'componentDidMount', 'Initialization');
    }
  }

  // Log exceptions to SharePoint list
  private async logExceptions(ex: any, methodName: string, subMethodName: string): Promise<void> {
    const log: LogDetails = {
      Title: this.LOG_SOURCE,
      ErrorMessage: ex?.message || ex.toString(),
      SubMethodName: subMethodName,
      MethodName: methodName,
      StackTrace: ex?.stackTrace || ex?.stack || ''
    };
    await this.props.spHelper.writeLog(this.props, log);
  }


  public render(): React.ReactElement<IRotanaBrandStandardProps> {
    const { configItems, brandListItems, departMentListItems, standardListItems, bannerTitle, bannerDescription, loading } = this.state;
    return (
      <section className={styles.rotanaBrandStandard}>
        <div id="bannerSection">
          {loading && <Spinner label="Loading ..." size={SpinnerSize.large} />}
          {!loading && configItems.length === 0 && <div>No configuration found</div>}
          {!loading &&
            brandListItems.length > 0 &&
            standardListItems.length > 0 &&
            departMentListItems.length > 0 && (
              <BannerSection
                bannerId={this.bannerId}
                bannerImageURL={this.props.bannerImgURL}
                bannerImageURL2={this.props.bannerImgURL2}
                bannerTitle={bannerTitle}
                bannerDescription={bannerDescription}
              />
            )}
        </div>
        <div id="mainContent">
          main content
        </div>
      </section>
    );
  }
}
