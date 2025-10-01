import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'DmccSearchWebPartStrings';
import ImprovedSearchController from './dmccSearch';

export interface IDmccSearchWebPartProps {
  description: string;
}

export default class DmccSearchWebPart extends BaseClientSideWebPart<IDmccSearchWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  // private _FirstSite: string = "/sites/DMCCDev";
  private searchController: ImprovedSearchController | null = null;

  public render(): void {
    this.domElement.innerHTML = `
    <div class="main-wrapper min-h-screen-container">
    <div class="container container-gp px-3 px-lg-4 clearfix">
      <!-- widget start -->
      <div class="w-100 float-start py-4 d-flex flex-column gap-3">
          <div class="w-100 float-start d-flex align-items-center justify-content-end gap-2 details-filter-wrapper mt-3 mt-md-0">
            <div class="float-start filter-search-input">
              <input id="searchInput" class="form-control form-control gp-input gp-input-search bg-white gp-input-search-inside"
                type="text" placeholder="Search News & Events" aria-label="Search" />
            </div>
            <div class="dropdown dmcc-dropdown dropdown-widget-list">
              <select id="widget-category-list" class="dropdown-toggle dmcc-form-select">          
                <option value="all">All</option> 
                <option value="news">News</option>
                <option value="events">Events</option>
                <option value="special-offers">Special offers</option>
                <option value="bayzat-offers">Bayzat offers</option>
                <option value="announcements">Announcements</option>
                <option value="birthdays">Birthdays</option>
              </select>
            </div>
            <div class="dropdown dmcc-dropdown">
              <select id="month-dropdown" class="dropdown-toggle dmcc-form-select">          
                <option value="all">All</option> 
                <option value="0">January</option>
                <option value="1">February</option>
                <option value="2">March</option>
                <option value="3">April</option>
                <option value="4">May</option>
                <option value="5">June</option>
                <option value="6">July</option>
                <option value="7">August</option>
                <option value="8">September</option>
                <option value="9">October</option>
                <option value="10">November</option>
                <option value="11">December</option>     
              </select>
            </div>
            <div class="dropdown dmcc-dropdown">
              <select class="dropdown-toggle dmcc-form-select" id="year-dropdown">
                <option value="all">All</option>
                <option value="2025">2025</option>
                <option value="2024">2024</option>
                <option value="2023">2023</option>
              </select>
            </div>
          </div>
          
          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="news" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/news-icon.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  LATEST NEWS
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="news" class="w-100 float-start widget-tab-content" style="display: block;">
              <div id="NewsResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="news-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>
          
          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="events" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/calendar.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Upcoming Events
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="events" class="w-100 float-start widget-tab-content">
              <div id="EventsResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 mt-4 px-4 d-flex justify-content-center">
                <button id="events-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>

          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="special-offers" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/Offers.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Special Offers
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="special-offers" class="w-100 float-start widget-tab-content">
              <div id="offerResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="offer-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>

          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="bayzat-offers" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/Offers.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Bayzat Offers
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="bayzat-offers" class="w-100 float-start widget-tab-content">
              <div id="bayzat-offers-results" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="bayzat-offers-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>

          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="announcements" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/NewsFeed.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Announcements
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="announcements" class="w-100 float-start widget-tab-content">
              <div id="AnnoResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="anno-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>
          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="birthdays" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/Birthday.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Birthdays
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="birthdays" class="w-100 float-start widget-tab-content">
              <div id="birthdayResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="birthday-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>
          <div class="widget-tab-wrapper col-box-wrapper w-100 float-start bg-white gp-shadow d-flex flex-column">
            <div data-tab="anniversary" class="col-box-title col-box-title-details d-flex justify-content-between bg-white position-relative widget-tab-title">
              <div class="d-flex align-items-center gap-3">
                <div class="col-box-icon sqbx-theme-2 d-flex flex-shrink-0 align-items-center justify-content-center">
                  <img class="mw-px-60" src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/Anniversaries.png" />
                </div>
                <p class="text-truncate text-uppercase m-0 font-MyriadProBold">
                  Anniversaries
                </p>
              </div>
              <div class="ps-3 pe-3 d-flex align-self-center">
                  <img src="${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/icons/dropdown-arrow.png"/>
              </div>
            </div>
            <div id="anniversary" class="w-100 float-start widget-tab-content">
              <div id="anniversaryResults" class="row gap-0 px-4 py-4 gy-4">
                
              </div>
              <div class="w-100 float-start mb-4 px-4 d-flex justify-content-center">
                <button id="anniversary-load-more-btn" class="dmcc-btn float-start px-4 py-2 dmcc-bg-primary text-lg text-white" type="button">
                  Load More
                </button>
              </div>
            </div>
          </div>
      </div>
      <!-- widget end -->
    </div>
  </div>
    `;
    
    // Initialize the improved search controller
    this.initializeSearch();

    // Keep your existing jQuery event handlers for UI interactions
    this.setupUIEventHandlers();

    const workbenchContent = document.getElementById('workbenchPageContent');
    if (workbenchContent) {
      workbenchContent.style.maxWidth = 'none';
    }
  }

  /**
   * Initialize the search functionality
   */
  private async initializeSearch(): Promise<void> {
    try {
      // Get the singleton instance and initialize it
      this.searchController = ImprovedSearchController.getInstance(this.context);
      await this.searchController.init();
    } catch (error) {
      console.error('Error initializing search controller:', error);
    }
  }

  /**
   * Set up UI event handlers (keeping your existing jQuery code)
   */
  private setupUIEventHandlers(): void {
    // @ts-ignore
    $(document).on("click", ".widget-tab-title", function () {
      // @ts-ignore
      let tabId = $(this).data("tab");
      // @ts-ignore
      if($("#"+tabId).is(":hidden")){
        // @ts-ignore
        $(".widget-tab-content").slideUp();
        // @ts-ignore
        $("#"+tabId).slideDown();
      }
      else{
        // @ts-ignore
        $("#"+tabId).slideUp();
      }
    });

    // Note: The category change handler is now handled by ImprovedSearchController
    // But we keep this for the UI show/hide functionality
    // @ts-ignore
    $(document).on("change", "#widget-category-list", function () {
      // @ts-ignore
      let widgetName = $(this).val();
      if(widgetName !== 'all'){
        // @ts-ignore
        $(".widget-tab-wrapper").addClass("d-none");
        // @ts-ignore
        $("#"+widgetName).closest(".widget-tab-wrapper").removeClass("d-none");
        // @ts-ignore
        $("#"+widgetName).show();
      }
      else{
        // @ts-ignore
        $(".widget-tab-wrapper").removeClass("d-none");
        // @ts-ignore
        $(".widget-tab-content").hide();
        // @ts-ignore
        $(".widget-tab-wrapper").first().find(".widget-tab-content").show();
      }
    });
  }

  protected onInit(): Promise<void> {
    console.log(this._isDarkTheme + ': < current theme');
    console.log(this._environmentMessage + ': < current environmentMessage');
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}