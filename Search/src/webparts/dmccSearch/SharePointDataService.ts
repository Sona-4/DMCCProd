// Fixed SharePointDataService with proper pagination handling
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface ISearchFilters {
  searchText?: string;
  category?: string;
  month?: string;
  year?: string;
  pageSize?: number;
  pageNumber?: number;
  nextPageToken?: string;
}

export interface ISearchResult<T> {
  items: T[];
  totalCount: number;
  hasMore: boolean;
  nextPageToken?: string;
}

export default class SharePointDataService {
  // public _FirstSite = "/sites/DMCCDev";
  private context: WebPartContext;
  private siteUrl: string;
  private newsCache: Map<string, any[]> = new Map();
  private eventCache: Map<string, any[]> = new Map();
  private offersCache: Map<string, any[]> = new Map();
  private annoCache: Map<string, any[]> = new Map();
  private bayzatCache: Map<string, any[]> = new Map();
  private birthdayCache: Map<string, any[]> = new Map();
  private anniversaryCache: Map<string, any[]> = new Map();

  constructor(context: WebPartContext, siteUrl: string) {
    this.context = context;
    this.siteUrl = siteUrl;
  }

/**
   * Search news items with server-side filtering and proper pagination
   */
  public async searchNewsItems(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      // Build OData filter query
      const filterParts: string[] = ['DMCCIsActive eq 1'];
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Category filter (if needed)
      if (category !== 'all' && category === 'news') {
        // Add category-specific filters if you have category fields
      }
      
      // Date filters
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCStartDate ge datetime'${startOfMonth.toISOString()}' and DMCCStartDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCStartDate ge datetime'${startOfYear.toISOString()}' and DMCCStartDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, we'll need to get all data and filter client-side
      if (searchText) {
        return await this.searchWithClientSideFiltering('News', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('News', filters, filterParts);

    } catch (error) {
      console.error("Error in searchNewsItems:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search announcement items with server-side filtering and proper pagination
   */
  public async searchAnnoItems(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      // Build OData filter query
      const filterParts: string[] = ['DMCCIsActive eq 1'];
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Category filter (if needed)
      if (category !== 'all' && category === 'announcement') {
        // Add category-specific filters if you have category fields
      }
      
      // Date filters
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCStartDate ge datetime'${startOfMonth.toISOString()}' and DMCCStartDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCStartDate ge datetime'${startOfYear.toISOString()}' and DMCCStartDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, we'll need to get all data and filter client-side
      if (searchText) {
        return await this.searchWithClientSideFiltering('Announcements', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('Announcements', filters, filterParts);

    } catch (error) {
      console.error("Error in searchAnnouncementsItems:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search events with server-side filtering and proper pagination
   */
  public async searchEventItems(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      const filterParts: string[] = ['DMCCIsActive eq 1']; 
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Date filters for events
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`EventDate ge datetime'${startOfMonth.toISOString()}' and EventDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`EventDate ge datetime'${startOfYear.toISOString()}' and EventDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, we'll need to get all data and filter client-side
      if (searchText) {
        return await this.searchWithClientSideFiltering('Events', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('Events', filters, filterParts);

    } catch (error) {
      console.error("Error in searchEventItems:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search special offers with server-side filtering and proper pagination
   */
  public async searchSpecialOffers(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      // Filter for Special Offers only
      const filterParts: string[] = [`OfferName eq 'Special Offer' and DMCCIsActive eq 1`];
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Date filters for special offers
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCStartDate ge datetime'${startOfMonth.toISOString()}' and DMCCStartDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCStartDate ge datetime'${startOfYear.toISOString()}' and DMCCStartDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, we'll need to get all data and filter client-side
      if (searchText) {
        return await this.searchWithClientSideFiltering('SpecialOffers', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('SpecialOffers', filters, filterParts);

    } catch (error) {
      console.error("Error in searchSpecialOffers:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search Bayzat offers with server-side filtering and proper pagination
   */
  public async searchBayzatOffers(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      // Filter for Bayzat Offers only
      const filterParts: string[] = [`OfferName eq 'Bayzat Offer' and DMCCIsActive eq 1`];
      
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Date filters for Bayzat offers
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCStartDate ge datetime'${startOfMonth.toISOString()}' and DMCCStartDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCStartDate ge datetime'${startOfYear.toISOString()}' and DMCCStartDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, we'll need to get all data and filter client-side
      if (searchText) {
        return await this.searchWithClientSideFiltering('BayzatOffers', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('BayzatOffers', filters, filterParts);

    } catch (error) {
      console.error("Error in searchBayzatOffers:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search birthday items with server-side filtering and proper pagination
   */
  public async searchBirthdayItems(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      const filterParts: string[] = [];
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Date filters
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCArticleDate ge datetime'${startOfMonth.toISOString()}' and DMCCArticleDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCArticleDate ge datetime'${startOfYear.toISOString()}' and DMCCArticleDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, use client-side filtering
      if (searchText) {
        return await this.searchWithClientSideFiltering('UpcomingBirthdays', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('UpcomingBirthdays', filters, filterParts);

    } catch (error) {
      console.error("Error in searchBirthdayItems:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Search birthday items with server-side filtering and proper pagination
   */
  public async searchAnniversaryItems(filters: ISearchFilters = {}): Promise<ISearchResult<any>> {
    try {
      const {
        searchText = '',
        category = 'all',
        month = 'all',
        year = 'all',
        pageSize = 10,
        pageNumber = 1,
        nextPageToken = ''
      } = filters;

      const filterParts: string[] = [];
      console.log(category, pageSize, pageNumber, nextPageToken);
      
      // Date filters
      if (month !== 'all') {
        const monthNum = parseInt(month);
        if (!isNaN(monthNum)) {
          const startOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum, 1);
          const endOfMonth = new Date(parseInt(year) || new Date().getFullYear(), monthNum + 1, 0);
          filterParts.push(`DMCCArticleDate ge datetime'${startOfMonth.toISOString()}' and DMCCArticleDate le datetime'${endOfMonth.toISOString()}'`);
        }
      } else if (year !== 'all') {
        const yearNum = parseInt(year);
        if (!isNaN(yearNum)) {
          const startOfYear = new Date(yearNum, 0, 1);
          const endOfYear = new Date(yearNum, 11, 31, 23, 59, 59);
          filterParts.push(`DMCCArticleDate ge datetime'${startOfYear.toISOString()}' and DMCCArticleDate le datetime'${endOfYear.toISOString()}'`);
        }
      }

      // For text search, use client-side filtering
      if (searchText) {
        return await this.searchWithClientSideFiltering('UpcomingAnniversaries', filters, filterParts);
      }

      // For non-search pagination, handle SharePoint's server-side paging
      return await this.paginateWithServerSidePaging('UpcomingAnniversaries', filters, filterParts);

    } catch (error) {
      console.error("Error in searchAnniversaryItems:", error);
      return { items: [], totalCount: 0, hasMore: false };
    }
  }

  /**
   * Fixed server-side paging implementation
   */
  private async paginateWithServerSidePaging(listName: string, filters: ISearchFilters, filterParts: string[]): Promise<ISearchResult<any>> {
    const { pageSize = 10, pageNumber = 1 } = filters;
    
    // Calculate how many items we need
    const itemsNeeded = pageNumber * pageSize;
    
    // Get cached items for this filter combination
    const cacheKey = `${listName}_${JSON.stringify(filterParts)}`;
    const cache = this.getCache(listName);
    let allItems = cache.get(cacheKey) || [];
    
    // If we don't have enough items, fetch more
    if (allItems.length < itemsNeeded) {
      const newItems = await this.fetchAllItemsWithPagination(listName, filterParts);
      cache.set(cacheKey, newItems);
      allItems = newItems;
    }
    
    // Apply client-side pagination
    const startIndex = (pageNumber - 1) * pageSize;
    const endIndex = startIndex + pageSize;
    const pageItems = allItems.slice(startIndex, endIndex);
    
    return {
      items: pageItems,
      totalCount: allItems.length,
      hasMore: endIndex < allItems.length
    };
  }

  /**
   * Fetch all items using proper SharePoint pagination
   */
  private async fetchAllItemsWithPagination(listName: string, filterParts: string[]): Promise<any[]> {
    const allItems: any[] = [];
    let nextUrl: string | null = null;
    let isFirstRequest = true;
    
    do {
      try {
        let endpoint: string;
        
        if (isFirstRequest) {
          // Build the initial request URL
          endpoint = this.buildInitialEndpoint(listName, filterParts);
          isFirstRequest = false;
        } else {
          // Use the next page URL from previous response
          endpoint = nextUrl!;
        }

        console.log('Fetching from:', endpoint);

        const response: SPHttpClientResponse = await this.context.spHttpClient.get(
          endpoint,
          SPHttpClient.configurations.v1
        );

        if (!response.ok) {
          console.error(`Error fetching items: ${response.statusText}`);
          break;
        }

        const result = await response.json();
        
        if (result.value && result.value.length > 0) {
          const mappedItems = result.value.map((item: any) => this.mapItem(item, listName));
          allItems.push(...mappedItems);
        }
        
        // Get the next page URL from the response
        nextUrl = result['@odata.nextLink'] || null;
        
        // Safety check to prevent infinite loops
        if (allItems.length > 5000) {
          console.warn('Reached maximum item limit (5000) to prevent infinite loop');
          break;
        }
        
      } catch (error) {
        console.error('Error in pagination loop:', error);
        break;
      }
    } while (nextUrl);
    
    return allItems;
  }

  /**
   * Build the initial endpoint URL for a list
   */
  private buildInitialEndpoint(listName: string, filterParts: string[]): string {
    let siteEndpoint: string;
    let selectQuery: string;
    let orderQuery: string;
    let actualListName: string;
    console.log(this.siteUrl);
    switch (listName) {
      case 'UpcomingBirthdays':
        siteEndpoint = '';
        selectQuery = '$select=Id,Title,DMCCArticleDate,DMCCJobTitle,DMCCEmail';
        orderQuery = '$orderby=DMCCArticleDate desc';
        actualListName = 'UpcomingBirthdays';
        break;
      case 'UpcomingAnniversaries':
        siteEndpoint = '';
        selectQuery = '$select=Id,Title,DMCCArticleDate,DMCCJobTitle,DMCCEmail';
        orderQuery = '$orderby=DMCCArticleDate desc';
        actualListName = 'UpcomingAnniversaries';
        break;
      case 'Events':
        siteEndpoint = 'allevents';
        selectQuery = '$select=Id,Title,Location,EventDate,EndDate,DMCCContents,DMCCDepartment,DMCCShortDesc,BannerUrl';
        orderQuery = '$orderby=EventDate desc';
        actualListName = 'Events';
        break;
      case 'SpecialOffers':
        siteEndpoint = '';
        selectQuery = '$select=Id,Title,DMCCShopName,DMCCLocation,DMCCDiscountCode,DMCCShortDesc,DMCCContents,DMCCStartDate,DMCCEndDate,DMCCDepartment,OfferName,DMCCImage';
        orderQuery = '$orderby=DMCCStartDate desc';
        actualListName = 'SpecialOffers';
        break;
      case 'BayzatOffers':
        siteEndpoint = '';
        selectQuery = '$select=Id,Title,DMCCShopName,DMCCLocation,DMCCDiscountCode,DMCCShortDesc,DMCCContents,DMCCStartDate,DMCCEndDate,DMCCDepartment,OfferName,DMCCImage';
        orderQuery = '$orderby=DMCCStartDate desc';
        actualListName = 'SpecialOffers';
        break;
      case 'Announcements':
        siteEndpoint = '';
        selectQuery = '$select=Id,Title,DMCCShortDesc,DMCCContents,DMCCStartDate,DMCCEndDate,DMCCDepartment,DMCCImage';
        orderQuery = '$orderby=DMCCStartDate desc';
        actualListName = 'Announcements';
        break;
      default: // News
        siteEndpoint = 'allnews';
        selectQuery = '$select=Id,Title,DMCCContents,DMCCDepartment,DMCCShortDesc,DMCCStartDate,DMCCEndDate,DMCCImage';
        orderQuery = '$orderby=DMCCStartDate desc';
        actualListName = 'News';
        break;
    }
    
    const filterQuery = filterParts.length > 0 ? `$filter=${filterParts.join(' and ')}` : '';
    const topQuery = '$top=100'; // Increased page size for better performance
    
    const queryParts = [selectQuery, filterQuery, orderQuery, topQuery].filter(Boolean);
    
    if (siteEndpoint === '') {
      return `${this.context.pageContext.site.absoluteUrl}/_api/web/lists/getbytitle('${actualListName}')/items?${queryParts.join('&')}`;
    } else {
      return `${this.context.pageContext.site.absoluteUrl}/${siteEndpoint}/_api/web/lists/getbytitle('${actualListName}')/items?${queryParts.join('&')}`;
    }
  }

  /**
   * Get the appropriate cache for a list
   */
  private getCache(listName: string): Map<string, any[]> {
    switch (listName) {
      case 'UpcomingBirthdays': return this.birthdayCache;
      case 'UpcomingAnniversaries': return this.anniversaryCache;
      case 'Events': return this.eventCache;
      case 'SpecialOffers': return this.offersCache;
      case 'BayzatOffers': return this.bayzatCache;
      case 'Announcements': return this.annoCache;
      default: return this.newsCache;
    }
  }

  /**
   * Map SharePoint item to our interface based on list type
   */
  private mapItem(item: any, listName: string): any {
    switch (listName) {
      case 'UpcomingBirthdays': return this.mapBirthdayItem(item);
      case 'UpcomingAnniversaries': return this.mapAnniversaryItem(item);
      case 'Events': return this.mapEventItem(item);
      case 'SpecialOffers': return this.mapSpecialOfferItem(item);
      case 'BayzatOffers': return this.mapBayzatOfferItem(item);
      case 'Announcements': return this.mapAnnoItem(item);
      default: return this.mapNewsItem(item);
    }
  }

  /**
   * Handle client-side filtering for text search
   */
  private async searchWithClientSideFiltering(listName: string, filters: ISearchFilters, filterParts: string[]): Promise<ISearchResult<any>> {
    const { searchText = '', pageSize = 10, pageNumber = 1 } = filters;
    
    // Get all items that match the date/category filters
    const allItems = await this.fetchAllItemsWithPagination(listName, filterParts);
    
    // Apply client-side text filtering
    const filteredItems = this.applyClientSideTextFilter(allItems, searchText, listName);
    
    // Apply pagination to filtered results
    const startIndex = (pageNumber - 1) * pageSize;
    const endIndex = startIndex + pageSize;
    const pageItems = filteredItems.slice(startIndex, endIndex);
    
    return {
      items: pageItems,
      totalCount: filteredItems.length,
      hasMore: endIndex < filteredItems.length
    };
  }

  /**
   * Apply client-side text filtering
   */
  private applyClientSideTextFilter(items: any[], searchText: string, listName: string = ''): any[] {
    if (!searchText) return items;
    
    const searchTerms = searchText.toLowerCase().split(' ').filter(term => term.length > 0);
    
    return items.filter(item => {
      return searchTerms.every(term => {
        const title = (item.Title || '').toLowerCase();
        const contents = (item.Contents || '').toLowerCase();
        const shortDesc = (item.ShortDescription || '').toLowerCase();
        const department = (item.Department || '').toLowerCase();
        const location = (item.Location || '').toLowerCase();
        
        // Additional fields for offers
        const shopName = (item.ShopName || '').toLowerCase();
        const discountCode = (item.DiscountCode || '').toLowerCase();
        
        // Additional fields for birthdays
        const jobTitle = (item.DMCCJobTitle || '').toLowerCase();
        
        if (listName === 'SpecialOffers' || listName === 'BayzatOffers') {
          return title.includes(term) || 
                 contents.includes(term) || 
                 shortDesc.includes(term) || 
                 department.includes(term) ||
                 shopName.includes(term) ||
                 discountCode.includes(term);
        }
        
        if (listName === 'UpcomingBirthdays' || listName === 'UpcomingAnniversaries') {
          return title.includes(term) || jobTitle.includes(term);
        }
        
        return title.includes(term) || 
               contents.includes(term) || 
               shortDesc.includes(term) || 
               department.includes(term) ||
               location.includes(term);
      });
    });
  }

  /**
   * Clear cache
   */
  public clearCache(): void {
    this.birthdayCache.clear();
    this.anniversaryCache.clear();
    this.newsCache.clear();
    this.eventCache.clear();
    this.offersCache.clear();
    this.annoCache.clear();
    this.bayzatCache.clear();
  }

  // Keep all your existing mapping methods
  private mapNewsItem(item: any): any {
    let attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/default.jpg`;
    if (item.DMCCImage && item.DMCCImage !== null) {
      try {
        const pictureData = JSON.parse(item.DMCCImage);
        if(pictureData.serverRelativeUrl === undefined) {
          attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/allnews/Lists/News/Attachments/${item.Id}/${pictureData.fileName}`;
        } else {
          attachmentUrl = pictureData.serverRelativeUrl
        }
      } catch (e) {
        console.warn("Error parsing image data:", e);
      }
    }

    return {
      Id: item.Id,
      Title: item.Title || "",
      Contents: item.DMCCContents || "",
      Department: item.DMCCDepartment || "",
      ShortDescription: item.DMCCShortDesc || "",
      StartDate: new Date(item.DMCCStartDate),
      EndDate: new Date(item.DMCCEndDate),
      ImageUrl: attachmentUrl,
      _context: this.context.pageContext.site.absoluteUrl,
      ReadMoreUrl: `${this.context.pageContext.site.absoluteUrl}/allnews/SitePages/News-Details-Page.aspx?env=WebView&NewsID=${item.Id}`
    };
  }

  private mapAnnoItem(item: any): any {
    let attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/default.jpg`;
    if (item.DMCCImage && item.DMCCImage !== null) {
      try {
        const pictureData = JSON.parse(item.DMCCImage);
        if(pictureData.serverRelativeUrl === undefined) {
          attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/Lists/Announcements/Attachments/${item.Id}/${pictureData.fileName}`;
        } else {
          attachmentUrl = pictureData.serverRelativeUrl
        }
      } catch (e) {
        console.warn("Error parsing image data:", e);
      }
    }

    return {
      Id: item.Id,
      Title: item.Title || "",
      Contents: item.DMCCContents || "",
      Department: item.DMCCDepartment || "",
      ShortDescription: item.DMCCShortDesc || "",
      StartDate: new Date(item.DMCCStartDate),
      EndDate: new Date(item.DMCCEndDate),
      ImageUrl: attachmentUrl,
      _context: this.context.pageContext.site.absoluteUrl,
      ReadMoreUrl: `${this.context.pageContext.site.absoluteUrl}/SitePages/Announcement-Detail-Page.aspx?env=WebView&AnnouncementID=${item.Id}`
    };
  }

  private mapEventItem(item: any): any {
    return {
      Id: item.Id,
      Title: item.Title || "",
      Location: item.Location || "",
      EventDate: new Date(item.EventDate),
      EndDate: new Date(item.EndDate),
      Contents: item.DMCCContents || "",
      Department: item.DMCCDepartment || "",
      ShortDescription: item.DMCCShortDesc || "",
      _context: this.context.pageContext.site.absoluteUrl,
      ImageUrl: item.BannerUrl?.Url || `${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/default.jpg`,
      ReadMoreUrl: `${this.context.pageContext.site.absoluteUrl}/allevents/SitePages/Upcoming-Event-Details.aspx?env=WebView&UpcomingEventsID=${item.Id}`
    };
  }

  private mapSpecialOfferItem(item: any): any {
    let attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/default.jpg`;
    if (item.DMCCImage && item.DMCCImage !== null) {
      try {
        const pictureData = JSON.parse(item.DMCCImage);
        if(pictureData.serverRelativeUrl === undefined) {
          attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/Lists/SpecialOffers/Attachments/${item.Id}/${pictureData.fileName}`;
        } else {
          attachmentUrl = pictureData.serverRelativeUrl
        }
      } catch (e) {
        console.warn("Error parsing image data:", e);
      }
    }
    return {
      Id: item.Id,
      Title: item.Title || "",
      ShopName: item.DMCCShopName || "",
      Location: item.DMCCLocation || "",
      DiscountCode: item.DMCCDiscountCode || "",
      Contents: item.DMCCContents || "",
      Department: item.DMCCDepartment || "",
      ShortDescription: item.DMCCShortDesc || "",
      StartDate: new Date(item.DMCCStartDate),
      EndDate: new Date(item.DMCCEndDate),
      ImageUrl: attachmentUrl,
      _context: this.context.pageContext.site.absoluteUrl,
      ReadMoreUrl: `${this.context.pageContext.site.absoluteUrl}/SitePages/Special-Offers-details.aspx?env=WebView&SpecialOfferID=${item.Id}`
    };
  }

  private mapBayzatOfferItem(item: any): any {
    let attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/SiteAssets/images/default.jpg`;
    if (item.DMCCImage && item.DMCCImage !== null) {
      try {
        const pictureData = JSON.parse(item.DMCCImage);
        if(pictureData.serverRelativeUrl === undefined) {
          attachmentUrl = `${this.context.pageContext.site.absoluteUrl}/Lists/SpecialOffers/Attachments/${item.Id}/${pictureData.fileName}`;
        } else {
          attachmentUrl = pictureData.serverRelativeUrl
        }
      } catch (e) {
        console.warn("Error parsing image data:", e);
      }
    }
    return {
      Id: item.Id,
      Title: item.Title || "",
      ShopName: item.DMCCShopName || "",
      Location: item.DMCCLocation || "",
      DiscountCode: item.DMCCDiscountCode || "",
      Contents: item.DMCCContents || "",
      Department: item.DMCCDepartment || "",
      ShortDescription: item.DMCCShortDesc || "",
      StartDate: new Date(item.DMCCStartDate),
      EndDate: new Date(item.DMCCEndDate),
      ImageUrl: attachmentUrl,
      _context: this.context.pageContext.site.absoluteUrl,
      ReadMoreUrl: `${this.context.pageContext.site.absoluteUrl}/SitePages/Special-Offers-details.aspx?env=Embedded&SpecialOfferID=${item.Id}`,
      OfferType: 'Bayzat'
    };
  }

  private mapBirthdayItem(item: any): any {
    let DMCCImage = `${this.context.pageContext.site.absoluteUrl}/_layouts/15/userphoto.aspx?size=M&accountname=${item.DMCCEmail}`;

    return {
      Id: item.Id,
      Title: item.Title || "",
      DMCCJobTitle: item.DMCCJobTitle || "",
      DMCCArticleDate: new Date(item.DMCCArticleDate),
      ImageUrl: DMCCImage,
      ReadMoreUrl: `#`,
      _context: this.context.pageContext.site.absoluteUrl,
      Email: item.DMCCEmail
    };
  }

  private mapAnniversaryItem(item: any): any {
    let DMCCImage = `${this.context.pageContext.site.absoluteUrl}/_layouts/15/userphoto.aspx?size=M&accountname=${item.DMCCEmail}`;

    return {
      Id: item.Id,
      Title: item.Title || "",
      DMCCJobTitle: item.DMCCJobTitle || "",
      DMCCArticleDate: new Date(item.DMCCArticleDate),
      ImageUrl: DMCCImage,
      ReadMoreUrl: `#`,
      _context: this.context.pageContext.site.absoluteUrl,
      Email: item.DMCCEmail
    };
  }
}