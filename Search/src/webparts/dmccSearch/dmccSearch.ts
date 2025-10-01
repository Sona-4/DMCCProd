import { WebPartContext } from "@microsoft/sp-webpart-base";
import SharePointDataService, { ISearchFilters } from "./SharePointDataService";

export default class SearchController {
  private static instance: SearchController;
  private dataService: SharePointDataService;
  private searchTimeout: number | null = null;
  private readonly SEARCH_DELAY = 300; // ms
  
  // Current state
  private currentFilters: ISearchFilters = {
    pageSize: 6,
    pageNumber: 1
  };
  
  private newsData: any[] = [];
  private eventsData: any[] = [];
  private specialOffersData: any[] = [];
  private announcementData: any[] = [];
  private newsHasMore = false;
  private eventsHasMore = false;
  private specialOffersHasMore = false;
  private announcementHasMore = false;
  private isLoading = false;
  private bayzatOffersData: any[] = [];
  private bayzatOffersHasMore = false;
  private birthdayData: any[] = [];
  private birthdayHasMore = false;
  private anniversaryData: any[] = [];
  private anniversaryHasMore = false;
  
  // Track current page numbers for load more functionality
  private newsCurrentPage = 1;
  private eventsCurrentPage = 1;
  private specialOffersCurrentPage = 1;
  private announcementsCurrentPage = 1;
  private bayzatOffersCurrentPage = 1;
  private birthdayCurrentPage = 1;
  private anniversaryCurrentPage = 1;
  
  public _FirstSite = "/sites/DMCC-Intranet-Prod"; 
  // private siteUrl: string;
  

  private constructor(context: WebPartContext) {
    this.dataService = new SharePointDataService(context, `/sites/DMCC-Intranet-Prod`);
    this.handleUrlParameters();
  }

  public static getInstance(context: WebPartContext): SearchController {
    if (!SearchController.instance) {
      SearchController.instance = new SearchController(context);
    }
    return SearchController.instance;
  }

  /**
   * Initialize the search functionality
   */
  public async init(): Promise<void> {
    this.setupEventListeners();
    await this.performSearch(true); // Initial load
  }

  /**
   * Accept keyword from URL
   */
  private handleUrlParameters(): void {
    const urlParams = new URLSearchParams(window.location.search);
    const searchKey = urlParams.get('searchKey');
    
    if (searchKey) {
      // Set the search text from URL
      this.currentFilters.searchText = searchKey;
      
      // Update the search input if it exists
      const searchInput = document.getElementById('searchInput') as HTMLInputElement;
      if (searchInput) {
        searchInput.value = searchKey;
      }
    }
  }

  /**
   * Set up event listeners with debouncing
   */
  private setupEventListeners(): void {
    // Search input with debouncing
    const searchInput = document.getElementById('searchInput') as HTMLInputElement;
    if (searchInput) {
      searchInput.addEventListener('input', (e) => {
        this.debouncedSearch((e.target as HTMLInputElement).value);
      });
    }

    // Category filter
    const categorySelect = document.getElementById('widget-category-list') as HTMLSelectElement;
    if (categorySelect) {
      categorySelect.addEventListener('change', (e) => {
        this.currentFilters.category = (e.target as HTMLSelectElement).value;
        this.performSearch(true);
      });
    }

    // Month filter
    const monthSelect = document.getElementById('month-dropdown') as HTMLSelectElement;
    if (monthSelect) {
      monthSelect.addEventListener('change', (e) => {
        this.currentFilters.month = (e.target as HTMLSelectElement).value;
        this.performSearch(true);
      });
    }

    // Year filter
    const yearSelect = document.getElementById('year-dropdown') as HTMLSelectElement;
    if (yearSelect) {
      yearSelect.addEventListener('change', (e) => {
        this.currentFilters.year = (e.target as HTMLSelectElement).value;
        this.performSearch(true);
      });
    }

    // Load more buttons
    const newsLoadMore = document.getElementById('news-load-more-btn');
    if (newsLoadMore) {
      newsLoadMore.addEventListener('click', () => this.loadMoreNews());
    }

    const eventsLoadMore = document.getElementById('events-load-more-btn');
    if (eventsLoadMore) {
      eventsLoadMore.addEventListener('click', () => this.loadMoreEvents());
    }

    const offersLoadMore = document.getElementById('offer-load-more-btn');
    if (offersLoadMore) {
      offersLoadMore.addEventListener('click', () => this.loadMoreSpecialOffers());
    }

    const annoLoadMore = document.getElementById('anno-load-more-btn');
    if (annoLoadMore) {
      annoLoadMore.addEventListener('click', () => this.loadMoreAnno());
    }

    const bayzatOffersLoadMore = document.getElementById('bayzat-offers-load-more-btn');
    if (bayzatOffersLoadMore) {
      bayzatOffersLoadMore.addEventListener('click', () => this.loadMoreBayzatOffers());
    }

    const birthdayLoadMore = document.getElementById('birthday-load-more-btn');
    if (birthdayLoadMore) {
      birthdayLoadMore.addEventListener('click', () => this.loadMoreBirthday());
    }

    const anniversaryLoadMore = document.getElementById('anniversary-load-more-btn');
    if (anniversaryLoadMore) {
      anniversaryLoadMore.addEventListener('click', () => this.loadMoreAnniversary());
    }
  }

  /**
   * Debounced search for text input
   */
  private debouncedSearch(searchText: string): void {
    if (this.searchTimeout) {
      clearTimeout(this.searchTimeout);
    }

    this.searchTimeout = window.setTimeout(() => {
      this.currentFilters.searchText = searchText;
      this.performSearch(true);
    }, this.SEARCH_DELAY);
  }

  /**
   * Perform search with current filters
   */
  private async performSearch(resetPage: boolean = false): Promise<void> {
    if (this.isLoading) return;

    this.isLoading = true;
    this.showLoadingState();

    try {
      if (resetPage) {
        this.birthdayCurrentPage = 1;
        this.anniversaryCurrentPage = 1;
        this.currentFilters.pageNumber = 1;
        this.newsCurrentPage = 1;
        this.eventsCurrentPage = 1;
        this.specialOffersCurrentPage = 1;
        this.announcementsCurrentPage = 1;
        this.birthdayData = [];
        this.anniversaryData = [];
        this.newsData = [];
        this.eventsData = [];
        this.specialOffersData = [];
        this.bayzatOffersData = [];
        this.announcementData = [];
      }

      const category = this.currentFilters.category || 'all';

      // Load birthdays if category is 'all' or 'birthdays'
      if (category === 'all' || category === 'birthdays') {
        const birthdayResult = await this.dataService.searchBirthdayItems({
          ...this.currentFilters,
          category: 'birthdays',
          pageNumber: this.birthdayCurrentPage
        });
        
        if (resetPage) {
          this.birthdayData = birthdayResult.items;
        } else {
          this.birthdayData = [...this.birthdayData, ...birthdayResult.items];
        }
        this.birthdayHasMore = birthdayResult.hasMore;
        this.renderBirthdayItems();
      }

      // Load anniversary if category is 'all' or 'anniversary'
      if (category === 'all' || category === 'anniversary') {
        const anniversaryResult = await this.dataService.searchAnniversaryItems({
          ...this.currentFilters,
          category: 'anniversary',
          pageNumber: this.anniversaryCurrentPage
        });
        
        if (resetPage) {
          this.anniversaryData = anniversaryResult.items;
        } else {
          this.anniversaryData = [...this.anniversaryData, ...anniversaryResult.items];
        }
        this.anniversaryHasMore = anniversaryResult.hasMore;
        this.renderAnniversaryItems();
      }
      
      // Load news if category is 'all' or 'news'
      if (category === 'all' || category === 'news') {
        const newsResult = await this.dataService.searchNewsItems({
          ...this.currentFilters,
          category: 'news',
          pageNumber: this.newsCurrentPage
        });
        
        if (resetPage) {
          this.newsData = newsResult.items;
        } else {
          this.newsData = [...this.newsData, ...newsResult.items];
        }
        this.newsHasMore = newsResult.hasMore;
        this.renderNewsItems();
      }

      // Load events if category is 'all' or 'events'
      if (category === 'all' || category === 'events') {
        const eventsResult = await this.dataService.searchEventItems({
          ...this.currentFilters,
          category: 'events',
          pageNumber: this.eventsCurrentPage
        });
        
        if (resetPage) {
          this.eventsData = eventsResult.items;
        } else {
          this.eventsData = [...this.eventsData, ...eventsResult.items];
        }
        this.eventsHasMore = eventsResult.hasMore;
        this.renderEventItems();
      }

      // Load special offers if category is 'all' or 'special-offers'
      if (category === 'all' || category === 'special-offers') {
        const specialOffersResult = await this.dataService.searchSpecialOffers({
          ...this.currentFilters,
          category: 'special-offers',
          pageNumber: this.specialOffersCurrentPage
        });
        
        if (resetPage) {
          this.specialOffersData = specialOffersResult.items;
        } else {
          this.specialOffersData = [...this.specialOffersData, ...specialOffersResult.items];
        }
        this.specialOffersHasMore = specialOffersResult.hasMore;
        this.renderSpecialOfferItems();
      }

      // Load Bayzat offers if category is 'all' or 'bayzat-offers'
      if (category === 'all' || category === 'bayzat-offers') {
        const bayzatOffersResult = await this.dataService.searchBayzatOffers({
            ...this.currentFilters,
            category: 'bayzat-offers',
            pageNumber: this.bayzatOffersCurrentPage
        });
        
        if (resetPage) {
            this.bayzatOffersData = bayzatOffersResult.items;
        } else {
            this.bayzatOffersData = [...this.bayzatOffersData, ...bayzatOffersResult.items];
        }
        this.bayzatOffersHasMore = bayzatOffersResult.hasMore;
        this.renderBayzatOfferItems();
      }

      // Load announcements if category is 'all' or 'announcements'
      if (category === 'all' || category === 'announcements') {
        const annoResult = await this.dataService.searchAnnoItems({
          ...this.currentFilters,
          category: 'announcements',
          pageNumber: this.announcementsCurrentPage
        });
        
        if (resetPage) {
          this.announcementData = annoResult.items;
        } else {
          this.announcementData = [...this.announcementData, ...annoResult.items];
        }
        this.announcementHasMore = annoResult.hasMore;
        this.renderAnnouncementItems();
      }

      

      // Handle visibility based on category
      this.updateSectionVisibility();

    } catch (error) {
      console.error('Search error:', error);
      this.showErrorState();
    } finally {
      this.isLoading = false;
      this.hideLoadingState();
    }
  }

  /**
   * Load more news items
   */
  private async loadMoreNews(): Promise<void> {
    if (this.isLoading || !this.newsHasMore) return;

    try {
      this.isLoading = true;
      this.newsCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchNewsItems({
        ...this.currentFilters,
        category: 'news',
        pageNumber: this.newsCurrentPage
      });

      this.newsData = [...this.newsData, ...result.items];
      this.newsHasMore = result.hasMore;
      this.renderNewsItems();
      
      console.log(`Loaded page ${this.newsCurrentPage} for news, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more news:', error);
      this.newsCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

  /**
   * Load more event items
   */
  private async loadMoreEvents(): Promise<void> {
    if (this.isLoading || !this.eventsHasMore) return;

    try {
      this.isLoading = true;
      this.eventsCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchEventItems({
        ...this.currentFilters,
        category: 'events',
        pageNumber: this.eventsCurrentPage
      });

      this.eventsData = [...this.eventsData, ...result.items];
      this.eventsHasMore = result.hasMore;
      this.renderEventItems();
      
      console.log(`Loaded page ${this.eventsCurrentPage} for events, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more events:', error);
      this.eventsCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

  /**
   * Load more special offer items
   */
  private async loadMoreSpecialOffers(): Promise<void> {
    if (this.isLoading || !this.specialOffersHasMore) return;

    try {
      this.isLoading = true;
      this.specialOffersCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchSpecialOffers({
        ...this.currentFilters,
        category: 'special-offers',
        pageNumber: this.specialOffersCurrentPage
      });

      this.specialOffersData = [...this.specialOffersData, ...result.items];
      this.specialOffersHasMore = result.hasMore;
      this.renderSpecialOfferItems();
      
      console.log(`Loaded page ${this.specialOffersCurrentPage} for special offers, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more special offers:', error);
      this.specialOffersCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

    /**
   * Load more bayzat offer items
   */
  private async loadMoreBayzatOffers(): Promise<void> {
    if (this.isLoading || !this.bayzatOffersHasMore) return;

    try {
        this.isLoading = true;
        this.bayzatOffersCurrentPage++;
        
        const result = await this.dataService.searchBayzatOffers({
            ...this.currentFilters,
            category: 'bayzat-offers',
            pageNumber: this.bayzatOffersCurrentPage
        });

        this.bayzatOffersData = [...this.bayzatOffersData, ...result.items];
        this.bayzatOffersHasMore = result.hasMore;
        this.renderBayzatOfferItems();
        
        console.log(`Loaded page ${this.bayzatOffersCurrentPage} for Bayzat offers, hasMore: ${result.hasMore}`);
    } catch (error) {
        console.error('Error loading more Bayzat offers:', error);
        this.bayzatOffersCurrentPage--;
    } finally {
        this.isLoading = false;
    }
  }

  /**
   * Load more announcement items
   */
  private async loadMoreAnno(): Promise<void> {
    if (this.isLoading || !this.announcementHasMore) return;

    try {
      this.isLoading = true;
      this.announcementsCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchAnnoItems({
        ...this.currentFilters,
        category: 'announcements',
        pageNumber: this.announcementsCurrentPage
      });

      this.announcementData = [...this.announcementData, ...result.items];
      this.announcementHasMore = result.hasMore;
      this.renderAnnouncementItems();
      
      console.log(`Loaded page ${this.announcementsCurrentPage} for Announcement, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more Announcement:', error);
      this.newsCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

  /**
   * Load more birthday items
   */
  private async loadMoreBirthday(): Promise<void> {
    if (this.isLoading || !this.birthdayHasMore) return;

    try {
      this.isLoading = true;
      this.birthdayCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchBirthdayItems({
        ...this.currentFilters,
        category: 'birthdays',
        pageNumber: this.birthdayCurrentPage
      });

      this.birthdayData = [...this.birthdayData, ...result.items];
      this.birthdayHasMore = result.hasMore;
      this.renderBirthdayItems();
      
      console.log(`Loaded page ${this.birthdayCurrentPage} for Announcement, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more Announcement:', error);
      this.birthdayCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

  /**
   * Load more birthday items
   */
  private async loadMoreAnniversary(): Promise<void> {
    if (this.isLoading || !this.anniversaryHasMore) return;

    try {
      this.isLoading = true;
      this.anniversaryCurrentPage++; // Increment page counter
      
      const result = await this.dataService.searchAnniversaryItems({
        ...this.currentFilters,
        category: 'anniversary',
        pageNumber: this.anniversaryCurrentPage
      });

      this.anniversaryData = [...this.anniversaryData, ...result.items];
      this.anniversaryHasMore = result.hasMore;
      this.renderAnniversaryItems();
      
      console.log(`Loaded page ${this.anniversaryCurrentPage} for Announcement, hasMore: ${result.hasMore}`);
    } catch (error) {
      console.error('Error loading more Announcement:', error);
      this.anniversaryCurrentPage--; // Revert page counter on error
    } finally {
      this.isLoading = false;
    }
  }

  /**
   * Render news items
   */
  private renderNewsItems(): void {
    const container = document.getElementById('NewsResults');
    const loadMoreBtn = document.getElementById('news-load-more-btn');
    
    if (!container) return;

    if (this.newsData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('news');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.newsData.map(item => this.createNewsItemHtml(item)).join('');
    }
    
    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.newsHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render news items
   */
  private renderAnnouncementItems(): void {
    const container = document.getElementById('AnnoResults');
    const loadMoreBtn = document.getElementById('anno-load-more-btn');
    
    if (!container) return;

    if (this.announcementData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('announcements');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.announcementData.map(item => this.createAnnoItemHtml(item)).join('');
    }
    
    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.announcementHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render event items
   */
  private renderEventItems(): void {
    const container = document.getElementById('EventsResults');
    const loadMoreBtn = document.getElementById('events-load-more-btn');
    
    if (!container) return;

    if (this.eventsData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('events');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.eventsData.map(item => this.createEventItemHtml(item)).join('');
    }
    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.eventsHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render special offer items
   */
  private renderSpecialOfferItems(): void {
    const container = document.getElementById('offerResults');
    const loadMoreBtn = document.getElementById('offer-load-more-btn');
    
    if (!container) return;

    if (this.specialOffersData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('special-offers');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.specialOffersData.map(item => this.createSpecialOfferItemHtml(item)).join('');
    }

    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.specialOffersHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render bayzat offer items
   */
  private renderBayzatOfferItems(): void {
    const container = document.getElementById('bayzat-offers-results');
    const loadMoreBtn = document.getElementById('bayzat-offers-load-more-btn');
    
    if (!container) return;

    if (this.bayzatOffersData.length === 0) {
        container.innerHTML = this.getNoResultsHtml('bayzat-offers');
        if (loadMoreBtn) loadMoreBtn.style.display = 'none';
        return;
    }

    if(container) {
    container.innerHTML = this.bayzatOffersData.map(item => this.createSpecialOfferItemHtml(item)).join('');
    }

    if (loadMoreBtn) {
        loadMoreBtn.style.display = this.bayzatOffersHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render birthday items
   */
  private renderBirthdayItems(): void {
    const container = document.getElementById('birthdayResults');
    const loadMoreBtn = document.getElementById('birthday-load-more-btn');
    
    if (!container) return;

    if (this.birthdayData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('birthday');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.birthdayData.map(item => this.createBirthdayItemHtml(item)).join('');
    }
    
    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.birthdayHasMore ? 'block' : 'none';
    }
  }

  /**
   * Render anniversary items
   */
  private renderAnniversaryItems(): void {
    const container = document.getElementById('anniversaryResults');
    const loadMoreBtn = document.getElementById('anniversary-load-more-btn');
    
    if (!container) return;

    if (this.anniversaryData.length === 0) {
      container.innerHTML = this.getNoResultsHtml('anniversary');
      if (loadMoreBtn) loadMoreBtn.style.display = 'none';
      return;
    }

    // Render items
    if(container) {
    container.innerHTML = this.anniversaryData.map(item => this.createAnniversaryItemHtml(item)).join('');
    }
    
    // Show/hide load more button
    if (loadMoreBtn) {
      loadMoreBtn.style.display = this.anniversaryHasMore ? 'block' : 'none';
    }
  }


  /**
   * Update section visibility based on category filter
   */
  private updateSectionVisibility(): void {
    
    const category = this.currentFilters.category || 'all';
    const newsSection = document.querySelector('[data-tab="news"]')?.closest('.widget-tab-wrapper');
    const eventsSection = document.querySelector('[data-tab="events"]')?.closest('.widget-tab-wrapper');
    const offersSection = document.querySelector('[data-tab="special-offers"]')?.closest('.widget-tab-wrapper');
    const annoSection = document.querySelector('[data-tab="announcements"]')?.closest('.widget-tab-wrapper');
    const bayzatOffersSection = document.querySelector('[data-tab="bayzat-offers"]')?.closest('.widget-tab-wrapper');
    const birthdaysSection = document.querySelector('[data-tab="birthdays"]')?.closest('.widget-tab-wrapper');
    const anniversarySection = document.querySelector('[data-tab="anniversary"]')?.closest('.widget-tab-wrapper');
    
    if (category === 'all') {
      newsSection?.classList.remove('d-none');
      eventsSection?.classList.remove('d-none');
      offersSection?.classList.remove('d-none');
      annoSection?.classList.remove('d-none');
      bayzatOffersSection?.classList.remove('d-none');
      birthdaysSection?.classList.remove('d-none');
    } else if (category === 'news') {
      newsSection?.classList.remove('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
    } else if (category === 'anniversary') {
      anniversarySection?.classList.remove('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
      newsSection?.classList.add('d-none');
    } else if (category === 'events') {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.remove('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
    } else if (category === 'special-offers') {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.remove('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
    } else if (category === 'announcements') {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.remove('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
    } else if (category === 'bayzat-offers') {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.remove('d-none');
      birthdaysSection?.classList.add('d-none');
    } else if (category === 'birthdays') {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      if(birthdaysSection) {
        birthdaysSection.classList.remove('d-none');
      }
    }  else {
      newsSection?.classList.add('d-none');
      eventsSection?.classList.add('d-none');
      offersSection?.classList.add('d-none');
      annoSection?.classList.add('d-none');
      bayzatOffersSection?.classList.add('d-none');
      birthdaysSection?.classList.add('d-none');
    }
  }

  /**
   * Show loading state
   */
  private showLoadingState(): void {
    const newsContainer = document.getElementById('NewsResults');
    const eventsContainer = document.getElementById('EventsResults');
    const offersContainer = document.getElementById('offerResults');
    const annoContainer = document.getElementById('annoResults');
    const bayzatOfferContainer = document.getElementById('bayzat-offers-results');
    const birthdayContainer = document.getElementById('birthdayResults');
    const anniversaryContainer = document.getElementById('anniversaryResults');

    if (this.birthdayData.length === 0 && birthdayContainer) {
      birthdayContainer.innerHTML = '<div class="col-12 text-center p-4">Loading Birthdays...</div>';
    }

    if (this.anniversaryData.length === 0 && anniversaryContainer) {
      anniversaryContainer.innerHTML = '<div class="col-12 text-center p-4">Loading Anniversaries...</div>';
    }

    if (this.newsData.length === 0 && newsContainer) {
      newsContainer.innerHTML = '<div class="col-12 text-center p-4">Loading news...</div>';
    }
    
    if (this.eventsData.length === 0 && eventsContainer) {
      eventsContainer.innerHTML = '<div class="col-12 text-center p-4">Loading events...</div>';
    }

    if (this.specialOffersData.length === 0 && offersContainer) {
      offersContainer.innerHTML = '<div class="col-12 text-center p-4">Loading special offers...</div>';
    }

    if (this.announcementData.length === 0 && annoContainer) {
      annoContainer.innerHTML = '<div class="col-12 text-center p-4">Loading announcements...</div>';
    }

    if (this.bayzatOffersData.length === 0 && bayzatOfferContainer) {
      bayzatOfferContainer.innerHTML = '<div class="col-12 text-center p-4">Loading Bayzat Offers...</div>';
    }
  }

  /**
   * Hide loading state
   */
  private hideLoadingState(): void {
    // Loading state is replaced by actual content or no results message
  }

  /**
   * Show error state
   */
  private showErrorState(): void {
    const newsContainer = document.getElementById('NewsResults');
    const eventsContainer = document.getElementById('EventsResults');
    const offersContainer = document.getElementById('offerResults');
    const annoContainer = document.getElementById('annoResults');
    const bayzatOfferContainer = document.getElementById('bayzat-offers-results');
    const birthdayContainer = document.getElementById('birthdayResults');
    const anniversaryContainer = document.getElementById('anniversaryResults');
    
    if (bayzatOfferContainer) {
      bayzatOfferContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading Bayzat Offers. Please try again.</div>';
    }

    if (birthdayContainer) {
      birthdayContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading birthdays. Please try again.</div>';
    }

    if (anniversaryContainer) {
      anniversaryContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading anniversaries. Please try again.</div>';
    }

    if (newsContainer) {
      newsContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading news. Please try again.</div>';
    }
    
    if (eventsContainer) {
      eventsContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading events. Please try again.</div>';
    }

    if (offersContainer) {
      offersContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading special offers. Please try again.</div>';
    }

    if (annoContainer) {
      annoContainer.innerHTML = '<div class="col-12 text-center p-4 text-danger">Error loading announcements. Please try again.</div>';
    }
  }

  /**
   * Get no results HTML
   */
  private getNoResultsHtml(type: 'news' | 'events' | 'special-offers' | 'announcements' | 'bayzat-offers' | 'birthday' | 'anniversary'): string {
    
    let message = 'No results found';
    switch (type) {
      case 'news':
        message = 'No news found';
        break;
      case 'events':
        message = 'No events found';
        break;
      case 'special-offers':
        message = 'No special offers found';
        break;
      case 'announcements':
        message = 'No announcements found';
        break;
      case 'bayzat-offers':
        message = 'No bayzat offers found';
        break;
      case 'birthday':
        message = 'No birthday found';
        break;
      case 'anniversary':
        message = 'No anniversary found';
        break;
    }
    
    return `
      <div class="col-12 px-4 special-offers">
        <div class="w-100 d-flex align-items-center py-4 gp-border-primary"> 
          <div class="ms-3 overflow-hidden">
            <p class="m-0 font-size-22 font-MyriadProSemibold lh-base text-truncate">
              ${message}
            </p> 
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for news item (simplified - use your existing template)
   */
  private createNewsItemHtml(item: any): string {
    // Use your existing newsSingleElementHtml template
    // This is a simplified version - replace with your actual template logic
    const date = new Date(item.StartDate);
    const day = date.getDate() < 10 ? '0' + date.getDate() : date.getDate().toString();
    const monthNames = ["Jan", "Febr", "March", "April", "May", "June",
                       "July", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const month = monthNames[date.getMonth()];
    const year = date.getFullYear();

    return `
      <div class="col-md-4 float-start">
        <div class="w-100 h-100 float-start d-flex flex-column gap-3 pb-2 justify-content-between border">
          <div class="w-100 d-flex flex-column">
            <div class="w-100 float-start position-relative">
              <div class="date-box-news position-absolute text-white top-0 start-0 d-flex flex-column align-items-center justify-content-center">
                <p class="m-0 p-0 font-MyriadProBold">${day}</p>
                <span class="text-sm font-MyriadProSemibold">${month} ${year}</span>
              </div>
              <img class="w-100 max-h-260 object-cover-center news-img-list" src="${item.ImageUrl}" />
            </div>
            <div class="w-100 float-start p-3">
              <a class="dmcc-text-dark font-MyriadProBold font-size-22 float-start m-0 lh-sm text-decoration-none">
                ${item.ShortDescription.length > 100 ? item.ShortDescription.substring(0, 100) + "..." : item.ShortDescription}
              </a>
            </div>
          </div>
          <div class="w-100 d-flex flex-wrap gap-2 flex-shrink-0 justify-content-between align-items-center px-3">
            <div class="d-flex float-start align-items-center">
              <a href="${item.ReadMoreUrl || '#'}" class="d-flex align-items-center gap-1 text-base dmcc-text-dark pt-1 cursor-pointer text-decoration-none">
                Read More
                <img class="mw-px-18" src="${item._context}/SiteAssets/images/icons/arrow-right-line.png" />
              </a>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for anno item (simplified - use your existing template)
   */
  private createAnnoItemHtml(item: any): string {
    // Use your existing newsSingleElementHtml template
    // This is a simplified version - replace with your actual template logic
    const date = new Date(item.StartDate);
    const day = date.getDate() < 10 ? '0' + date.getDate() : date.getDate().toString();
    const monthNames = ["Jan", "Febr", "March", "April", "May", "June",
                       "July", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const month = monthNames[date.getMonth()];
    const year = date.getFullYear();

    return `
      <div class="col-md-4 float-start">
        <div class="w-100 h-100 float-start d-flex flex-column gap-3 pb-2 justify-content-between border">
          <div class="w-100 d-flex flex-column">
            <div class="w-100 float-start position-relative">
              <div class="date-box-news position-absolute text-white top-0 start-0 d-flex flex-column align-items-center justify-content-center">
                <p class="m-0 p-0 font-MyriadProBold">${day}</p>
                <span class="text-sm font-MyriadProSemibold">${month} ${year}</span>
              </div>
              <img class="w-100 max-h-260 object-cover-center news-img-list" src="${item.ImageUrl}" />
            </div>
            <div class="w-100 float-start p-3">
              <a class="dmcc-text-dark font-MyriadProSemibold font-size-22 float-start m-0 lh-sm text-decoration-none">
                ${item.ShortDescription.length > 100 ? item.ShortDescription.substring(0, 100) + "..." : item.ShortDescription}
              </a>
            </div>
          </div>
          <div class="w-100 d-flex flex-wrap gap-2 flex-shrink-0 justify-content-between align-items-center px-3">
            <div class="d-flex float-start align-items-center">
              <a href="${item.ReadMoreUrl || '#'}" class="d-flex align-items-center gap-1 text-base dmcc-text-dark pt-1 cursor-pointer text-decoration-none">
                Read More
                <img class="mw-px-18" src="${item._context}/SiteAssets/images/icons/arrow-right-line.png" />
              </a>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for event item (simplified - use your existing template)
   */
  private createEventItemHtml(item: any): string {
    // Use your existing eventSingleElementHtml template
    // This is a simplified version - replace with your actual template logic
    const eventDate = new Date(item.EventDate);
    const endDate = new Date(item.EndDate);
    
    const day = eventDate.getDate() < 10 ? '0' + eventDate.getDate() : eventDate.getDate().toString();
    const monthNames = ["Jan", "Febr", "March", "April", "May", "June",
                       "July", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const month = monthNames[eventDate.getMonth()];
    const year = eventDate.getFullYear();
    
    const eventDateStr = `${eventDate.getDate()}/${eventDate.getMonth() + 1}/${eventDate.getFullYear()}`;
    const endDateStr = `${endDate.getDate()}/${endDate.getMonth() + 1}/${endDate.getFullYear()}`;

    return `
      <div class="col-md-4 float-start">
        <div class="w-100 h-100 float-start d-flex flex-column gap-3 pb-2 justify-content-between border">
          <div class="w-100 d-flex flex-column">
            <div class="w-100 float-start position-relative">
              <div class="date-box-news position-absolute text-white top-0 start-0 d-flex flex-column align-items-center justify-content-center">
                <p class="m-0 p-0 font-MyriadProBold">${day}</p>
                <span class="text-sm font-MyriadProSemibold">${month} ${year}</span>
              </div>
              <img class="w-100 max-h-260 object-cover-center event-img-list" src="${item.ImageUrl}" />
            </div>
            <div class="w-100 float-start p-3">
              <a class="dmcc-text-dark font-MyriadProSemibold font-size-22 float-start m-0 lh-sm text-decoration-none">
                ${item.Title}
              </a>
              <div class="w-100 float-start mt-2">
                <p class="m-0 text-sm">
                  <i class="fas fa-map-marker-alt me-1"></i>${item.Location || ''}
                </p>
                <p class="m-0 text-sm mt-1">
                  <i class="fas fa-calendar me-1"></i>${eventDateStr} - ${endDateStr}
                </p>
              </div>
            </div>
          </div>
          <div class="w-100 d-flex flex-wrap gap-2 flex-shrink-0 justify-content-between align-items-center px-3">
            <div class="d-flex float-start align-items-center">
              <a href="${item.ReadMoreUrl || '#'}" class="d-flex align-items-center gap-1 text-base dmcc-text-dark pt-1 cursor-pointer text-decoration-none">
                Read More
                <img class="mw-px-18" src="${item._context}/SiteAssets/images/icons/arrow-right-line.png" />
              </a>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for special offer item using your provided template
   */
  private createSpecialOfferItemHtml(item: any): string {
    const date = new Date(item.StartDate);
    const day = date.getDate() < 10 ? '0' + date.getDate() : date.getDate().toString();
    const monthNames = ["Jan", "Febr", "March", "April", "May", "June",
                       "July", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const month = monthNames[date.getMonth()];
    const year = date.getFullYear();

    return `
      <div class="col-md-4 float-start">
        <div class="w-100 h-100 float-start d-flex flex-column align-items-start border">
          <div class="w-100 float-start position-relative">
            <div class="date-box-news position-absolute text-white top-0 start-0 d-flex flex-column align-items-center justify-content-center">
              <p class="m-0 p-0 font-MyriadProBold">${day}</p>
              <span class="text-sm font-MyriadProSemibold">${month} ${year}</span>
            </div>
            <img class="w-100 max-h-260 object-cover-center news-img-list" src="${item.ImageUrl}" />
          </div>
          <div class="w-100 float-start p-3">
            <a class="dmcc-text-dark font-MyriadProSemibold font-size-22 float-start m-0 lh-sm text-decoration-none">
              ${item.Title}
            </a>
            <div class="d-flex w-100 float-start align-items-center mt-4">
              <a href="${item.ReadMoreUrl || '#'}" class="d-flex align-items-center gap-1 font-MyriadProSemibold gp-text-dark pt-1 cursor-pointer text-decoration-none">
                Read More
                <img src="${item._context}/SiteAssets/images/icons/arrow-right-line.png" />
              </a>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for birthday item
   */
  private createBirthdayItemHtml(item: any): string {
    let UpcomingBirthdayDate = new Date(item.DMCCArticleDate);							
    const options = { month: 'long'} as const;
    let monthname = new Intl.DateTimeFormat('en-US', options).format(UpcomingBirthdayDate); 
    let Month = monthname.toString().substring(0,3);
    let Day = UpcomingBirthdayDate.toString().split(' ',3)[2]; 

    // let DMCCImage =  `${this._FirstSite}/_layouts/15/userphoto.aspx?size=M&accountname=${item.DMCCEmail}`

    return `
      <div class="col-md-6 col-lg-4 float-start event-list">
        <div class="w-100 d-flex align-items-center gp-border-primary py-2">
          <img class="bd-avatar border rounded-circle" src="${item.ImageUrl}" />
          <div class="ms-3 overflow-hidden">
            <p class="m-0 font-size-22 font-MyriadProSemibold lh-base text-gray-dark text-truncate">
            <a class="cursor-pointer text-decoration-none text-gray-dark text-truncate" href="/sites/DMCC-Intranet-Prod/SitePages/My-Profile.aspx?env=WebView&ProfileType=Public&Email=${item.Email}">
            ${item.Title}</a>
            </p>
            <p class="m-0 pb-2px text-sm lh-sm text-truncate gp-text-dark font-MyriadProLight">
              ${item.DMCCJobTitle}
            </p>
            <div class="d-flex align-items-center">
              <img class="me-1" src="/sites/DMCC-Intranet-Prod/SiteAssets/images/icons/calendar-blue.png" />
              <p class="m-0 dmcc-text-secondary text-sm font-pt-4">
                ${Day} ${Month}
              </p>
            </div>
          </div>
          <a class="ms-3 d-flex justify-content-end flex-grow-1" href="https://teams.microsoft.com/l/chat/0/0?users=${item.Email}" target="_blank">
            <img title="Send Message" src="${item._context}/SiteAssets/images/icons/Message-icon.svg" width="35px" />
          </a>
        </div>
      </div>
    `;
  }

  /**
   * Create HTML for birthday item
   */
  private createAnniversaryItemHtml(item: any): string {
    let UpcomingAnniversaryDate = new Date(item.DMCCArticleDate);							
    const options = { month: 'long'} as const;
    let monthname = new Intl.DateTimeFormat('en-US', options).format(UpcomingAnniversaryDate); 
    let Month = monthname.toString().substring(0,3);
    let Day = UpcomingAnniversaryDate.toString().split(' ',3)[2]; 

    // let DMCCImage =  `${this._FirstSite}/_layouts/15/userphoto.aspx?size=M&accountname=${item.DMCCEmail}`

    return `
      <div class="col-md-6 col-lg-4 float-start event-list">
        <div class="w-100 d-flex align-items-center gp-border-primary py-2">
          <img class="bd-avatar border rounded-circle" src="${item.ImageUrl}" />
          <div class="ms-3 overflow-hidden">
            <p class="m-0 font-size-22 font-MyriadProSemibold lh-base text-gray-dark text-truncate">
            <a class="cursor-pointer text-decoration-none text-gray-dark text-truncate" href="/sites/DMCC-Intranet-Prod/SitePages/My-Profile.aspx?env=WebView&ProfileType=Public&Email=${item.Email}">
            ${item.Title}</a>
            </p>
            <p class="m-0 pb-2px text-sm lh-sm text-truncate gp-text-dark font-MyriadProLight">
              ${item.DMCCJobTitle}
            </p>
            <div class="d-flex align-items-center">
              <img class="me-1" src="/sites/DMCC-Intranet-Prod/SiteAssets/images/icons/calendar-blue.png" />
              <p class="m-0 dmcc-text-secondary text-sm font-pt-4">
                ${Day} ${Month}
              </p>
            </div>
          </div>
          <a class="ms-3 d-flex justify-content-end flex-grow-1" href="https://teams.microsoft.com/l/chat/0/0?users=${item.Email}" target="_blank">
            <img title="Send Message" src="${item._context}/SiteAssets/images/icons/Message-icon.svg" width="35px" />
          </a>
        </div>
      </div>
    `;
  }
}