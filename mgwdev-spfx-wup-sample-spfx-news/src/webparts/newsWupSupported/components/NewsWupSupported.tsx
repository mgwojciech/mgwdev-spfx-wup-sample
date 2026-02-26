import * as React from 'react';
import styles from './NewsWupSupported.module.scss';
import type { INewsWupSupportedProps } from './INewsWupSupportedProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { Spinner, SpinnerSize, Icon, PrimaryButton } from '@fluentui/react';
import { useSP } from '../../../context/SPContext';
import { ISPNews } from '../../../model/ISPNews';
import NewsCard from './NewsCard';
import { SPNewsProvider } from '../../../services/SPNewsService';
declare global {
  interface Window {
    __WUP: Record<string, unknown>;
  }
}
export default function NewsWupSupported(props: INewsWupSupportedProps): React.ReactElement<INewsWupSupportedProps> {
  const { spClient, siteUrl } = useSP();

  const newsService = React.useMemo(() => {
    const service = new SPNewsProvider(spClient, siteUrl);
    return service;
  }, [spClient, siteUrl]);

  const [newsItems, setNewsItems] = React.useState<ISPNews[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [loadingMore, setLoadingMore] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [hasMore, setHasMore] = React.useState<boolean>(false);
  const [totalCount, setTotalCount] = React.useState<number>(0);

  // Initial data load
  React.useEffect(() => {
    const loadInitialData = async (): Promise<void> => {
      try {
        setLoading(true);
        setError('');
        const items = await newsService.getData();
        setNewsItems(items);
        setHasMore(newsService.isNextPageAvailable());
        setTotalCount(newsService.allItemsCount);
      } catch (err) {
        setError(err instanceof Error ? err.message : 'An error occurred while loading news');
      } finally {
        setLoading(false);
      }
    };

    loadInitialData().catch(console.error);
    window.__WUP = window.__WUP || { actions: {} };
    //@ts-expect-error - this is a dynamic action added to the global WUP actions object
    window.__WUP.actions.setNewsQuery = {
      description: "Set the search query for news items. Use SharePoint Search KQL syntax. Example: 'SharePoint AND ContentTypeId:0x0101009D1CB255DA76424F860D9*'. If You detect that a user is mentioned or other resources stored on SharePoint, use You semantic index to identify it by id and use it in a query. For example if the prompt will be manager - get the manager of current user. If there will be prompt for Name or surname - use semantic index to identify user and use it as author:\"John Doe\". If there will be reference to a site find the site id and use it in query as SiteId:<site-id>",
      input: { searchQuery: "string" },
      run: async ({ searchQuery }: { searchQuery: string }) => {
        newsService.setQuery(searchQuery);
        setLoading(true);
        setError('');
        const items = await newsService.getData();
        setNewsItems(items);
        setHasMore(newsService.isNextPageAvailable());
        setTotalCount(newsService.allItemsCount);
        loadInitialData().catch(console.error);
      }
    }
  }, [newsService]);

  // Load more handler
  const handleLoadMore = React.useCallback(async (): Promise<void> => {
    if (loadingMore || !hasMore) return;

    try {
      setLoadingMore(true);
      const nextItems = await newsService.getNextPage();
      setNewsItems(prevItems => [...prevItems, ...nextItems]);
      setHasMore(newsService.isNextPageAvailable());
    } catch (err) {
      setError(err instanceof Error ? err.message : 'An error occurred while loading more news');
    } finally {
      setLoadingMore(false);
    }
  }, [newsService, loadingMore, hasMore]);

  // Render loading state
  if (loading) {
    return (
      <div className={styles.newsWupSupported}>
        <div className={styles.loadingContainer}>
          <Spinner size={SpinnerSize.large} label="Loading news..." />
          <span className={styles.loadingText}>Fetching the latest news for you...</span>
        </div>
      </div>
    );
  }

  return (
    <div className={styles.newsWupSupported}>
      {/* Header */}
      <header className={styles.header}>
        <h2 className={styles.title}>
          <Icon iconName="News" className={styles.icon} />
          News
        </h2>
        {totalCount > 0 && (
          <span className={styles.itemCount}>
            Showing {newsItems.length} of {totalCount} articles
          </span>
        )}
      </header>

      {/* Error Message */}
      {error && (
        <div className={styles.error}>
          <Icon iconName="ErrorBadge" className={styles.errorIcon} />
          <span className={styles.errorMessage}>{error}</span>
        </div>
      )}

      {/* Empty State */}
      {!error && newsItems.length === 0 && (
        <div className={styles.emptyState}>
          <Icon iconName="News" className={styles.emptyIcon} />
          <h3 className={styles.emptyTitle}>No News Available</h3>
          <p className={styles.emptyDescription}>
            There are no news articles to display at this time. Check back later for updates.
          </p>
        </div>
      )}

      {/* News Grid */}
      {newsItems.length > 0 && (
        <div className={styles.newsGrid}>
          {newsItems.map((item) => (
            <NewsCard key={item.UniqueId} item={item} />
          ))}
        </div>
      )}

      {/* Load More Section */}
      {newsItems.length > 0 && (
        <div className={styles.loadMoreContainer}>
          {hasMore && (
            <PrimaryButton
              className={styles.loadMoreButton}
              onClick={handleLoadMore}
              disabled={loadingMore}
              iconProps={{ iconName: loadingMore ? undefined : 'ChevronDown' }}
            >
              {loadingMore ? (
                <Spinner size={SpinnerSize.small} />
              ) : (
                'Load More News'
              )}
            </PrimaryButton>
          )}
          <span className={styles.paginationInfo}>
            {hasMore
              ? `Showing ${newsItems.length} of ${totalCount} articles`
              : `All ${newsItems.length} articles loaded`
            }
          </span>
        </div>
      )}
    </div>
  );
}
