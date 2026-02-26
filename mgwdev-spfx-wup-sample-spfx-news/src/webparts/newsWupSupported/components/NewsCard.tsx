import * as React from 'react';
import {
  DocumentCard,
  DocumentCardPreview,
  DocumentCardDetails,
  DocumentCardTitle,
  DocumentCardActivity,
  IDocumentCardPreviewProps,
  ImageFit,
  Stack,
  Text,
  Icon,
  mergeStyles
} from '@fluentui/react';
import { ISPNews } from '../../../model/ISPNews';
import styles from './NewsWupSupported.module.scss';

// Helper function to extract author display name from OWS format
export const parseAuthorName = (owsUser: string | undefined): string => {
  if (!owsUser) return 'Unknown Author';
  // OWS format: "email | display name | id"
  const parts = owsUser.split('|');
  return parts.length >= 2 ? parts[1].trim() : owsUser;
};

// Helper function to format date
export const formatDate = (dateString: string | undefined): string => {
  if (!dateString) return '';
  const date = new Date(dateString);
  return date.toLocaleDateString(undefined, { 
    year: 'numeric', 
    month: 'short', 
    day: 'numeric' 
  });
};

// Helper function to format relative time
export const formatRelativeTime = (dateString: string | undefined): string => {
  if (!dateString) return '';
  const date = new Date(dateString);
  const now = new Date();
  const diffMs = now.getTime() - date.getTime();
  const diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));
  
  if (diffDays === 0) return 'Today';
  if (diffDays === 1) return 'Yesterday';
  if (diffDays < 7) return `${diffDays} days ago`;
  if (diffDays < 30) return `${Math.floor(diffDays / 7)} weeks ago`;
  if (diffDays < 365) return `${Math.floor(diffDays / 30)} months ago`;
  return `${Math.floor(diffDays / 365)} years ago`;
};

// Helper function to parse tags from metadata
export const parseTags = (tagsInfo: string | undefined): string[] => {
  if (!tagsInfo) return [];
  // Parse the owstaxidmetadataalltagsinfo format
  return tagsInfo
    .split(';')
    .map(tag => tag.split('|').pop()?.trim())
    .filter((tag): tag is string => !!tag && tag.length > 0)
    .slice(0, 3); // Limit to 3 tags for display
};

// Styled classes for Fluent UI components
const cardStyles = mergeStyles({
  maxWidth: 400,
  minHeight: 380,
  margin: 0,
  selectors: {
    ':hover': {
      transform: 'translateY(-4px)',
      boxShadow: '0 8px 24px rgba(0, 0, 0, 0.12)'
    }
  }
});

const tagStyles = mergeStyles({
  backgroundColor: '#deecf9',
  color: '#005a9e',
  padding: '2px 8px',
  borderRadius: 4,
  fontSize: 11,
  fontWeight: 500
});

const statItemStyles = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  gap: 4,
  fontSize: 12,
  color: '#605e5c'
});

// News Card Component Props
export interface INewsCardProps {
  item: ISPNews;
}

export const NewsCard: React.FC<INewsCardProps> = ({ item }) => {
  const authorName = parseAuthorName(item.AuthorOWSUSER);
  const tags = parseTags(item.owstaxidmetadataalltagsinfo);
  const imageUrl = item.BannerImageUrlOWSURLH || item.PictureThumbnailURL;

  // Document Card Preview configuration
  const previewProps: IDocumentCardPreviewProps = {
    previewImages: [
      {
        previewImageSrc: imageUrl || '',
        imageFit: ImageFit.cover,
        height: 180,
        width: 400
      }
    ]
  };

  // Activity string for DocumentCardActivity
  const activityDate = item.FirstPublishedDate 
    ? `Published ${formatDate(item.FirstPublishedDate)}`
    : item.LastModifiedTime 
      ? `Modified ${formatRelativeTime(item.LastModifiedTime)}`
      : '';

  return (
    <DocumentCard
      className={cardStyles}
      onClick={() => window.open(item.Path, '_blank', 'noopener,noreferrer')}
    >
      {/* Card Image Preview */}
      {imageUrl ? (
        <DocumentCardPreview {...previewProps} />
      ) : (
        <div className={styles.cardImage}>
          <div className={styles.imagePlaceholder}>
            <Icon iconName="News" className={styles.placeholderIcon} />
          </div>
        </div>
      )}

      {/* Site Badge */}
      {item.SiteTitle && (
        <Text 
          variant="tiny" 
          styles={{ 
            root: { 
              position: 'absolute', 
              top: 12, 
              left: 12, 
              backgroundColor: 'rgba(0,0,0,0.7)', 
              color: '#fff', 
              padding: '4px 10px', 
              borderRadius: 4,
              maxWidth: 150,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap'
            } 
          }}
        >
          {item.SiteTitle}
        </Text>
      )}

      <DocumentCardDetails>
        {/* Title */}
        <DocumentCardTitle
          title={item.Title}
          shouldTruncate
          styles={{ root: { height: 'auto', minHeight: 40, padding: '12px 16px 8px' } }}
        />

        {/* Description */}
        {item.Description && (
          <Text
            variant="small"
            styles={{
              root: {
                padding: '0 16px'
              }
            }}
          >
            {item.Description}
          </Text>
        )}

        {/* Tags */}
        {tags.length > 0 && (
          <Stack horizontal tokens={{ childrenGap: 6 }} styles={{ root: { padding: '8px 16px 0' } }}>
            {tags.map((tag, index) => (
              <Text key={index} className={tagStyles}>{tag}</Text>
            ))}
          </Stack>
        )}

        {/* Engagement Stats */}
        <Stack 
          horizontal 
          tokens={{ childrenGap: 16 }} 
          styles={{ root: { padding: '12px 16px' } }}
        >
          {item.LikeCount !== undefined && (
            <Stack horizontal className={statItemStyles}>
              <Icon iconName="Like" styles={{ root: { color: '#e74c3c' } }} />
              <Text variant="small">{item.LikeCount}</Text>
            </Stack>
          )}
          {item.CommentCount !== undefined && (
            <Stack horizontal className={statItemStyles}>
              <Icon iconName="Comment" styles={{ root: { color: '#0078d4' } }} />
              <Text variant="small">{item.CommentCount}</Text>
            </Stack>
          )}
          {item.ViewsLifeTime !== undefined && (
            <Stack horizontal className={statItemStyles}>
              <Icon iconName="View" styles={{ root: { color: '#27ae60' } }} />
              <Text variant="small">{item.ViewsLifeTime}</Text>
            </Stack>
          )}
        </Stack>

        {/* Activity (Author + Date) */}
        <DocumentCardActivity
          activity={activityDate}
          people={[{ name: authorName, profileImageSrc: '' }]}
        />
      </DocumentCardDetails>
    </DocumentCard>
  );
};

export default NewsCard;
