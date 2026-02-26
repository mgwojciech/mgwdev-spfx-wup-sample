export interface ISPNews {
  Path: string;
  Title: string;
  BannerImageUrlOWSURLH: string;
  PictureThumbnailURL: string;
  Description: string;
  LastModifiedTime: string;
  FirstPublishedDate: string;
  AuthorOWSUSER: string;
  EditorOWSUSER: string;
  SPWebUrl?: string;
  ListID: string;
  ListItemID: string;
  UniqueId: string;
  NormUniqueId: string;
  SiteId: string;
  LikeCount?: number;
  CommentCount?: number;
  owstaxidmetadataalltagsinfo?: string;
  ViewsLifeTime?: number;
  SiteTitle?: string
}