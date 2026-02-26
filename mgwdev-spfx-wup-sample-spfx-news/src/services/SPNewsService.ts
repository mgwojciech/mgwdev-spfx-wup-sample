import { SPSearchDataProvider, IHttpClient } from "mgwdev-m365-helpers";
import { ISPNews } from "../model/ISPNews";

export class SPNewsProvider extends SPSearchDataProvider<ISPNews>{
    constructor(spClient: IHttpClient, siteUrl: string, queryTemplate = "{searchTerms} AND ContentTypeId:0x0101009D1CB255DA76424F860D9* AND (PromotedState:1 OR PromotedState:2)") {
        super(`${siteUrl}/_api/search/postquery`, spClient, [
            "Path",
            "Title",
            "BannerImageUrlOWSURLH",
            "PictureThumbnailURL",
            "Description",
            "LastModifiedTime",
            "FirstPublishedDate",
            "AuthorOWSUSER",
            "EditorOWSUSER",
            "SPWebUrl",
            "ListID",
            "ListItemID",
            "UniqueId",
            "DepartmentId",
            "NormUniqueId",
            "RelatedHubSites",
            "SiteId",
            "LikeCount",
            "CommentCount",
            "owstaxidmetadataalltagsinfo",
            "Audiences"], queryTemplate);
        this.setOrder("LastModifiedTime", "ASC");
        this.setQuery("*");
        this.pageSize = 4;
    }
}