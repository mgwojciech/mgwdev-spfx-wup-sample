import { IHttpClient } from "mgwdev-m365-helpers/lib/dal/http/IHttpClient";
import { IAuthenticationService } from "mgwdev-m365-helpers/lib/services/IAuthenticationService";
export interface ISPCustomContext {
    graphClient: IHttpClient;
    spClient: IHttpClient;
    authService: IAuthenticationService;
    backendClient?: IHttpClient;
    siteUrl: string;
    language: string;
    hubSiteId: string;
    siteId: string;
    pageId: string;
    pageUrl: string;
}
