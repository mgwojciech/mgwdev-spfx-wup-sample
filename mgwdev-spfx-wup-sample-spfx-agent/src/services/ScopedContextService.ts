import { ServiceKey, ServiceScope } from "@microsoft/sp-core-library";
import { AadHttpClientFactory, AadTokenProviderFactory, SPHttpClient } from "@microsoft/sp-http";
import { BatchGraphClient } from 'mgwdev-m365-helpers/lib/dal/http/BatchGraphClient';
import { SPFxSPHttpClient } from 'mgwdev-m365-helpers/lib/dal/http/SPFxSPHttpClient';
import { SPFxGraphHttpClient } from 'mgwdev-m365-helpers/lib/dal/http/SPFxGraphHttpClient';
import { SPFxAuthService } from "./SPFxAuthService";
import { PageContext } from "@microsoft/sp-page-context";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { ISPCustomContext } from "../model/ISPCustomContext";

export class ScopedContextService {
    public static readonly serviceKey: ServiceKey<ScopedContextService> = ServiceKey.create<ScopedContextService>('avenga:ScopedContextService', ScopedContextService);
    private httpClientFactory: AadHttpClientFactory;
    private tokenFactory: AadTokenProviderFactory;
    private scopedContext: ISPCustomContext;
    constructor(protected serviceScope: ServiceScope) {
        serviceScope.whenFinished(() => {
            this.httpClientFactory = serviceScope.consume(AadHttpClientFactory.serviceKey);
            this.tokenFactory = serviceScope.consume(AadTokenProviderFactory.serviceKey);
        });
    }

    protected async getTenantProperty(propertyName: string): Promise<string> {
        const spClient = new SPFxSPHttpClient(this.serviceScope.consume(SPHttpClient.serviceKey));
        const response = await spClient.get(`/_api/web/GetStorageEntity('${propertyName}')`);
        if (response.ok) {
            const data = await response.json();
            return data.Value;
        }
        return ""
    }

    public async getScopedContext(spContext: WebPartContext, config?: {
        backendResourceUri?: string
        backendUrl?: string
    }): Promise<ISPCustomContext> {
        if (!this.scopedContext) {
            const spfxGraphClient = await this.httpClientFactory.getClient("https://graph.microsoft.com");
            const graphClient = new BatchGraphClient(new SPFxGraphHttpClient(spfxGraphClient));
            const spClient = new SPFxSPHttpClient(this.serviceScope.consume(SPHttpClient.serviceKey));
            const siteUrl = this.serviceScope.consume(PageContext.serviceKey).web.absoluteUrl;
            const tokenProvider = await this.tokenFactory.getTokenProvider();
            const authService = new SPFxAuthService(tokenProvider);

            const pageUrl = window.location.pathname.indexOf(".aspx") > 0 ? window.location.origin + window.location.pathname : spContext.pageContext.web.absoluteUrl + "/sitePages/home.aspx";
            this.scopedContext = {
                graphClient,
                authService,
                spClient,
                siteUrl,
                language: "en-us",
                hubSiteId: this.serviceScope.consume(PageContext.serviceKey).legacyPageContext.hubSiteId,
                siteId: spContext.pageContext.site.id.toString(),
                pageId: (spContext.pageContext.listItem as any).uniqueId,
                pageUrl: pageUrl
            }
        }
        return this.scopedContext;
    }
}