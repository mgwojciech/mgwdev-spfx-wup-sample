import { IAuthenticationService } from "mgwdev-m365-helpers/lib/services/IAuthenticationService";
import { AadTokenProvider } from "@microsoft/sp-http";

export class SPFxAuthService implements IAuthenticationService {
    constructor(private tokenProvider: AadTokenProvider) {
    }
    public async getAccessToken(resource: string): Promise<string> {
        return await this.tokenProvider.getToken(resource);
    }

}