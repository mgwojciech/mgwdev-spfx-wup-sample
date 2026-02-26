import * as React from "react";
import {FetchHttpClient, IHttpClient } from "mgwdev-m365-helpers";

export interface ISPContextProps {
    spClient: IHttpClient;
    siteUrl: string;
}

export interface ISPContextProviderProps extends React.PropsWithChildren<{}> {
    spClient?: IHttpClient;
    siteUrl: string;
}
export const SPContext = React.createContext<ISPContextProps>({
    spClient: new FetchHttpClient(),
    siteUrl: ""
});
export const useSP: () => ISPContextProps = () => React.useContext<ISPContextProps>(SPContext);

export const SPContextProvider: React.FC<ISPContextProviderProps> = (props: ISPContextProviderProps) => {

  

    return (
        <SPContext.Provider value={{
            spClient: props.spClient || new FetchHttpClient(),
            siteUrl: props.siteUrl
        }}>
            {props.children}
        </SPContext.Provider>
    );
}