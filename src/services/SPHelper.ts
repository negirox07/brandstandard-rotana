import { LogDetails } from "../models/LogDetails";
import { ISPHelper } from "./ISPHelper";
import {
    SPHttpClient, SPHttpClientResponse
} from '@microsoft/sp-http';
import { ListNames, postheaders, putHeaders } from "../models/SPConstants";
export class SPHelpers implements ISPHelper {
    private _client: SPHttpClient;
    private _clientConfig = SPHttpClient.configurations.v1;
    constructor(client: SPHttpClient) {
        this._client = client;
    }
    public async getListData(url: string): Promise<any> {
        const response = await this._client.get(url, this._clientConfig);
        return await response.json();
    }
    public async setListData(url: string, postData: string): Promise<SPHttpClientResponse> {
        const headers = { ...postheaders }
        headers.body = postData;
        const response = await this._client.post(url, this._clientConfig, headers);
        return response;
    }
    public async putListData(url: string, postData: string): Promise<SPHttpClientResponse> {
        const headers = { ...putHeaders }
        headers.body = postData;
        const response = await this._client.post(url, this._clientConfig, headers);
        return response;
    }
    public async writeLog(props: any, logDetails: LogDetails): Promise<void> {
        const url = `${props.webpartContext.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('${ListNames.LogList}')/Items`;
        await this.setListData(url, JSON.stringify(logDetails));
    }
}