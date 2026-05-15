import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import { WebPartContext } from "@microsoft/sp-webpart-base";

let _webPartContext: WebPartContext;
export interface SharePointService {
    getUsers: any;
    addUser: any;
    removeUser: any;
    listGroups: any;
    searchUsers: any;
}

export function createSharePointService(context: WebPartContext) : SharePointService { 
    _webPartContext = context;
    return { 
        getUsers: getUsers, 
        addUser: addUser,
        removeUser: removeUser,
        listGroups: listGroups,
        searchUsers: searchUsers
    }; 
}


async function getUsers(groupName: string) {
    return _webPartContext.spHttpClient.get(`${_webPartContext.pageContext.web.absoluteUrl}/_api/web/sitegroups/getbyname('${groupName}')/users`, SPHttpClient.configurations.v1)
    .then((res: SPHttpClientResponse): Promise<any> => {
        return res.json();
    }).then((result: any): void => {
        return result.value;
  });
}

async function addUser(groupID: string, loginName: string) {
    return _webPartContext.spHttpClient.post(`${_webPartContext.pageContext.web.absoluteUrl}/_api/web/sitegroups/GetByID(${groupID})/users`, SPHttpClient.configurations.v1, {
        headers: {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose',
            'odata-version': ''
        },
        body: JSON.stringify({
            '__metadata': { 'type': 'SP.User' },
            'LoginName': loginName
        })
    }).then((res: SPHttpClientResponse): Promise<any> => {
        return res.json();
    }).then((result: any): void => {
        return result;
  });
}

async function removeUser(groupID: string, loginName: string) {
    return _webPartContext.spHttpClient.post(`${_webPartContext.pageContext.web.absoluteUrl}/_api/web/sitegroups/GetByID(${groupID})/users/removeByLoginName('${encodeURIComponent(loginName)}')`, SPHttpClient.configurations.v1, {
        headers: {
            'Accept': 'application/json;odata=verbose',
            'Content-Type': 'application/json;odata=verbose',
            'odata-version': ''
        }
    }).then((res: SPHttpClientResponse): Promise<any> => {
        return res.json();
    }).then((result: any): void => {
        return result;
  });
}

async function listGroups() : Promise<void | any[]> {
    return _webPartContext.spHttpClient.get(`${_webPartContext.pageContext.web.absoluteUrl}/_api/web/sitegroups/`, SPHttpClient.configurations.v1)
    .then((res: SPHttpClientResponse): Promise<any> => {
        return res.json();
    }).then((result: any): void => {
        return result.value;
  });
}

async function searchUsers(searchQuery: string): Promise<any[]> {
    if (!searchQuery || searchQuery.trim().length === 0) {
        return [];
    }

    return _webPartContext.spHttpClient.get(
        `${_webPartContext.pageContext.web.absoluteUrl}/_api/web/siteusers?$filter=startswith(Title,'${encodeURIComponent(searchQuery)}') or startswith(Email,'${encodeURIComponent(searchQuery)}')&$top=10`,
        SPHttpClient.configurations.v1
    )
    .then((res: SPHttpClientResponse): Promise<any> => {
        return res.json();
    })
    .then((result: any) => {
        return result.value || [];
    })
    .catch((error) => {
        console.error('Error searching users:', error);
        return [];
    });
}