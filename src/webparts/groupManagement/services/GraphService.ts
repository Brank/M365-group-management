import { MSGraphClientV3, MSGraphClientFactory } from '@microsoft/sp-http';

let _msGraphClientFactory : MSGraphClientFactory;

export function createUserService(msGraphClientFactory: MSGraphClientFactory) { 
    _msGraphClientFactory = msGraphClientFactory;
    return { 
        getUsers: getUsers, 
        addUser: addUser,
        removeUsers: removeUsers
    }; 
}

async function getUsers(groupID: string) {
    return _msGraphClientFactory.getClient('3').then((client: MSGraphClientV3) => {
        return client.api(`/groups/${groupID}/members`).get((error, response: any, rawResponse?: any) => {
            console.log(response);
        });
    });
}

async function addUser(groupID: string, userID: string) {
    _msGraphClientFactory.getClient('3').then((client: MSGraphClientV3) => {

    }).catch((error) => {
        console.error('Error adding user to group:', error);
    });
}

async function removeUsers(groupID: string, userID: string) {
    _msGraphClientFactory.getClient('3').then((client: MSGraphClientV3) => {

    }).catch((error) => {
        console.error('Error removing user from group:', error);
    });
}