import * as React from 'react';
import styles from './GroupManagement.module.scss';
import { Dialog, DialogType, DialogFooter, TextField, PrimaryButton, DefaultButton } from '@fluentui/react';
import { IPeoplePickerContext, PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IAddUserDialogProps {
    hidden: boolean;
    onDismiss: () => void;
    onConfirm: (users: any[]) => void;
    onToggleUserSelection: (user: any) => void;
    sharePointService: any;
    context: WebPartContext;
    selecetedUsers: any[];
}

export default class AddUserDialog extends React.Component<IAddUserDialogProps, any> {

    constructor(props: IAddUserDialogProps) {
        super(props);

        this.state = {
            searchResults: [],
            searching: false,
            selectedUsers: []
        }
    }



    private handleSearchUsers = async (query: string): Promise<void> => {
        this.setState({ searchQuery: query, searching: true });

        if (query.trim().length === 0) {
            this.setState({ searchResults: [], searching: false });
            return;
        }

        try {
            const results = await this.props.sharePointService.searchUsers(query);
            this.setState({ searchResults: results, searching: false });
        } catch (error) {
            console.error('Error searching users:', error);
            this.setState({ searchResults: [], searching: false });
        }
    }

    private _getPeoplePickerItems = (items: any[]) => {
        this.setState({ selectedUsers: items });
    }

    public render(): React.ReactElement<IAddUserDialogProps> {
        const {
            hidden,
            onDismiss,
            onConfirm,
            onToggleUserSelection
        } = this.props;

        const peoplePickerContext: IPeoplePickerContext = {
            absoluteUrl: this.props.context.pageContext.web.absoluteUrl,
            msGraphClientFactory: this.props.context.msGraphClientFactory as any,
            spHttpClient: this.props.context.spHttpClient as any
        };

        return (
            <Dialog
                hidden={hidden}
                onDismiss={onDismiss}
                dialogContentProps={{
                    type: DialogType.normal,
                    title: 'Add User to Group',
                    closeButtonAriaLabel: 'Close',
                }}
            >
                <div>
                    <PeoplePicker
                        context={peoplePickerContext}
                        titleText="People Picker"
                        personSelectionLimit={3}
                        showtooltip={true}
                        required={true}
                        searchTextLimit={5}
                        onChange={this._getPeoplePickerItems}
                        showHiddenInUI={false}
                        principalTypes={[PrincipalType.User]}
                        resolveDelay={1000} />

                    <div>
                        {this.state.searching && <div>Searching...</div>}
                        {!this.state.searching && this.state.searchResults.length === 0 && this.state.searchQuery && <div>No users found</div>}
                        {this.state.searchResults.map((user: any) => {
                            const isSelected = this.state.selectedUsers.find((u: any) => u.Id === user.Id);
                            return (
                                <div key={user.Id}>
                                    <input
                                        type="checkbox"
                                        checked={!!isSelected}
                                        onChange={() => onToggleUserSelection(user)}
                                    />
                                    <div>
                                        <div>{user.Title}</div>
                                        <div>{user.Email}</div>
                                    </div>
                                </div>
                            );
                        })}
                    </div>

                    {this.state.selectedUsers.length > 0 && (
                        <div>
                            <h4>Selected Users ({this.state.selectedUsers.length})</h4>
                            {this.state.selectedUsers.map((user: any) => (
                                <div key={user.Id}>
                                    <span>{user.Title}</span>
                                </div>
                            ))}
                        </div>
                    )}
                </div>

                <DialogFooter>
                    <PrimaryButton
                        onClick={() => onConfirm(this.state.selectedUsers)}
                        text="Add Selected"
                        disabled={this.state.selectedUsers.length === 0}
                    />
                    <DefaultButton
                        onClick={onDismiss}
                        text="Cancel"
                    />
                </DialogFooter>
            </Dialog>
        );
    }
}