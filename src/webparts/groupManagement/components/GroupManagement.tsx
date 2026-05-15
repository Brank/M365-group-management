import * as React from 'react';
import styles from './GroupManagement.module.scss';
import type { IGroupManagementProps } from './IGroupManagementProps';
import { createSharePointService } from '../services/SharePointService';
import { LivePersona } from "@pnp/spfx-controls-react/lib/LivePersona";
import { Persona, PrimaryButton, DefaultButton, IconButton, Panel, PanelType } from '@fluentui/react';
import AddUserDialog from './AddUserDialog';

let _sharePointService: any;

export default class GroupManagement extends React.Component<IGroupManagementProps, any> {

  constructor(props: IGroupManagementProps) {
    super(props);

    this.state = {
      loading: true,
      groups: [],
      editingGroupId: null,
      showEditPanel: false,
      showAddUserDialog: false,
      searchResults: [],
      searchQuery: '',
      selectedUsersToAdd: []
    }

    //Get the members of the group
    _sharePointService = createSharePointService(this.props.context);
    let listPromises: Promise<any>[] = [];
    props.groupsList.forEach((group: any) => {
      listPromises.push(_sharePointService.getUsers(group.Title).then((members: any[]) => {
        group.members = members;
        return group;
      }));
    });

    Promise.all(listPromises).then((groupUsersResult: any[]) => {
      this.setState({ loading: false, groups: groupUsersResult });
    }).catch((error) => {
      console.error('Error loading group members:', error);
      this.setState({ loading: false });
    });
  }

  private openEditPanel = (groupId: number): void => {
    this.setState({ editingGroupId: groupId, showEditPanel: true });
  }

  private closeEditPanel = (): void => {
    this.setState({ showEditPanel: false, editingGroupId: null });
  }

  private removeUserFromGroup = (groupId: number, userID: string): void => {
    _sharePointService.removeUser(this.state.editingGroupId, userID).then((result: any) => {
      let editingGroup = this.state.groups.find((g: any) => g.Id === this.state.editingGroupId);
      _sharePointService.getUsers(editingGroup.Title).then((members: any[]) => {
        editingGroup.members = members;
        this.setState({
          groups: this.state.groups.map((group: any) => group.Id === editingGroup.Id ? editingGroup : group)
        });
      })
    }).catch((error: any) => {
      console.error('Error removing user:', error);
    });
  }

  private handleAddUser = (): void => {
    this.setState({
      showAddUserDialog: true,
      searchResults: [],
      selectedUsersToAdd: []
    });
  }

  private closeAddUserDialog = (): void => {
    this.setState({
      showAddUserDialog: false,
      searchResults: [],
      selectedUsersToAdd: [],
      searchQuery: ''
    });
  }



  private toggleUserSelection = (user: any): void => {
    const { selectedUsersToAdd } = this.state;
    const userExists = selectedUsersToAdd.find((u: any) => u.Id === user.Id);

    if (userExists) {
      this.setState({
        selectedUsersToAdd: selectedUsersToAdd.filter((u: any) => u.Id !== user.Id)
      });
    } else {
      this.setState({
        selectedUsersToAdd: [...selectedUsersToAdd, user]
      });
    }
  }

  private confirmAddUsers = (users: any[]): void => {
    let listPromises: any[] = [];
    users.forEach((user: any) => {
      listPromises.push(_sharePointService.addUser(this.state.editingGroupId, user.loginName).then((result: any) => {
        console.log('User added:', result);
      }).catch((error: any) => {
        console.error('Error adding user:', error);
      }));
    });

    Promise.all(listPromises).then(() => {
      // After all users are added, refresh the group members
      let editingGroup = this.state.groups.find((g: any) => g.Id === this.state.editingGroupId);
      _sharePointService.getUsers(editingGroup.Title).then((members: any[]) => {
        editingGroup.members = members;
        this.setState({
          groups: this.state.groups.map((group: any) => group.Id === editingGroup.Id ? editingGroup : group),
          showAddUserDialog: false
        });
      })
    })
  }

  public render(): React.ReactElement<IGroupManagementProps> {
    const {
      hasTeamsContext,
    } = this.props;
    const { loading, groups, editingGroupId, showEditPanel, showAddUserDialog, searchResults, selectedUsersToAdd, searching } = this.state;

    const listGroups = loading ? <div className={styles.loading}>Loading...</div> : groups.map((group: any) =>
      <div key={group.Id} className={styles.groupCard}>
        <div className={styles.groupHeader}>
          <h2 className={styles.groupTitle}>{group.Title}</h2>
          <IconButton
            iconProps={{ iconName: 'Edit' }}
            onClick={() => this.openEditPanel(group.Id)}
            title="Edit group"
          />
        </div>
        <div className={styles.membersList}>
          {
            group.members && group.members.map((member: any) =>
              <div key={member.Email} className={styles.memberItem}>
                <LivePersona upn={member.Email}
                  template={
                    <>
                      <Persona text={member.Title} secondaryText={member.Email} coinSize={48} />
                    </>
                  }
                  serviceScope={this.props.context.serviceScope as any} />
              </div>
            )
          }
        </div>
      </div>
    );

    const editingGroup = groups.find((g: any) => g.Id === editingGroupId);

    return (
      <section className={`${styles.groupManagement} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.groupsContainer}>
          {listGroups}
        </div>

        <Panel
          headerText={`Edit ${editingGroup?.Title}`}
          isOpen={showEditPanel}
          hasCloseButton={false}
          type={PanelType.medium}
        >
          <div className={styles.panelContent}>
            <h3 className={styles.panelTitle}>Current Members</h3>
            <div>
              {editingGroup && editingGroup.members && editingGroup.members.map((member: any) =>
                <div key={member.Email} className={styles.memberListItem}>
                  <span className={styles.memberInfo}>{member.Title} ({member.Email})</span>
                  <IconButton
                    iconProps={{ iconName: 'Delete' }}
                    onClick={() => this.removeUserFromGroup(editingGroupId, member.LoginName)}
                    title="Remove user"
                  />
                </div>
              )}
            </div>

            <div className={styles.panelActions}>
              <PrimaryButton
                text="Add User"
                onClick={this.handleAddUser}
              />
              <DefaultButton
                text="Close"
                onClick={this.closeEditPanel}
              />
            </div>
          </div>
        </Panel>

        <AddUserDialog
          hidden={!showAddUserDialog}
          onDismiss={this.closeAddUserDialog}
          onConfirm={this.confirmAddUsers}
          sharePointService={_sharePointService}
          onToggleUserSelection={this.toggleUserSelection}
          context={this.props.context}
          selecetedUsers={selectedUsersToAdd}
        />
      </section>
    );
  }
}
