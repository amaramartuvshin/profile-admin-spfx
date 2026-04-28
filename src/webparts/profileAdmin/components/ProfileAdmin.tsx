import * as React from 'react';
import { useEffect, useMemo, useState } from 'react';
import { IProfileAdminProps } from './IProfileAdminProps';
import { tailwindStyles } from './tailwindStyles';
import {
  getDashboardData,
  IDocumentItem,
  IListItem,
  IProfileUser,
  ITeamMember
} from '../services/spService';

type ITab = 'overview' | 'documents' | 'team';

const ProfileAdmin: React.FC<IProfileAdminProps> = ({ context, userName, userEmail }) => {
  const [activeTab, setActiveTab] = useState<ITab>('overview');
  const [currentUser, setCurrentUser] = useState<IProfileUser | null>(null);
  const [teamMembers, setTeamMembers] = useState<ITeamMember[]>([]);
  const [recentDocuments, setRecentDocuments] = useState<IDocumentItem[]>([]);
  const [lists, setLists] = useState<IListItem[]>([]);
  const [loading, setLoading] = useState<boolean>(true);

  useEffect(() => {
    let mounted = true;

    getDashboardData(context)
      .then((data) => {
        if (!mounted) {
          return;
        }

        setCurrentUser(data.currentUser);
        setTeamMembers(data.teamMembers);
        setRecentDocuments(data.recentDocuments);
        setLists(data.lists);
        setLoading(false);
      })
      .catch((error: unknown) => {
        console.error('PROFILE ADMIN LOAD ERROR:', error);
        if (mounted) {
          setLoading(false);
        }
      });

    return () => {
      mounted = false;
    };
  }, [context]);

  const firstLetters = useMemo(() => {
    const source = (currentUser?.Title || userName || 'PA').trim();
    return source
      .split(' ')
      .filter(Boolean)
      .slice(0, 2)
      .map((item) => item.charAt(0).toUpperCase())
      .join('');
  }, [currentUser, userName]);

  const stats = useMemo(() => {
    const documentCount = recentDocuments.length;
    const teamCount = teamMembers.length;
    const listCount = lists.length;
    const libraryCount = lists.filter((item) => item.BaseTemplate === 101).length;

    return { documentCount, teamCount, listCount, libraryCount };
  }, [lists, recentDocuments.length, teamMembers.length]);

  const formatBytes = (length: string): string => {
    const value = Number(length || '0');
    if (!value) {
      return '0 KB';
    }

    if (value >= 1024 * 1024) {
      return `${(value / (1024 * 1024)).toFixed(1)} MB`;
    }

    return `${Math.max(1, Math.round(value / 1024))} KB`;
  };

  const formatDate = (value: string): string => {
    if (!value) {
      return '-';
    }

    return new Date(value).toLocaleString('en-US', {
      year: 'numeric',
      month: 'short',
      day: 'numeric'
    });
  };

  const webUrl = context.pageContext.web.absoluteUrl;

  return (
    <div className="profile-admin-shell">
      <style>{tailwindStyles}</style>
      <div className="topbar">
        <div className="topbar-brand">
          <div className="brand-badge">P</div>
          <div>
            <div style={{ fontSize: '0.82rem', color: '#8a97aa' }}>React Material Admin Style</div>
            <div>Profile Admin</div>
          </div>
        </div>
        <div className="topbar-right">
          <div className="search-box">Search</div>
          <button type="button" className="button-secondary">Notifications</button>
        </div>
      </div>

      <div className="layout">
        <aside className="sidebar">
          <p className="sidebar-title">Navigation</p>
          <div className="nav-list">
            {[
              { label: 'Overview', tab: 'overview' as ITab },
              { label: 'Documents', tab: 'documents' as ITab },
              { label: 'Team', tab: 'team' as ITab },
              { label: 'Settings', tab: 'overview' as ITab }
            ].map((item) => (
              <button
                key={`${item.label}-${item.tab}`}
                type="button"
                className={`nav-item ${activeTab === item.tab ? 'active' : ''}`}
                onClick={() => setActiveTab(item.tab)}
              >
                {item.label}
              </button>
            ))}
          </div>

          <div className="sidebar-card">
            <div style={{ fontSize: '0.78rem', opacity: 0.82, textTransform: 'uppercase', letterSpacing: '0.14em' }}>
              Teams Ready
            </div>
            <div style={{ fontSize: '1.2rem', fontWeight: 700, marginTop: 10 }}>
              SharePoint and Teams starter workspace
            </div>
            <div style={{ marginTop: 10, lineHeight: 1.6, opacity: 0.84 }}>
              This project is prepared for SPFx web part and Teams tab packaging.
            </div>
          </div>
        </aside>

        <main className="main">
          <div className="content-stack">
            <section className="cover-card">
              <div className="cover-top" />
              <div className="cover-body">
                <div className="profile-row">
                  <div className="profile-main">
                    <div className="avatar">{firstLetters || 'PA'}</div>
                    <div>
                      <h1 className="profile-name">{currentUser?.Title || userName}</h1>
                      <div className="muted" style={{ marginTop: 8 }}>
                        {currentUser?.JobTitle || 'Product designer'} at {context.pageContext.web.title || 'SharePoint site'}
                      </div>
                      <div className="chip-row">
                        <span className="chip">{currentUser?.Department || 'Digital workspace'}</span>
                        <span className="chip">{currentUser?.Email || userEmail}</span>
                        <span className="chip">SPFx + Teams</span>
                      </div>
                    </div>
                  </div>

                  <div style={{ display: 'flex', gap: 10 }}>
                    <button type="button" className="button-secondary">Message</button>
                    <button type="button" className="button-primary">Edit Profile</button>
                  </div>
                </div>

                <div className="tabs">
                  {[
                    { label: 'Overview', tab: 'overview' as ITab },
                    { label: 'Documents', tab: 'documents' as ITab },
                    { label: 'Team', tab: 'team' as ITab }
                  ].map((item) => (
                    <button
                      key={item.tab}
                      type="button"
                      className={`tab ${activeTab === item.tab ? 'active' : ''}`}
                      onClick={() => setActiveTab(item.tab)}
                    >
                      {item.label}
                    </button>
                  ))}
                </div>
              </div>
            </section>

            <section className="stats-grid">
              <div className="card stat-card">
                <div className="muted">Visible Lists</div>
                <div className="stat-value">{stats.listCount}</div>
                <div className="muted">Current site structure</div>
              </div>
              <div className="card stat-card">
                <div className="muted">Libraries</div>
                <div className="stat-value">{stats.libraryCount}</div>
                <div className="muted">Detected in this workspace</div>
              </div>
              <div className="card stat-card">
                <div className="muted">Recent Files</div>
                <div className="stat-value">{stats.documentCount}</div>
                <div className="muted">From Shared Documents</div>
              </div>
              <div className="card stat-card">
                <div className="muted">Team Members</div>
                <div className="stat-value">{stats.teamCount}</div>
                <div className="muted">Users with email address</div>
              </div>
            </section>

            <section className="two-col">
              <div className="content-stack">
                {(activeTab === 'overview' || activeTab === 'documents') && (
                  <section className="card">
                    <div className="card-header">
                      <h2 className="card-title">Recent Documents</h2>
                      <div className="muted" style={{ marginTop: 6 }}>Library activity from SharePoint</div>
                    </div>
                    <div className="card-body">
                      {recentDocuments.length === 0 ? (
                        <div className="empty-state">No recent documents were found in Shared Documents.</div>
                      ) : (
                        <div className="list">
                          {recentDocuments.map((document) => (
                            <a
                              key={document.ServerRelativeUrl}
                              className="list-item"
                              href={`${window.location.origin}${document.ServerRelativeUrl}`}
                              style={{ textDecoration: 'none', color: 'inherit' }}
                            >
                              <div>
                                <div className="list-item-title">{document.Name}</div>
                                <div className="muted" style={{ marginTop: 4 }}>
                                  Modified {formatDate(document.TimeLastModified)}
                                </div>
                              </div>
                              <div className="tag">{formatBytes(document.Length)}</div>
                            </a>
                          ))}
                        </div>
                      )}
                    </div>
                  </section>
                )}

                <section className="card">
                  <div className="card-header">
                    <h2 className="card-title">Site Collections</h2>
                    <div className="muted" style={{ marginTop: 6 }}>Largest visible lists and libraries</div>
                  </div>
                  <div className="card-body">
                    {lists.length === 0 ? (
                      <div className="empty-state">No visible lists were returned from the site.</div>
                    ) : (
                      <div className="list">
                        {lists.map((item) => (
                          <div key={item.Id} className="list-item">
                            <div>
                              <div className="list-item-title">{item.Title}</div>
                              <div className="muted" style={{ marginTop: 4 }}>
                                Last modified {formatDate(item.LastItemModifiedDate)}
                              </div>
                            </div>
                            <div className="tag">
                              {item.BaseTemplate === 101 ? 'Library' : `${item.ItemCount} items`}
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </section>
              </div>

              <div className="content-stack">
                <section className="card">
                  <div className="card-header">
                    <h2 className="card-title">Profile Summary</h2>
                    <div className="muted" style={{ marginTop: 6 }}>
                      {loading ? 'Loading SharePoint data...' : 'Live SharePoint snapshot'}
                    </div>
                  </div>
                  <div className="card-body">
                    <div className="list">
                      <div className="list-item">
                        <div>
                          <div className="muted">Site</div>
                          <div className="list-item-title">{context.pageContext.web.title || 'Current site'}</div>
                        </div>
                      </div>
                      <div className="list-item">
                        <div>
                          <div className="muted">Email</div>
                          <div className="list-item-title">{currentUser?.Email || userEmail}</div>
                        </div>
                      </div>
                      <div className="list-item">
                        <div>
                          <div className="muted">Web URL</div>
                          <div className="list-item-title">{webUrl}</div>
                        </div>
                      </div>
                    </div>
                  </div>
                </section>

                {(activeTab === 'overview' || activeTab === 'team') && (
                  <section className="card">
                    <div className="card-header">
                      <h2 className="card-title">Team</h2>
                      <div className="muted" style={{ marginTop: 6 }}>People from the current SharePoint site</div>
                    </div>
                    <div className="card-body">
                      {teamMembers.length === 0 ? (
                        <div className="empty-state">No site users with email address were returned.</div>
                      ) : (
                        <div className="people-grid">
                          {teamMembers.map((member) => (
                            <div key={member.Id} className="person">
                              <div className="mini-avatar">{member.Title.slice(0, 2).toUpperCase()}</div>
                              <div>
                                <div className="list-item-title">{member.Title}</div>
                                <div className="muted" style={{ marginTop: 4 }}>
                                  {member.JobTitle || 'Team member'}
                                </div>
                                <div className="muted" style={{ marginTop: 2 }}>
                                  {member.Email}
                                </div>
                              </div>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </section>
                )}
              </div>
            </section>
          </div>
        </main>
      </div>
    </div>
  );
};

export default ProfileAdmin;
