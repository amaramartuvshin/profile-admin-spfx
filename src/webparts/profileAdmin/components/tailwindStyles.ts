export const tailwindStyles = `
  .profile-admin-shell {
    min-height: 100vh;
    background: #f5f7fb;
    color: #1f2d3d;
    font-family: "Segoe UI", Arial, sans-serif;
  }

  .topbar {
    height: 68px;
    background: #ffffff;
    border-bottom: 1px solid #e6ebf2;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 0 24px;
    position: sticky;
    top: 0;
    z-index: 3;
  }

  .topbar-brand {
    display: flex;
    align-items: center;
    gap: 14px;
    font-weight: 700;
  }

  .brand-badge {
    width: 38px;
    height: 38px;
    border-radius: 12px;
    background: #ffb74d;
    color: #ffffff;
    display: grid;
    place-items: center;
    font-weight: 800;
  }

  .topbar-right {
    display: flex;
    align-items: center;
    gap: 14px;
  }

  .search-box {
    min-width: 280px;
    border: 1px solid #d8e0eb;
    background: #f9fbfd;
    border-radius: 999px;
    padding: 10px 16px;
    color: #65748b;
  }

  .layout {
    display: grid;
    grid-template-columns: 264px minmax(0, 1fr);
    min-height: calc(100vh - 68px);
  }

  .sidebar {
    background: #ffffff;
    border-right: 1px solid #e6ebf2;
    padding: 22px 18px;
  }

  .sidebar-title {
    font-size: 0.76rem;
    letter-spacing: 0.18em;
    text-transform: uppercase;
    color: #9aa8ba;
    margin: 0 0 14px;
  }

  .nav-list {
    display: grid;
    gap: 8px;
  }

  .nav-item {
    border: 0;
    background: transparent;
    border-radius: 12px;
    padding: 12px 14px;
    text-align: left;
    font-weight: 600;
    color: #536277;
    cursor: pointer;
  }

  .nav-item.active,
  .nav-item:hover {
    background: #eef3ff;
    color: #3563e9;
  }

  .sidebar-card {
    margin-top: 24px;
    border-radius: 18px;
    background: linear-gradient(135deg, #3563e9, #5f87ff);
    color: #ffffff;
    padding: 18px;
  }

  .main {
    padding: 24px;
  }

  .content-stack {
    display: grid;
    gap: 24px;
  }

  .cover-card,
  .card {
    background: #ffffff;
    border: 1px solid #e6ebf2;
    border-radius: 18px;
    overflow: hidden;
    box-shadow: 0 10px 30px rgba(31, 45, 61, 0.05);
  }

  .cover-top {
    height: 180px;
    background:
      linear-gradient(115deg, rgba(255,255,255,0.16), rgba(255,255,255,0)),
      linear-gradient(135deg, #ffb74d, #ff8a65);
    position: relative;
  }

  .cover-body {
    padding: 0 24px 24px;
  }

  .profile-row {
    display: flex;
    justify-content: space-between;
    gap: 20px;
    align-items: flex-end;
    margin-top: -42px;
    flex-wrap: wrap;
  }

  .profile-main {
    display: flex;
    gap: 18px;
    align-items: flex-end;
  }

  .avatar {
    width: 96px;
    height: 96px;
    border-radius: 20px;
    background: linear-gradient(135deg, #49b7a5, #7fdad0);
    border: 5px solid #ffffff;
    display: grid;
    place-items: center;
    color: #ffffff;
    font-size: 2rem;
    font-weight: 800;
    box-shadow: 0 14px 28px rgba(73, 183, 165, 0.24);
  }

  .profile-name {
    margin: 0;
    font-size: 2rem;
    line-height: 1.05;
  }

  .muted {
    color: #7c8ca1;
  }

  .chip-row {
    display: flex;
    gap: 10px;
    flex-wrap: wrap;
    margin-top: 16px;
  }

  .chip {
    padding: 8px 12px;
    border-radius: 999px;
    background: #f2f6fb;
    color: #5d6b7d;
    font-size: 0.82rem;
    font-weight: 600;
  }

  .button-primary,
  .button-secondary {
    border-radius: 12px;
    padding: 11px 16px;
    font-weight: 700;
    cursor: pointer;
    border: 1px solid transparent;
  }

  .button-primary {
    background: #3563e9;
    color: #ffffff;
  }

  .button-secondary {
    background: #ffffff;
    color: #3563e9;
    border-color: #cfdaf5;
  }

  .tabs {
    display: flex;
    gap: 8px;
    border-top: 1px solid #edf2f8;
    margin-top: 22px;
    padding-top: 18px;
    flex-wrap: wrap;
  }

  .tab {
    border: 0;
    background: transparent;
    color: #6c7b90;
    font-weight: 700;
    padding: 10px 14px;
    border-radius: 10px;
    cursor: pointer;
  }

  .tab.active,
  .tab:hover {
    background: #eef3ff;
    color: #3563e9;
  }

  .stats-grid {
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 18px;
  }

  .stat-card {
    padding: 20px;
  }

  .stat-value {
    font-size: 1.9rem;
    font-weight: 800;
    margin: 10px 0 4px;
  }

  .two-col {
    display: grid;
    grid-template-columns: minmax(0, 1.4fr) minmax(320px, 0.9fr);
    gap: 24px;
  }

  .card-header {
    padding: 20px 22px 0;
  }

  .card-title {
    margin: 0;
    font-size: 1.1rem;
  }

  .card-body {
    padding: 20px 22px 22px;
  }

  .list {
    display: grid;
    gap: 14px;
  }

  .list-item {
    display: flex;
    justify-content: space-between;
    gap: 14px;
    align-items: center;
    border: 1px solid #eef2f7;
    border-radius: 14px;
    padding: 14px 16px;
    background: #fbfcfe;
  }

  .list-item-title {
    font-weight: 700;
  }

  .tag {
    padding: 7px 10px;
    border-radius: 999px;
    background: #eaf7f5;
    color: #2b8a7d;
    font-size: 0.76rem;
    font-weight: 700;
  }

  .people-grid {
    display: grid;
    gap: 14px;
  }

  .person {
    display: flex;
    gap: 12px;
    align-items: center;
    padding: 12px 0;
    border-bottom: 1px solid #edf2f8;
  }

  .person:last-child {
    border-bottom: 0;
  }

  .mini-avatar {
    width: 46px;
    height: 46px;
    border-radius: 14px;
    background: #eef3ff;
    color: #3563e9;
    display: grid;
    place-items: center;
    font-weight: 800;
  }

  .empty-state {
    border: 1px dashed #d9e2ef;
    border-radius: 14px;
    padding: 20px;
    text-align: center;
    color: #7c8ca1;
    background: #fbfcfe;
  }

  @media (max-width: 1180px) {
    .layout,
    .two-col,
    .stats-grid {
      grid-template-columns: 1fr;
    }

    .sidebar {
      display: none;
    }
  }
`;
