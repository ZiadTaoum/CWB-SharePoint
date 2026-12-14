import * as React from 'react';
import { IDhMenuProps } from './IDhMenuProps';
import styles from './DhMenu.module.scss';

const DhMenu: React.FC<IDhMenuProps> = ({ context }) => {

  const [openMenu, setOpenMenu] = React.useState<string | null>(null);

  const toggleMenu = (menu: string) => {
    setOpenMenu(prev => (prev === menu ? null : menu));
  };

  const closeAll = () => setOpenMenu(null);

  React.useEffect(() => {
    document.addEventListener("click", closeAll);
    return () => document.removeEventListener("click", closeAll);
  }, []);

  return (
    <nav className={`navbar navbar-expand-lg ${styles.customNavbar}`}>
      <div className="container-fluid">

        <button className="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#dhMenu">
          ☰
        </button>

        <div className="collapse navbar-collapse" id="dhMenu">
          <ul className="navbar-nav ms-auto">

            <li className="nav-item">
              <a className="nav-link"
                href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/SitePages/NewHome.aspx">
                Home
              </a>
            </li>

            <li
              className={`${styles.dropdownCustom} ${openMenu === "workspaces" ? styles.open : ""}`}
              onClick={(e) => e.stopPropagation()}
            >
              <button
                className={styles.dropdownToggleCustom}
                aria-expanded={openMenu === "workspaces"}
                onClick={() => toggleMenu("workspaces")}
              >
                Workspaces <span className={styles.arrow}></span>
              </button>

              <ul className={styles.submenu}>
                <li><a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/Hr/SitePages/NewHome.aspx">HR Workspace</a></li>
                <li><a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/It/SitePages/NewHome.aspx">IT Workspace</a></li>
                <li><a href="#">Marcom Workspace</a></li>
              </ul>
            </li>

            <li className="nav-item">
              <a className="nav-link"
                href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/SitePages/Policies.aspx">
                Resource Center
              </a>
            </li>

          </ul>
        </div>
      </div>
    </nav>
  );
};

export default DhMenu;
