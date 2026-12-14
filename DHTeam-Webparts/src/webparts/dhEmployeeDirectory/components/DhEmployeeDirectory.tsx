import * as React from 'react';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import styles from './DhEmployeeDirectory.module.scss';
import { NeutralIcon, MaleIcon, FemaleIcon } from './AvatarIcons';

export interface IDhEmployeeDirectoryProps {
  graphClient: MSGraphClientV3;
}

export interface IEmployee {
  id: string;
  displayName: string;
  jobTitle?: string;
  gender?: string;
  mail?: string;
  userPrincipalName?: string;
  phone?: string;
  photoUrl?: string | null;
}

const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');

const DhEmployeeDirectory: React.FC<IDhEmployeeDirectoryProps> = ({ graphClient }) => {
  const [employees, setEmployees] = React.useState<IEmployee[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [nextLink, setNextLink] = React.useState<string | null>(null);
  const [prevLinks, setPrevLinks] = React.useState<string[]>([]);
  const [searchText, setSearchText] = React.useState('');
  const [activeLetter, setActiveLetter] = React.useState<string | null>(null);

  React.useEffect(() => {
    loadInitial();
  }, []);

  // ---------- PHOTO ----------
  const getUserPhoto = async (userId: string): Promise<string | null> => {
    try {
      const arrayBuffer = await graphClient
        .api(`/users/${userId}/photo/$value`)
        .get();

      const blob = new Blob([arrayBuffer], { type: 'image/jpeg' });
      return URL.createObjectURL(blob);
    } catch {
      return null;
    }
  };

  const mapUsersWithPhotos = async (rawUsers: any[]): Promise<IEmployee[]> => {
    return Promise.all(
      rawUsers.map(async (u) => ({
        id: u.id,
        displayName: u.displayName,
        jobTitle: u.jobTitle,
        gender: u.gender,
        mail: u.mail,
        userPrincipalName: u.userPrincipalName,
        phone: u.mobilePhone || (u.businessPhones?.length ? u.businessPhones[0] : ''),
        photoUrl: await getUserPhoto(u.id)
      }))
    );
  };

  // ---------- INITIAL LOAD ----------
  const loadInitial = async () => {
    setLoading(true);
    try {
      const res: any = await graphClient
        .api('/users')
        .filter('accountEnabled eq true')
        .select('id,displayName,jobTitle,mail,userPrincipalName,mobilePhone,businessPhones')
        .top(9)
        .get();

      const mapped = await mapUsersWithPhotos(res.value || []);
      setEmployees(mapped);
      setNextLink(res['@odata.nextLink'] || null);
      setPrevLinks([]);
    } finally {
      setLoading(false);
    }
  };

  // ---------- PAGINATION ----------
  const loadNext = async () => {
    if (!nextLink) return;
    setLoading(true);
    try {
      const res: any = await graphClient.api(nextLink).get();
      setPrevLinks([...prevLinks, nextLink]);
      setEmployees(await mapUsersWithPhotos(res.value || []));
      setNextLink(res['@odata.nextLink'] || null);
    } finally {
      setLoading(false);
    }
  };

  const loadPrev = async () => {
    if (prevLinks.length === 0) return;

    const last = prevLinks[prevLinks.length - 1];
    const newPrev = prevLinks.slice(0, -1);

    setLoading(true);
    try {
      const res: any = await graphClient.api(last).get();
      setEmployees(await mapUsersWithPhotos(res.value || []));
      setNextLink(res['@odata.nextLink'] || null);
      setPrevLinks(newPrev);
    } finally {
      setLoading(false);
    }
  };

  // ---------- TEXTBOX SEARCH (STARTS AFTER 3 CHARACTERS) ----------
  const searchByText = async (text: string) => {
    if (text.length < 3) return;

    setActiveLetter(null);
    setLoading(true);

    try {
      const safe = text.replace(/'/g, "''");

      const res: any = await graphClient
        .api('/users')
        .filter(`(accountEnabled eq true) and startswith(displayName,'${safe}')`)
        .select('id,displayName,jobTitle,mail,userPrincipalName,mobilePhone,businessPhones')
        .top(9)
        .get();

      const mapped = await mapUsersWithPhotos(res.value || []);
      setEmployees(mapped);
      setNextLink(res['@odata.nextLink'] || null);
      setPrevLinks([]);

    } finally {
      setLoading(false);
    }
  };

  // ---------- A–Z SEARCH ----------
  const searchByLetter = async (letter: string | null) => {
    setActiveLetter(letter);
    setSearchText('');

    if (!letter) {
      loadInitial();
      return;
    }

    setLoading(true);
    try {
      const res: any = await graphClient
        .api('/users')
        .filter(`(accountEnabled eq true) and startswith(displayName,'${letter}')`)
        .select('id,displayName,jobTitle,mail,userPrincipalName,mobilePhone,businessPhones')
        .top(9)
        .get();

      const mapped = await mapUsersWithPhotos(res.value || []);
      setEmployees(mapped);
      setNextLink(res['@odata.nextLink'] || null);
      setPrevLinks([]);
    } finally {
      setLoading(false);
    }
  };

  // ---------- UI ----------
  return (
    <div className={styles.dhEmployeeDirectory}>
      {/* SEARCH BAR */}
      <div className="search-section py-4 px-4 text-center">
        <form className="Ed_searcform" onSubmit={(e) => e.preventDefault()}>
          <input
            className="Ed_searchInput"
            type="search"
            placeholder="Search name"
            value={searchText}
            onChange={(e) => {
              const value = e.target.value;
              setSearchText(value);

              if (value.length >= 3) {
                searchByText(value);
              }

              if (value.length === 0) {
                loadInitial();
              }
            }}
          />
          <button
            type="button"
            className="search-button"
            onClick={() => searchByText(searchText)}
          >
            <img className="noImg"
              src="https://dubaihealthae.sharepoint.com/sites/DEV-DubaiHealth/Assets/DubaiHealth/images/search.svg"
              alt="Search"
            />
          </button>
        </form>

        {/* A–Z BAR */}
        <div className="dir-letters py-2">
          {letters.map((l) => (
            <a
              key={l}
              href="#"
              onClick={(e) => {
                e.preventDefault();
                searchByLetter(l);
              }}
              style={
                activeLetter === l
                  ? { border: '1px solid #32affc', borderRadius: 5 }
                  : {}
              }
            >
              {l}
            </a>
          ))}

          <a
            href="#"
            onClick={(e) => {
              e.preventDefault();
              setSearchText('');
              setActiveLetter(null);
              loadInitial();
            }}
          >
            Show All
          </a>
        </div>
      </div>

      {/* EMPLOYEE LIST */}
      <div className="row py-4 px-4">
        {loading && <div>Loading...</div>}
        {!loading && employees.length === 0 && <div>No employees found.</div>}


        <div className="row">
          {!loading &&
            employees.map((emp) => (
              <div className="col-lg-4 col-sm-12" key={emp.id}>
                <div className="profile-head EdList_item">
                  <div className="thumbnail">
                    {emp.photoUrl ? (
                      <img className="azureImg" src={emp.photoUrl} alt={emp.displayName} />
                    ) : emp.gender?.toLowerCase() === 'female' ? (
                      <FemaleIcon />
                    ) : emp.gender?.toLowerCase() === 'male' ? (
                      <MaleIcon />
                    ) : (
                      <NeutralIcon />
                    )}
                  </div>

                  <div className="infos">
                    <span className="fw-bold " title={emp.displayName}>
                      {emp.displayName}
                    </span>

                    <h4 className="designation " title={emp.jobTitle || ''}>
                      {emp.jobTitle || ''}
                    </h4>

                    {/* <h4 className="designation trimText" title={emp.mail || ''}>
                      {emp.mail || ''}
                    </h4>

                    <h4 className="designation trimText" title={emp.phone || ''}>
                      {emp.phone || ''}
                    </h4> */}
                  </div>
                </div>
              </div>
            ))}
        </div>

      </div>

      {/* PAGINATION */}
      <div className="text-center py-4">
        <button
          disabled={prevLinks.length === 0}
          onClick={loadPrev}
          className="btn btn-primary mx-2"
        >
          Previous
        </button>

        <button
          disabled={!nextLink}
          onClick={loadNext}
          className="btn btn-primary mx-2"
        >
          Next
        </button>
      </div>
    </div>
  );
};

export default DhEmployeeDirectory;
