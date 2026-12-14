import * as React from 'react';
import { useEffect, useState } from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';

import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/views";

import {
  DetailsList,
  IColumn,
  IconButton,
  Pivot,
  PivotItem
} from '@fluentui/react';

import styles from './FileFavorites.module.scss';

export interface IFileFavoritesProps {
  context: WebPartContext;
  corporateLibrary: string;
  facilityLibrary: string;
  corporateView: string;
  facilityView: string;
}

interface IFileItem {
  id: number;
  name: string;
  modified: string;
  serverRelativeUrl: string;
  libraryName: string;
  isFavorite: boolean;
}

const FAVORITES_LIST = "User File Favorites";

const FileFavorites: React.FC<IFileFavoritesProps> = ({
  context,
  corporateLibrary,
  facilityLibrary,
  corporateView,
  facilityView
}) => {

  const sp: SPFI = spfi().using(SPFx(context));

  const [items, setItems] = useState<IFileItem[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [saving, setSaving] = useState<boolean>(false);

  const userLogin: string = context.pageContext.user.loginName;

  useEffect(() => {
    loadAll();
  }, []);

  const loadAll = async () => {
    setLoading(true);
    try {
      const [corpFiles, facFiles, favorites] = await Promise.all([
        loadLibraryFromView(corporateLibrary, corporateView),
        loadLibraryFromView(facilityLibrary, facilityView),
        loadFavorites()
      ]);

      const favMap = new Map<string, boolean>();
      favorites.forEach(f => {
        favMap.set(`${f.LibraryName}|${f.FileUrl}`, true);
      });

      const merged: IFileItem[] = [
        ...corpFiles.map(f => ({
          ...f,
          isFavorite: favMap.has(`${f.libraryName}|${f.serverRelativeUrl}`)
        })),
        ...facFiles.map(f => ({
          ...f,
          isFavorite: favMap.has(`${f.libraryName}|${f.serverRelativeUrl}`)
        }))
      ];

      setItems(merged);
    } catch (e) {
      console.error("Error loading data", e);
    } finally {
      setLoading(false);
    }
  };

  const loadLibraryFromView = async (libraryName: string, viewName: string): Promise<IFileItem[]> => {
    if (!libraryName || !viewName) return [];

    const view = await sp.web.lists.getByTitle(libraryName).views.getByTitle(viewName)();
    const caml = view.ListViewXml;

    const results: any[] = await sp.web.lists
      .getByTitle(libraryName)
      .getItemsByCAMLQuery({ ViewXml: caml }, "File");

    return results.map(r => ({
      id: r.Id,
      name: r.FileLeafRef,
      modified: r.Modified,
      serverRelativeUrl: r.File.ServerRelativeUrl,
      libraryName,
      isFavorite: false
    }));
  };

  const loadFavorites = async (): Promise<any[]> => {
    try {
      const favs = await sp.web.lists
        .getByTitle(FAVORITES_LIST)
        .items
        .filter(`UserLogin eq '${userLogin.replace("'", "''")}'`)
        .select("Id", "FileUrl", "LibraryName")();

      return favs;
    } catch (e) {
      console.error("Error loading favorites", e);
      return [];
    }
  };

  const toggleFavorite = async (item: IFileItem) => {
    setSaving(true);
    try {
      const existing = await sp.web.lists
        .getByTitle(FAVORITES_LIST)
        .items
        .filter(
          `UserLogin eq '${userLogin.replace("'", "''")}' and ` +
          `LibraryName eq '${item.libraryName.replace("'", "''")}' and ` +
          `FileUrl eq '${item.serverRelativeUrl.replace("'", "''")}'`
        )
        .top(1)();

      if (existing.length > 0) {
        await sp.web.lists
          .getByTitle(FAVORITES_LIST)
          .items
          .getById(existing[0].Id)
          .delete();
      } else {
        await sp.web.lists
          .getByTitle(FAVORITES_LIST)
          .items
          .add({
            Title: item.name,
            FileUrl: item.serverRelativeUrl,
            LibraryName: item.libraryName,
            UserLogin: userLogin
          });
      }

      setItems(prev =>
        prev.map(i =>
          i.libraryName === item.libraryName &&
          i.serverRelativeUrl === item.serverRelativeUrl
            ? { ...i, isFavorite: !i.isFavorite }
            : i
        )
      );

    } catch (e) {
      console.error("Error toggling favorite", e);
    } finally {
      setSaving(false);
    }
  };

  const downloadFile = (item: IFileItem) => {
    const url = context.pageContext.web.absoluteUrl + item.serverRelativeUrl;
    window.open(url, "_blank");
  };

  const columns: IColumn[] = [
    {
      key: 'fav',
      name: '',
      minWidth: 40,
      maxWidth: 40,
      onRender: (item: IFileItem) => (
        <IconButton
          iconProps={{ iconName: item.isFavorite ? "HeartFill" : "Heart" }}
          className={`${styles.favoriteIcon} ${item.isFavorite ? styles.active : ""}`}
          title={item.isFavorite ? "Remove from favorites" : "Add to favorites"}
          onClick={() => toggleFavorite(item)}
        />
      )
    },
    {
      key: 'name',
      name: 'Title',
      fieldName: 'name',
      minWidth: 200,
      isResizable: true,
      onRender: (item: IFileItem) => (
        <span className={styles.fileName}>{item.name}</span>
      )
    },
    {
      key: 'modified',
      name: 'Modified',
      fieldName: 'modified',
      minWidth: 150,
      isResizable: true,
      onRender: (item: IFileItem) => (
        <span className={styles.modifiedDate}>
          {new Date(item.modified).toLocaleString()}
        </span>
      )
    },
    {
      key: 'download',
      name: '',
      minWidth: 40,
      maxWidth: 40,
      onRender: (item: IFileItem) => (
        <IconButton
          iconProps={{ iconName: "Download" }}
          title="Download file"
          className={styles.downloadIcon}
          onClick={() => downloadFile(item)}
        />
      )
    }
  ];

  return (
    <div className={styles.fileFavorites}>

      <div className={styles.header}>Documents & Favorites</div>

      <Pivot>

        <PivotItem headerText="Corporate">
          {loading ? (
            <div className={styles.loading}>Loading Corporate files…</div>
          ) : (
            <DetailsList
              items={items.filter(i => i.libraryName === corporateLibrary)}
              columns={columns}
            />
          )}
        </PivotItem>

        <PivotItem headerText="Facility">
          {loading ? (
            <div className={styles.loading}>Loading Facility files…</div>
          ) : (
            <DetailsList
              items={items.filter(i => i.libraryName === facilityLibrary)}
              columns={columns}
            />
          )}
        </PivotItem>

        <PivotItem headerText="Favorites ❤️">
          {loading ? (
            <div className={styles.loading}>Loading favorites…</div>
          ) : (
            <DetailsList
              items={items.filter(i => i.isFavorite)}
              columns={columns}
            />
          )}
        </PivotItem>

      </Pivot>

      {saving && <div className={styles.saving}>Updating favorites…</div>}
    </div>
  );
};

export default FileFavorites;
