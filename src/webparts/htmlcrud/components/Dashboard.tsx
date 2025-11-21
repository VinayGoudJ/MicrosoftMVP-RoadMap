import * as React from 'react';
import { useState, useEffect, useCallback } from 'react';
import styles from './Htmlcrud.module.scss';
import type { IHtmlcrudProps } from './IHtmlcrudProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import {
  TextField,
  PrimaryButton,
  DefaultButton,
  DetailsList,
  DetailsListLayoutMode,
  IColumn,
  SearchBox
} from '@fluentui/react';

interface IContactItem {
  id: number;
  name: string;
  email: string;
  phone: string;
  message: string;
}

const Htmlcrud: React.FC<IHtmlcrudProps> = (props) => {
  const listName: string = "contactList"; // SharePoint list name

  // ------------ FORM STATE ------------
  const [name, setName] = useState<string>("");
  const [email, setEmail] = useState<string>("");
  const [phone, setPhone] = useState<string>("");
  const [message, setMessage] = useState<string>("");

  // ------------ DATA STATE ------------
  const [items, setItems] = useState<IContactItem[]>([]);
  const [editItemId, setEditItemId] = useState<number | null>(null);

  // ------------ UI STATE ------------
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  // search + pagination + sorting
  const [searchTerm, setSearchTerm] = useState<string>("");
  const [currentPage, setCurrentPage] = useState<number>(1);
  const pageSize: number = 5;

  const [sortKey, setSortKey] = useState<keyof IContactItem | null>(null);
  const [isSortDesc, setIsSortDesc] = useState<boolean>(false);

  // ------------ GET ITEMS (READ) ------------
  const getItems = useCallback((): void => {
    setIsLoading(true);
    setError(null);

    const url: string =
      `${props.siteUrl}/_api/web/lists/getbytitle('${listName}')/items` +
      `?$select=Id,Title,Email,Phone,Message&$orderby=Id desc`;

    props.spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: any) => {
        const mapped: IContactItem[] = data.value.map((item: any) => ({
          id: item.Id,
          name: item.Title,
          email: item.Email,
          phone: item.Phone,
          message: item.Message
        }));
        setItems(mapped);
        setIsLoading(false);
        setCurrentPage(1); // reset to first page on reload
      })
      .catch((err: any) => {
        console.error("Error fetching items", err);
        setError("Error fetching items from SharePoint.");
        setIsLoading(false);
      });
  }, [props.siteUrl, props.spHttpClient]);

  // componentDidMount
  useEffect(() => {
    getItems();
  }, [getItems]);

  // ------------ CREATE (POST) ------------
  const createItem = useCallback((entry: Omit<IContactItem, "id">): void => {
    const url: string =
      `${props.siteUrl}/_api/web/lists/getbytitle('${listName}')/items`;

    const body: any = {
      Title: entry.name,
      Email: entry.email,
      Phone: entry.phone,
      Message: entry.message
    };

    props.spHttpClient
      .post(url, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify(body)
      })
      .then(() => {
        getItems();
      })
      .catch(error => {
        console.error("Error creating item", error);
        setError("Error creating item.");
      });
  }, [props.siteUrl, props.spHttpClient, getItems]);

  // ------------ UPDATE (MERGE) ------------
  const updateItem = useCallback((id: number, entry: Omit<IContactItem, "id">): void => {
    const url: string =
      `${props.siteUrl}/_api/web/lists/getbytitle('${listName}')/items(${id})`;

    const body: any = {
      Title: entry.name,
      Email: entry.email,
      Phone: entry.phone,
      Message: entry.message
    };

    props.spHttpClient
      .post(url, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: JSON.stringify(body)
      })
      .then(() => {
        getItems();
      })
      .catch(error => {
        console.error("Error updating item", error);
        setError("Error updating item.");
      });
  }, [props.siteUrl, props.spHttpClient, getItems]);

  // ------------ DELETE ------------
  const deleteItem = useCallback((id: number): void => {
    const url: string =
      `${props.siteUrl}/_api/web/lists/getbytitle('${listName}')/items(${id})`;

    props.spHttpClient
      .post(url, SPHttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE'
        }
      })
      .then(() => {
        getItems();
      })
      .catch(error => {
        console.error("Error deleting item", error);
        setError("Error deleting item.");
      });
  }, [props.siteUrl, props.spHttpClient, getItems]);

  // ------------ HANDLERS (FORM) ------------
  const handleSubmit = (): void => {
    if (!name || !email || !phone || !message) {
      alert("Please fill all fields.");
      return;
    }

    const entry = { name, email, phone, message };

    if (editItemId !== null) {
      updateItem(editItemId, entry);
      setEditItemId(null);
    } else {
      createItem(entry);
    }

    handleReset();
  };

  const handleEdit = (item: IContactItem): void => {
    setName(item.name);
    setEmail(item.email);
    setPhone(item.phone);
    setMessage(item.message);
    setEditItemId(item.id);
  };

  const handleDelete = (item: IContactItem): void => {
    deleteItem(item.id);
    if (editItemId === item.id) {
      handleReset();
    }
  };

  const handleReset = (): void => {
    setName("");
    setEmail("");
    setPhone("");
    setMessage("");
    setEditItemId(null);
  };

  // ------------ SEARCH / FILTER / SORT / PAGE ------------
  const handleSearchChange = (_: any, value?: string): void => {
    setSearchTerm(value || "");
    setCurrentPage(1);
  };

  const filteredItems = items.filter(i => {
    const term = searchTerm.toLowerCase();
    return (
      i.name.toLowerCase().indexOf(term) !== -1 ||
      i.email.toLowerCase().indexOf(term) !== -1 ||
      i.phone.toLowerCase().indexOf(term) !== -1 ||
      i.message.toLowerCase().indexOf(term) !== -1
    );
  });

  let viewItems = [...filteredItems];

  if (sortKey) {
    viewItems.sort((a, b) => {
      const av = a[sortKey] || "";
      const bv = b[sortKey] || "";
      if (av < bv) return isSortDesc ? 1 : -1;
      if (av > bv) return isSortDesc ? -1 : 1;
      return 0;
    });
  }

  const totalPages = Math.max(1, Math.ceil(viewItems.length / pageSize));
  const safePage = Math.min(currentPage, totalPages);
  const startIndex = (safePage - 1) * pageSize;
  const pagedItems = viewItems.slice(startIndex, startIndex + pageSize);

  // ------------ DASHBOARD STATS ------------
  const totalContacts = items.length;
  const filteredContacts = filteredItems.length;
  const emailDomains = items
    .map(i => (i.email.split('@')[1] || "").toLowerCase())
    .filter(d => d !== "");
  const uniqueDomains = new Set(emailDomains).size;
  const currentPageCount = pagedItems.length;

  const onColumnClick = (
    _ev: React.MouseEvent<HTMLElement>,
    column: IColumn
  ): void => {
    const field = column.fieldName as keyof IContactItem;

    if (sortKey === field) {
      setIsSortDesc(!isSortDesc);
    } else {
      setSortKey(field);
      setIsSortDesc(false);
    }
  };

  // ------------ COLUMNS FOR DETAILSLIST ------------
  const columns: IColumn[] = [
    {
      key: 'col_name',
      name: 'Name',
      fieldName: 'name',
      isResizable: true,
      isSorted: sortKey === 'name',
      isSortedDescending: isSortDesc,
      onColumnClick: onColumnClick,
      minWidth: 100
    },
    {
      key: 'col_email',
      name: 'Email',
      fieldName: 'email',
      isResizable: true,
      isSorted: sortKey === 'email',
      isSortedDescending: isSortDesc,
      onColumnClick: onColumnClick,
      minWidth: 150
    },
    {
      key: 'col_phone',
      name: 'Phone',
      fieldName: 'phone',
      isResizable: true,
      isSorted: sortKey === 'phone',
      isSortedDescending: isSortDesc,
      onColumnClick: onColumnClick,
      minWidth: 90
    },
    {
      key: 'col_message',
      name: 'Message',
      fieldName: 'message',
      isResizable: true,
      isSorted: sortKey === 'message',
      isSortedDescending: isSortDesc,
      onColumnClick: onColumnClick,
      minWidth: 150
    },
    {
      key: 'col_actions',
      name: 'Actions',
      fieldName: 'actions',
      minWidth: 180,
      onRender: (item?: IContactItem) => (
        <>
          <PrimaryButton
            text="Edit"
            onClick={() => handleEdit(item!)}
            style={{ marginRight: 8 }}
          />
          <DefaultButton
            text="Delete"
            onClick={() => handleDelete(item!)}
          />
        </>
      )
    }
  ];

  // ------------ RENDER ------------
  const { hasTeamsContext } = props;

  return (
    <section className={`${styles.htmlcrud} ${hasTeamsContext ? styles.teams : ''}`}>
      <div className={styles.container}>
        <h2>React Hooks + Fluent UI CRUD – Contacts</h2>

        {isLoading && <p>Loading items...</p>}
        {error && <p style={{ color: 'red' }}>{error}</p>}

        {/* DASHBOARD */}
        <div className={styles.row}>
          <div className={styles.card}>
            <div>Total Contacts</div>
            <div>{totalContacts}</div>
          </div>
          <div className={styles.card}>
            <div>Matching Search</div>
            <div>{filteredContacts}</div>
          </div>
          <div className={styles.card}>
            <div>Current Page Items</div>
            <div>{currentPageCount}</div>
          </div>
          <div className={styles.card}>
            <div>Unique Email Domains</div>
            <div>{uniqueDomains}</div>
          </div>
        </div>

        {/* FORM */}
        <div className={styles.form}>
          <TextField
            label="Name"
            value={name}
            onChange={(_, val) => setName(val || "")}
          />

          <TextField
            label="Email"
            value={email}
            onChange={(_, val) => setEmail(val || "")}
          />

          <TextField
            label="Phone"
            value={phone}
            onChange={(_, val) => setPhone(val || "")}
          />

          <TextField
            label="Message"
            multiline
            rows={3}
            value={message}
            onChange={(_, val) => setMessage(val || "")}
          />

          <div className={styles.actions}>
            <PrimaryButton
              text={editItemId !== null ? "Update" : "Add"}
              onClick={handleSubmit}
              style={{ marginRight: 8 }}
            />
            <DefaultButton
              text="Reset"
              onClick={handleReset}
            />
          </div>
        </div>

        {/* SEARCH */}
        <SearchBox
          placeholder="Search contacts..."
          onChange={handleSearchChange}
          value={searchTerm}
          styles={{ root: { maxWidth: 300, marginTop: 16, marginBottom: 8 } }}
        />

        {/* LIST */}
        <h3>Submitted Records</h3>

        {pagedItems.length === 0 ? (
          <p>No records found.</p>
        ) : (
          <DetailsList
            items={pagedItems}
            columns={columns}
            layoutMode={DetailsListLayoutMode.justified}
            selectionMode={0}
          />
        )}

        {/* PAGINATION */}
        <div style={{ marginTop: 10 }}>
          <DefaultButton
            text="Prev"
            disabled={safePage === 1}
            onClick={() => setCurrentPage(safePage - 1)}
            style={{ marginRight: 8 }}
          />
          <DefaultButton
            text="Next"
            disabled={safePage === totalPages}
            onClick={() => setCurrentPage(safePage + 1)}
          />
          <span style={{ marginLeft: 15 }}>
            Page {safePage} of {totalPages}
          </span>
        </div>
      </div>
    </section>
  );
};

export default Htmlcrud;
