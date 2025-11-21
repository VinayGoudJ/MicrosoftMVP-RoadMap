// import * as React from 'react';
// import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

// //import styles from './Htmlcrud.module.scss';
// import styles from './Htmlcrud.module.scss';
// import type { IHtmlcrudProps } from './IHtmlcrudProps';
// import { escape } from '@microsoft/sp-lodash-subset';


// interface IHtmlcrudState {
//   name: string;
//   email: string;
//   phone: string;
//   message: string;
//   items: { id: number; name: string; email: string; phone: string; message: string }[];
//   editIndex: number | null;
// }


// export default class Htmlcrud extends React.Component<IHtmlcrudProps, IHtmlcrudState> {

//   private _listName: string = "contactList";

//   constructor(props: IHtmlcrudProps) {
//     super(props);
//     console.log("Constructor called in Htmlcrud component");


//     this.state = {
//       name: "",
//       email: "",
//       phone: "",
//       message: "",
//       items: [],
//       editIndex: null
//     };

//     this.handleSubmit = this.handleSubmit.bind(this);
//     this.handleEdit = this.handleEdit.bind(this);
//     this.handleDelete = this.handleDelete.bind(this);
//     this.handleReset = this.handleReset.bind(this);
//   }

//     private handleSubmit(e: React.FormEvent<HTMLFormElement>): void {
//     e.preventDefault();

//     const { name, email, phone, message, items, editIndex } = this.state;

//     if (!name || !email || !phone || !message) {
//       alert("Please fill all fields.");
//       return;
//     }

//     const newEntry = { name, email, phone, message };

//     if (editIndex !== null) {
//       // UPDATE existing row
//       const currentItem = items[editIndex];
//        this._updateItem(currentItem.id, newEntry);
//     this.setState({ editIndex: null });
//      } else {
//     this._createItem(newEntry);
//   }

//     // Reset form
//     this.setState({
//       name: "",
//       email: "",
//       phone: "",
//       message: ""
//     });
//   }

//   private handleEdit(index: number): void {
//     const item = this.state.items[index];
//     this.setState({
//       name: item.name,
//       email: item.email,
//       phone: item.phone,
//       message: item.message,
//       editIndex: index
//     });
//   }

//   private handleDelete(index: number): void {
//     const item = this.state.items[index];
//     this._deleteItem(item.id);

//     // If deleted row is the one being edited, reset form
//     if (this.state.editIndex === index) {
//       this.handleReset();
//     }
//   }

//   private handleReset(): void {
//     this.setState({
//       name: "",
//       email: "",
//       phone: "",
//       message: "",
//       editIndex: null
//     });
//   }

//   public render(): React.ReactElement<IHtmlcrudProps> {

//     console.log("Rendering Htmlcrud component");
//     const {
//       description,
//       isDarkTheme,
//       environmentMessage,
//       hasTeamsContext,
//       userDisplayName
//     } = this.props;

//        const {
//       name,
//       email,
//       phone,
//       message,
//       items,
//       editIndex
//     } = this.state;

//     return (
//       <section className={`${styles.htmlcrud} ${hasTeamsContext ? styles.teams : ''}`}>
//         <div className={styles.welcome}>
//           <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
//           <h2>Well done, {escape(userDisplayName)}!</h2>
//           <div>{environmentMessage}</div>
//           <div>Web part property value: <strong>{escape(description)}</strong></div>
//         </div>
//         <div className={styles.container}>
//           <h2>React CRUD – Contact Form</h2>

//           <form onSubmit={this.handleSubmit} className={styles.form}>
//             <div className={styles.row}>
//               <label>Name</label>
//               <input
//                 type="text"
//                 value={name}
//                 onChange={e => this.setState({ name: e.target.value })}
//               />
//             </div>

//             <div className={styles.row}>
//               <label>Email</label>
//               <input
//                 type="email"
//                 value={email}
//                 onChange={e => this.setState({ email: e.target.value })}
//               />
//             </div>

//             <div className={styles.row}>
//               <label>Phone</label>
//               <input
//                 type="text"
//                 value={phone}
//                 onChange={e => this.setState({ phone: e.target.value })}
//               />
//             </div>

//             <div className={styles.row}>
//               <label>Message</label>
//               <textarea
//                 value={message}
//                 onChange={e => this.setState({ message: e.target.value })}
//               />
//             </div>

//             <div className={styles.actions}>
//               <button type="submit">
//                 {editIndex !== null ? "Update" : "Add"}
//               </button>
//               <button type="button" onClick={this.handleReset}>
//                 Reset
//               </button>
//             </div>
//           </form>

//           <h3>Submitted Records</h3>

//           {items.length === 0 ? (
//             <p>No records found.</p>
//           ) : (
//             <table className={styles.table}>
//               <thead>
//                 <tr>
//                   <th>Name</th>
//                   <th>Email</th>
//                   <th>Phone</th>
//                   <th>Message</th>
//                   <th>Actions</th>
//                 </tr>
//               </thead>
//               <tbody>
//                 {items.map((item, index) => (
//                   <tr key={index}>
//                      <td>
//                       <button type="button" onClick={() => this.handleEdit(index)}>
//                         Edit
//                       </button>
//                       <button type="button" onClick={() => this.handleDelete(index)}>
//                         Delete
//                       </button>
//                     </td>
//                     <td>{item.name}</td>
//                     <td>{item.email}</td>
//                     <td>{item.phone}</td>
//                     <td>{item.message}</td>
                   
//                   </tr>
//                 ))}
//               </tbody>
//             </table>
//           )}
//         </div>
//       </section>
//     );
//   }

//   public componentDidMount(): void {
//     console.log("componentDidMount called in Htmlcrud component");
//      this._getItems();
//   }

//   private _getItems(): void {
//   const url: string =
//     `${this.props.siteUrl}/_api/web/lists/getbytitle('${this._listName}')/items` +
//     `?$select=Id,Title,Email,Phone,Message&$orderby=Id desc`;

//   this.props.spHttpClient
//     .get(url, SPHttpClient.configurations.v1)
//     .then((response: SPHttpClientResponse) => response.json())
//     .then((data: any) => {
//       const items = data.value.map((item: any) => ({
//         id: item.Id,
//         name: item.Title,
//         email: item.Email,
//         phone: item.Phone,
//         message: item.Message
//       }));

//       this.setState({ items });
//     })
//     .catch((error: any) => {
//       console.error("Error fetching items", error);
//     });
// }

// private _createItem(entry: { name: string; email: string; phone: string; message: string }): void {
//   const url: string =
//     `${this.props.siteUrl}/_api/web/lists/getbytitle('${this._listName}')/items`;

//   const body: any = {
//     Title: entry.name,
//     Email: entry.email,
//     Phone: entry.phone,
//     Message: entry.message
//   };

//   this.props.spHttpClient
//     .post(url, SPHttpClient.configurations.v1, {
//       headers: {
//         'Accept': 'application/json;odata=nometadata',
//         'Content-type': 'application/json;odata=nometadata'
//       },
//       body: JSON.stringify(body)
//     })
//     .then(() => {
//       this._getItems(); // refresh list
//     })
//     .catch(error => console.error("Error creating item", error));
// }

// private _updateItem(id: number, entry: { name: string; email: string; phone: string; message: string }): void {
//   const url: string =
//     `${this.props.siteUrl}/_api/web/lists/getbytitle('${this._listName}')/items(${id})`;

//   const body: any = {
//     Title: entry.name,
//     Email: entry.email,
//     Phone: entry.phone,
//     Message: entry.message
//   };

//   this.props.spHttpClient
//     .post(url, SPHttpClient.configurations.v1, {
//       headers: {
//         'Accept': 'application/json;odata=nometadata',
//         'Content-type': 'application/json;odata=nometadata',
//         'IF-MATCH': '*',
//         'X-HTTP-Method': 'MERGE'
//       },
//       body: JSON.stringify(body)
//     })
//     .then(() => {
//       this._getItems();
//     })
//     .catch(error => console.error("Error updating item", error));
// }

// private _deleteItem(id: number): void {
//   const url: string =
//     `${this.props.siteUrl}/_api/web/lists/getbytitle('${this._listName}')/items(${id})`;

//   this.props.spHttpClient
//     .post(url, SPHttpClient.configurations.v1, {
//       headers: {
//         'Accept': 'application/json;odata=nometadata',
//         'Content-type': 'application/json;odata=nometadata',
//         'IF-MATCH': '*',
//         'X-HTTP-Method': 'DELETE'
//       }
//     })
//     .then(() => {
//       this._getItems();
//     })
//     .catch(error => console.error("Error deleting item", error));
// }


//   public componentDidUpdate(): void {
//     console.log("componentDidUpdate called in Htmlcrud component");
//   }

//   public componentWillUnmount(): void {
//     console.log("componentWillUnmount called in Htmlcrud component");
//   }
// }

import * as React from 'react';
import { useState, useEffect, useCallback } from 'react';
import styles from './Htmlcrud.module.scss';
import type { IHtmlcrudProps } from './IHtmlcrudProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
// import { escape } from '@microsoft/sp-lodash-subset'; // Only if you need it

interface IContactItem {
  id: number;
  name: string;
  email: string;
  phone: string;
  message: string;
}

const Htmlcrud: React.FC<IHtmlcrudProps> = (props) => {

  const listName: string = "contactList"; // Your SharePoint list name

  // ------------------- STATE -------------------
  const [name, setName] = useState<string>("");
  const [email, setEmail] = useState<string>("");
  const [phone, setPhone] = useState<string>("");
  const [message, setMessage] = useState<string>("");

  const [items, setItems] = useState<IContactItem[]>([]);
  const [editIndex, setEditIndex] = useState<number | null>(null);

  // Optional: loading / error state
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  // ------------------- GET ITEMS (READ) -------------------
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
      })
      .catch((err: any) => {
        console.error("Error fetching items", err);
        setError("Error fetching items from SharePoint.");
        setIsLoading(false);
      });
  }, [props.siteUrl, props.spHttpClient]);

  // componentDidMount equivalent
  useEffect(() => {
    getItems();
  }, [getItems]);

  // ------------------- CREATE (POST) -------------------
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
        getItems(); // refresh from SharePoint
      })
      .catch(error => {
        console.error("Error creating item", error);
        setError("Error creating item.");
      });
  }, [props.siteUrl, props.spHttpClient, getItems]);

  // ------------------- UPDATE (MERGE) -------------------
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

  // ------------------- DELETE -------------------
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

  // ------------------- HANDLERS (FORM + TABLE) -------------------
  const handleSubmit = (e: React.FormEvent<HTMLFormElement>): void => {
    e.preventDefault();

    if (!name || !email || !phone || !message) {
      alert("Please fill all fields.");
      return;
    }

    const newEntry = { name, email, phone, message };

    if (editIndex !== null) {
      const current = items[editIndex];
      updateItem(current.id, newEntry);
      setEditIndex(null);
    } else {
      createItem(newEntry);
    }

    // Reset form
    setName("");
    setEmail("");
    setPhone("");
    setMessage("");
  };

  const handleEdit = (index: number): void => {
    const item = items[index];
    setName(item.name);
    setEmail(item.email);
    setPhone(item.phone);
    setMessage(item.message);
    setEditIndex(index);
  };

  const handleDelete = (index: number): void => {
    const item = items[index];
    deleteItem(item.id);
    if (editIndex === index) {
      handleReset();
    }
  };

  const handleReset = (): void => {
    setName("");
    setEmail("");
    setPhone("");
    setMessage("");
    setEditIndex(null);
  };

  // ------------------- RENDER -------------------
  const { hasTeamsContext } = props;

  return (
    <section className={`${styles.htmlcrud} ${hasTeamsContext ? styles.teams : ''}`}>
      <div className={styles.container}>
        <h2>React Hooks CRUD – Contact Form</h2>

        {isLoading && <p>Loading items...</p>}
        {error && <p style={{ color: 'red' }}>{error}</p>}

        <form onSubmit={handleSubmit} className={styles.form}>
          <div className={styles.row}>
            <label>Name</label>
            <input
              type="text"
              value={name}
              onChange={e => setName(e.target.value)}
            />
          </div>

          <div className={styles.row}>
            <label>Email</label>
            <input
              type="email"
              value={email}
              onChange={e => setEmail(e.target.value)}
            />
          </div>

          <div className={styles.row}>
            <label>Phone</label>
            <input
              type="text"
              value={phone}
              onChange={e => setPhone(e.target.value)}
            />
          </div>

          <div className={styles.row}>
            <label>Message</label>
            <textarea
              value={message}
              onChange={e => setMessage(e.target.value)}
            />
          </div>

          <div className={styles.actions}>
            <button type="submit">
              {editIndex !== null ? "Update" : "Add"}
            </button>
            <button type="button" onClick={handleReset}>
              Reset
            </button>
          </div>
        </form>

        <h3>Submitted Records</h3>

        {items.length === 0 ? (
          <p>No records found.</p>
        ) : (
          <table className={styles.table}>
            <thead>
              <tr>
                <th>Name</th>
                <th>Email</th>
                <th>Phone</th>
                <th>Message</th>
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {items.map((item, index) => (
                <tr key={item.id}>
                  <td>{item.name}</td>
                  <td>{item.email}</td>
                  <td>{item.phone}</td>
                  <td>{item.message}</td>
                  <td>
                    <button type="button" onClick={() => handleEdit(index)}>
                      Edit
                    </button>
                    <button type="button" onClick={() => handleDelete(index)}>
                      Delete
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </section>
  );
};

export default Htmlcrud;
