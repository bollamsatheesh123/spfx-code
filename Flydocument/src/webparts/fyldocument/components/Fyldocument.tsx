

// import * as React from 'react';
// import styles from './Fyldocument.module.scss';
// import type { IFyldocumentProps } from './IFyldocumentProps';
// import { sp } from "@pnp/sp/presets/all";
// import {
//   PrimaryButton,
//   DetailsList,
//   IColumn,
//   Icon,
//   Modal,
//   IconButton,
//   DetailsRow,
//   IDetailsRowProps,
//   IDetailsHeaderProps,
//   DetailsHeader,
//   TextField
// } from '@fluentui/react';

// export interface IFyldocumentState {
//   selectedFile: File | null;
//   status: string;
//   items: any[];
//   isModalOpen: boolean;
//   previewFileUrl: string;
//   previewFileContent: string;
//   previewType: 'pdf' | 'image' | 'text' | '';
//   filters: { [key: string]: string };
// }

// export default class Fyldocument extends React.Component<IFyldocumentProps, IFyldocumentState> {
//   private columns: IColumn[];

//   constructor(props: IFyldocumentProps) {
//     super(props);

//     this.state = {
//       selectedFile: null,
//       status: "",
//       items: [],
//       isModalOpen: false,
//       previewFileUrl: "",
//       previewFileContent: "",
//       previewType: '',
//       filters: {}
//     };

//     sp.setup({ sp: { baseUrl: this.props.siteUrl } });

//     this.columns = [
//       {
//         key: 'type',
//         name: 'Type',
//         fieldName: 'FSObjType',
//         minWidth: 50,
//         maxWidth: 50,
//         onRender: (item: any) => {
//           if (item.FSObjType === 1) return <Icon iconName="FolderHorizontal" style={{ fontSize: 18, color: "#0078d4" }} />;
//           const ext = item.Name.split('.').pop()?.toLowerCase();
//           let icon = "Page";
//           if (ext === "pdf") icon = "PDF";
//           else if (["doc","docx"].includes(ext!)) icon = "WordDocument";
//           else if (["xls","xlsx"].includes(ext!)) icon = "ExcelDocument";
//           else if (["ppt","pptx"].includes(ext!)) icon = "PowerPointDocument";
//           else if (["png","jpg","jpeg","gif","bmp"].includes(ext!)) icon = "Photo2";
//           else if (ext === "txt") icon = "TextDocument";
//           return <Icon iconName={icon} style={{ fontSize: 18, color: "#333" }} />;
//         }
//       },
//       { key: 'name', name: 'Name', fieldName: 'Name', minWidth: 150, isResizable: true },
//       { key: 'modified', name: 'Modified', fieldName: 'Modified', minWidth: 120, isResizable: true },
//       { key: 'modifiedBy', name: 'Modified By', fieldName: 'Editor', minWidth: 120, isResizable: true },
//       { key: 'created', name: 'Created', fieldName: 'Created', minWidth: 120, isResizable: true },
//       { key: 'createdBy', name: 'Created By', fieldName: 'Author', minWidth: 120, isResizable: true },
//       { key: 'department', name: 'Department', fieldName: 'Department', minWidth: 120, isResizable: true },
//       { key: 'size', name: 'File Size', fieldName: 'File_x0020_Size', minWidth: 80, isResizable: true }
//     ];
//   }

//   componentDidMount() {
//     this.loadFiles();
//   }

//   private handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
//     if (event.target.files && event.target.files.length > 0) {
//       this.setState({ selectedFile: event.target.files[0] });
//     }
//   };

//   private uploadFile = async () => {
//     const { selectedFile } = this.state;
//     if (!selectedFile) {
//       this.setState({ status: "Please select a file first!" });
//       return;
//     }
//     try {
//       const result = await sp.web.lists.getByTitle("Employeesdocuments").rootFolder.files.add(selectedFile.name, selectedFile, true);
//       this.setState({ status: `File uploaded successfully: ${result.data.Name}` });
//       this.loadFiles();
//     } catch (error) {
//       console.error(error);
//       this.setState({ status: `Error uploading file: ${error}` });
//     }
//   };

//   private loadFiles = async () => {
//     try {
//       const files = await sp.web.lists.getByTitle("Employeesdocuments").items
//         .select(
//           "Id",
//           "FileLeafRef",
//           "FSObjType",
//           "Modified",
//           "Editor/Title",
//           "Created",
//           "Author/Title",
//           "Department",
//           "File/Length",
//           "File/ServerRelativeUrl"
//         )
//         .expand("Author","Editor","File")();

//       const items = files.map((f: any) => ({
//         key: f.Id,
//         FSObjType: f.FSObjType,
//         Name: f.FileLeafRef,
//         Modified: new Date(f.Modified).toLocaleString(),
//         Editor: f.Editor?.Title,
//         Created: new Date(f.Created).toLocaleString(),
//         Author: f.Author?.Title,
//         Department: f.Department || "-",
//         File_x0020_Size: f.FSObjType === 0 && f.File?.Length ? `${(f.File.Length / 1024).toFixed(1)} KB` : "",
//         FileUrl: f.File?.ServerRelativeUrl
//       }));

//       this.setState({ items });
//     } catch (err) {
//       console.error("Error loading files:", err);
//       this.setState({ status: "Error loading files." });
//     }
//   };

//   private onItemInvoked = async (item: any) => {
//     if (item.FSObjType === 0 && item.FileUrl) {
//       const siteUrl = this.props.siteUrl;
//       const ext = item.Name.split('.').pop()?.toLowerCase();

//       if (ext === 'pdf') {
//         this.setState({ isModalOpen: true, previewFileUrl: `${siteUrl}${item.FileUrl}`, previewType: 'pdf' });
//       } else if (['png','jpg','jpeg','gif','bmp'].includes(ext!)) {
//         this.setState({ isModalOpen: true, previewFileUrl: `${siteUrl}${item.FileUrl}`, previewType: 'image' });
//       } else if (ext === 'txt') {
//         const textContent = await sp.web.getFileByServerRelativePath(item.FileUrl).getText();
//         this.setState({ isModalOpen: true, previewFileContent: textContent, previewType: 'text' });
//       } else if (['doc','docx','xls','xlsx','ppt','pptx'].includes(ext!)) {
//         const officeUrl = `${siteUrl}/_layouts/15/WopiFrame.aspx?sourcedoc=${encodeURIComponent(item.FileUrl)}&action=default`;
//         window.open(officeUrl, "_blank");
//       } else {
//         window.open(`${siteUrl}${item.FileUrl}`, "_blank");
//       }
//     } else if (item.FSObjType === 1) {
//       alert(`Folder clicked: ${item.Name}`);
//     }
//   };

//   private closeModal = () => {
//     this.setState({ isModalOpen: false, previewFileUrl: "", previewFileContent: "", previewType: '' });
//   };

//   private onRenderRow = (props?: IDetailsRowProps) => {
//     if (!props) return null;
//     return <DetailsRow {...props} className={styles.hoverRow} />;
//   };

//   private handleFilterChange = (key: string, value: string) => {
//     this.setState(prev => ({
//       filters: { ...prev.filters, [key]: value }
//     }));
//   };

//   private getFilteredItems = () => {
//     const { items, filters } = this.state;
//     return items.filter(item =>
//       this.columns.every(col => {
//         const filterValue = filters[col.key];
//         if (!filterValue) return true;
//         const itemValue = item[col.fieldName || '']?.toString().toLowerCase() || '';
//         return itemValue.includes(filterValue.toLowerCase());
//       })
//     );
//   };

//   private onRenderDetailsHeader = (props?: IDetailsHeaderProps) => {
//     if (!props) return null;
//     return (
//       <div>
//         <DetailsHeader {...props} />
//         <div style={{ display: 'flex', marginTop: 2 }}>
//           {props.columns.map(col => (
//             <div key={col.key} style={{ minWidth: col.minWidth || 100, marginRight: 8 }}>
//               <TextField
//                 placeholder={`Search ${col.name}`}
//                 onChange={(_, val) => this.handleFilterChange(col.key, val || '')}
//               />
//             </div>
//           ))}
//         </div>
//       </div>
//     );
//   };

//   render() {
//     const filteredItems = this.getFilteredItems();

//     return (
//       <section className={styles.fyldocument}>
//         <h3>Upload Document to Employeesdocuments Library</h3>

//         <div style={{ display: "flex", alignItems: "center", marginBottom: 10 }}>
//           <input type="file" onChange={this.handleFileChange} />
//           <PrimaryButton text="Upload" onClick={this.uploadFile} style={{ marginLeft: 10 }} />
//         </div>

//         {this.state.status && <div style={{ marginTop: 10, color: "blue" }}>{this.state.status}</div>}

//         <DetailsList
//           items={filteredItems}
//           columns={this.columns}
//           onItemInvoked={this.onItemInvoked}
//           selectionMode={0}
//           onRenderRow={this.onRenderRow}
//           onRenderDetailsHeader={this.onRenderDetailsHeader}
//         />

//         <Modal
//           isOpen={this.state.isModalOpen}
//           onDismiss={this.closeModal}
//           isBlocking={false}
//           className={styles.pdfModal}
//         >
//           <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
//             <h3 style={{ margin: 0 }}>File Preview</h3>
//             <IconButton iconProps={{ iconName: 'Cancel' }} onClick={this.closeModal} />
//           </div>
//           <div style={{ marginTop: 10, width: '100%', height: '80vh', display: 'flex', justifyContent: 'center', alignItems: 'center' }}>
//             {this.state.previewType === 'pdf' && (
//               <iframe
//                 src={this.state.previewFileUrl}
//                 style={{ width: '100%', height: '100%', border: 'none' }}
//               />
//             )}
//             {this.state.previewType === 'image' && (
//               <img src={this.state.previewFileUrl} style={{ maxWidth: '100%', maxHeight: '100%' }} />
//             )}
//             {this.state.previewType === 'text' && (
//               <pre style={{ width: '100%', height: '100%', overflow: 'auto', backgroundColor: '#f4f4f4', padding: 10 }}>{this.state.previewFileContent}</pre>
//             )}
//           </div>
//         </Modal>
//       </section>
//     );
//   }
// }



import * as React from 'react';
import styles from './Fyldocument.module.scss';
import type { IFyldocumentProps } from './IFyldocumentProps';
import { sp } from "@pnp/sp/presets/all";
import {
  PrimaryButton,
  DetailsList,
  IColumn,
  Icon,
  Modal,
  IconButton,
  DetailsRow,
  IDetailsRowProps,
  IDetailsHeaderProps,
  DetailsHeader,
  TextField,
  Selection
} from '@fluentui/react';

export interface IFileItem {
  key: number;
  FSObjType: number;
  Name: string;
  Modified: string;
  Editor: string;
  Created: string;
  Author: string;
  Department: string;
  File_x0020_Size: string;
  FileUrl: string;
}

export interface IFyldocumentState {
  selectedFile: File | null;
  status: string;
  items: IFileItem[];
  isModalOpen: boolean;
  previewFileUrl: string;
  previewFileContent: string;
  previewType: 'pdf' | 'image' | 'text' | '';
  filters: { [key: string]: string };
  selection: Selection;
}

export default class Fyldocument extends React.Component<IFyldocumentProps, IFyldocumentState> {
  private columns: IColumn[];

  constructor(props: IFyldocumentProps) {
    super(props);

    this.state = {
      selectedFile: null,
      status: "",
      items: [],
      isModalOpen: false,
      previewFileUrl: "",
      previewFileContent: "",
      previewType: '',
      filters: {},
      selection: new Selection({
        onSelectionChanged: () => this.forceUpdate()
      })
    };

    sp.setup({ sp: { baseUrl: this.props.siteUrl } });

    this.columns = [
      {
        key: 'type',
        name: 'Type',
        fieldName: 'FSObjType',
        minWidth: 50,
        maxWidth: 50,
        onRender: (item: IFileItem) => {
          if (item.FSObjType === 1) return <Icon iconName="FolderHorizontal" style={{ fontSize: 18, color: "#0078d4" }} />;
          const ext = item.Name.split('.').pop()?.toLowerCase();
          let icon = "Page";
          if (ext === "pdf") icon = "PDF";
          else if (["doc","docx"].includes(ext!)) icon = "WordDocument";
          else if (["xls","xlsx"].includes(ext!)) icon = "ExcelDocument";
          else if (["ppt","pptx"].includes(ext!)) icon = "PowerPointDocument";
          else if (["png","jpg","jpeg","gif","bmp"].includes(ext!)) icon = "Photo2";
          else if (ext === "txt") icon = "TextDocument";
          return <Icon iconName={icon} style={{ fontSize: 18, color: "#333" }} />;
        }
      },
      { key: 'name', name: 'Name', fieldName: 'Name', minWidth: 150, isResizable: true },
      { key: 'modified', name: 'Modified', fieldName: 'Modified', minWidth: 120, isResizable: true },
      { key: 'modifiedBy', name: 'Modified By', fieldName: 'Editor', minWidth: 120, isResizable: true },
      { key: 'created', name: 'Created', fieldName: 'Created', minWidth: 120, isResizable: true },
      { key: 'createdBy', name: 'Created By', fieldName: 'Author', minWidth: 120, isResizable: true },
      { key: 'department', name: 'Department', fieldName: 'Department', minWidth: 120, isResizable: true },
      { key: 'size', name: 'File Size', fieldName: 'File_x0020_Size', minWidth: 80, isResizable: true }
    ];
  }

  componentDidMount() {
    this.loadFiles();
  }

  private handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    if (event.target.files && event.target.files.length > 0) {
      this.setState({ selectedFile: event.target.files[0] });
    }
  };

  private uploadFile = async () => {
    const { selectedFile } = this.state;
    if (!selectedFile) {
      this.setState({ status: "Please select a file first!" });
      return;
    }
    try {
      const result = await sp.web.lists.getByTitle("Employeesdocuments").rootFolder.files.add(selectedFile.name, selectedFile, true);
      this.setState({ status: `File uploaded successfully: ${result.data.Name}` });
      this.loadFiles();
    } catch (error) {
      console.error(error);
      this.setState({ status: `Error uploading file: ${error}` });
    }
  };

  private loadFiles = async () => {
    try {
      const files = await sp.web.lists.getByTitle("Employeesdocuments").items
        .select(
          "Id",
          "FileLeafRef",
          "FSObjType",
          "Modified",
          "Editor/Title",
          "Created",
          "Author/Title",
          "Department",
          "File/Length",
          "File/ServerRelativeUrl"
        )
        .expand("Author","Editor","File")();

      const items: IFileItem[] = files.map((f: any) => ({
        key: f.Id,
        FSObjType: f.FSObjType,
        Name: f.FileLeafRef,
        Modified: new Date(f.Modified).toLocaleString(),
        Editor: f.Editor?.Title,
        Created: new Date(f.Created).toLocaleString(),
        Author: f.Author?.Title,
        Department: f.Department || "-",
        File_x0020_Size: f.FSObjType === 0 && f.File?.Length ? `${(f.File.Length / 1024).toFixed(1)} KB` : "",
        FileUrl: f.File?.ServerRelativeUrl
      }));

      this.setState({ items });
    } catch (err) {
      console.error("Error loading files:", err);
      this.setState({ status: "Error loading files." });
    }
  };

  private onItemInvoked = async (item: IFileItem) => {
    if (item.FSObjType === 0 && item.FileUrl) {
      const siteUrl = this.props.siteUrl;
      const ext = item.Name.split('.').pop()?.toLowerCase();

      if (ext === 'pdf') {
        this.setState({ isModalOpen: true, previewFileUrl: `${siteUrl}${item.FileUrl}`, previewType: 'pdf' });
      } else if (['png','jpg','jpeg','gif','bmp'].includes(ext!)) {
        this.setState({ isModalOpen: true, previewFileUrl: `${siteUrl}${item.FileUrl}`, previewType: 'image' });
      } else if (ext === 'txt') {
        const textContent = await sp.web.getFileByServerRelativePath(item.FileUrl).getText();
        this.setState({ isModalOpen: true, previewFileContent: textContent, previewType: 'text' });
      } else if (['doc','docx','xls','xlsx','ppt','pptx'].includes(ext!)) {
        const officeUrl = `${siteUrl}/_layouts/15/WopiFrame.aspx?sourcedoc=${encodeURIComponent(item.FileUrl)}&action=default`;
        window.open(officeUrl, "_blank");
      } else {
        window.open(`${siteUrl}${item.FileUrl}`, "_blank");
      }
    } else if (item.FSObjType === 1) {
      alert(`Folder clicked: ${item.Name}`);
    }
  };

  private closeModal = () => {
    this.setState({ isModalOpen: false, previewFileUrl: "", previewFileContent: "", previewType: '' });
  };

  private onRenderRow = (props?: IDetailsRowProps) => {
    if (!props) return null;
    return <DetailsRow {...props} className={styles.hoverRow} />;
  };

  private handleFilterChange = (key: string, value: string) => {
    this.setState(prev => ({
      filters: { ...prev.filters, [key]: value }
    }));
  };

  private getFilteredItems = () => {
    const { items, filters } = this.state;
    return items.filter(item =>
      this.columns.every(col => {
        const filterValue = filters[col.key];
        if (!filterValue) return true;
        const itemValue = (item as any)[col.fieldName || '']?.toString().toLowerCase() || '';
        return itemValue.includes(filterValue.toLowerCase());
      })
    );
  };

  private onRenderDetailsHeader = (props?: IDetailsHeaderProps) => {
    if (!props) return null;
    return (
      <div>
        <DetailsHeader {...props} />
        <div style={{ display: 'flex', marginTop: 2 }}>
          {props.columns.map(col => (
            <div key={col.key} style={{ minWidth: col.minWidth || 100, marginRight: 8 }}>
              <TextField
                placeholder={`Search ${col.name}`}
                onChange={(_, val) => this.handleFilterChange(col.key, val || '')}
              />
            </div>
          ))}
        </div>
      </div>
    );
  };

  private deleteSelectedFiles = async () => {
    const selectedItems = this.state.selection.getSelection() as IFileItem[];
    if (selectedItems.length === 0) {
      alert("Please select files to delete.");
      return;
    }
    if (!window.confirm(`Are you sure you want to delete ${selectedItems.length} file(s)?`)) return;

    try {
      for (const item of selectedItems) {
        await sp.web.getFileByServerRelativePath(item.FileUrl!).delete();
      }
      this.setState({ status: `Deleted ${selectedItems.length} file(s)` });
      this.loadFiles();
      this.state.selection.setAllSelected(false);
    } catch (err) {
      console.error(err);
      this.setState({ status: "Error deleting files." });
    }
  };

  render() {
    const filteredItems = this.getFilteredItems();

    return (
      <section className={styles.fyldocument}>
        <h3>Upload Document to Employeesdocuments Library</h3>

        <div style={{ display: "flex", alignItems: "center", marginBottom: 10 }}>
          <input type="file" onChange={this.handleFileChange} />
          <PrimaryButton text="Upload" onClick={this.uploadFile} style={{ marginLeft: 10 }} />
          <PrimaryButton
            text="Delete Selected"
            onClick={this.deleteSelectedFiles}
            style={{ marginLeft: 10 }}
            disabled={this.state.selection.getSelectedCount() === 0}
          />
        </div>

        {this.state.status && <div style={{ marginTop: 10, color: "blue" }}>{this.state.status}</div>}

        <DetailsList
          items={filteredItems}
          columns={this.columns}
          selectionMode={2}
          selection={this.state.selection}
          onItemInvoked={this.onItemInvoked}
          onRenderRow={this.onRenderRow}
          onRenderDetailsHeader={this.onRenderDetailsHeader}
        />

        <Modal
          isOpen={this.state.isModalOpen}
          onDismiss={this.closeModal}
          isBlocking={false}
          className={styles.pdfModal}
          styles={{ main: { top: 0, left: 0, height: '100vh', width: '100vw', maxWidth: '100vw', maxHeight: '100vh' } }}
        >
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: 10 }}>
            <h3 style={{ margin: 0 }}>File Preview</h3>
            <IconButton iconProps={{ iconName: 'Cancel' }} onClick={this.closeModal} />
          </div>
          <div style={{ width: '100%', height: 'calc(100% - 50px)', display: 'flex', justifyContent: 'center', alignItems: 'center' }}>
            {this.state.previewType === 'pdf' && (
              <iframe
                src={this.state.previewFileUrl}
                style={{ width: '100%', height: '100%', border: 'none' }}
              />
            )}
            {this.state.previewType === 'image' && (
              <img src={this.state.previewFileUrl} style={{ maxWidth: '100%', maxHeight: '100%' }} />
            )}
            {this.state.previewType === 'text' && (
              <pre style={{ width: '100%', height: '100%', overflow: 'auto', backgroundColor: '#f4f4f4', padding: 10 }}>{this.state.previewFileContent}</pre>
            )}
          </div>
        </Modal>
      </section>
    );
  }
}
