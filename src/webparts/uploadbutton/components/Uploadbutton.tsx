import * as React from 'react';
import styles from './FileUpload.module.scss';
import { IFileUploadProps } from './IFileUploadProps';
import DropzoneComponent from 'react-dropzone-component';
import { sp, IFileAddResult, Web } from "@pnp/sp/presets/all";
import { PrimaryButton, TextField } from '@fluentui/react';

interface IFileUploadState {
  selectedFile: File | null;
  folderName: string;
  status: string;
}

export default class FileUpload extends React.Component<IFileUploadProps, IFileUploadState> {
  private myDropzone: any;

  constructor(props: IFileUploadProps) {
    super(props);
    this.state = {
      selectedFile: null,
      folderName: '',
      status: ''
    };

    // Setup PnP JS with SPFx context
    sp.setup({ spfxContext: this.props.context });
  }

  // ===================== Manual Upload Handlers =====================
  private handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      this.setState({ selectedFile: e.target.files[0] });
    }
  };

  private handleFolderChange = (
    e: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ) => {
    this.setState({ folderName: newValue || '' });
  };

  private handleUpload = async () => {
    const { selectedFile, folderName } = this.state;
    if (!selectedFile) {
      alert("Please select a file first!");
      return;
    }

    try {
      let folderUrl = "/sites/testsitefilter/Documents"; // base library
      if (folderName.trim() !== "") folderUrl += `/${folderName.trim()}`;

      // Upload file to SharePoint
      const fileAdd: IFileAddResult = await sp.web
        .getFolderByServerRelativeUrl(folderUrl)
        .files.add(selectedFile.name, selectedFile, true);

      // Optional: update metadata
      const item = await fileAdd.file.getItem();
      await item.update({ Title: selectedFile.name });

      this.setState({
        status: `✅ '${selectedFile.name}' uploaded successfully!`,
        selectedFile: null,
        folderName: ''
      });
    } catch (error: any) {
      console.error(error);
      this.setState({ status: `❌ Error uploading file: ${error.message || error}` });
    }
  };

  // ===================== Dropzone Handlers =====================
  private dropzoneEventHandlers = {
    init: (dz: any) => { this.myDropzone = dz; },
    processing: (file: any) => {
      this.myDropzone.options.url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/Lists/getByTitle('${this.props.listName}')/rootfolder/files/add(overwrite=true,url='${file.name}')`;
    },
    removedfile: async (file: any) => {
      try {
        // Use PnP JS factory function (no 'new')
        const web = Web(this.props.context.pageContext.web.absoluteUrl);
        await web.lists.getByTitle(this.props.listName)
          .rootFolder.files.getByName(file.name).delete();
      } catch (error: any) {
        console.error(error);
        alert(`❌ Error deleting '${file.name}': ${error.message || error}`);
      }
    },
    error: (file: any, error: any) => {
      alert(`❌ Error uploading '${file.name}': ${error}`);
    }
  };

  private dropzoneConfig = {
    iconFiletypes: ['.pdf', '.docx', '.xlsx'],
    showFiletypeIcon: true,
    postUrl: ''
  };

  private dropzoneDjsConfig = {
    headers: { "X-RequestDigest": this.props.digest },
    addRemoveLinks: true
  };

  // ===================== Render =====================
  public render() {
    return (
      <section className={styles.uploadbutton}>
        {/* === Manual Upload Section === */}
        <input type="file" onChange={this.handleFileChange} />
        <TextField
          label="Folder Name (optional)"
          placeholder="Leave empty for root"
          value={this.state.folderName}
          onChange={this.handleFolderChange}
          styles={{ root: { marginTop: "10px", maxWidth: "300px" } }}
        />
        <PrimaryButton
          text="Upload"
          onClick={this.handleUpload}
          style={{ marginTop: "10px" }}
        />
        <div style={{ marginTop: "10px", fontWeight: "bold" }}>
          {this.state.status}
        </div>

        {/* === Dropzone Upload Section === */}
        <DropzoneComponent
          config={this.dropzoneConfig}
          eventHandlers={this.dropzoneEventHandlers}
          djsConfig={this.dropzoneDjsConfig}
        >
          <div className="dz-message icon ion-upload">
            Drop files here or click to upload
          </div>
        </DropzoneComponent>
      </section>
    );
  }
}
