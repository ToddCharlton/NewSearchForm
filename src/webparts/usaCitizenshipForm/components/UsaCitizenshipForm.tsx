import * as React from 'react';
import styles from './UsaCitizenshipForm.module.scss';
import { IUsaCitizenshipFormProps,IPlayWithTaxonomyState } from './IUsaCitizenshipFormProps';
// import "@pnp/polyfill-ie11";
import { sp } from '@pnp/sp';
import 'bootstrap/dist/css/bootstrap.min.css';
import 'bootstrap/dist/js/bootstrap.min.js';
import { IPickerTerms, TaxonomyPicker } from "@pnp/spfx-controls-react/lib/TaxonomyPicker";
//import { ListView, IViewField, SelectionMode } from "@pnp/spfx-controls-react/lib/ListView";
//import { escape } from '@microsoft/sp-lodash-subset'

//create array

export default class UsaCitizenshipForm extends React.Component<IUsaCitizenshipFormProps, IPlayWithTaxonomyState> {


  constructor(props: IUsaCitizenshipFormProps) {
    super(props);

    this.state = {
      documentType: [],
      dateToReview: '',
      department: [],
      successMessage: '',
      terms: undefined
    };
    this.handleTaxChange = this.handleTaxChange.bind(this);
    this.handleTaxChange2 = this.handleTaxChange2.bind(this);
    this.filesave = this.filesave.bind(this);
    this.handleChange = this.handleChange.bind(this);
   // this.handleDisabilityImpairment = this.handleDisabilityImpairment.bind(this);
    this.resetForm = this.resetForm.bind(this);
    this.validateForm = this.validateForm.bind(this);
  }

  // handle validation for candidateName Field
private validateForm() {
  //const { department } = this.state;
  if (!this.state.department) {
    alert('Please fill in all the required fields.');
    return false;
  }
  return true;
}


  // reset the field to initial state
private resetForm() {
  const successMessage = this.state.successMessage; // store the success message
  this.setState({
    //documentType: '',
    dateToReview: '',
    //department: ''
  });
  const fileInput = document.getElementById('newfile') as HTMLInputElement;
  if (fileInput) {
    fileInput.value = '';
  }
  this.setState({ successMessage }); // set the success message back after resetting the form
}


  //handle field submission
  private async filesave() {
    if (!this.validateForm()) {
      return;
    }

    const myfile = (document.querySelector("#newfile") as HTMLInputElement).files[0];
    const folderUrl = "/sites/TechnicalServicesDepartment/Shared Documents";
    const fileUrl = `${folderUrl}/${myfile.name}`;

    try {
      // Try to get the file by its server-relative URL
      console.log("Trying to get the file by its server relative URL")
      await sp.web.getFileByServerRelativeUrl(fileUrl).get();
      alert(`File "${myfile.name}" already exists in the folder "${folderUrl}".`);
    } catch (error) {
      if (error.status === 404) {
        if (myfile.size <= 10486760) {
          sp.web.getFolderByServerRelativeUrl(folderUrl)
            .files.addUsingPath(myfile.name, myfile)
            .then(({ file }) => file.getItem()).then((item: any) => {
            console.log("File Uploaded");
            //f.file.getItem().then(item => {
              return item.update({
                Department: {__metadata:{type:"SP.Taxonomy.TaxonomyFieldValue"},
                Label:this.state.department[0].name,
                TermGuid:this.state.department[0].key,
                WssId: -1,
               },
                DocType: {__metadata:{type:"SP.Taxonomy.TaxonomyFieldValue"},
                Label:this.state.documentType[0].name,
                TermGuid:this.state.documentType[0].key,
                WssId: -1,
               },
                //Title: "Metadata Updated",
                //DocType: this.state.documentType,
                ReviewDate: this.state.dateToReview,
                //Department: this.state.department,
              }).then((myupdate: any) => {
                console.log(myupdate);
                console.log("Metadata Updated");
                this.setState({ successMessage: 'Data saved successfully.' });
                this.resetForm();
              });
            }).catch(console.log);
            
          
        } else {
          sp.web.getFolderByServerRelativeUrl(folderUrl)
            .files.addUsingPath(myfile.name, myfile)
            .then(({ file }) => file.getItem()).then((item: any) => {
              console.log("File Uploaded");
              return item.update({
                Department: {__metadata:{type:"SP.Taxonomy.TaxonomyFieldValue"},
                Label:this.state.department[0].name,
                TermGuid: this.state.department[0].key,
                WssId: -1,
               },
                DocType: {__metadata:{type:"SP.Taxonomy.TaxonomyFieldValue"},
                Label:this.state.documentType[0].name,
                TermGuid: this.state.documentType[0].key,
                WssId: -1,
               },
                //Title: "Metadata Updated",
                //DocType: this.state.documentType,
                ReviewDate: this.state.dateToReview,
                //Department: this.state.department,
              }).then((myupdate: any) => {
                console.log(myupdate);
                console.log("Metadata Updated");
                this.setState({ successMessage: 'Data saved successfully.' });
                this.resetForm();
              });
            }).catch(console.log);
        }
      } else {
        console.log(`Error while getting the file "${myfile.name}" at "${fileUrl}":`, error);
      }
    }
  }


  private handleChange(event: any) {
    const target = event.target;
    const value = target.value;
    const name = target.name;

    this.setState({
      [name]: value
    });
  
  }
  public handleTaxChange(selectedTerm:IPickerTerms) {
    console.log(selectedTerm);
    this.setState({department: selectedTerm});
  }
  public handleTaxChange2(selectedTerm:IPickerTerms) {
    console.log(selectedTerm);
    this.setState({documentType: selectedTerm});
  }
  public render(): React.ReactElement<IUsaCitizenshipFormProps> {
    const {
      isDarkTheme,
      hasTeamsContext,
      userDisplayName
    } = this.props;
    
    const { successMessage } = this.state;

    

    return (
      <section className={`${styles.usaCitizenshipForm} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.welcome}>
        <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
        <h2>Hello, {userDisplayName}!</h2>
        <h1 className='text-center fs-2 text-primary'>Upload Form</h1><br/>
          {successMessage && <p className='fs-5 fw-semibold text-success'>{successMessage}</p>}
        </div>
        <div>
          <h3>Here is the PnP Taxonomy Picker contol in action!</h3>
          <div>
          <TaxonomyPicker allowMultipleSelections={false}
              termsetNameOrID="Department"
              panelTitle="Select Department"
              label="Department Picker"
              context={this.props.context as any}
              onChange={this.handleTaxChange}
              isTermSetSelectable={false}></TaxonomyPicker>

          <TaxonomyPicker allowMultipleSelections={false}
              termsetNameOrID="Controlled Document Type"
              panelTitle="Select Doc Type"
              label="Document Type Picker"
              context={this.props.context as any}
              onChange={this.handleTaxChange2}
              isTermSetSelectable={false}></TaxonomyPicker>
          </div>
          {/* Date Of Birth */}


          <div className="form-group">
            <label htmlFor="dateToReview" className="fs-6">Date to Review:</label>
            <input type="date" className="form-control" id="dateToReview" name="dateToReview" value={this.state.dateToReview} onChange={this.handleChange}  />
          </div>
          {/* Upload file */}

          <div className="mb-3">
            <label htmlFor="formFile" className="form-label fs-6">Upload Identity Proof:</label><br />
            <input className="form-control" type="file" name="myFile" id="newfile"></input>
          </div>
          <div>
            <button className="btn btn-primary" type='submit' onClick={this.filesave}>
              Submit
            </button>
          </div>
          
</div>
          
      </section>
    );
  }

 
}