import { Version } from '@microsoft/sp-core-library';

import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPComponentLoader } from '@microsoft/sp-loader';
import styles from './OjtRosterJqueryWebPart.module.scss';
import * as strings from 'OjtRosterJqueryWebPartStrings';
import * as $ from 'jquery'

export interface IOjtRosterJqueryWebPartProps {
  description: string;
  test2: string;
}

export default class OjtRosterJqueryWebPart extends BaseClientSideWebPart<IOjtRosterJqueryWebPartProps> {

  

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  


  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: string, newValue: string): void {
  super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);

  if (propertyPath === 'test2' && oldValue !== newValue) {
    this.properties.test2 = newValue;

    // Trigger re-render of the web part
    this.render();
  }
}




  public render(): void {
 const countsBySkillTitle: { [skillTitle: string]: number } = {}; // ✅ GLOBAL SCOPE for this render


  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css');
  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.css');
  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap-table@1.24.1/dist/bootstrap-table.min.css');
  SPComponentLoader.loadScript('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js')
  .catch(error => console.error("Failed to load Bootstrap JS:", error));
  SPComponentLoader.loadScript('https://cdn.jsdelivr.net/npm/bootstrap-table@1.24.1/dist/bootstrap-table.min.js')
  .catch(error => console.error("Failed to load Bootstraptable JS:", error));

//const valueToSend = this.properties.test2;
const valueToSend = this.properties.test2 || $('#locationDropdown').val();

  
// For Title
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('LocationList')/items?$filter=Title eq '" + valueToSend + "'", function( data ) {
  const nameValue = data.value[0].Description
  $("#Title").text(nameValue); 
   console.log("LocationDisplay:", data ); 
},"json");

// For Dropdown - Location
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('LocationList')/items?$OrderBy Title asc", function( data ) {
   console.log("LocationDropdown:", data ); 
},"json");

// For Dropdown - Location
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('CertRostersAssignedSkills')/items?$top=5000", function( data ) {
   console.log("CertAssignedList:", data ); 
},"json");

 
// Get Employees, Skills and Assigned Skills
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('AllEmployeeList')/items?$Filter=(field_13 eq 'LUMBER' or field_13 eq 'WINDOW') and field_9 eq '" + valueToSend + "'&$orderby=field_3 asc&$select=Title,EmpName,field_6,field_9,field_23,IsSupervisor", function( data ) { 
   const EmployeeData = data.value;
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('SkillList')/items?$Filter=SkillCatagory/Title eq 'Skill' & $OrderBy Title asc", function( data4 ) {
const SkillsData = data4.value;    
 $.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('CertRostersAssignedSkills')/items?$top=5000", function( data7 ) {   
const AssSkills = data7.value; 



 let bodyrow = "";
 console.log( "Skills Data:", SkillsData ) 
 console.log( "Employee Data:", EmployeeData )
 console.log( "Assigned.skills:", AssSkills)

 $.each(EmployeeData, function(index, emp) {   //Emp Loop Start

  bodyrow += "<tr>";
    const dateObj = new Date(emp.field_23);
     const formattedDate = `${("0" + (dateObj.getMonth() + 1)).slice(-2)}/` +
                      `${("0" + dateObj.getDate()).slice(-2)}/` +
                                  `${dateObj.getFullYear().toString().slice(-2)}`;

  bodyrow += `<td nowrap>
  <a href="#" 
     class="employee-link link-underline link-underline-opacity-50 text-reset" 
     data-empid="${emp.Title}" 
     data-empname="${emp.EmpName}" 
     data-title="${emp.field_6}" 
     data-bs-toggle="modal" 
     data-bs-target="#employeeModal">
    ${emp.EmpName}
  </a>
</td>`;
  bodyrow += "<td nowrap>" + emp.field_6.slice(0, -3) + "</td>";
  bodyrow += "<td nowrap style='text-align:center;'>" + formattedDate +"</td>";
  
   $.each(SkillsData, function(index,aSkill){ //Skills Loop start
    
    // Find matching record in AssSkills
   const assigned = AssSkills.find((as: { Title: string; field_1: string; }) =>
  as.Title?.trim().toLowerCase() === emp.Title?.trim().toLowerCase() &&
  as.field_1?.trim().toLowerCase() === aSkill.Title?.trim().toLowerCase()
);
    if (assigned && assigned.field_3) {
      const key = aSkill.Title?.trim().toLowerCase();
      countsBySkillTitle[key] = (countsBySkillTitle[key] || 0) + 1;
       const dateObj = new Date(assigned.field_3);
       const formattedDate = `${("0" + (dateObj.getMonth() + 1)).slice(-2)}/` +
                      `${("0" + dateObj.getDate()).slice(-2)}/` +
                                  `${dateObj.getFullYear().toString().slice(-2)}`;
    const oneYearAgo = new Date();
    oneYearAgo.setFullYear(oneYearAgo.getFullYear() - 1);

    if (assigned.field_2 === "Suspended") {
    bodyrow += "<td style='text-align:center' class='table-secondary'> Suspended </td>";
    } else if (dateObj < oneYearAgo) {
    bodyrow += "<td style='text-align:center' class='table-warning'>" + formattedDate + "</td>";
    } else if (assigned.field_2 === "In Training") {
    bodyrow += "<td style='text-align:center' class='table-info' nowrap> In Training </td>";
    }else if (assigned.field_2 === "2") {
    bodyrow += "<td style='text-align:center' class='table-success'>" + formattedDate + "</td>";
    } else if (assigned.field_2 === "3") {
    bodyrow += "<td style='text-align:center' class='table-danger'>" + formattedDate + "</td>";
    } else {
    bodyrow += "<td style='text-align:center'>" + formattedDate + "</td>";
   }
    } else {
      bodyrow += "<td></td>";
    }
  }); //Skills Loop End
 }); //Emp Loop End
bodyrow += "</tr>";



$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('BudgetedActual')/items?Filter=Location/Title eq '" + valueToSend + "' &$Select=BudgetedActual,TrainingGoal,Skill/Title,Location/Title&$Expand=Skill,Location&$top=5000", function( data20 ) {
const BgtAct = data20.value;   
 const ColumnSpan = 3 + SkillsData.length
// const ColumnSpan2 = 2 + SkillsData.length
bodyrow  += "<tr class='table-primary'>";
bodyrow  += "<th colspan="+ColumnSpan+"> Allocations </th>";
bodyrow  += "<tr>";

let rowSum = 0; 

bodyrow  += "<tr>";
bodyrow  += "<td> Proficiency Lvl 1 </td>";
bodyrow  += "<td colspan=2> <strong>Budgeted Actual</strong> </td>";
$.each(SkillsData, function(index,skills2){
  $.each(BgtAct, function(index,Budget) {
   if(Budget.Skill.Title === skills2.Title && Budget.Location.Title === valueToSend)  {
 const val = parseFloat(Budget.BudgetedActual) || 0;
      rowSum += val;
      bodyrow += "<td style='text-align: center;'>" + val + "</td>";
   }
  });
});
bodyrow  += "</tr>";
bodyrow  += "<tr>";
bodyrow  += "<td class='table-success'> Proficiency Lvl 2 </td>";
bodyrow  += "<td colspan=2> <strong>Actual + Support Training Goal</strong> </td>";
$.each(SkillsData, function(index,skills3){
  $.each(BgtAct, function(index,Goal) {
   if(Goal.Skill.Title === skills3.Title && Goal.Location.Title === valueToSend)  {
  bodyrow  += "<td style='text-align: center;'>" + Goal.TrainingGoal +"</td>";
    }
  });
});
bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td class='table-danger'> Proficiency Lvl 3 </td>";
bodyrow  += "<td colspan='10'></td>";
bodyrow  += "<td colspan='5' style='text-align:right;padding-right:10px;'>Budgeted Actual Total: " + rowSum + " </td>";
bodyrow  += "</tr>";

// bodyrow  += "<tr>";
// bodyrow  += "<td colspan="+ColumnSpan+">" + "<hr style='margin-top:2px;margin-bottom:2px;'>" + "</td>";
// bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td class='table-warning'> Certification Expired </td>";
bodyrow  += "<td colspan=2> <strong>Total</strong> </td>";
$.each(SkillsData, function(index, aSkill) {
  const key = aSkill.Title;
  const count = countsBySkillTitle[key] || 0;
  bodyrow += "<td style='text-align:center'>" + count + "</td>";
});
bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td></td>";
bodyrow  += "<td colspan=2> <strong>Varience</strong> </td>";
$.each(SkillsData, function(index, aSkill) {
   $.each(BgtAct, function(index,Goal) {
  if(Goal.Skill.Title === aSkill.Title && Goal.Location.Title === valueToSend)  {
  const key = aSkill.Title;
  const count = countsBySkillTitle[key] || 0;
  const Varance = Math.abs(count - Goal.TrainingGoal)
  if(Varance > 0) {
  bodyrow += "<td style='text-align:center'> +"+Varance+"</td>";
  }
  else {
  bodyrow += "<td style='text-align:center'>" + Varance + "</td>";
  }
  }
  });
});
bodyrow  += "</tr>";

// Modal Render Start
$(document).on('click', '.employee-link', function (e) {
  e.preventDefault();

  const empId = $(this).data('empid'); // Employee Title (unique key)

  // Show initial loading for Modal
  $('#employeeModalBody').html('<p>Loading employee details...</p>');

  // Modal instance is triggered via data-bs-toggle, so no need to call show()

  // Fetch full employee record
  $.get(
    `https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('AllEmployeeList')/items?$filter=Title eq '${empId}'`,
    function (data) {
      const emp = data.value[0];

      // Set Modal Header (name + title)
      $('#employeeModal .modal-title').html(
        `<strong><span class="fs-5">${emp.EmpName}</span></strong> (${empId})<br><span style="margin-top:-5px;">${emp.field_6}</span>`
      );

      // Now fetch Assigned Skills for the employee
      $.get(
        `https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('CertRostersAssignedSkills')/items?$filter=Title eq '${empId}'`,
        function (data7) {
          const AsSkills = data7.value;

          $.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('SkillList')/items?$OrderBy Title asc", function( data4 ) {
          const SkillsData = data4.value;    

          if (AsSkills.length === 0) {
            $('#employeeModalBody').html('<p>No skills found for this employee.</p>');
            return;
          }

          let tableRows = '';

$.each(AsSkills, function (index, empSkill) {
  // Assuming Skill is a lookup object with Title
  const skillTitle = empSkill.field_1 || '—'; 

  const skillObj = SkillsData.find((s: { Title: string; }) => s.Title === skillTitle);
  const skillDesc = skillObj?.Description || '—';

  const effDate = empSkill.field_3
    ? new Date(empSkill.field_3).toLocaleDateString()
    : '—';

  const profLevel = empSkill.field_2 || '—';

  tableRows += `
    <tr>
      <td>
      <strong>${skillDesc}</strong><br>
      <small>${skillTitle} </small>
      </td>
      <td>${effDate}</td>
      <td>${profLevel}</td>
    </tr>
  `;
});

          const modalBody = `
            <table class="table table-bordered table-sm mt-3">
              <thead class="table-light">
                <tr>
                  <th>Certification</th>
                  <th>Date Acquired</th>
                  <th>Proficiency Level</th>
                </tr>
              </thead>
              <tbody>
                ${tableRows}
              </tbody>
            </table>
          `;

          $('#employeeModalBody').html(modalBody);
         },
        'json'
      ); 
        },
        'json'
      );
    },
    'json'
  );
});
// Modal Render End

  $("#data-table tbody").html(bodyrow);
 
},"json");   
},"json");
},"json");
},"json");



 

// Get Skills For Table Header
    $.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('SkillList')/items?$Filter=SkillCatagory/Title eq 'Skill' & $OrderBy Title asc", function( data ) {
    const SkillsData = data.value;
    $.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('SkillDocURL')/items?$OrderBy Title asc", function( data30 ) {
    const DocLinks = data30.value;
    let headercol = ""
    headercol += "<tr>";
    headercol += "<th>Employee Name</th>";
    headercol += "<th >Job Title</th>";
    headercol += "<th >Seniority Date</th>";
  $.each(SkillsData, function(index, skill) {
  if (skill.SkillCatagoryId === 1) {
    const matchingLink = DocLinks.find((link: { Title: string; SkillDocLink: { Url: string; }; }) =>
      link.Title?.trim().toLowerCase() === skill.Title?.trim().toLowerCase()
    );

   if (matchingLink && matchingLink.Link) {
  const safeUrl = matchingLink.Link; // Don't re-encode
  headercol += `<th style='text-align:center;'>
    <a href='${safeUrl}' target='_blank' style='text-decoration:none;'>${skill.Description}</a>
  </th>`;
} else {
  headercol += `<th style='text-align:center;'>${skill.Description}</th>`;
}


    console.log("DocLinks", DocLinks);
  }
});


   console.log( SkillsData ); 

   headercol += "</tr>";
   $("#data-table thead").html(headercol);
},"json");
},"json");
 




    this.domElement.innerHTML = `
    <div class="container">
    <div id="ojtWebPartContent">
   
    <div class="row fullWidth">
   <div class="col-md-5 d-flex align-items-center gap-2">
  <h5 class="mb-0 text-nowrap">OJT Roster for</h5>
  <select 
    class="form-select form-select-sm" 
    style="width: 170px; font-size: 1.25rem; font-weight: 500; line-height: 1.5;margin-left: -8px; " 
    aria-label="Select location" 
    id="locationDropdown">
    <option></option>
  </select>
</div>
    <div class="col d-flex justify-content-end align-items-center gap-2" >
   
  
   <button type="button" class="btn btn-sm btn-primary" data-bs-toggle="tooltip" title="Print This Document" id="printWebPart">
    Print Roster <i class="bi bi-printer style="font-size: 2rem;" style=""margin-top:-5px;></i>
        </button>

<script>
  const tooltipTriggerList = [].slice.call(document.querySelectorAll('[data-bs-toggle="tooltip"]'));
  tooltipTriggerList.map(function (tooltipTriggerEl) {
    return new bootstrap.Tooltip(tooltipTriggerEl);
  });
</script>



    </div>
  </div>
    
    <div class="table-responsive" style="max-width:100%; overflow-x:auto;">
     <table class="table table-sm table-bordered border-primary table-striped-columns table-hover w-auto" id="data-table">
      <thead></thead>
      <tbody>
      <!--- Modal Start ---->
      <div class="modal fade" id="employeeModal" tabindex="-1" aria-labelledby="employeeModalLabel" aria-hidden="true">
  <div class="modal-dialog modal-dialog-scrollable">
    <div class="modal-content">
      <div class="modal-header">
        <div class="modal-title"></div>
        <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="Close"></button>
      </div>
      <div class="modal-body" id="employeeModalBody">
        <p>Loading...</p>
      </div>
    </div>
  </div>
</div>
 <!--- Modal End --->     
      </tbody>
    </table>
   

    </div>
 </div>
 </div>

    <!---
    <section class="${styles.ojtRosterJquery} ${!!this.context.sdks.microsoftTeams ? styles.teams : ''}">
      <div class="${styles.welcome}">
        <img alt="" src="${this._isDarkTheme ? require('./assets/welcome-dark.png') : require('./assets/welcome-light.png')}" class="${styles.welcomeImage}" />
        <h2>Well done, ${escape(this.context.pageContext.user.displayName)}!</h2>
        <div>${this._environmentMessage}</div>
        <div>Web part property value: <strong>${escape(this.properties.description)}</strong></div>
      </div>
    </section> --->
    `;

 $.get("https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('LocationList')/items?$OrderBy Title asc", (data) => {
  const defaultLocation = this.properties.test2 || '02';
  let options = "";
  $.each(data.value, function(index, item) {
    const selectedAttr = (item.Title === defaultLocation) ? 'selected' : '';
    options += `<option value="${item.Title}" ${selectedAttr}>${item.Description || item.Title}</option>`;
  });
  $('#locationDropdown').html(options);
  console.log("Location list data:", data);
},"json");

    
    $('#locationDropdown').on('change', () => {
  const selectedValue = $('#locationDropdown').val() as string || '02';

  // Store new value in the class (or properties)
  this.properties.test2 = selectedValue;

  // ✅ Rerender the web part
  this.render();
});

$('#printWebPart').on('click', () => {
  const content = document.getElementById('ojtWebPartContent');
  const printWindow = window.open('', '', 'height=1000,width=1440');
  
  if (printWindow && content) {
    printWindow.document.write(`
   <html>
  <head>
    <title>OJT Roster</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css">
    <style>
      @page {
        size: A4 landscape;
        margin: 0.5in;
      }

      html, body {
        margin: 0;
        padding: 0;
        font-size: 10pt;
        width: 100%;
        height: 100%;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }

      body {
        transform: scale(0.9); /* Shrink entire content slightly */
        transform-origin: top left;
        overflow: hidden;
      }

      #ojtWebPartContent {
        width: 110%;
        overflow-x: visible !important;
      }

      table {
        width: 150%;
        table-layout: fixed;
        border-collapse: collapse;
        font-size: 8.5pt;
      }

      th, td {
       
        padding: 4px;
        text-align: center;
        border: 1px solid #ccc;
        overflow: hidden;
        text-overflow: ellipsis;
      }

      tr {
        page-break-inside: avoid;
      }
    </style>
  </head>
  <body>
    <div id="ojtWebPartContent">
      ${content.innerHTML}
    </div>
  </body>
</html>

    `);

    printWindow.document.close();
    printWindow.focus();

    setTimeout(() => {
      printWindow.print();
      printWindow.close();
    }, 500);
  }
});


  }

  

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
       if (!this.properties.test2) {
    this.properties.test2 = '02'; // set default if not defined
  }
    });
   
  
  }

  

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: 'OJT Roster'
          },
          groups: [
            {
              groupFields: [
                PropertyPaneDropdown('test2' , {
              label: 'Select a Location',
              selectedKey: this.properties.test2 || '02',
              options: [
                { key: '02', text: 'NW 19th' },
                { key: '03', text: 'Raleigh Hills' },
                { key: '05', text: 'MLK' },
                { key: '06', text: 'Rockwood' },
                { key: '08', text: 'West Linn' },
                { key: '09', text: 'Vancouver' },
                { key: '10', text: 'Logistics' },
                { key: '11', text: 'Bend' },
                { key: '12', text: 'Hillsboro' },
                { key: '14', text: 'Newberg' },
                { key: '15', text: 'Salem' },
                { key: '18', text: 'Prineville' },
                { key: '20', text: 'Burns' },
                { key: '21', text: 'Medford' },
                { key: '22', text: 'Forest Grove' },
                { key: '23', text: 'Albany' },
                { key: '24', text: 'Pasco' },
                { key: '25', text: 'Springfield' },
                { key: '26', text: 'Ridgefield' },
                { key: '28', text: 'Marysville' },
                { key: '29', text: 'Tacoma' },
                { key: '32', text: 'Bothell' },
                { key: '33', text: 'Win Doors' },
                { key: '35', text: 'Spokane' },
                { key: '36', text: 'Damascus' },
                { key: '37', text: 'Woodinville' },
                { key: '38', text: 'Rochrster' }
              ],
              
              })
              ]
            }
          ]
        }
      ]
    };
  }
}
