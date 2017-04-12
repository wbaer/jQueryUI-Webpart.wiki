# Create a New Web Part Project

## Create a New Project Directory

In the Command Prompt (Windows) or Terminal (macOS) run:

**Windows**

     md jQueryUI-Webpart

**macOS**

     mkdir jQueryUI-Webpart

In the Command Prompt or Terminal run the following command to navigate to the project directory created in the previous step:

**Windows**

     cd /Users/<user>/jQueryUI-Webpart

**macOS**

     cd /Users/<user>/jQueryUI-Webpart

Create a new base web part by running the Yeoman SharePoint Generator from the Command Prompt or Terminal:

**Windows**

     yo @microsoft/sharepoint

**macOS**

     yo @microsoft/sharepoint

**NOTE**

* Accept the default No javascript web framework as the framework you would like to use and choose Enter.

* Accept the default JQueryUI as your web part name and choose Enter.

* Accept the default JQueryUI description as your web part description and choose Enter.

Yeoman will install the required dependencies and scaffold the solution files in addition to the jQueryUI web part.  Once complete the web part can be opened in a code editor.

# Connect the jQueryUI web part to SharePoint List Data

To work with SharePoint List data the jQueryUI web part needs to define a list model.  To retrieve the lists, you need two models.

Open a code editor and navigate to src\webparts\jQueryUI\JQueryUIWebPart.ts and define the following interface models just above the jQueryWebPart class:

     export interface ISPLists {
         value: ISPList[];
     }

     export interface ISPList {
         Title: string;
         Description: string;
     }

The ISPList interface holds the SharePoint list information the web part connects to.

# Create an Http Client and Retrieve Lists from Mock Store

To work with the jQueryUI web part in the local SharePoint Workbench you will need a mock store that returns mock data.

Create a new file inside the src\webparts\jQueryUI folder named MockHttpClient.ts.

Copy the following code into MockHttpClient.ts:

     import { ISPList } from './jQueryUIWebPart';

     export default class MockHttpClient  {

         private static _items: ISPList[] = [{ Title: 'Mock List', Description: '1' },
                                             { Title: 'Mock List 2', Description: '2' },
                                             { Title: 'Mock List 3', Description: '3' }];
    
         public static get(): Promise<ISPList[]> {
         return new Promise<ISPList[]>((resolve) => {
                 resolve(MockHttpClient._items);
             });
         }
     }

## Implement an Http Client

To use the MockHttpClient class in the JQueryUIWebPart class you will need to import the MockHttpClient module.

To import the MockHttpClient module, open the JQueryUIWebPart.ts file and copy and paste the following code just below import `{ IHelloWorldWebPartProps }` from './IJQueryUIWebPartProps';.

     import MockHttpClient from './MockHttpClient';

Next add the following private method that mocks the list retrieval inside the JQueryUIWebPart class.

       private _getMockListData(): Promise<ISPLists> {
         return MockHttpClient.get()
           .then((data: ISPList[]) => {
             var listData: ISPLists = { value: data };
             return listData;
           }) as Promise<ISPLists>;
       }

Save JQueryUIWebPart.ts.

# Retrieve List Data from SharePoint

To retrieve List data from the current site you will need use SharePoint REST APIs to retrieve the lists and their respective data from the site, located at https://<tenant>.sharepoint.com/_api/web/lists.

The SharePoint Framework includes a helper class `spHttpClient` to execute REST API requests against SharePoint.  It adds default headers, manages the digest needed for writes, and collects telemetry that helps the service to monitor the performance of an application.

To use the spHttpClient helper class, you will first need to import them from the `@microsoft/sp-http module`.

Open JQueryUIWebPart.ts if not already open and scroll to the top of the file.

Copy and paste the following code just below `import MockHttpClient from './MockHttpClient';` :

     import {
       SPHttpClient,
       SPHttpClientResponse   
     } from '@microsoft/sp-http';

Add the following private method to retrieve List data from SharePoint inside the JQueryUIWebPart class:

     private _getListData(): Promise<ISPLists> {
       return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + `/_api/web/lists/GetByTitle('` + this.properties.list + `')/items`, SPHttpClient.configurations.v1)
         .then((response: SPHttpClientResponse) => {
           return response.json();
         });
     }

The method uses the spHttpClient helper class and issues a get request. It uses the ISPLists model and also applies a filter to not retrieve hidden lists.

Next, immediately following the _getListData() method above, add the following private method to retrieve a List of Lists from SharePoint inside the JQueryUIWebPart class:

     private _getLists(): Promise<ISPLists> {
        return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + `/_api/web/lists?$filter=Hidden eq false`, SPHttpClient.configurations.v1)
          .then((response: Response) => {
          return response.json();
        });
     }

Save JQueryUIWebpart.ts.

## Render Lists Information

Open the JQueryUIWebPart class.

The SharePoint Workbench provides the flexibility to test web parts in a local environment and from a SharePoint site.  The SharePoint Framework supports this capability by helping you understand which environment your web part is running from using an EnvironmentType module.

To use the module, you first need to import the Environment and the EnvironmentType modules from the `@microsoft/sp-core-library` bundle and add it to the import section at the top as shown in the following code:

    import {
      Environment,
      EnvironmentType
    } from '@microsoft/sp-core-library';

Add the following private method inside the HelloWorldWebPart class to call the respective methods to retrieve List data:

    // Call methods for list data retrieval
    private _renderListAsync(): void {
    // Mock List data
    if (Environment.type === EnvironmentType.Local) {
      this._getMockListData().then((response) => {
        this._renderList(response.value);
      }); }
      else {
      const list: string = this.properties.list;
      // Check if a list is selected
      if (!list || list.toString == null) {
        this.domElement.innerHTML = `
        <div class="${styles.container}">
              <span>${escape(this.properties.description)}</span>
              <p>No list has been selected.  Open the tool pane and select a list.</p>
        </div>
        `;
        return;
      }

      this._getListData()
        .then((response) => {
          this._renderList(response.value);
        });
      }
    }

Save JQueryUIWebPart.ts.

Now you need to render the list data with the value fetched from the REST API.

Add the following private method inside the JQueryUIWebPart class:

    // Render the list data with the values fetched from the REST API
    private _renderList(items: ISPList[]): void {
      // Clear the container for initial configuration
      this.domElement.innerHTML = ``;

      // Reset the Accordion to handle property changes
      $('#accordion').remove();

      // Set up html for the jQuery UI Accordion Widget to display collapsible content panels
      // Learn more about the Accordion Widget at http://jqueryui.com/accordion/
      let html: string = '';

      html += `<div id='accordion'>`;

      items.forEach((item: ISPList) => {
          html += `
          <div class='group'>
            <h3>${item.Title}</h3>
              <div>
                  <p> ${item.Description} </p>
              </div>
          </div>`;
      });

      this.domElement.innerHTML += html;

      html += `</div>`;

## Setup the base Accordion Widget Options

      // Set up base Accordion options
      const accordionOptions: JQueryUI.AccordionOptions = {
        header: "> div > h3",
        animate: this.properties.speed,
        collapsible: true,
        icons: {
          header: 'ui-icon-circle-arrow-e',
          activeHeader: 'ui-icon-circle-arrow-s'
        }
      };

Save JQueryUIWebPart.ts.