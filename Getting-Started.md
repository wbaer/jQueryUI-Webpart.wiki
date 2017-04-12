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

To import the MockHttpClient module, open the JQueryUIWebPart.ts file and copy and paste the following code just below ''import { IHelloWorldWebPartProps }'' from './IJQueryUIWebPartProps';.

     import MockHttpClient from './MockHttpClient';

Next add the following private method that mocks the list retrieval inside the JQueryUIWebPart class.

       private _getMockListData(): Promise<ISPLists> {
         return MockHttpClient.get()
           .then((data: ISPList[]) => {
             var listData: ISPLists = { value: data };
             return listData;
           }) as Promise<ISPLists>;
       }

Save JQueryUIWebPart.ts
