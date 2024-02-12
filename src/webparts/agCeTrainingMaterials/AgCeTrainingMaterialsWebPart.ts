import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { escape } from '@microsoft/sp-lodash-subset';
import styles from './AgCeTrainingMaterialsWebPart.module.scss';
import * as strings from 'AgCeTrainingMaterialsWebPartStrings';
import { Environment, EnvironmentType, DisplayMode } from '@microsoft/sp-core-library';
import * as TMCWP_Export from './TMCWP_Export';
//import * as TMCWP from './TMCWP';
import { SPComponentLoader } from '@microsoft/sp-loader';
//import 'jquery';
// import 'sp-init';
// import 'microsoft-ajax';
// import 'sp-runtime';
// import 'sharepoint';
// import 'sp-taxonomy';
import 'camljs';
//import 'jqx';
import 'TMCWP';
require('../../../src/webparts/agCeTrainingMaterials/TMCWP.css');
require('../../../src/webparts/agCeTrainingMaterials/Scripts/jqwidgets/styles/jqx.base.css');
//var SP = <any>require('sharepoint');




export interface IAgCeTrainingMaterialsWebPartProps {
  description: string;
}

export default class AgCeTrainingMaterialsWebPart extends BaseClientSideWebPart<IAgCeTrainingMaterialsWebPartProps> {
  jQuery: any;

  public render(): void {
    this.domElement.innerHTML = `
    <div class="ms-webpart-chrome-title" id="WebPartWPQ5_ChromeTitle">
	<span title="Ag &amp; CE Technical Materials - Allows authors to enter rich text content." id="WebPartTitleWPQ5"
		class="js-webpart-titleCell">
		<h2 style="text-align:justify;" class="ms-webpart-titleText-TMCWP">
			<span>Ag&amp;Ce Technical Materials</span><span id="WebPartCaptionWPQ5"></span>
		</h2>
	</span>
</div>
    <div class="TMCWPContainer">
    <div class="TMCWPMainPanel TMCWPAdminPanel">
        <div class="TMCWPHeaderPanel TMCWPHeaderAdminPanel">
            <h2 class="TMCWPchoose TMCWPchooseAdmin">Admin Operations:</h2>
        </div>
        <div class="TMCWPGroupColFil">
            <div class="TMCWPcolumnContainer">
                <h2 class="TMCWPchoose">
                    Choose Columns (*ie: Business,Community,...):
                </h2>
                <div>
                    <input type="text" class="TMCWPText TMCWPSelectColumnText">
                </div>
            </div>
            <div class="TMCWPfilterContainer">
                <h2 class="TMCWPchoose">
                    Filters (*ie: Business:Ag & CE:Ag:CE, Document Status:Released,...):
                </h2>
                <div>
                    <input type="text" class="TMCWPText TMCWPSelectFilterText">
                </div>
            </div>
            <div class="TMCWPsortContainer">
                <h2 class="TMCWPchoose">
                    Sort (*ie: TM Visibility:ASC, Document Status:DESC,...):
                </h2>
                <div>
                    <input type="text" class="TMCWPText TMCWPSortContainerText">
                </div>
            </div>
            <div class="TMCWPgroupByContainer">
                <h2 class="TMCWPchoose">
                    Group By:
                </h2>
                <div>
                    <input type="text" class="TMCWPText TMCWPGroupByText">
                </div>
            </div>
            <div class="TMCWPPageSizeContainer">
                <h2 class="TMCWPchoose">
                    Page Size:
                </h2>
                <input type="text" class="TMCWPText TMCWPPageSizeText">
            </div>
            <div class="TMCWPReload">
                <button type="button" class="TMCWPButtonReload"
                    onclick="javascript:TMCWPUtils.reload(this)">Apply</button>
            </div>
        </div>
    </div>
    <div class="TMCWPLoader">
        <img class="TMCWPLoaderImage" />
    </div>
    <div class="TMCWPMainPanel TMCWPDatasheetPanel">
        <div class="TMCWPSearchLink">
            <div class="TMCWPSearchLinkTitleContainer">
                <h2 class="TMCWPchoose TMCWPsearch">
                    TMC Search:
                </h2>
            </div>
            <div class="TMCWPSearchLinkTextContainer">
                <input type="text" class="TMCWPText TMCWPlink TMCWPSearchLinkText" id="TMCSearchEngine">
            </div>
            <div class="TMCWPSearchLinkButtonContainer">
                <button type="button" class="TMCWPButtonLink" onclick="javascript:TMCWPUtils.search(this)">GO</button>
            </div>
            <div class="TMCWPSearchLinkInfoContainer">
                <img class="TMCWPInfoIcon" src="/sites/PDES/siteassets/WebParts/TMCWP/images/icon.png" />
            </div>
        </div>
        <div class="TMCWPPOP">
            <div class="TMCWPPOPText">
                <img src="/sites/PDES/SiteAssets/WebParts/TMCWP/images/TMCWP_Info.jpg" width="500px">
            </div>
        </div>
        <div class="TMCWP">
        </div>
    </div>
</div>`;


    if (Environment.type == EnvironmentType.SharePoint) {
      SPComponentLoader.loadScript('https://code.jquery.com/jquery-2.1.1.min.js', {
        globalExportsName: 'jQuery'
      }).then(($: any) => {
        this.jQuery = $;
        SPComponentLoader.loadScript('https://cdnjs.cloudflare.com/ajax/libs/jqwidgets/18.0.0/jqwidgets/jqx-all.js', {
          globalExportsName: 'jQuery'
        })
      }).then(() => {

        return SPComponentLoader.loadScript('/_layouts/15/init.js', {
          globalExportsName: '$_global_init'
        })
      })
        .then((): Promise<{}> => {
          return SPComponentLoader.loadScript('/_layouts/15/MicrosoftAjax.js', {
            globalExportsName: 'Sys'
          });
        })
        .then((): Promise<{}> => {
          return SPComponentLoader.loadScript('/_layouts/15/SP.Runtime.js', {
            globalExportsName: 'SP'
          });
        })
        .then((): Promise<{}> => {
          return SPComponentLoader.loadScript('/_layouts/15/sp.js', {
            globalExportsName: 'SP'
          });
        })
        .then((): Promise<{}> => {
          return SPComponentLoader.loadScript('/_layouts/15/SP.Taxonomy.js', {
            globalExportsName: 'SP'
          });
        })
        .then(() => {
          if (this.displayMode == DisplayMode.Edit) {
            this.domElement.querySelector(".TMCWPAdminPanel").classList.add("TMCWPactive");
            //TMCWP_Export.TMCWP_Export();
            SP.SOD.executeFunc('sp.js', 'SP.ClientContext', TMCWP_Export.TMCWP_Export);
          } else if (this.displayMode == DisplayMode.Read) {
            //TMCWP_Export.TMCWP_Export();
            SP.SOD.executeFunc('sp.js', 'SP.ClientContext', TMCWP_Export.TMCWP_Export);
          }
        });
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
