import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
//import { Dialog } from '@microsoft/sp-dialog';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

import * as strings from 'LeadershipTemplateApplicationCustomizerStrings';

const LOG_SOURCE: string = 'LeadershipTemplateApplicationCustomizer';
require('../assets/OOTB-Override.css')

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface ILeadershipTemplateApplicationCustomizerProperties {
  // This is an example; replace with your own property
  testMessage: string;
}

/** A Custom Action which can be run during execution of a Client Side Application */
export default class LeadershipTemplateApplicationCustomizer
  extends BaseApplicationCustomizer<ILeadershipTemplateApplicationCustomizerProperties> {

  private replaceDirectorTitle(): void {
    const selector = 'div[title="Director of Human Services Police"]';
    const nodes = document.querySelectorAll<HTMLDivElement>(selector);
    nodes.forEach(node => {
      if (node && node.textContent?.trim() !== 'Leadership Development Coach') {
        node.textContent = 'Leadership Development Coach';
      }
    });
  }

  private attachMoreClickHandlers(): void {
    const selector = '[data-icon-name="More"]';
    const nodes = document.querySelectorAll<HTMLElement>(selector);
    nodes.forEach(node => {
      if (!node.hasAttribute('data-lto-listener')) {
        node.addEventListener('click', () => {
          //this.replaceDirectorTitle();
          alert('More button clicked - additional logic can be implemented here.'); 
        });
        node.setAttribute('data-lto-listener', 'true');
      }
    });
  }

  private async attachGoToWebsiteClickHandler(): Promise<void> {
    const selector = 'a[aria-label="Go to website"]';
    const nodes = document.querySelectorAll<HTMLAnchorElement>(selector);
    
    // Get the current page context
    const pageContext = this.context.pageContext;
    const listId = pageContext.list?.id;
    const itemId = pageContext.listItem?.id;
    
    // Fetch CategoryofNews from Site Pages library using PnP JS
    if (listId && itemId) {
      try {
        // Initialize PnP JS with the current context
        const sp = spfi().using(SPFx(this.context));
        
        // Query the list item for CategoryofNews column
        const item = await sp.web.lists.getById(listId.toString()).items.getById(itemId).select('CategoryofNews')<any>();
        const category = item.CategoryofNews || '';
        
        console.log(`Fetched CategoryofNews: ${category}`);
        let targetUrl = 'https://njdhs.sharepoint.com/_layouts/15/sharepoint.aspx?v=news&locale=en-us';
        
        if (category.includes('Leadership Lift')) {
          targetUrl = 'https://njdhs.sharepoint.com/sites/LeadershipCentral/_layouts/15/news.aspx?title=Leadership%20Lift%20News&newsSource=1&instanceId=00000000-0000-0000-0000-000000000002&webPartId=8c88f208-6c77-4bdb-86a0-0c47b4316588&serverRelativeUrl=%2Fsites%2FLeadershipCentral%2FSitePages%2FTopicHome.aspx&pagesListId=d3fb8172-4957-4653-ad7b-d7be0e1a856b';
        } else if (category.includes('Leadership Insight & Impact')) {
          targetUrl = 'https://njdhs.sharepoint.com/sites/LeadershipCentral/_layouts/15/news.aspx?title=Leadership%20Insight%20%26%20Impact%20News&newsSource=1&instanceId=3f93320f-0199-41bc-ab57-495b2e8d8e6c&webPartId=8c88f208-6c77-4bdb-86a0-0c47b4316588&serverRelativeUrl=%2Fsites%2FLeadershipCentral%2FSitePages%2FTopicHome.aspx&pagesListId=d3fb8172-4957-4653-ad7b-d7be0e1a856b';
        }
        console.log(`Setting Go to website URL to: ${targetUrl}`);
        nodes.forEach(node => {
          if (!node.hasAttribute('data-lto-website-listener')) {
            node.href = targetUrl;
            node.setAttribute('data-lto-website-listener', 'true');
          }
        });
      } catch (error) {
        console.error('Error fetching CategoryofNews:', error);
        Log.error(LOG_SOURCE, error instanceof Error ? error : new Error(String(error)));
      }
    }
  }

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);

    let message: string = this.properties.testMessage;
    if (!message) {
      message = '(No properties were provided.)';
    }

    // attempt immediate replacement
    this.replaceDirectorTitle();
    this.attachMoreClickHandlers();
    await this.attachGoToWebsiteClickHandler();

    // watch for late-loaded / dynamically added content and replace when needed
    if (typeof MutationObserver !== 'undefined') {
      const observer = new MutationObserver(async (mutations) => {
        for (const m of mutations) {
          if (m.addedNodes && m.addedNodes.length > 0) {
            this.replaceDirectorTitle();
            this.attachMoreClickHandlers();
            await this.attachGoToWebsiteClickHandler();
            break;
          }
        }
      });
      observer.observe(document.body, { childList: true, subtree: true });
    }
    return Promise.resolve();
  }
}
