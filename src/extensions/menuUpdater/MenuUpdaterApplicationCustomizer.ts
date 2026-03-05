import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IMenuUpdaterApplicationCustomizerProperties {
}

export interface IMenuItemDefinition {
  caption: string;
  title: string;
  url: string;
  position: number;
}

export interface IMenuClassNames {
  buttonClass: string;
  linkContentClass: string;
  labelClass: string;
}

/** A Custom Action which can be run during execution of a Client Side Application */
export default class MenuUpdaterApplicationCustomizer
  extends BaseApplicationCustomizer<IMenuUpdaterApplicationCustomizerProperties> {
    private readonly customItemAttribute: string = 'data-custom-menu-item';

    // Items to remove from the menu, identified by button name attribute
    private readonly itemsToRemove: string[] = [
      'App', 'Unterwebsite'
    ];

    // Items to add to the menu
    private readonly itemsToAdd: IMenuItemDefinition[] = [
      {
        caption: 'Heise Newsticker',
        title: 'Informationen',
        url: 'https://www.heise.de',
        position: 0
       }
    ];

  @override
  public onInit(): Promise<void> {
    if (window.location.pathname.toLocaleLowerCase().indexOf('viewlsts.aspx') !== -1) {
      this.applyCustomization();
    }
    return Promise.resolve();
  }

  private applyCustomization = () => {
    // tslint:disable-next-line: max-line-length
    const newButton: HTMLDivElement = document.querySelector('div.CommandBarItem-link:has(i.od-CommandBarItem-down)') as HTMLDivElement;
    if (newButton) {
      newButton.onclick = this.menuOpenClicked;
    } else {
      console.log('Button noch nicht da :-o');
      window.setTimeout(this.applyCustomization, 300);
    }
  }

  private menuOpenClicked = async () => {
    const items: NodeListOf<HTMLLIElement> = await this.getExistingMenuItems();
    if (!items || !items.length) {
      return;
    }

    // Get the parent UL to manipulate items
    const menuList: HTMLUListElement = items[0].parentElement as HTMLUListElement;
    if (!menuList) {
      return;
    }

    // Skip if we already customized this menu instance
    // tslint:disable-next-line: max-line-length
    const existingCustomItems: NodeListOf<HTMLLIElement> = menuList.querySelectorAll(`li[${this.customItemAttribute}]`) as NodeListOf<HTMLLIElement>;
    if (existingCustomItems.length > 0) {
      return;
    }

    // Hide the menu while we manipulate it to prevent flicker
    const calloutContainer: HTMLElement = menuList.closest('div.ms-Callout-container') as HTMLElement;
    const originalVisibility: string = calloutContainer ? calloutContainer.style.visibility : '';
    if (calloutContainer) {
      calloutContainer.style.visibility = 'hidden';
    }

    // Extract dynamic class names from the first existing item
    const classNames: IMenuClassNames = this.extractClassNames(items[0]);

    // Remove unwanted items
    items.forEach((item: HTMLLIElement) => {
      const button: HTMLButtonElement = item.querySelector('button[role="menuitem"]') as HTMLButtonElement;
      if (button && this.itemsToRemove.indexOf(button.name) !== -1) {
        item.remove();
      }
    });

    // Add new items at specified positions
    this.itemsToAdd.forEach((itemDef: IMenuItemDefinition) => {
      const newItem: HTMLLIElement = this.createMenuItem(itemDef, classNames);
      const currentChildren: HTMLCollection = menuList.children;
      if (itemDef.position >= 0 && itemDef.position < currentChildren.length) {
        menuList.insertBefore(newItem, currentChildren[itemDef.position]);
      } else {
        menuList.appendChild(newItem);
      }
    });

    // Update aria attributes on all remaining items
    this.updateAriaAttributes(menuList);

    // Show the menu again
    if (calloutContainer) {
      calloutContainer.style.visibility = originalVisibility;
    }
  }

  private getExistingMenuItems = (): Promise<NodeListOf<HTMLLIElement> | undefined> => {
    const selector: string = 'div.ms-Callout-container ul.ms-ContextualMenu-list li.ms-ContextualMenu-item';
    return new Promise((resolve) => {
      const intervalMs: number = 100;
      const maxMs: number = 2000;
      let elapsed: number = 0;

      const intervalId: number = window.setInterval(() => {
        const elements: NodeListOf<HTMLLIElement> = document.querySelectorAll(selector) as NodeListOf<HTMLLIElement>;
        if (elements.length > 0) {
          window.clearInterval(intervalId);
          resolve(elements);
        } else {
          elapsed += intervalMs;
          if (elapsed >= maxMs) {
            window.clearInterval(intervalId);
            resolve(undefined);
          }
        }
      }, intervalMs);
    });
  }

  private extractClassNames = (existingItem: HTMLLIElement): IMenuClassNames => {
    const button: HTMLButtonElement = existingItem.querySelector('button[role="menuitem"]') as HTMLButtonElement;
    const linkContent: HTMLElement = existingItem.querySelector('[class*="linkContent"]') as HTMLElement;
    const label: HTMLElement = existingItem.querySelector('[class*="label"]') as HTMLElement;

    return {
      buttonClass: button ? button.className : 'ms-ContextualMenu-link',
      linkContentClass: linkContent ? linkContent.className : 'ms-ContextualMenu-linkContent',
      labelClass: label ? label.className : 'ms-ContextualMenu-itemText'
    };
  }

  private createMenuItem = (itemDef: IMenuItemDefinition, classNames: IMenuClassNames): HTMLLIElement => {
    const li: HTMLLIElement = document.createElement('li');
    li.setAttribute('role', 'presentation');
    li.setAttribute(this.customItemAttribute, 'true');
    li.title = itemDef.title;
    li.className = 'ms-ContextualMenu-item';

    const button: HTMLButtonElement = document.createElement('button');
    button.name = itemDef.caption;
    button.className = classNames.buttonClass;
    button.setAttribute('aria-label', itemDef.caption);
    button.setAttribute('aria-disabled', 'false');
    button.setAttribute('role', 'menuitem');
    button.tabIndex = 0;
    button.addEventListener('click', () => {
      window.location.href = itemDef.url;
    });

    const div: HTMLDivElement = document.createElement('div');
    div.className = classNames.linkContentClass;

    const span: HTMLSpanElement = document.createElement('span');
    span.className = classNames.labelClass;
    span.textContent = itemDef.caption;

    div.appendChild(span);
    button.appendChild(div);
    li.appendChild(button);

    return li;
  }

  private updateAriaAttributes = (menuList: HTMLUListElement): void => {
    // tslint:disable-next-line: max-line-length
    const remainingItems: NodeListOf<HTMLLIElement> = menuList.querySelectorAll('li.ms-ContextualMenu-item') as NodeListOf<HTMLLIElement>;
    const totalCount: number = remainingItems.length;

    remainingItems.forEach((item: HTMLLIElement, index: number) => {
      const button: HTMLButtonElement = item.querySelector('button[role="menuitem"]') as HTMLButtonElement;
      if (button) {
        button.setAttribute('aria-posinset', String(index + 1));
        button.setAttribute('aria-setsize', String(totalCount));
      }
    });
  }
}
