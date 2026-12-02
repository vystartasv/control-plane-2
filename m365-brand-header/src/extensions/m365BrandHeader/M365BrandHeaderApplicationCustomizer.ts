import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import styles from './M365BrandHeader.module.scss';

export interface IM365BrandHeaderApplicationCustomizerProperties {
  title?: string;
  subtitle?: string;
}

export default class M365BrandHeaderApplicationCustomizer
  extends BaseApplicationCustomizer<IM365BrandHeaderApplicationCustomizerProperties> {
  private _topPlaceholder: PlaceholderContent | undefined;

  public onInit(): Promise<void> {
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceholder);
    this._renderPlaceholder();
    return Promise.resolve();
  }

  private _renderPlaceholder(): void {
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );
    }
    if (!this._topPlaceholder) return;

    const header = document.createElement('header');
    header.className = styles.header;
    header.setAttribute('aria-label', 'Client workspace branding');

    const mark = document.createElement('span');
    mark.className = styles.mark;
    mark.setAttribute('aria-hidden', 'true');

    const text = document.createElement('div');
    const title = document.createElement('strong');
    title.className = styles.title;
    title.textContent = this.properties.title || 'Client workspace';
    const subtitle = document.createElement('span');
    subtitle.className = styles.subtitle;
    subtitle.textContent = this.properties.subtitle || 'A shared space for your project team';
    text.append(title, subtitle);
    header.append(mark, text);
    this._topPlaceholder.domElement.replaceChildren(header);
  }

  private _onDispose = (): void => {
    this._topPlaceholder = undefined;
  };
}
