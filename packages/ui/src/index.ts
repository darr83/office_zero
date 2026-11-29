import './ui.css';

export { Backstage, type BackstageAction, type BackstageProps } from './Backstage';
export { Dialog, type DialogProps } from './Dialog';
export { FileSummary, type FileSummaryProps } from './FileSummary';
export { Notice, type NoticeProps } from './Notice';
export { Ribbon, type RibbonProps } from './Ribbon';
export {
  groupRows,
  visibleTabs,
  type RibbonBreak,
  type RibbonColor,
  type RibbonCommand,
  type RibbonGallery,
  type RibbonGalleryItem,
  type RibbonGroup,
  type RibbonItem,
  type RibbonMenu,
  type RibbonMenuItem,
  type RibbonOption,
  type RibbonSelect,
  type RibbonSwatch,
  type RibbonTab,
} from './ribbon-model';
export {
  StatusBar,
  ZOOM_MAX,
  ZOOM_MIN,
  ZOOM_STEP,
  clampZoom,
  type StatusBarProps,
} from './StatusBar';
export {
  TitleBar,
  WindowControls,
  type QuickAction,
  type TitleBarProps,
  type WindowActions,
} from './TitleBar';
