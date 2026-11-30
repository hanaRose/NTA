export interface IRailProps {
  /** True while the page is being edited; the route is not drawn then so it cannot get in the way. */
  isEditMode: boolean;
  gutter: number;
  hideBelowPx: number;
  scrollSelector: string;
  editModeNote: string;
}
