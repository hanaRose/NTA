declare interface IRailWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  GutterFieldLabel: string;
  HideBelowFieldLabel: string;
  ScrollSelectorFieldLabel: string;
  ScrollSelectorDescription: string;
  EditModeNote: string;
}

declare module 'RailWebPartStrings' {
  const strings: IRailWebPartStrings;
  export = strings;
}
