declare interface IExportExcelCommandSetStrings {
  Command1: string;
  Command2: string;
}

declare module 'ExportExcelCommandSetStrings' {
  const strings: IExportExcelCommandSetStrings;
  export = strings;
}
