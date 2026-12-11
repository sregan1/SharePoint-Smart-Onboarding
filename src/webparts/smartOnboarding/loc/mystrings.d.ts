declare interface ISmartOnboardingWebPartStrings {
  PropertyPane_HeaderDescription: string;
  PropertyPane_GroupName: string;
  PropertyPane_DefaultTabLabel: string;
  PropertyPane_Tab_Auto: string;
  PropertyPane_Tab_MyTasks: string;
  PropertyPane_Tab_NewHire: string;
  PropertyPane_Tab_Hires: string;
  PropertyPane_Tab_Admin: string;
}

declare module 'SmartOnboardingWebPartStrings' {
  const strings: ISmartOnboardingWebPartStrings;
  export = strings;
}
