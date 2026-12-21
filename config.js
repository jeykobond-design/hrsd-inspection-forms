/* Settings for the HRSD Pipeline inspection forms on SharePoint.
   Change a value, save, and reload the page. Leave siteUrl blank to use the site the page is stored in. */
window.SP_CONFIG = {
  siteUrl: '',                        // e.g. 'https://sharepoint.hrsd.com/sites/ConditionAssessment'
  testsList: 'Inspection Tests',      // list that holds one item per pipeline inspection test
  reportsList: 'Daily Reports',       // list that holds one item per daily field report
  photoLibrary: 'Inspection Photos',  // document library that holds the tech memo photos
  refreshSeconds: 30,                 // how often the page re-reads the list to show other people's tests
  autoCreate: true,                   // create the list and library the first time the page opens (needs Manage Lists)
  deviceOnly: true                    // GitHub test copy: no SharePoint, tests and photos stay on this device
};
