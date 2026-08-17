/* Adapted from Macros/OCS_code.sas (%ODSPD_Init, %ODSPD_Open, %ODSPD_Close)
   in this repo. These three macros form the open/close bracket the library
   uses around each captured report section: %ODSPD_Init declares the two
   global macro variables that track the current ODS document library and
   catalog, %ODSPD_Open opens an ODS document capture and records which
   library/catalog it's writing into, and %ODSPD_Close closes it. Between
   the open and close this bundle runs a small PROC PRINT, the same
   "capture whatever runs in between" pattern the macros are built for.

   No data substitution was needed for these three macros -- they take no
   embedded values, just library=/catalog=/mode= arguments -- so the macro
   bodies are reproduced unmodified; only a small mock dataset and PROC
   PRINT call were added as the thing being captured. */

%MACRO ODSPD_Init;
%global ODSPD_currentLibrary;
%global ODSPD_currentCatalog;
%MEND ODSPD_Init;

%MACRO ODSPD_Open(library=, catalog=, mode=update);
%let ODSPD_currentLibrary=&library;
%let ODSPD_currentCatalog=&catalog;
ods document name=&library..&catalog(&mode);
%MEND ODSPD_Open;

%MACRO ODSPD_Close;
ods document close;
%MEND ODSPD_Close;

%ODSPD_Init;
%ODSPD_Open(library=work, catalog=demodoc, mode=write);

data work.demo;
  length site $10 subj 8;
  input site $ subj;
  datalines;
SiteA 101
SiteA 102
SiteB 201
SiteB 202
SiteC 301
;
run;

proc print data=work.demo;
run;

%ODSPD_Close;

%put NOTE: ODSPD_currentLibrary=&ODSPD_currentLibrary ODSPD_currentCatalog=&ODSPD_currentCatalog;
