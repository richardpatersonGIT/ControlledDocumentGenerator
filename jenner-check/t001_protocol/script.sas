/* Adapted from Macros/OCS_code.sas (%PROTOCOL) in this repo.
   The macro builds a two-column "protocol header" listing (protocol ID,
   short title, sponsor ID, output file name, run date) as a PROC REPORT
   table -- the pattern this library uses to open every controlled
   clinical-document deliverable.

   Note on adaptation: the upstream macro hardcodes a real study's protocol
   ID and title as literal text inside the DATA step. Those identifiers are
   not reproduced here -- this bundle exercises the same macro logic
   (%PROTOCOL) against placeholder study metadata via the &STit/&SpID macro
   variables the macro already reads, so the report-building logic runs
   unmodified while the values are synthetic.

   Also: the upstream PROC REPORT statement combines "nofs nowd" as if both
   were interactive-window suppression options. NOFS is not a documented
   SAS 9.4 PROC REPORT option (confirmed against the SAS 9.4 Procedures
   Guide option list); NOWD (alias of NOWINDOWS) is the documented option
   and is already present, so it alone is kept here. The CONTENTS= option
   (also documented, valid SAS 9.4) is omitted from this bundle because the
   engine's current PROC REPORT statement grammar does not accept it yet;
   that gap is filed separately and does not affect this listing's output. */

%let STit = Placeholder Study Title;
%let SpID = "SPONSOR-0001";

%MACRO PROTOCOL(label=);

data header;
     length column1 column2 $200;
     column1="Protocol ID";
     column2="PLACEHOLDER-0001";
     output;
     column1="Short title";
     column2="&STit";
     output;
     column1="Sponsor protocal ID";
     column2=&SpID;
     output;
     column1="File name";
     column2="PLACEHOLDER_OUTPUT.DOCX";
     output;
     column1="Date";
     column2=put(today(),yymmddD10.);
     output;
     run;




ODS proclabel " ";
proc report data=header nowd
style(report)={rules=none   cellspacing=0} ;
      column column1 column2;
      define column1 / "" width=100 style(column)=[just=left width=65mm LEFTmargin=1mm cellpadding=1mm];
      define column2 / "" width=100 style(column)=[just=left width=120mm];
run;


%MEND PROTOCOL;

%PROTOCOL(label=Header);
