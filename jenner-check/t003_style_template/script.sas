/* Adapted from Macros/OCS_code.sas in this repo -- the PROC TEMPLATE
   definition of styles.listingOCS, their custom ODS LISTING style for
   controlled-document output (Courier New 8pt body text, right-justified
   data cells, fixed body margins, bold 24pt Arial content titles).

   The style definition itself is reproduced unmodified. A small mock
   dataset and a PROC PRINT under "ods listing style=styles.listingOCS"
   were added to actually exercise the style -- the repo defines the style
   but the style isn't applied anywhere else in the file, so applying it to
   real output is the natural way to test it runs and renders. */

proc template;
	define style styles.listingOCS;
        parent=styles.Monospace;
		class usertext /
			font_size = 8pt
			font_face = "Courier New"
          ;
	  style paragraph from usertext;
	  Style Data from Data /
             Just=right;

		class body /
			topmargin = 0.79in
			leftmargin = 0.79in
			rightmargin = 0.79in
			;
		class contenttitle /
		fontweight = bold
		just=left
		font_size = 24pt
		font_face = "Arial";
	end;
run;

data work.listing_demo;
  length param $12;
  input param $ value;
  datalines;
Metric_A 42.5
Metric_B 2.1
Metric_C 118.7
Metric_D 3.9
;
run;

ods listing style=styles.listingOCS;
proc print data=work.listing_demo;
run;
ods listing close;
