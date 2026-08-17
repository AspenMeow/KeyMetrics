/* Adapted from MetricsByCollTrend.sas, the AA Metrics -SRI report block
   (the final proc report in the %ppsmetricdp macro, around line 1329).

   The original reads AAprog -- itself sourced from BIMSUTST.* tables over
   ODBC against Michigan State's data warehouse -- and filters to one MAU
   (college) to build "aads" before this report runs. Here that same-shaped
   aads dataset (dummy, Dept, TAXONOMY, year, PCT_SCHLR_RSCH_INDEX1) is
   supplied inline as sample data for one department across three years, and
   the PROC REPORT crosstab + computed year-over-year percent-change columns
   are reproduced unmodified from the source script. */

data aads;
length Dept $40 TAXONOMY $30;
input dummy Dept $ TAXONOMY $ year PCT_SCHLR_RSCH_INDEX1;
datalines;
1 Dept_of_Animal_Science Agricultural_Sciences 2018 42.10
1 Dept_of_Animal_Science Agricultural_Sciences 2019 45.30
1 Dept_of_Animal_Science Agricultural_Sciences 2020 51.80
1 Dept_of_Crop_and_Soil_Sciences Agricultural_Sciences 2018 30.00
1 Dept_of_Crop_and_Soil_Sciences Agricultural_Sciences 2019 27.50
1 Dept_of_Crop_and_Soil_Sciences Agricultural_Sciences 2020 24.90
;
run;

data aads;
set aads;
Dept = translate(Dept, ' ', '_');
TAXONOMY = translate(TAXONOMY, ' ', '_');
run;

/* AA Metrics -SRI report, unmodified from MetricsByCollTrend.sas's
   %ppsmetricdp macro body (single-college case) */
ods proclabel="AA Metrics College of Agriculture and Natural Resources";
proc report data=aads style(report)={outputwidth=95% font_size=8pt} style(header)={font_face='Arial, Helvetica' font_size=8pt}
spanrows ;
title1 h=13pt "AA Metrics -SRI"  ;
title2 h=6pt " ";
title3 h=10pt "College of Agriculture and Natural Resources" ;
footnote3 h=9pt justify=left " ";
footnote4 j = r 'Page !{thispage} of !{lastpage}';
column dummy Dept TAXONOMY  PCT_SCHLR_RSCH_INDEX1,year ('Percent Change'   fiveyr Oneyr);
define dummy/ group noprint;
define Dept/ order group 'Department' ;
define TAXONOMY/group 'Taxonomy';
define year/'Year' across;
define PCT_SCHLR_RSCH_INDEX1/' ' analysis sum format=comma15.2 ;
define fiveyr/'Five Year' computed format=percentn15.1;
define Oneyr/'One Year' computed format=percentn15.1;
compute fiveyr;
fiveyr = (_c6_- _c4_)/_c4_;
if fiveyr gt 0 & fiveyr ne . then call define(_col_,"style","style={background=#a1d99b}");
	 else if fiveyr lt 0 & fiveyr ne . then call define(_col_,"style","style={background=#fff7bc}");
endcomp;
compute oneyr;
oneyr = (_c6_- _c5_)/_c5_;
if oneyr gt 0 & oneyr ne . then call define(_col_,"style","style={background=#a1d99b}");
	 else if oneyr lt 0 & oneyr ne . then call define(_col_,"style","style={background=#fff7bc}");
endcomp;
compute dept;
     if find(Dept,'All','i') then call define(_row_,"style","style={font_weight=bold}");
endcomp;
break before dummy/ page;
run;
