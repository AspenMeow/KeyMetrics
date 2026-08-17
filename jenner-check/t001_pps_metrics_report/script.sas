/* Adapted from WriteReptUndergrd.sas (the %ppsmetric report block, lines ~657-736)
   and the percentile-threshold pattern in old code/WriteRept.sas (PROC UNIVARIATE
   with pctlpre=PSV1-PSV5 pctlpts=33.3 66.6).

   The original reads Devdm.rowdata_no_extras / BIMSUTST.* via ODBC/Oracle libnames
   against Michigan State's data warehouse. Here that same-shaped "pps" dataset
   (MANAGE_LEVEL_3, Dept, Undergraduates, Masters, Doctoral, Grad_Prof, V1-V5) is
   supplied inline as sample data below, and the PROC REPORT + PROC TEMPLATE +
   conditional-coloring logic is reproduced from the source script. */

proc template;
 define style Styles.Custom;
 parent = Styles.Printer;
 Style SystemTitle from SystemTitle /
Font = ("Arial, Helvetica", 6pt, bold );
Style SystemFooter from systemFooter /
Font = ("Arial, Helvetica", 6pt, bold );

class color_list /
'link' = blue /* links */
'bgH' = white /* row and column header background */
'bgT' = white /* table background */
'bgD' = white /* data cell background */
'fg' = black /* text color */
'bg' = white;
class Table from Output /
 frame = box
rules = all
cellpadding = 4pt
cellspacing = 0.2pt
borderwidth = 0.1pt
bordercolor = #636363
background = color_list('bgT');
 end;
run;

/* sample data shaped like the "pps" dataset MetricsByCollTrend.sas / WriteReptUndergrd.sas
   build from Devdm.rowdata_no_extras + BIMSUTST.* joins -- one lead college, several
   departments, with the same five ratio metrics (V1-V5) the original computes */
data pps;
length MANAGE_LEVEL_3 $2 Dept $40 leadcoll $40;
input MANAGE_LEVEL_3 $ Dept $ Undergraduates Masters Doctoral Grad_Prof V1 V2 V3 V4 V5;
leadcoll = "08-College of Agriculture and Natural Resources";
datalines;
08 08-Dept_of_Agricultural_Economics 412 58 21 0 185000 210 0.62 410000 95000
08 08-Dept_of_Animal_Science 530 44 33 0 221000 198 0.58 520000 102000
08 08-Dept_of_Crop_and_Soil_Sciences 298 39 27 0 164000 175 0.71 380000 88000
08 08-Dept_of_Entomology 145 22 18 0 132000 160 0.55 290000 76000
08 08-Dept_of_Food_Science_and_Human_Nutrition 376 51 24 0 198000 205 0.66 455000 99000
08 08-Dept_of_Forestry 187 19 14 0 121000 150 0.49 240000 61000
08 08-All 1948 233 137 0 1021000 1098 0.6017 2295000 521000
;
run;

data pps;
set pps;
Dept = translate(Dept, ' ', '_');
run;

/* college has professional (Grad_Prof) students, matching the &gradprofn=0 branch
   check in the original macro */
data _null_;
set pps end=eof;
if Grad_Prof > 0 then call symput('gradprofn','1');
run;
%if %symexist(gradprofn)=0 %then %let gradprofn=0;

/* percentile thresholds for the conditional cell coloring, same pattern as
   old code/WriteRept.sas: PROC UNIVARIATE ... pctlpre=PSV1-PSV5 pctlpts=33.3 66.6 */
proc univariate data=pps noprint;
 var V1 V2 V3 V4 V5;
 output out=qt pctlpre=PSV1 PSV2 PSV3 PSV4 PSV5 pctlpts=33.3 66.6;
run;

proc transpose data=qt out=qtlg;
run;

data _null_;
set qtlg;
call symput(_NAME_,col1);
run;

/* the actual PPS Metrics report, unmodified from WriteReptUndergrd.sas's %ppsmetric
   macro body (the %do k=1 %to &collcnt loop collapses to one college here) */
%macro colorblock(var=V, t=PSV, j=2, add=5);
	  compute &&var.&j;
     if &&var.&j lt &&&t.&j.33_3 & &&var.&j ne . then call define(_col_,"style","style={background=#fff7bc}");
	 else if &&var.&j gt &&&t.&j.66_6 & &&var.&j ne . then call define(_col_,"style","style={background=#a1d99b}");
	 else if &&var.&j ne . then call define(_col_,"style","style={background=#bdbdbd}");
	 if find(_c1_,'All','i') then  CALL DEFINE("_c%eval(&j+&add)_", "style","STYLE=[BACKGROUND=#ffffff]");
       endcomp;
   %mend;

data ds;
set pps;
where MANAGE_LEVEL_3="08";
call symput('collname',leadcoll);
run;

ods proclabel="Agriculture and Natural Resources";
proc report data=ds style(report)={outputwidth=100%} style(header)={font_face='Arial, Helvetica' font_size=8pt};
		title1 h=13pt "PPS Metrics by Lead Organization Structure";
		title2 h=6pt " ";
		title3 h=10pt "&collname";
		footnote1 h=9pt justify=left "Note: master student counts include non-degree seeking lifelong graduates and MSU Law lifelong students.";
		footnote2 h=9pt justify=left "Departments included are those led by instructional colleges and have data in at least one PPS metrics.";
		footnote4 j = r 'Page !{thispage} of !{lastpage}';
		column MANAGE_LEVEL_3 Dept Undergraduates Masters Doctoral Grad_Prof V1 V2 V3 V4 V5;
		define Dept/display 'Dept Name';
		define Undergraduates/display "Undergrads Fall 2020" format=comma15.0;
		define Masters/display "Masters Fall 2020" format=comma15.0;
		define Doctoral/display "Doctoral Fall 2020" format=comma15.0;
		define Grad_Prof/display "Professional Students Fall 2020" format=comma15.0;
		define V1/display "General Fund Budget/FY Admin SCH" format=dollar15.0 style(column)=[width=8%];
		define V2/display "Admin Based SCH per Rank Fac FY" format=comma15.0 style(column)=[width=8%];
		define V3/display "Tuition Revenue/Instructional Cost" format=percentn15.0 style(column)=[width=8%];
		define V4/display "Total Grants - 3 Year Average-PI-Real$" format=dollar15.0;
		define V5/display "Total Grant PI Based/TS AF-FTE" format=dollar15.0 style(column)=[width=8%];
		define MANAGE_LEVEL_3/group noprint;
		break before MANAGE_LEVEL_3 / page;

 compute V1;
     if V1 lt &PSV133_3 & V1 ne . then call define(_col_,"style","style={background=#a1d99b}");
	 else if V1 gt &PSV166_6 & V1 ne . then call define(_col_,"style","style={background=#fff7bc}");
	 else if V1 ne . then call define(_col_,"style","style={background=#bdbdbd}");
	 if find(_c1_,'All','i') then  CALL DEFINE("_c6_", "style","STYLE=[BACKGROUND=white]");

 endcomp;
 %colorblock(j=2);
 %colorblock(j=3);
 %colorblock(j=4);
 %colorblock(j=5);
 compute Dept;
     if find(Dept,'All','i') then call define(_row_,"style","style={font_weight=bold}");

 endcomp;

run;
