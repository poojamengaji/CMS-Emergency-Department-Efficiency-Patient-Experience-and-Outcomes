
/* 1. IMPORT COMPLETE DATASET */

filename reffile
"/export/viya/homes/poojamengaji@oakland.edu/CMS/CMS_Data.xlsx";

proc import datafile=reffile
    dbms=xlsx
    out=work.cms_hospital
    replace;
    getnames=yes;
run;


/* 2. RETAIN EXISTING GOVERNMENT OWNERSHIP FLAG */

data work.cms_rq1;
    set work.cms_hospital;
run;


/* 3. VERIFY GOVERNMENT OWNERSHIP FLAG */

proc freq data=work.cms_rq1;
    tables Government_Ownership_Flag / missing;
    title "Government Ownership Flag Validation";
run;


/* 4. CREATE DUMMY VARIABLES FOR CATEGORICAL PREDICTORS */

data work.cms_rq1;
    set work.cms_rq1;

    if missing(ED_Volume_Category_Code) then
        call missing(EDV_2, EDV_3, EDV_4);
    else do;
        EDV_2=(ED_Volume_Category_Code=2);
        EDV_3=(ED_Volume_Category_Code=3);
        EDV_4=(ED_Volume_Category_Code=4);
    end;

    if missing(Hospital_Overall_Rating) then
        call missing(
            Hospital_Overall_Rating_1,
            Hospital_Overall_Rating_2,
            Hospital_Overall_Rating_3,
            Hospital_Overall_Rating_4
        );
    else do;
        Hospital_Overall_Rating_1=(Hospital_Overall_Rating=1);
        Hospital_Overall_Rating_2=(Hospital_Overall_Rating=2);
        Hospital_Overall_Rating_3=(Hospital_Overall_Rating=3);
        Hospital_Overall_Rating_4=(Hospital_Overall_Rating=4);
    end;

run;


/* 5. CORRELATION ANALYSIS */

proc corr data=work.cms_rq1 pearson;
    var
        HCAHPS_Communication
        HCAHPS_Environment
        HCAHPS_Discharge
        HCAHPS_Overall_Experience
        HCAHPS_Combined_Measure
        HCAHPS_Summary_Star_Rating
        HCAHPS_Recommend_Star_Rating
        HCAHPS_Quiet_Star_Rating
        HCAHPS_Cleanliness_Star_Rating
        HCAHPS_Overall_Star_Rating
        Hospital_Overall_Rating
        Hybrid_HWM_Score
        Excess_Days_AMI
        Excess_Days_Heart_Failure
        Excess_Days_Pneumonia;
    with ED_Median_Time_Minutes;
run;


/* 6. DEFINE THE NINE DEPENDENT VARIABLES */

%let outcomes =
    HCAHPS_Environment
    HCAHPS_Communication
    HCAHPS_Combined_Measure
    HCAHPS_Discharge
    HCAHPS_Overall_Experience
    Hybrid_HWM_Score
    Excess_Days_AMI
    Excess_Days_Heart_Failure
    Excess_Days_Pneumonia
;


/* 7. MACRO FOR RQ1 BACKWARD ELIMINATION */

%macro RQ1_Backward(y=);

    data work.train_&y;
        set work.cms_rq1;

        if nmiss(
            ED_Median_Time_Minutes,
            ED_Volume_Category_Code,
            Hospital_Overall_Rating,
            EDV_2, EDV_3, EDV_4,
            Emergency_Service_Flag,
            Acute_Care_Flag,
            Government_Ownership_Flag,
            Hospital_Overall_Rating_1,
            Hospital_Overall_Rating_2,
            Hospital_Overall_Rating_3,
            Hospital_Overall_Rating_4,
            &y
        )=0;

    run;

    title "Sample Size - &y";

    proc sql;
        select count(*) as Complete_Case_Observations
        from work.train_&y;
    quit;

    title "RQ1 Backward Elimination - &y";

    proc reg data=work.train_&y
             outest=work.BE_&y;

        model &y =
            ED_Median_Time_Minutes
            EDV_2 EDV_3 EDV_4
            Emergency_Service_Flag
            Acute_Care_Flag
            Government_Ownership_Flag
            Hospital_Overall_Rating_1
            Hospital_Overall_Rating_2
            Hospital_Overall_Rating_3
            Hospital_Overall_Rating_4

            / selection=backward
            include=1
            slstay=0.05
            aic
            adjrsq
            stb
            outstb
            details=all
            vif
            tol
            clb;

    run;
    quit;

    title "Selected Model Estimates - &y";

    proc print data=work.BE_&y;
    run;

%mend;


/* 8. RUN RQ1 FOR ALL NINE OUTCOMES */

%RQ1_Backward(y=HCAHPS_Environment);
%RQ1_Backward(y=HCAHPS_Communication);
%RQ1_Backward(y=HCAHPS_Combined_Measure);
%RQ1_Backward(y=HCAHPS_Discharge);
%RQ1_Backward(y=HCAHPS_Overall_Experience);
%RQ1_Backward(y=Hybrid_HWM_Score);
%RQ1_Backward(y=Excess_Days_AMI);
%RQ1_Backward(y=Excess_Days_Heart_Failure);
%RQ1_Backward(y=Excess_Days_Pneumonia);


/*==============================================================*/
/* RQ2: COUNTY ED SUPPLY AND MODERATION REGRESSION              */
/*==============================================================*/

/* 1. CREATE RQ2 DATASET FROM THE PROCESSED RQ1 DATASET */

data work.cms_rq2;
    set work.cms_rq1;
run;

/* 2. IDENTIFY DISTINCT COUNTIES */

proc sql;
    create table work.county_list as
    select distinct
        Hospital_State,
        Hospital_County
    from work.cms_rq2;

    create table work.county_ed_count as
    select
        Hospital_State,
        Hospital_County,
        count(distinct Hospital_ID) as County_ED_Supply
    from work.cms_rq2
    where Emergency_Service_Flag=1
      and not missing(Hospital_State)
      and not missing(Hospital_County)
      and not missing(Hospital_ID)
    group by Hospital_State, Hospital_County;

    create table work.county_supply as
    select
        a.Hospital_State,
        a.Hospital_County,
        coalesce(b.County_ED_Supply,0) as County_ED_Supply
    from work.county_list as a
    left join work.county_ed_count as b
    on a.Hospital_State=b.Hospital_State
    and a.Hospital_County=b.Hospital_County;
quit;

/* 3. CREATE THREE COUNTY ED SUPPLY GROUPS */

proc rank data=work.county_supply
    out=work.county_ranked
    groups=3 ties=mean;
    var County_ED_Supply;
    ranks County_ED_Group;
run;

/* 4. REVIEW COUNTY ED SUPPLY */

title "County ED Supply Distribution";

proc means data=work.county_supply
    n mean std min max;
    var County_ED_Supply;
run;

proc freq data=work.county_ranked;
    tables County_ED_Group / missing;
run;

/* 5. MERGE COUNTY GROUPS WITH HOSPITAL DATA */

proc sort data=work.cms_rq2;
    by Hospital_State Hospital_County;
run;

proc sort data=work.county_ranked;
    by Hospital_State Hospital_County;
run;

data work.cms_rq2_county;
    merge work.cms_rq2(in=a)
          work.county_ranked(in=b);
    by Hospital_State Hospital_County;
    if a;

    if missing(County_ED_Supply) then County_ED_Supply=0;
    if missing(County_ED_Group) then County_ED_Group=0;
run;

/* 6. LABEL COUNTY SUPPLY GROUPS */

data work.cms_rq2_county;
    set work.cms_rq2_county;

    length County_ED_Group_Label $10;

    if County_ED_Group=0 then County_ED_Group_Label="Low";
    else if County_ED_Group=1 then County_ED_Group_Label="Medium";
    else if County_ED_Group=2 then County_ED_Group_Label="High";
run;

title "County ED Supply Group Distribution";

proc freq data=work.cms_rq2_county;
    tables County_ED_Group_Label / missing;
run;

/* 7. VERIFY HOSPITAL TYPE */

title "Hospital Type Distribution";

proc freq data=work.cms_rq2_county;
    tables Acute_Care_Flag / missing;
run;

/* 8. CENTER ED MEDIAN TIME */

proc sql noprint;
    select mean(ED_Median_Time_Minutes)
    into :ED_TIME_MEAN trimmed
    from work.cms_rq2_county
    where not missing(ED_Median_Time_Minutes);
quit;

data work.cms_rq2_final;
    set work.cms_rq2_county;

    ED_Time_C=ED_Median_Time_Minutes-&ED_TIME_MEAN;
run;

/*==============================================================*/
/* 9. RQ2 MODERATION REGRESSION MACRO                            */
/*==============================================================*/

%macro RQ2_Moderation(y=);

    /* Create outcome-specific complete-case dataset */

    data work.rq2_&y;
        set work.cms_rq2_final;

        if nmiss(
            &y,
            ED_Time_C,
            ED_Volume_Category_Code,
            County_ED_Group,
            Acute_Care_Flag,
            Emergency_Service_Flag,
            Government_Ownership_Flag,
            Hospital_Overall_Rating_1,
            Hospital_Overall_Rating_2,
            Hospital_Overall_Rating_3,
            Hospital_Overall_Rating_4
        )=0;
    run;

    /* Report sample size */

    title "RQ2 Sample Size - &y";

    proc sql;
        select count(*) as Sample_Size
        from work.rq2_&y;
    quit;

    /* Moderation regression */

    title "RQ2 Moderation Regression - &y";

    proc glm data=work.rq2_&y;

        class
            ED_Volume_Category_Code
            County_ED_Group
            Acute_Care_Flag;

        model &y =
            ED_Time_C
            ED_Volume_Category_Code
            County_ED_Group
            Acute_Care_Flag

            ED_Time_C*ED_Volume_Category_Code
            ED_Time_C*County_ED_Group
            ED_Time_C*Acute_Care_Flag

            Emergency_Service_Flag
            Government_Ownership_Flag
            Hospital_Overall_Rating_1
            Hospital_Overall_Rating_2
            Hospital_Overall_Rating_3
            Hospital_Overall_Rating_4

            / solution ss3;

    run;
    quit;

%mend RQ2_Moderation;

/*==============================================================*/
/* 10. RUN RQ2 FOR ALL NINE OUTCOMES                             */
/*==============================================================*/

%RQ2_Moderation(y=HCAHPS_Environment);
%RQ2_Moderation(y=HCAHPS_Communication);
%RQ2_Moderation(y=HCAHPS_Combined_Measure);
%RQ2_Moderation(y=HCAHPS_Discharge);
%RQ2_Moderation(y=HCAHPS_Overall_Experience);
%RQ2_Moderation(y=Hybrid_HWM_Score);
%RQ2_Moderation(y=Excess_Days_AMI);
%RQ2_Moderation(y=Excess_Days_Heart_Failure);
%RQ2_Moderation(y=Excess_Days_Pneumonia);

title;
