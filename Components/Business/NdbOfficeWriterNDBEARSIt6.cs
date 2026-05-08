using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;
using System.Collections;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBEARSIt6 : NdbOfficeWriterReport
    {
        protected string reportLocationId;
        protected long LocationInId;
        protected int reportTime;
        protected int reportCYMonth;
        public string timeList;
        public string formverion;

        //public string elementList;

        public string elementList1;
        public string elementList2;
        public string elementList3;
        public string elementList4;
        public string elementList5;

        protected string reportTemplatePath;
        protected int tabIndex = 0;

        protected string database_name = "";

        protected ExcelApplication xla = new ExcelApplication();
        protected Workbook workbook = null;

        

        protected string query1 = @"		
select [AgencyId],[StateId],[RegionId],[LocationId],
[75236],[75237],[75238],[75239],[75240],
[75241],[75242],[75243],[75244],[75245],
[75246],[75247],[75248],[75249],[75250],
[75251],[75252],[75253],[75254],[75255],
[75256],ISNULL([75257],0)+ISNULL([75321],0)+ISNULL([75322],0)+ISNULL([75323],0)+ISNULL([75324],0) as [75257],
[75258]
from 
(SELECT * FROM @MeasureTime 
where ElementId in (75236,75237,75238,75239,75240, 
75241,75242,75243,75244,75245,
75246,75247,75248,75249,75250,
75251,75252,75253,75254,75255,
75256,75257,75258, 
75321,75322,75323,75324 ) 
) sourcetable 
pivot 
( sum(CellValue) 
for ElementId in 
([75236],[75237],[75238],[75239],[75240], 
[75241],[75242],[75243],[75244],[75245],
[75246],[75247],[75248],[75249],[75250],
[75251],[75252],[75253],[75254],[75255],
[75256],[75257],[75258],
[75321],[75322],[75323],[75324]) 
) as pvt
";

        protected string query2 = @"     
Update @MeasureTIme 
Set LookupId = '759.$version$.C_6.B_22' 
where LookupId in ('759.$version$.C_6.B_23','759.$version$.C_6.B_24','759.$version$.C_6.B_25','759.$version$.C_6.B_26') 

Update @MeasureTIme 
Set LookupId = '759.$version$.C_6.C_22' 
where LookupId in ('759.$version$.C_6.C_23','759.$version$.C_6.C_24','759.$version$.C_6.C_25','759.$version$.C_6.C_26') 

select [759.$version$.C_6.B_1] AS [C_6.B_1], [759.$version$.C_6.B_2] AS [C_6.B_2],[759.$version$.C_6.B_3] AS [C_6.B_3], 
[759.$version$.C_6.B_4] AS [C_6.B_4],[759.$version$.C_6.B_5] AS [C_6.B_5],[759.$version$.C_6.B_6] AS [C_6.B_6],[759.$version$.C_6.B_7] AS [C_6.B_7],
[759.$version$.C_6.B_8] AS [C_6.B_8],[759.$version$.C_6.B_9] AS [C_6.B_9],[759.$version$.C_6.B_10] AS [C_6.B_10],[759.$version$.C_6.B_11] AS [C_6.B_11],
[759.$version$.C_6.B_12] AS [C_6.B_12],[759.$version$.C_6.B_13] AS [C_6.B_13],[759.$version$.C_6.B_14] AS [C_6.B_14],[759.$version$.C_6.B_15] AS [C_6.B_15],
[759.$version$.C_6.B_16] AS [C_6.B_16],[759.$version$.C_6.B_17] AS [C_6.B_17],[759.$version$.C_6.B_18] AS [C_6.B_18],[759.$version$.C_6.B_19] AS [C_6.B_19],
[759.$version$.C_6.B_20] AS [C_6.B_20],[759.$version$.C_6.B_21] AS [C_6.B_21],[759.$version$.C_6.B_22] AS [C_6.B_22],
[759.$version$.C_6.C_1] AS [C_6.C_1],[759.$version$.C_6.C_2] AS [C_6.C_2],[759.$version$.C_6.C_3] AS [C_6.C_3],[759.$version$.C_6.C_4] AS [C_6.C_4],
[759.$version$.C_6.C_5] AS [C_6.C_5],[759.$version$.C_6.C_6] AS [C_6.C_6],[759.$version$.C_6.C_7] AS [C_6.C_7],[759.$version$.C_6.C_8] AS [C_6.C_8],
[759.$version$.C_6.C_9] AS [C_6.C_9],[759.$version$.C_6.C_10] AS [C_6.C_10],[759.$version$.C_6.C_11] AS [C_6.C_11],[759.$version$.C_6.C_12] AS [C_6.C_12],
[759.$version$.C_6.C_13] AS [C_6.C_13],[759.$version$.C_6.C_14] AS [C_6.C_14],[759.$version$.C_6.C_15] AS [C_6.C_15],[759.$version$.C_6.C_16] AS [C_6.C_16],
[759.$version$.C_6.C_17] AS [C_6.C_17],[759.$version$.C_6.C_18] AS [C_6.C_18],[759.$version$.C_6.C_19] AS [C_6.C_19],[759.$version$.C_6.C_20] AS [C_6.C_20],
[759.$version$.C_6.C_21] AS [C_6.C_21],[759.$version$.C_6.C_22] AS [C_6.C_22] 
from 
(select LookupId, count(distinct AgencyId) as NumberOfAgency from @MeasureTIme 
where ElementId in (75297, 75299, 75300, 75301,75302, 75304, 75305, 75309, 75312, 75314, 75315, 75316, 75317 ) 
group by LookupId) as src  
pivot 
(sum(NumberOfAgency) 
for LookUpId in 
(
[759.$version$.C_6.B_1],[759.$version$.C_6.B_2],[759.$version$.C_6.B_3],[759.$version$.C_6.B_4],[759.$version$.C_6.B_5],[759.$version$.C_6.B_6],[759.$version$.C_6.B_7],
[759.$version$.C_6.B_8],[759.$version$.C_6.B_9],[759.$version$.C_6.B_10],[759.$version$.C_6.B_11],[759.$version$.C_6.B_12],[759.$version$.C_6.B_13],[759.$version$.C_6.B_14],
[759.$version$.C_6.B_15],[759.$version$.C_6.B_16],[759.$version$.C_6.B_17],[759.$version$.C_6.B_18],[759.$version$.C_6.B_19],[759.$version$.C_6.B_20],[759.$version$.C_6.B_21],
[759.$version$.C_6.B_22],
[759.$version$.C_6.C_1],[759.$version$.C_6.C_2],
[759.$version$.C_6.C_3],[759.$version$.C_6.C_4],[759.$version$.C_6.C_5],[759.$version$.C_6.C_6],[759.$version$.C_6.C_7],[759.$version$.C_6.C_8],[759.$version$.C_6.C_9],
[759.$version$.C_6.C_10],[759.$version$.C_6.C_11],[759.$version$.C_6.C_12],[759.$version$.C_6.C_13],[759.$version$.C_6.C_14],[759.$version$.C_6.C_15],[759.$version$.C_6.C_16],
[759.$version$.C_6.C_17],[759.$version$.C_6.C_18],[759.$version$.C_6.C_19],[759.$version$.C_6.C_20],[759.$version$.C_6.C_21],[759.$version$.C_6.C_22]  
) 
) as pvt";

        protected string query3 =
@"  
Update @MeasureTIme 
Set LookupId = '759.$version$.C_6.B_22' 
where LookupId in ('759.$version$.C_6.B_23','759.$version$.C_6.B_24','759.$version$.C_6.B_25','759.$version$.C_6.B_26') 

Update @MeasureTIme 
Set LookupId = '759.$version$.C_6.C_22' 
where LookupId in ('759.$version$.C_6.C_23','759.$version$.C_6.C_24','759.$version$.C_6.C_25','759.$version$.C_6.C_26') 


   ;WITH Partitioned AS
(SELECT LookupId, REPLACE(Code, 'U', 'O10') AS Code, ROW_NUMBER() OVER (PARTITION BY LookupId ORDER BY Code) AS CodeNumber, COUNT(*) OVER (PARTITION BY LookupId) AS CodeCount 
FROM 
(SELECT distinct LookupId, CHAR(ElementId-75296+64) as Code from @MeasureTIme 
 WHERE ElementId in (75297, 75299, 75300, 75301,75302, 75304, 75305, 75309, 75312, 75314, 75315, 75316, 75317 ) ) T1
),
Concatenated AS
(SELECT LookupId, CAST(Code AS nvarchar(90)) AS Codes, Code, CodeNumber, CodeCount 
FROM Partitioned 
WHERE CodeNumber = 1 
UNION ALL
SELECT 
    P.LookupId, 
    CAST(C.Codes + ',' + P.Code AS nvarchar(90)), 
    P.Code, 
    P.CodeNumber, 
    P.CodeCount
FROM Partitioned AS P
INNER JOIN Concatenated AS C 
ON P.LookupId = C.LookupId AND P.CodeNumber = C.CodeNumber + 1
)

SELECT [759.$version$.C_6.B_1] AS [C_6.B_1], [759.$version$.C_6.B_2] AS [C_6.B_2],[759.$version$.C_6.B_3] AS [C_6.B_3], 
[759.$version$.C_6.B_4] AS [C_6.B_4],[759.$version$.C_6.B_5] AS [C_6.B_5],[759.$version$.C_6.B_6] AS [C_6.B_6],[759.$version$.C_6.B_7] AS [C_6.B_7],
[759.$version$.C_6.B_8] AS [C_6.B_8],[759.$version$.C_6.B_9] AS [C_6.B_9],[759.$version$.C_6.B_10] AS [C_6.B_10],[759.$version$.C_6.B_11] AS [C_6.B_11],
[759.$version$.C_6.B_12] AS [C_6.B_12],[759.$version$.C_6.B_13] AS [C_6.B_13],[759.$version$.C_6.B_14] AS [C_6.B_14],[759.$version$.C_6.B_15] AS [C_6.B_15],
[759.$version$.C_6.B_16] AS [C_6.B_16],[759.$version$.C_6.B_17] AS [C_6.B_17],[759.$version$.C_6.B_18] AS [C_6.B_18],[759.$version$.C_6.B_19] AS [C_6.B_19],
[759.$version$.C_6.B_20] AS [C_6.B_20],[759.$version$.C_6.B_21] AS [C_6.B_21],[759.$version$.C_6.B_22] AS [C_6.B_22],
[759.$version$.C_6.C_1] AS [C_6.C_1],[759.$version$.C_6.C_2] AS [C_6.C_2],[759.$version$.C_6.C_3] AS [C_6.C_3],[759.$version$.C_6.C_4] AS [C_6.C_4],
[759.$version$.C_6.C_5] AS [C_6.C_5],[759.$version$.C_6.C_6] AS [C_6.C_6],[759.$version$.C_6.C_7] AS [C_6.C_7],[759.$version$.C_6.C_8] AS [C_6.C_8],
[759.$version$.C_6.C_9] AS [C_6.C_9],[759.$version$.C_6.C_10] AS [C_6.C_10],[759.$version$.C_6.C_11] AS [C_6.C_11],[759.$version$.C_6.C_12] AS [C_6.C_12],
[759.$version$.C_6.C_13] AS [C_6.C_13],[759.$version$.C_6.C_14] AS [C_6.C_14],[759.$version$.C_6.C_15] AS [C_6.C_15],[759.$version$.C_6.C_16] AS [C_6.C_16],
[759.$version$.C_6.C_17] AS [C_6.C_17],[759.$version$.C_6.C_18] AS [C_6.C_18],[759.$version$.C_6.C_19] AS [C_6.C_19],[759.$version$.C_6.C_20] AS [C_6.C_20],
[759.$version$.C_6.C_21] AS [C_6.C_21],[759.$version$.C_6.C_22] AS [C_6.C_22]  
from 
(SELECT LookupId, Codes
FROM Concatenated
WHERE CodeNumber = CodeCount
) as src  
pivot 
(Max(Codes) 
for LookUpId in 
(
[759.$version$.C_6.B_1],[759.$version$.C_6.B_2],[759.$version$.C_6.B_3],[759.$version$.C_6.B_4],[759.$version$.C_6.B_5],[759.$version$.C_6.B_6],[759.$version$.C_6.B_7],
[759.$version$.C_6.B_8],[759.$version$.C_6.B_9],[759.$version$.C_6.B_10],[759.$version$.C_6.B_11],[759.$version$.C_6.B_12],[759.$version$.C_6.B_13],[759.$version$.C_6.B_14],
[759.$version$.C_6.B_15],[759.$version$.C_6.B_16],[759.$version$.C_6.B_17],[759.$version$.C_6.B_18],[759.$version$.C_6.B_19],[759.$version$.C_6.B_20],[759.$version$.C_6.B_21],
[759.$version$.C_6.B_22],
[759.$version$.C_6.C_1],[759.$version$.C_6.C_2],
[759.$version$.C_6.C_3],[759.$version$.C_6.C_4],[759.$version$.C_6.C_5],[759.$version$.C_6.C_6],[759.$version$.C_6.C_7],[759.$version$.C_6.C_8],[759.$version$.C_6.C_9],
[759.$version$.C_6.C_10],[759.$version$.C_6.C_11],[759.$version$.C_6.C_12],[759.$version$.C_6.C_13],[759.$version$.C_6.C_14],[759.$version$.C_6.C_15],[759.$version$.C_6.C_16],
[759.$version$.C_6.C_17],[759.$version$.C_6.C_18],[759.$version$.C_6.C_19],[759.$version$.C_6.C_20],[759.$version$.C_6.C_21],[759.$version$.C_6.C_22]   
) 
) as pvt";

        protected string query4 =
@"  
Update @MeasureTIme  
Set LookupId = '759.$version$.C_6.D_22'  
where LookupId in ('759.$version$.C_6.D_23','759.$version$.C_6.D_24','759.$version$.C_6.D_25','759.$version$.C_6.D_26')  


   ;WITH Partitioned AS
(
SELECT 
LookupId, REPLACE(REPLACE(REPLACE(Code, 'B', 'DE'), 'G', 'SM'), 'J', 'PSE') AS CodeTrans, 
ROW_NUMBER() OVER (PARTITION BY LookupId ORDER BY Code) AS CodeNumber, COUNT(*) OVER (PARTITION BY LookupId) AS CodeCount 
FROM (select distinct LookupId, CHAR(ElementId-75296+64) as Code from @MeasureTIme where ElementId in (75298, 75303, 75306) ) T1
),
Concatenated AS
(
SELECT LookupId, CAST(CodeTrans AS nvarchar(90)) AS Codes, CodeTrans, CodeNumber, CodeCount 
FROM Partitioned 
WHERE CodeNumber = 1
UNION ALL
SELECT P.LookupId, CAST(C.Codes + ', ' + P.CodeTrans AS nvarchar(90)), P.CodeTrans, P.CodeNumber, P.CodeCount 
FROM Partitioned AS P
INNER JOIN Concatenated AS C 
ON P.LookupId = C.LookupId 
AND P.CodeNumber = C.CodeNumber + 1
)
				
select [759.$version$.C_6.D_1] AS [C_6.D_1], [759.$version$.C_6.D_2] AS [C_6.D_2],[759.$version$.C_6.D_3] AS [C_6.D_3], 
[759.$version$.C_6.D_4] AS [C_6.D_4],[759.$version$.C_6.D_5] AS [C_6.D_5],[759.$version$.C_6.D_6] AS [C_6.D_6],[759.$version$.C_6.D_7] AS [C_6.D_7],
[759.$version$.C_6.D_8] AS [C_6.D_8],[759.$version$.C_6.D_9] AS [C_6.D_9],[759.$version$.C_6.D_10] AS [C_6.D_10],[759.$version$.C_6.D_11] AS [C_6.D_11],
[759.$version$.C_6.D_12] AS [C_6.D_12],[759.$version$.C_6.D_13] AS [C_6.D_13],[759.$version$.C_6.D_14] AS [C_6.D_14],[759.$version$.C_6.D_15] AS [C_6.D_15],
[759.$version$.C_6.D_16] AS [C_6.D_16],[759.$version$.C_6.D_17] AS [C_6.D_17],[759.$version$.C_6.D_18] AS [C_6.D_18],[759.$version$.C_6.D_19] AS [C_6.D_19],
[759.$version$.C_6.D_20] AS [C_6.D_20],[759.$version$.C_6.D_21] AS [C_6.D_21],[759.$version$.C_6.D_22] AS [C_6.D_22] 
from 
(SELECT LookupId,Codes
FROM Concatenated
WHERE CodeNumber = CodeCount
) as src  
pivot 
(Max(Codes) 
for LookUpId in 
(
[759.$version$.C_6.D_1],[759.$version$.C_6.D_2],[759.$version$.C_6.D_3],[759.$version$.C_6.D_4],[759.$version$.C_6.D_5],
[759.$version$.C_6.D_6],[759.$version$.C_6.D_7],[759.$version$.C_6.D_8],[759.$version$.C_6.D_9],[759.$version$.C_6.D_10],[759.$version$.C_6.D_11],[759.$version$.C_6.D_12],
[759.$version$.C_6.D_13],[759.$version$.C_6.D_14],[759.$version$.C_6.D_15],[759.$version$.C_6.D_16],[759.$version$.C_6.D_17],[759.$version$.C_6.D_18],[759.$version$.C_6.D_19],
[759.$version$.C_6.D_20],[759.$version$.C_6.D_21],[759.$version$.C_6.D_22] 
) 
) as pvt";

        protected string query5 =
@"  ;With T1 As(
Select * from  D2I..TSubmission759  
Where AgencyId IN ($AgencyList$) AND ForCYMonth = $TIME$ and StatusId='P'),
T2 As(
select AgencyId, max(Revision) as Revision 
from D2I..TSubmission759 
Where AgencyId IN ($AgencyList$) AND ForCYMonth = $TIME$ and StatusId='P' 
group by AgencyId 
), 
T5 As(
select T3.FormCellId, T3.CellValue, T4.AgencyId from TSubmissionDataText759 T3 
inner join (
Select SubmissionId, T1.AgencyId 
from T1 inner join T2 
on T1.AgencyId = T2.AgencyId and T1.Revision = T2.Revision ) as T4 
on T3.SubmissionId = T4.SubmissionId and T3.FormCellId like '%C_6.D_%' 
),
T6 As(
select REPLACE(T3.FormCellId, '.C_6.A_', '.C_6.D_') as FormCellId, T3.CellValue, T4.AgencyId from TSubmissionData759 T3 
inner join (
Select SubmissionId, T1.AgencyId 
from T1 inner join T2 
on T1.AgencyId = T2.AgencyId and T1.Revision = T2.Revision ) as T4 
on T3.SubmissionId = T4.SubmissionId and T3.FormCellId like '%C_6.A_%' 
)

select Codes, sum(AgencyCount) as AgencyCount, sum(PartnerCount) as PartnerCount, sum (RowOrder) as RowOrder from 
(
select Codes, count(distinct AgencyId ) as AgencyCount, Sum(CellValue ) as PartnerCount, sum (RowOrder) as RowOrder 
from
(select T5.CellValue as Codes,  T5.AgencyId ,  T6.CellValue, 0 as RowOrder 
from T5 inner join T6 
on T5.AgencyId =T6.AgencyId and T5.FormCellId = T6.FormCellId 
) T7 
Group By Codes 
union 
select 'DE', 0, 0, 1 
union 
select 'SM', 0, 0, 2 
union 
select 'PSE', 0, 0, 3 
union 
select 'DE,SM', 0, 0, 4 
union 
select 'DE,PSE', 0, 0, 5 
union 
select 'SM,PSE', 0, 0, 6 
union 
select 'DE,SM,PSE', 0, 0, 7 
) T3 
group by Codes 
Order by RowOrder";
            
 
        public NdbOfficeWriterNDBEARSIt6()
        {
            this.ReportName = "NDBEARSIt6";
            this.database_name = "ANALYSIS";

            this.ElementList = "75236, 75237, 75238, 75239, 75240, " +
                               "75241, 75242, 75243, 75244, 75245, " +
                               "75246, 75247, 75248, 75249, 75250, " +
                               "75251, 75252, 75253, 75254, 75255, " +
                               "75256, 75257, 75258, " +
                               "75297, 75298, 75299, 75300, 75301, " +
                               "75302, 75303, 75304, 75305, 75306, " +
                               "75309, 75312, 75314, 75315, 75316, 75317, " +
                               "75321, 75322, 75323, 75324 " 
                                        ;
            this.elementList1 = "75236, 75237, 75238, 75239, 75240, " +
                               "75241, 75242, 75243, 75244, 75245, " +
                               "75246, 75247, 75248, 75249, 75250, " +
                               "75251, 75252, 75253, 75254, 75255, " +
                               "75256, 75257, 75258, " +
                               "75321, 75322, 75323, 75324 ";

            this.elementList2 = "75297, 75299, 75300, 75301,75302, 75304, 75305, 75309, 75312, 75314, 75315, 75316, 75317";

            this.elementList3 = "75297, 75299, 75300, 75301,75302, 75304, 75305, 75309, 75312, 75314, 75315, 75316, 75317";

            this.elementList4 = "75298, 75303, 75306";

            this.elementList5 = this.elementList1 + ", " + this.elementList4;
        }

        protected string getFormverion(int year)
        {
            string sql = "select Version from D2I..TFormVersion where formId ='759' and CYMonthStart <= " + year + "01 AND CYMonthEnd >= " + +year + "01;";

            string formverion = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

            return formverion;
        }

        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            if (database_name == "ANALYSIS")
                this.DataBaseName = NdbConstant.DB_ANALYSIS;

            this.ElementList = "75236, 75237, 75238, 75239, 75240, " +
                               "75241, 75242, 75243, 75244, 75245, " +
                               "75246, 75247, 75248, 75249, 75250, " +
                               "75251, 75252, 75253, 75254, 75255, " +
                               "75256, 75257, 75258, " +
                               "75297, 75298, 75299, 75300, 75301, " +
                               "75302, 75303, 75304, 75305, 75306, " +
                               "75309, 75312, 75314, 75315, 75316, 75317, " +
                               "75321, 75322, 75323, 75324 "
                                        ;



            this.LocationList = LocationIn.Replace(",", "");
            this.timeList = TimeIn.Replace(",", "");

            

            string sql = "SELECT RegionId, Name, Shortname from TRegion";
            //DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            //DataTable dtRegion = dsRegion.Tables[0];

            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            string formversion = getFormverion(reportTime);

            query2 = query2.Replace("$version$", formversion);
            query3 = query3.Replace("$version$", formversion);
            query4 = query4.Replace("$version$", formversion);


            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/EARSItem6.xlsx";

            workbook = xla.Open(reportTemplatePath);

            reportLocationId = LocationIn.Replace(",", "");
            //loc2 = LocationIn.Replace(",", "");//added for KD21
            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            reportCYMonth = reportTime * 100 + 9;

            if (reportLocationId == "X")
            {
                //ALL
                sql = "SELECT RegionId, Name, Shortname from TRegion";
                DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                int regionCount = dsRegion.Tables[0].Rows.Count;

                //Leaving the Tab 0 alone as the template and delete it at last


                for (int i = 0; i < regionCount; i++)
                {
                    // one region
                    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();

                    //exclude DOD tabs from the US report
                    if (regionId == "-1")
                        continue;

                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;

                    //For each state
                    for (int j = 0; j < stateCount; j++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();

                        ////exclude AS, GU, MP from the US reports since those are not in the location tree of EARS reports
                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                        //CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                                continue;


                        string starttime = ((reportTime - 1) * 100 + 10).ToString();
                        string endtime = ((reportTime) * 100 + 9).ToString();
                        sql = "SELECT S.StateId, S.Shortname, S.Name, A.AgencyId FROM " +
                            "TState S INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + currentStateId +
                            "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                            "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + starttime + "' and APFW.CYMonthEnd >= '" + endtime + "'";

                        DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                        int agencyCount = dsAgency.Tables[0].Rows.Count;

                        //For each Agency, CopySheet and Write some basic meta info in each sheet
                        for (int k = 0; k < agencyCount; k++)
                        {
                            string currentAgencyId = dsAgency.Tables[0].Rows[k][3].ToString();

                            this.tabIndex++;
                            string agencyTabName = currentAgencyId;
                            workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, agencyTabName);

                            // put generate date
                            workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                            workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                            //put location related info
                            workbook.Worksheets[tabIndex].Cells["A2"].Value += dsRegion.Tables[0].Rows[i][2].ToString();
                            workbook.Worksheets[tabIndex].Cells["A3"].Value += dsAgency.Tables[0].Rows[k][1].ToString();
                            workbook.Worksheets[tabIndex].Cells["A4"].Value += dsAgency.Tables[0].Rows[k][3].ToString();

                            // put fiscal year
                            workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                        }



                        //put the sheet for state total 
                        this.tabIndex++;
                        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);

                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["A2"].Value += dsState.Tables[0].Rows[j][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["A3"].Value += dsState.Tables[0].Rows[j][4].ToString();
                        workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                        //generateOneSheet(TabName, currentStateId, "S");

                    }

                    //Put Sheet for the regional total
                    this.tabIndex++;
                    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);

                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value += dsRegion.Tables[0].Rows[i][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                }

                //Sheet for US total
                this.tabIndex++;
                workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, "US");

                // put generate date
                workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                //put location related info
                workbook.Worksheets[tabIndex].Cells["A2"].Value = "US Total";
                workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                // put fiscal year
                workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());




                SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                xlts.RemoveExtraDataMarkers = true;
                xlts.PreserveStrings = true;

                xlts.Open(xla, workbook);

                //bind data sheet by sheet
                for (int i = 0; i < regionCount; i++)
                {
                    //one region
                    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();

                    //exclude DOD tabs from the US report
                    if (regionId == "-1")
                        continue;

                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;

                    for (int j = 0; j < stateCount; j++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();

                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                        //CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                                continue;

                        string starttime = ((reportTime - 1) * 100 + 10).ToString();
                        string endtime = ((reportTime) * 100 + 9).ToString();
                        sql = "SELECT S.StateId, S.Shortname, S.Name, A.AgencyId FROM " +
                            "TState S INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + currentStateId +
                            "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                            "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + starttime + "' and APFW.CYMonthEnd >= '" + endtime + "'";
                        ;
                        DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                        int agencyCount = dsAgency.Tables[0].Rows.Count;

                        //CopySheet and Write some basic meta info in each sheet
                        for (int k = 0; k < agencyCount; k++)
                        {
                            string currentAgencyId = dsAgency.Tables[0].Rows[k][3].ToString();
                            string agencyTabName = currentAgencyId;
                            generateOneSheet(agencyTabName, currentAgencyId, xlts);

                        }

                        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                        generateOneSheet(TabName, currentStateId, xlts);
                    }
                    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();

                    generateOneSheet(RegionTabName, regionId, xlts);

                }

                generateOneSheet("US", "0", xlts);

                xlts.Process();

                workbook = xla.Open(xlts);

                workbook.Worksheets.Delete(0);
            }
            else
            {

                LocationInId = Int64.Parse(LocationIn.Replace(",", ""));

                if (LocationInId > 60)
                {
                    //one agency

                    sql = "SELECT R.RegionId, R.Name, R.Shortname as RName, S.Name, S.Shortname AS SName, A.AgencyId FROM TRegion R INNER JOIN TState S " +
                          "ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId AND A.AgencyId = '" + reportLocationId + "'";
                    DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

                    string sheetname = dsAgency.Tables[0].Rows[0]["SName"] + "_" + dsAgency.Tables[0].Rows[0]["AgencyId"];
                    tabIndex++;
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], tabIndex, sheetname);


                    //NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, this.LocationList);
                    //string dataQuery1 = ndbQuery.Sql + ;//KDReportCommon.sqlTemplate;

                    //DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery1);
                    //string dataQuery2 =


                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"); ;
                    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value += dsAgency.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value += dsAgency.Tables[0].Rows[0][4].ToString();
                    workbook.Worksheets[tabIndex].Cells["A4"].Value += dsAgency.Tables[0].Rows[0][5].ToString();


                    // put report time
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                    xlts.Open(xla, workbook);
                    DataBindingProperties bindingProperties = xlts.CreateDataBindingProperties();
                    bindingProperties.MaxRows = 200;
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;
                    bindingProperties.WorksheetName = sheetname;

                    xlts.BindData(dsAgency, "M", bindingProperties); //bind meta data


                    generateOneSheet(sheetname, reportLocationId, xlts);



                    xlts.Process();

                    workbook = xla.Open(xlts);
                    workbook.Worksheets.Delete(0);

                    //SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                    //xlw is the one from base class
                    xlw.Open(xla, workbook);

                    return xlw;


                }
                else if (LocationInId > 0)
                { //State
                    string starttime = ((reportTime - 1) * 100 + 10).ToString();
                    string endtime = ((reportTime) * 100 + 9).ToString();
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name, A.AgencyId FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + LocationInId +
                        "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                        "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + starttime + "' and APFW.CYMonthEnd >= '" + endtime + "'";
                    ;
                    DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int agencyCount = dsAgency.Tables[0].Rows.Count;



                    //CopySheet and Write some basic meta info in each sheet
                    for (int i = 0; i < agencyCount; i++)
                    {
                        string currentAgencyId = dsAgency.Tables[0].Rows[i][6].ToString();

                        this.tabIndex++;
                        string TabName = currentAgencyId;
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);

                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["A2"].Value += dsAgency.Tables[0].Rows[i][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["A3"].Value += dsAgency.Tables[0].Rows[i][4].ToString();
                        workbook.Worksheets[tabIndex].Cells["A4"].Value += dsAgency.Tables[0].Rows[i][6].ToString();

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    }

                    this.tabIndex++;
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + LocationInId;
                    ;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

                    string StateTabName = dsState.Tables[0].Rows[0][4].ToString();
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, StateTabName);
                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value += dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value += dsState.Tables[0].Rows[0][4].ToString();
                    //clean up AgencyId title
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    for (int i = 0; i < agencyCount; i++)
                    {
                        string currentAgencyId = dsAgency.Tables[0].Rows[i][6].ToString();
                        generateOneSheet(currentAgencyId, currentAgencyId, xlts);
                    }

                    generateOneSheet(StateTabName, LocationInId.ToString(), xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
                else if (LocationInId < 0)
                {  // one region
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + LocationInId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;
                    //this.tabIndex = 1;
                    //string statelist = "";

                    //Write data in each sheet
                    //for (int i = 0; i < stateCount; i++)
                    //{
                    //    string currentStateId = dsState.Tables[0].Rows[i][3].ToString();
                    //    if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                    //        continue;

                    //    this.tabIndex++;
                    //    string TabName = dsState.Tables[0].Rows[i][4].ToString();
                    //    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);
                    //    //generateOneSheet(TabName, currentStateId,"S");
                    //    // put generate date
                    //    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    //    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //    //put location related info
                    //    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsState.Tables[0].Rows[i][2].ToString();
                    //    workbook.Worksheets[tabIndex].Cells["B3"].Value = dsState.Tables[0].Rows[i][4].ToString();
                    //    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    //    // put fiscal year
                    //    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    //}

                    this.tabIndex++;
                    string RegionTabName = dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);
                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value += dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    //for (int i = 0; i < stateCount; i++)
                    //{
                    //    string currentStateId = dsState.Tables[0].Rows[i][3].ToString();
                    //    if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                    //        continue;

                    //    string TabName = dsState.Tables[0].Rows[i][4].ToString();
                    //    generateOneSheet(TabName, currentStateId, xlts);
                    //}

                    generateOneSheet(RegionTabName, LocationInId.ToString(), xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
                else
                {//US

                    sql = "SELECT RegionId, Name, Shortname from TRegion";
                    DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int regionCount = dsRegion.Tables[0].Rows.Count;

                    //Leaving the Tab 0 along as the template and delete it at last
                    //this.tabIndex = 1;

                    //for (int i = 0; i < regionCount; i++)
                    //{
                    //    // one region
                    //    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                    //    //string regionstatelist = "";

                    //    //exclude DOD tabs from the US report
                    //    if (regionId == "-1")
                    //        continue;



                    //    //For the regional total
                    //    this.tabIndex++;
                    //    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();
                    //    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);

                    //    // put generate date
                    //    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    //    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //    //put location related info
                    //    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsRegion.Tables[0].Rows[i][2].ToString();
                    //    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    //    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    //    // put fiscal year
                    //    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    //    //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                    //}

                    this.tabIndex++;
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, "US");

                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["H1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["H2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value = "US Total";
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = workbook.Worksheets[tabIndex].Cells["B3"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    //for (int i = 0; i < regionCount; i++)
                    //{
                    //    // one region
                    //    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                    //    //string regionstatelist = "";

                    //    //exclude DOD tabs from the US report
                    //    if (regionId == "-1")
                    //        continue;

                    //    /* //put each state
                    //    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    //    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    //    int stateCount = dsState.Tables[0].Rows.Count;

                    //    for (int j = 0; j < stateCount; j++)
                    //    {
                    //        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();

                    //        if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                    //            continue;

                    //        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                    //        generateOneSheet(TabName, currentStateId, xlts);
                    //    }*/
                    //    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();

                    //    generateOneSheet(RegionTabName, regionId, xlts);

                    //}

                    generateOneSheet("US", "0", xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
            }






            xlw.Open(xla, workbook);

            return xlw;
        }

        public DataSet AllData = new DataSet();
        public DataSet GetALLData(string DataBaseName, string TimeList, String tabLocationId)
        {
            string formversion = getFormverion(reportTime);

            query2 = query2.Replace("$version$", formversion);
            query3 = query3.Replace("$version$", formversion);
            query4 = query4.Replace("$version$", formversion);


            NdbQuery ndbQuery1 = new NdbQuery(DataBaseName, this.ElementList, TimeList, tabLocationId);
            string dataQuery1 = ndbQuery1.Sql + query1 + query3 + query4;
            DataSet ds1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery1);

            DataSet AllData = new DataSet();

            if (ds1.Tables[0].Rows.Count > 0)
            {
                //For Query 2 and Query 5
                string dataQuery2 = "";
                string dataQuery5 = "";
                string agencyList = "";
                long inLocationId = Int64.Parse(tabLocationId);
                if (inLocationId <= 60)
                {// State or Region or US
                    agencyList = GetAgencyList(inLocationId);
                    NdbQuery ndbQuery2 = new NdbQuery(this.DataBaseName, this.elementList2, this.timeList, agencyList);
                    dataQuery2 = ndbQuery2.Sql + query2;

                    dataQuery5 = dataQuery2 + query5.Replace("$AgencyList$", "'" + agencyList.Replace(",", "','") + "'").Replace("$TIME$", reportCYMonth.ToString());

                }
                else
                {//Agency
                    dataQuery2 = ndbQuery1.Sql + query2;

                    dataQuery5 = dataQuery2 + query5.Replace("$AgencyList$", "'" + tabLocationId + "'").Replace("$TIME$", reportCYMonth.ToString());
                }

                DataSet ds5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery5);


                

                AllData.Tables.Add(ds1.Tables[0]); //D1
                AllData.Tables.Add(ds5.Tables[0]); //D2
                AllData.Tables.Add(ds1.Tables[1]); //D3
                AllData.Tables.Add(ds1.Tables[2]); //D4
                AllData.Tables.Add(ds5.Tables[1]); //D5

                return AllData;
            }

            //Still have Table[0], but no rows
            return ds1;
        }
            private void generateOneSheet(string TabName, string tabLocationId, SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts)
        {
            NdbQuery ndbQuery1 = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, tabLocationId);
            string dataQuery1 = ndbQuery1.Sql + query1 + query3 + query4;
            DataSet ds1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery1);

            DataBindingProperties bindingProperties = xlts.CreateDataBindingProperties();
            bindingProperties.MaxRows = 200;
            bindingProperties.WorksheetName = TabName;


            if (ds1.Tables[0].Rows.Count > 0)
            {
                //For Query 2 and Query 5
                string dataQuery2 = "";
                string dataQuery5 = "";
                string agencyList = "";
                long inLocationId = Int64.Parse(tabLocationId);
                if (inLocationId <= 60)
                {// State or Region or US
                    agencyList = GetAgencyList(inLocationId);
                    NdbQuery ndbQuery2 = new NdbQuery(this.DataBaseName, this.elementList2, this.timeList, agencyList);
                    dataQuery2 = ndbQuery2.Sql + query2;

                    //NdbQuery ndbQuery5 = new NdbQuery(this.DataBaseName, this.elementList5, this.timeList, agencyList);
                    dataQuery5 = dataQuery2+ query5.Replace("$AgencyList$", "'"+agencyList.Replace(",","','")+"'").Replace("$TIME$", reportCYMonth.ToString());

                }
                else
                {//Agency
                    //NdbQuery ndbQuery2 = new NdbQuery(this.DataBaseName, this.elementList2, this.timeList, tabLocationId);
                    dataQuery2 = ndbQuery1.Sql + query2;

                    //NdbQuery ndbQuery5 = new NdbQuery(this.DataBaseName, this.elementList5, this.timeList, tabLocationId);
                    dataQuery5 = dataQuery2 + query5.Replace("$AgencyList$", "'"+tabLocationId+"'").Replace("$TIME$", reportCYMonth.ToString());
                }

                ////For Query 3
                //NdbQuery ndbQuery3 = new NdbQuery(this.DataBaseName, this.elementList3, this.timeList, tabLocationId);
                //string dataQuery3 = ndbQuery3.Sql + query3;

                ////For Query 4
                //NdbQuery ndbQuery4 = new NdbQuery(this.DataBaseName, this.elementList4, this.timeList, tabLocationId);
                //string dataQuery4 = ndbQuery4.Sql + query4;

           
                //DataSet ds2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery2);
                //DataSet ds3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery3);
                //DataSet ds4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery4);
                DataSet ds5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery5);

                

            
                
                xlts.BindData(ds1.Tables[0], "D1", bindingProperties);   //bind data
                if (ds5.Tables.Count > 0)
                    xlts.BindData(ds5.Tables[0], "D2", bindingProperties);   //bind data
                //if (ds1.Tables.Count > 0)
                    xlts.BindData(ds1.Tables[1], "D3", bindingProperties);   //bind data
                //if (ds1.Tables.Count > 0)
                    xlts.BindData(ds1.Tables[2], "D4", bindingProperties);   //bind data
                                                                   
                xlts.BindData(ds5.Tables[1], "D5", bindingProperties);   //bind data

            }
            else
            {

                xlts.BindCellData("No Data Available", "NoDataNote", bindingProperties);
            }


        }

        protected string GetAgencyList(long AreaId)
        {
            string stateList = "";
            string starttime = ((reportTime - 1) * 100 + 10).ToString();
            string endtime = ((reportTime) * 100 + 9).ToString();
            DataSet dsAgency = new DataSet();
            string sql = "";
            if (AreaId == 0)
            {
                //US, all agencyId
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name, A.AgencyId FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId  " +
                        "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                        "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
            }
            else if (AreaId < 0)
            {
                //Region
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name, A.AgencyId FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND R.RegionId = " + AreaId +
                        "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                        "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
            }
            else if (AreaId <= 60)
            {   //State
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name, A.AgencyId FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + AreaId +
                        "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                        "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
            }
            else
            {
                //one Agency
                return AreaId.ToString();
            }

            dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            int count = dsAgency.Tables[0].Rows.Count;
            for (int i = 0; i < count; i++)
            {
                stateList = stateList+ dsAgency.Tables[0].Rows[i][6] + ",";
            }
            //remove the last comma
            if (stateList.Length > 0)
                stateList = stateList.Remove(stateList.Length-1);


            return stateList;
        }

        protected override void GetTimeList()
        {

        }

        protected override void GetLocationList()
        {


        }
    }
}