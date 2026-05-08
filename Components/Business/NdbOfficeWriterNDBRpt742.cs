using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;

//CR2060

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt742:NdbOfficeWriterReport
    {
        //define selected year and forCYMonth
        string year;
        protected int CyMonth;
        

        public NdbOfficeWriterNDBRpt742()
        {
            this.ReportName = "NDBRpt742";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt742.xlsx";
            string strForCYMonth = CyMonth.ToString();           
            string strSqlDataTextRowCount = string.Empty;
          //define a query to retrieve the information required in the form 742 Report 
         StringBuilder sqlDataTextRowCount = new StringBuilder(@"select N1,N2,N3,N4,N5,N6,N7,N8,N9,N1_1A,N1_1B, N1_2A,N1_2B,N1_2AA,N1_2AB,N1_2BA,N1_2BB,
                                        N2_1A,N2_1B,N2_2A,N2_2B,N2_2AB,N2_2BB,N2_3A,N2_3B,N2_4A,N2_4B,N2_5A,N2_5B,N3_11,N3_2B,N3_3B,N3_4B,N4_1A,N4_1B,N4_2A,N4_2B,N4_3A,N4_3B,
                                         NT_1,NT_2, N5_11,N5_21,N5_22,N5_23,N5_31,N5_32,N5_33, N5_41,N5_51, N5_61,N5_7A,N5_7B,N5_8A1A,N5_8A1B,N5_8A2A,N5_8A2B,N5_8A3A,N5_8A3B,N5_8A4A,N5_8A4B,
                                         N5_8B1A,N5_8B1B,N5_8B2A,N5_8B2B,N5_8B3A,N5_8B3B,N5_8B4A,N5_8B4B,N5_8C1A,N5_8C1B,N5_8C2A,N5_8C2B,N5_8C3A,N5_8C3B,N5_8C4A,N5_8C4B, N6_1VC,A.SubmissionID, A.RowIdentifier,TR.RegionId, TSA.Shortname, TS.AgencyId

                                        from 
                                        (SELECT SubmissionID,RowIdentifier, N1,N2,N5_41,N6_1VC,N7,N8,N9
                                        FROM
                                        (select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid
                                        ,CellValue
                                        from TSubmissionDataTextRow742
                                        where SubmissionId in 
                                             (select TSFA.SubmissionID
                                                from 
                                                      ( select SubmissionID, ForCyMonth,AgencyID,
                                                                case 
                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                from TSubmission742
                                                                 where ForCYMonth=$ForCYMonth$ and statusID='P'
                                                         )  TSFA
                                                         inner join
                                                            (
                                                                    select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                    from 
                                                                    (
                                                                    select SubmissionID,forcymonth, AgencyID,
                                                                    case 
                                                                        when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                        else (ONCYMONTH*10 + REVISION) end as weight
                                                                    from TSubmission742
                                                                    where ForCYMonth=$ForCYMonth$ and statusID='P'
                                                                    ) as A
                                                                        group by AgencyID, forCymonth
                                                                        ) as B
                                                                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
                                                )

                                        )
                                         AS SourceTable
                                            PIVOT
                                        (min(cellvalue) for formcellid In( N1,N2,N5_41,N6_1VC,N7,N8,N9)) AS PivotTable

                                        ) A
 
                                        Inner Join
 
                                        (SELECT SubmissionID,RowIdentifier, N1_1A,N1_1B,N1_2A,N1_2B,N1_2AA,N1_2AB,N1_2BA,N1_2BB,N2_1A,N2_1B,N2_2A,N2_2B,N2_2AB,N2_2BB,N2_3A,N2_3B,N2_4A,N2_4B,N2_5A,N2_5B,N3,N3_11,N3_2B,N3_3B,N3_4B,N4,N4_1A,N4_1B,N4_2A,N4_2B,N4_3A,N4_3B,N5,N5_11,N5_21,N5_22,N5_23,N5_31,N5_32,N5_33,N5_51,N5_61,N5_7A,N5_7B,N5_8A1A,N5_8A1B,N5_8A2A,N5_8A2B,N5_8A3A,N5_8A3B,N5_8A4A,N5_8A4B,N5_8B1A,N5_8B1B,N5_8B2A,N5_8B2B,N5_8B3A,N5_8B3B,N5_8B4A,N5_8B4B,N5_8C1A,N5_8C1B,N5_8C2A,N5_8C2B,N5_8C3A,N5_8C3B,N5_8C4A,N5_8C4B,N6,NT_1,NT_2
                                        FROM
                                            (select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                        from TSubmissionDataRow742
                                        where SubmissionId in 
                                             (select TSFA.SubmissionID
                                                from 
                                                      ( select SubmissionID, ForCyMonth,AgencyID,
                                                                case 
                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                from TSubmission742
                                                                 where ForCYMonth=$ForCYMonth$ and StatusID='P'
                                                         )  TSFA
                                                         inner join
                                                            (
                                                                    select  AgencyID, forCYmonth, MAX(weight) as weight
                                                                    from 
                                                                    (
                                                                    select SubmissionID,forcymonth, AgencyID,
                                                                    case 
                                                                        when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                        else (ONCYMONTH*10 + REVISION) end as weight
                                                                    from TSubmission742
                                                                    where ForCYMonth=$ForCYMonth$ and StatusID='P'
                                                                    ) as A
                                                                        group by AgencyID, forCymonth
                                                                        ) as B
                                                                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
                                                )

                                        ) AS SourceTable 
                                            PIVOT
                                            (min(cellvalue) for formcellid In(N1_1A,N1_1B,N1_2A,N1_2B,N1_2AA,N1_2AB,N1_2BA,N1_2BB,N2_1A,N2_1B,N2_2A,N2_2B,N2_2AB,N2_2BB,N2_3A,N2_3B,N2_4A,N2_4B,N2_5A,N2_5B,N3,N3_11,N3_2B,N3_3B,N3_4B,N4,N4_1A,N4_1B,N4_2A,N4_2B,N4_3A,N4_3B,N5,N5_11,N5_21,N5_22,N5_23,N5_31,N5_32,N5_33,N5_51,N5_61,N5_7A,N5_7B,N5_8A1A,N5_8A1B,N5_8A2A,N5_8A2B,N5_8A3A,N5_8A3B,N5_8A4A,N5_8A4B,N5_8B1A,N5_8B1B,N5_8B2A,N5_8B2B,N5_8B3A,N5_8B3B,N5_8B4A,N5_8B4B,N5_8C1A,N5_8C1B,N5_8C2A,N5_8C2B,N5_8C3A,N5_8C3B,N5_8C4A,N5_8C4B,N6,NT_1,NT_2)) AS PivotTable
                                          ) B
                                          on A.SubmissionId=B.SubmissionId and A.RowIdentifier=B.RowIdentifier 
                                         Inner join TSubmission742 TS
                                        on TS.SubmissionId=A.SubmissionId 
                                        inner join TAgency TA
                                        on TA.AgencyId=TS.AgencyId 
                                        inner join TState TSA
                                        on TA.StateId =TSA.StateId 
                                        inner join TRegion TR
                                        on TR.RegionId=TSA.RegionId 
                                        order by TR.RegionId, TSA.Shortname, TS.AgencyId,TS.SubmissionId, RowIdentifier
                                      ");

                sqlDataTextRowCount.Replace("$ForCYMonth$", strForCYMonth);

                strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

              
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            xlt.Open(templatePath);
            //binding the values to Rpt742
            xlt.BindData(dsDataTextRow, "Rpt742", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            return xlt;
        }
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            //get the selected year and forCYMonth
            year = timeIn[0].Substring(0, 4);
            CyMonth = Convert.ToInt32(year) * 100 + 1;
        }

        protected override void GetLocationList()
        {

        }
    }
}