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

//CR2089

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt874:NdbOfficeWriterReport
    {
        //define selected year and forCYMonth
        string year;
        protected int CyMonth;
        

        public NdbOfficeWriterNDBRpt874()
        {
            this.ReportName = "NDBRpt874";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt874.xlsx";
            string strForCYMonth = CyMonth.ToString();           
            string strSqlDataTextRowCount = string.Empty;
          //define a query to retrieve the information required in the form 874 Report 
            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select N1,N2,N3,N4, N5, N1_1,N1_2,N1_3,N1_4,N1_5A1,N1_5A2,N1_5A2a,N1_5A2b,N1_5A2c,N1_5A2d,N1_5A3,N1_5A3a,N1_5A3b,N1_5A3c,N1_5A3d,N1_5B1,N1_5B2,N1_5B2a,N1_5B2b,N1_5B2c,N1_5B2d,N1_5B3,N1_5B3a,N1_5B3b,N1_5B3c,N1_5C1,N1_5C2,N1_5C2a,N1_5C2b,N1_5C2c,N1_5C2d,N1_5C3,N1_5C3a,N1_5C3b,N1_5C3c,N1_5C3d,A.SubmissionID, A.RowIdentifier,TR.RegionId, TSA.Shortname, TS.AgencyId

                                        from 
                                        (SELECT SubmissionID,RowIdentifier, N1,N2,N3
                                        FROM
                                        (select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid
                                        ,CellValue
                                        from TSubmissionDataTextRow874
                                        where SubmissionId in 
                                             (select TSFA.SubmissionID
                                                from 
                                                      ( select SubmissionID, ForCyMonth,AgencyID,
                                                                case 
                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                from TSubmission874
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
                                                                    from TSubmission874
                                                                    where ForCYMonth=$ForCYMonth$ and statusID='P'
                                                                    ) as A
                                                                        group by AgencyID, forCymonth
                                                                        ) as B
                                                                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
                                                )

                                        )
                                         AS SourceTable
                                            PIVOT
                                        (min(cellvalue) for formcellid In( N1,N2,N3)) AS PivotTable

                                        ) A
 
                                        Inner Join
 
                                        (SELECT SubmissionID,RowIdentifier, N4,N5,N1_1,N1_2,N1_3,N1_4,N1_5A1,N1_5A2,N1_5A2a,N1_5A2b,N1_5A2c,N1_5A2d,N1_5A3,N1_5A3a,N1_5A3b,N1_5A3c,N1_5A3d,N1_5B1,N1_5B2,N1_5B2a,N1_5B2b,N1_5B2c,N1_5B2d,N1_5B3,N1_5B3a,N1_5B3b,N1_5B3c,N1_5C1,N1_5C2,N1_5C2a,N1_5C2b,N1_5C2c,N1_5C2d,N1_5C3,N1_5C3a,N1_5C3b,N1_5C3c,N1_5C3d
                                        FROM
                                            (select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                        from TSubmissionDataRow874
                                        where SubmissionId in 
                                             (select TSFA.SubmissionID
                                                from 
                                                      ( select SubmissionID, ForCyMonth,AgencyID,
                                                                case 
                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                from TSubmission874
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
                                                                    from TSubmission874
                                                                    where ForCYMonth=$ForCYMonth$ and StatusID='P'
                                                                    ) as A
                                                                        group by AgencyID, forCymonth
                                                                        ) as B
                                                                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
                                                )

                                        ) AS SourceTable 
                                            PIVOT
                                            (min(cellvalue) for formcellid In(N4, N5,N1_1,N1_2,N1_3,N1_4,N1_5A1,N1_5A2,N1_5A2a,N1_5A2b,N1_5A2c,N1_5A2d,N1_5A3,N1_5A3a,N1_5A3b,N1_5A3c,N1_5A3d,N1_5B1,N1_5B2,N1_5B2a,N1_5B2b,N1_5B2c,N1_5B2d,N1_5B3,N1_5B3a,N1_5B3b,N1_5B3c,N1_5C1,N1_5C2,N1_5C2a,N1_5C2b,N1_5C2c,N1_5C2d,N1_5C3,N1_5C3a,N1_5C3b,N1_5C3c,N1_5C3d)) AS PivotTable
                                          ) B
                                          on A.SubmissionId=B.SubmissionId and A.RowIdentifier=B.RowIdentifier 
                                         Inner join TSubmission874 TS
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
            xlt.BindData(dsDataTextRow, "Rpt874", xlt.CreateDataBindingProperties());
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