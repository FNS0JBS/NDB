using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data;
using System.Data.SqlClient;
using Ndb8.DataAccess;
using Ndb8.Common;

//Pai L
//CR 1727 MG2s report -- show element value of the selected quarter - order by region

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBMG2s : NdbOfficeWriterReport
    {
        protected ExcelApplication xlApp;
        protected Workbook workbook;

        //This query will be used to get CellValue,Estimation seperately when using different select string.
        string sqlGetData = @"Select (A.AgencyId + ' ' + ST.Shortname + ' ' + A.name) as Agency, $ElementListInBrackets$ from (

select  M.ElementId, M.AgencyId, $SelectStr$
from $DB$..TMeasure999 M
inner join FPRS..TCYMonth CY on CY.CYMONTH = M.ONCYMONTH
where M.elementId in ($ElementList$)
and M.OnCYMonth = @oncymonth
and M.FiscalYear = @fiscalYear
and (@regionId = 0 or M.RegionId = @regionId)
and M.CYMonth <= (Select CYMonthEnd from TNdbDatabase where NdbDatabaseId = '$NdbDataBaseId$')
and ('$NdbDataBaseId$' = 'YEAREND' or M.OnCYMonth <= (DATEPART(YEAR,GETDATE())*100 + DATEPART(MONTH,GETDATE())))
and M.SubmissionId > 0

) SourceTable pivot (max($Field$) for elementId in ($ElementListInBrackets$)) as P
inner join D2I..TAgency A on P.AgencyId = A.AgencyId
inner join D2I..TState ST on A.StateId = ST.StateId
order by A.AgencyId";


        public NdbOfficeWriterNDBMG2s()
        {
            TemplateFileName = "MG2s.xlsx";
            ReportName = "MG2s Report";
        }


        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            xlApp = GenerateWrokTemplate(true);
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);
            DataBindingProperties bp = xlt.CreateDataBindingProperties();
            
            string c_query = getQuery("C"); //cellvalue
            string e_query = getQuery("E"); //estimation method
            
            //looping through all region
            bool noRecord = true;
            for (int i=0;i<8;i++)
            {
                int regionId = i - 8;
            
                //sql parameters:
                int fiscalYear = Convert.ToInt32(this.TimeIn.TrimEnd(','));
                int reportYear = Convert.ToInt32(this.FiscalYear); //SelectedFiscalYear is the reporting year (not the fiscal year actually)
                int oncymonth = this.FiscalQuarter == "1" ? ((reportYear - 1) * 100 + 12) : reportYear * 100 + (Convert.ToInt32(this.FiscalQuarter) - 1) * 3;

                
                //though they all use the same parameters, I can only use once for one query.
                DataSet dsC = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, c_query, new SqlParameter[]
                {
                    new SqlParameter("regionId", regionId),
                    new SqlParameter("fiscalYear", fiscalYear),
                    new SqlParameter("oncymonth",oncymonth)
                });
                DataSet dsE = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, e_query, new SqlParameter[]
                {
                    new SqlParameter("regionId", regionId),
                    new SqlParameter("fiscalYear", fiscalYear),
                    new SqlParameter("oncymonth",oncymonth)
                });
                
                xlt.BindData(dsC, "C" + (i + 1), bp);
                xlt.BindData(dsE, "E" + (i + 1), bp);
                
                if (dsC.Tables[0] != null && dsC.Tables[0].Rows.Count > 0) noRecord = false;
            }

            xlt.BindCellData("FY " + this.TimeIn.TrimEnd(',') + " Report Time of " + this.FiscalYear + "Q" + this.FiscalQuarter, "TITLE", bp);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"), "DATE", bp);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt"), "TIME", bp);
            xlt.BindCellData(this.DataBaseName, "DATABASENAME", bp);
            xlt.BindCellData(noRecord ? "No Records Available" : "", "None", bp);

            return xlt;

        }

        //two ways: list agencies by region or by agency Ids
        protected ExcelApplication GenerateWrokTemplate(bool byRegion)
        {
            xlApp = new ExcelApplication();
            workbook = xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName);

            string[] elementIds = this.ElementList.Trim(',').Split(',');
            int totalElement = elementIds.Count();
            int rowStart = 4;   //0-based. from the 5th row to start populate data
            Cell cell;
            //looping through all regions
            int max = byRegion ? 8 : 1;
            for (int i = 0; i < max; i++)
            {
                //agency Id
                cell = workbook.Worksheets[0][rowStart + i*2, 0];
                cell.Value = String.Format("%%=[C{0}].#1", i + 1);

                for (int j = 0; j < totalElement; j++)
                {
                    //value
                    cell = workbook.Worksheets[0][rowStart + i*2, 1 + j * 2];
                    cell.Value = String.Format("%%=[C{0}].#{1}", i + 1, j + 2); //%%=[C1].#2
                    //estimation method
                    cell = workbook.Worksheets[0][rowStart + i*2, 2 + j * 2];
                    cell.Value = String.Format("%%=[E{0}].#{1}", i + 1, j + 2); //%%=[E1].#2
                    cell.Style.Font.ScriptStyle = Font.VerticalPosition.Superscript;
                    cell.Style.Font.Size = 10;        

                    //region total
                    cell = workbook.Worksheets[0][rowStart + i * 2 + 1, 1 + j * 2];
                    cell.Formula = String.Format("IF(COUNT({0}{1}:{0}{1})>0,SUM({0}{1}:{0}{1}),\"\")", ColumnIndexToColumnLetter(1 + j * 2 + 1), rowStart + i * 2 + 1); //@"IF(COUNT(B12:B12)>0,SUM(B12:B12),"")";

                    //region estimation -- if at least one record is user estimated, then region is user estimated. else if at least one record is system estimated, the region is system estimated. else none.
                    cell = workbook.Worksheets[0][rowStart + i * 2 + 1, 2 + j * 2];
                    cell.Formula = String.Format("IF(COUNTIF({0}{1}:{0}{1}, \"=b\") > 0, \"b\", IF(COUNTIF({0}{1}:{0}{1}, \"=a\") > 0,\"a\", \"\"))", ColumnIndexToColumnLetter(2 + j * 2 + 1), rowStart + i * 2 + 1); //IF(COUNTIF(F11:F11,"=b")>0,"b",IF(COUNTIF(F11:F11,"=a")>0,"a",""))
                    cell.Style.Font.ScriptStyle = Font.VerticalPosition.Superscript;
                    cell.Style.Font.Size = 10;

                }

                //database name
                workbook.Worksheets[0]["A1"].Value = workbook.Worksheets[0]["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName);
            }

            ColumnProperties columnProperties;
            for (int j = 0; j < totalElement; j++)
            {
                //update style of cell value column
                columnProperties = workbook.Worksheets[0].GetColumnProperties(1 + j * 2);
                columnProperties.Width = 72;

                //update style of estimation column
                columnProperties = workbook.Worksheets[0].GetColumnProperties(2 + j * 2);
                columnProperties.Width = 8;
                
            }

            //place element description
            Dictionary<string, string> dicElementDescription = GetElementDescription(this.ElementList.TrimEnd(','), this.TimeIn.Substring(0, 4));
            for (int j = 0; j < totalElement; j++)
            {
                int row = 3;    //0-based, where element description row is.
                int col = 1 + j * 2;

                workbook.Worksheets[0][row, col].Value = (dicElementDescription.ContainsKey(elementIds[j]) && dicElementDescription[elementIds[j]].Length > 0) ? dicElementDescription[elementIds[j]] : (elementIds[j] + " - no description");
                workbook.Worksheets[0][30, col].Value = "Element"+elementIds[j]; //show element Id below element description -- for trouble shooting.
            }

            //us total
            if(byRegion)    //this part is omitted when byRegion is false ( = order by agencyId), since the previous code already handle this part.
            for (int j = 0; j < totalElement; j++)
            {
                int col = 1 + j * 2;
                int row = 0;
                string rtotal = "";
                //looping through all regions -- cell value
                for (int i = 0; i < 8; i++)
                {
                    row = rowStart + i * 2 + 1;
                    rtotal += String.Format("{0}{1},", ColumnIndexToColumnLetter(col + 1), row + 1);    //B7,B9,B11,...
                }
                workbook.Worksheets[0][row+1, col].Formula = String.Format("IF(COUNT({0})>0,SUM({0}),\"\")",rtotal.Trim(',')); //= IF(COUNT(B7, B9, B11, B13, B15, B17, B19, B21) > 0, SUM(B7, B9, B11, B13, B15, B17, B19, B21), "")

                //estimation method
                col = 2 + j * 2;
                rtotal = String.Format("{0}{1}:{0}{2}", ColumnIndexToColumnLetter(col + 1), rowStart + 1, rowStart + 2 * 8);
               
                workbook.Worksheets[0][row + 1, col].Formula = String.Format("IF(COUNTIF({0},\"=b\")>0,\"b\",IF(COUNTIF({0},\"=a\")>0,\"a\",\"\"))", rtotal); //IF(COUNTIF(F11:F11,"=b")>0,"b",IF(COUNTIF(F11:F11,"=a")>0,"a",""))
                workbook.Worksheets[0][row + 1, col].Style.Font.ScriptStyle = Font.VerticalPosition.Superscript;
                workbook.Worksheets[0][row + 1, col].Style.Font.Size = 10;

            }
            return xlApp;
        }

        protected string getQuery(string field)
        {
            string elementList = this.ElementList.TrimEnd(',');  //ex: 90006,90009,90024,90509
            string elementListInBrackets = "[" + elementList.Replace(",", "],[") + "]";
            string database = this.DataBaseName == NdbConstant.DB_PUBLIC ? "S3" : this.DataBaseName == NdbConstant.DB_PRELOAD ? "S2" : this.DataBaseName == NdbConstant.DB_ANALYSIS ? "S1" : this.DataBaseName == NdbConstant.DB_YEAREND ? "S2" : this.DataBaseName == NdbConstant.DB_GREENSHEETS ? "S4" : "S1";

            string sql = sqlGetData.Replace("$ElementList$", elementList).Replace("$ElementListInBrackets$", elementListInBrackets).Replace("$DB$", database).Replace("$NdbDataBaseId$", this.DataBaseName);

            switch (field)
            {
                //cell value
                case "C":   sql = sql.Replace("$SelectStr$", "CellValue").Replace("$Field$", "CellValue");
                    break;
                //Estimation Method:
                case "E":   sql = sql.Replace("$SelectStr$", "Case when IsSystemEstimate = 1 then 'a' when IsUserEstimate = 1 then 'b' else '' end as EstimationMethod").Replace("$Field$", "EstimationMethod");
                    break;
            }

            return sql;
        }

        //Get the mapping between elementIds and the element description based on the elementIds and year
        //elementList: a list of element seperated by comma, ex: 90006,90009,90024,90509
        protected Dictionary<string,string> GetElementDescription(string elementList, string fiscalYear)
        {
            string sql = @"SELECT ElementId, D2I.dbo.FTrimElementDescription(MIN(Description)) as Description
FROM [m1].[dbo].[TElement_ElementCategory] EEC
where ElementId in ($ElementList$) and ($FiscalYear$ between EEC.CYMonthStart and EEC.CYMonthEnd)
group by ElementId";

            sql = sql.Replace("$ElementList$", elementList).Replace("$FiscalYear$", fiscalYear);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            Dictionary<string, string> dictionary = ds.Tables[0].AsEnumerable().ToDictionary(row => row[0].ToString(), row => row[1].ToString());

            return dictionary;
        }

        protected override void GetTimeList()
        {


        }

        protected override void GetLocationList()
        {


        }

        //1-based -- code copied from internet
        protected static string ColumnIndexToColumnLetter(int colIndex)
        {
            int div = colIndex;
            string colLetter = String.Empty;
            int mod = 0;

            while (div > 0)
            {
                mod = (div - 1) % 26;
                colLetter = (char)(65 + mod) + colLetter;
                div = (int)((div - mod) / 26);
            }
            return colLetter;
        }
    }
}