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
//CR 1727 MG5s report - show element value of the selected quarter - order by state agency

namespace Ndb8.Business {
    public class NdbOfficeWriterNDBMG5s : NdbOfficeWriterNDBMG2s
    {

        public NdbOfficeWriterNDBMG5s()
        {
            TemplateFileName = "MG5s.xlsx";
            ReportName = "MG5s Report";
        }

        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            xlApp = GenerateWrokTemplate(false);    //need to update this function to accomodate this.
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);
            DataBindingProperties bp = xlt.CreateDataBindingProperties();

            string c_query = getQuery("C"); //cellvalue
            string e_query = getQuery("E"); //estimation method
            
            bool noRecord = true;
            
            int regionId = 0;   //set regionId = 0 to ignore this criteria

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
            

            xlt.BindData(dsC, "C1", bp);
            xlt.BindData(dsE, "E1", bp);
            
            if (dsC.Tables[0] != null && dsC.Tables[0].Rows.Count > 0) noRecord = false;
            

            xlt.BindCellData("FY " + this.TimeIn.TrimEnd(',') + " Report Time of " + this.FiscalYear + "Q" + this.FiscalQuarter, "TITLE", bp);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"), "DATE", bp);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt"), "TIME", bp);
            xlt.BindCellData(this.DataBaseName, "DATABASENAME", bp);
            xlt.BindCellData(noRecord ? "No Records Available" : "", "None", bp);

            return xlt;

        }

    }
}