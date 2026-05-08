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



namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBHHFKADM:NdbOfficeWriterReport
    {
        string year;
        protected int sheetNumber;
 
        protected int   BeginForCYMonth,EndForCYMonth;


        public NdbOfficeWriterNDBHHFKADM()
        {
            this.ReportName = "NDBHHFKADM";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CNHHKADMTemplate.xlsx";
            string[] regionName = { "NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN" };

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(templatePath);
            xlt.Process();
            string reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            string reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
            string location = this.LocationIn.Split(new Char[] { ',' })[0];
            Workbook wb = xla.Open(xlt);
            Worksheet ws = wb[0];
            ws.Cells[2, 1].Value = "Grant Year " + year;
            if (location == "X")
            {
                ws.Cells[0, 7].Value = reportDate;
                ws.Cells[1, 7].Value = reportTime;
                for (int i = -7; i < -1; i++)
                {
                    wb.Worksheets.CopySheet(ws, 9 + i, regionName[8 + i]);
                }
                wb.Worksheets[0].Name = regionName[0];
                for (int l = -8; l < -1; l++)
                {
                    ShowData(wb, l.ToString(), BeginForCYMonth, EndForCYMonth);
                }
            }
            else if (Convert.ToInt32(location) < 0)
            {
                ws.Cells[0, 7].Value = reportDate;
                ws.Cells[1, 7].Value = reportTime;
                ws.Name = regionName[8 + Convert.ToInt32(location)];
                ShowData(wb, location, BeginForCYMonth, EndForCYMonth);
            }
            else if (Convert.ToInt32(location) > 0)
            {
                ws.Cells[0, 7].Value = reportDate;
                ws.Cells[1, 7].Value = reportTime;
                DataSet dRegion = GetRegion(location);
                ws.Name = regionName[8 + Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
                ShowData(wb, location, BeginForCYMonth, EndForCYMonth);
            }
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(xla, wb);
            xlt2.Process();
            return xlt2;

        }

        //get the region based on StateID
        protected virtual DataSet GetRegion(string location)
        {
            StringBuilder sql = new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
            sql.Replace("$LOCATION$", location);
            DataSet ds = SqlAccess.ExecuteDataset(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, sql.ToString());
            return ds;
        }


        protected void ShowData(Workbook wb, string location, int stForCYmonth, int endForCYmonth)
        {

            DataSet ds;
            ds = GetData(location, stForCYmonth, endForCYmonth);	//state 	
		    int it = 0;	

            //no agency for report
            if (ds==null ||ds.Tables[0].Rows.Count== 0)
            {
                Worksheet sheet;
                sheet = createOneSheet(wb);
                sheet.Cells[6, 1].Value = "There is no data for the selected criteria.";
                sheet.Cells[6, 1].Style.Font.Color = wb.Palette.GetClosestColor(System.Drawing.Color.Red);
                for (int j = 0; j < 6; j++)	//clean page 
                {
                        sheet.Cells[5 + j, 4].Value = null;
                        sheet.Cells[5 + j, 5].Value = null;
                 }
                
                return;
            }
            else 
            {
                Worksheet sheet;
                sheet = createOneSheet(wb);
                DataTable table2 = ds.Tables[0];	//state data table
                for (int i = 0; i < table2.Rows.Count; i++)		//loop page data
                {
                        SoftArtisans.OfficeWriter.ExcelWriter.Style style = wb.CreateStyle();
                        style.VerticalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Top;
                        style.HorizontalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Left;
                        style.WrapText = true;
                        style.Font.Bold = false;
                        style.Font.Size = 8;

                        SoftArtisans.OfficeWriter.ExcelWriter.Style style1 = wb.CreateStyle();
                        style1.VerticalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Top;
                        style1.HorizontalAlignment = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Center;
                        style1.Font.Bold = false;
                        style1.Font.Size = 8;
                        sheet.Cells[5 + it, 0].Value = table2.Rows[i][2].ToString();		//agencyid						
                        sheet.Cells[5 + it, 1].Value = table2.Rows[i][3].ToString();		//name
                        FormatData(wb, sheet,it);
                        sheet.Cells[5 + it, 2].Value =table2.Rows[i][4].ToString();
                         if (!Convert.IsDBNull(table2.Rows[i][5]))
                            {
                                sheet.Cells[5 + it, 5].Value = Convert.ToInt32(table2.Rows[i][5]);
                            }
                            if (!Convert.IsDBNull(table2.Rows[i][6]))
                            {
                                sheet.Cells[5 + it + 1, 5].Value = Convert.ToInt32(table2.Rows[i][6]);
                            }
                            if (!Convert.IsDBNull(table2.Rows[i][7]))
                            {
                                sheet.Cells[5 + it + 2, 5].Value = Convert.ToInt32(table2.Rows[i][7]);
                            }
                            if (!Convert.IsDBNull(table2.Rows[i][8]))
                            {
                                sheet.Cells[5 + it + 3, 5].Value = Convert.ToInt32(table2.Rows[i][8]);
                            }
                            if (!Convert.IsDBNull(table2.Rows[i][9]))
                            {
                                sheet.Cells[5 + it + 4, 5].Value = Convert.ToInt32(table2.Rows[i][9]);
                            }

                            //certification date
                            if (!Convert.IsDBNull(table2.Rows[i][10]))
                            {
                                sheet.Cells[5 + it, 6].Value = Convert.ToDateTime(table2.Rows[i][10]).ToString("MM/dd/yyyy");
                                sheet.Cells[5 + it, 6].ApplyStyle(style1);
                            }
                            //remarks
                            if (!Convert.IsDBNull(table2.Rows[i][11]))
                            {
                                Area ar2 = sheet.CreateArea(5 + it, 7, 6, 1);
                                ar2.ClearContent();
                                ar2.MergeCells();
                                sheet[5 + it, 7].ApplyStyle(style);
                                sheet.Cells[5 + it, 7].Value =table2.Rows[i][11].ToString();

                            }
                            it = it + 6;		//next state

                        }
                    }

            //end of state loop
            it = 0;

        }

        //copy from the previous set area(5,0,6,8)
        protected void FormatData(SoftArtisans.OfficeWriter.ExcelWriter.Workbook wb, SoftArtisans.OfficeWriter.ExcelWriter.Worksheet sheet, int it)
        {
            if ((it != 0))
            {
                Area ar = sheet.CreateArea(5, 0, 6, 8);

                CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
                properties.CopyFormatting = true;
                properties.CopyRowHeight = true;
                sheet.CopyPaste(6 + it, 0, ar, properties);
                for (int i = 0; i < 5; i++)
                {
                    for (int j = 3; j < 5; j++)
                    {
                        sheet.Cells[5 + it + i, j].Value = sheet.Cells[5 + i, j].Value;
                    }
                }

            }
        }
        protected SoftArtisans.OfficeWriter.ExcelWriter.Worksheet createOneSheet(SoftArtisans.OfficeWriter.ExcelWriter.Workbook wb)
        {
            SoftArtisans.OfficeWriter.ExcelWriter.Worksheet sheet = wb.Worksheets[sheetNumber];
            sheet.ShowGridlines = false;
            sheetNumber++;
            return sheet;
        }

        protected virtual DataSet GetData(string location, int beginForCYmonth, int endForCYmonth)
        {
            string strSqlDataTextRowCount = string.Empty;

            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select RegionID, State, Agencyid,  Name,  OnCYMonth,   N10d,N10e,N10f,N10g, N10h, StampDate, Note, SubmissionId, ForCYMonth,SubmissionTypeId,Revision, Weight
                                                                    from 

                                                                   (SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,('N'+ Substring(FormcellId,12,LEN(formcellid)-13)) as formcellid, SD.CELLVALUE, SU.FORCYMONTH, 
                                                                           Substring(Convert(varchar(10),SU.ONCYMonth),0,5)+'F'+convert(varchar(10),SU.Revision) as onCYmonth, SU.SUBMISSIONTYPEID, SU.REVISION,weight,Stampdate, Note
			                                                        FROM TSUBMISSIONDATA425 SD, 
			                                                             (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH, RI.OnCYMonth,RI.SUBMISSIONTYPEID, RI.REVISION, StampDate,Note
			                                                              FROM 
			                                                                  (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,TS.StampDate, TS.note,  
			                                                                            (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			                                                                            TS.FORCYMONTH,TS.ONCYMonth
			                                                                   FROM TSUBMISSION425 TS,  
			                                                                        (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID 
			                                                                         FROM
			                                                                            (Select Agencyid 
									                                                     FROM TAgency_Program_FormWhen where Programid ='CN-HHFKA-ADM'  AND $EM$ between CYMonthStart AND CYMonthEnd
									                                                     ) APFW
			                                                                         INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			                                                                         INNER JOIN TState S ON A.StateId = S.StateId $LO$
			                                                                         ) AG 
                                                                                   WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN-HHFKA-ADM'  And TS.StatusId = 'P' and TS.Submissiontypeid='Close' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			                                                                  )RI	

			                                                      )SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID and Substring(FormcellId,12,LEN(formcellid)-13) in ('10d','10e','10f','10g','10h')

		                                                   )  AS SourceTable

		                                          PIVOT
                                                 (min(cellvalue) for formcellid In( N10d, N10e,N10f,N10g,N10h)) AS PivotTable
		                                         order by RegionID, AgencyID, Weight"
                                                );




            if (location == "ALL")
                sqlDataTextRowCount.Replace("$LO$", "");
            else if (Convert.ToInt32(location) < 0)	//Region
                sqlDataTextRowCount.Replace("$LO$", "  and S.RegionId = " + location.ToString());
            else	//State
                sqlDataTextRowCount.Replace("$LO$", " and S.StateId = " + location.ToString());

            sqlDataTextRowCount.Replace("$SM$", beginForCYmonth.ToString());
            sqlDataTextRowCount.Replace("$EM$", endForCYmonth.ToString());
            DataSet ds = SqlAccess.ExecuteDataset(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, sqlDataTextRowCount.ToString());
            return ds;
        } 

        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            year = timeIn[0].Substring(0, 4);
            BeginForCYMonth = (Convert.ToInt32(year)-1) * 100 + 10;
            EndForCYMonth = Convert.ToInt32(year) * 100 + 9;
        }

        protected override void GetLocationList()
        {

        }
    }
}