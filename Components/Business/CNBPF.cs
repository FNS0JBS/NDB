using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
    // CN Block Projection file
    public class NdbCNBPF: NdbReport 
	{
		protected int cyYear;
		protected int regionId;
        protected int cyMonth;

       
        
        public NdbCNBPF()
		{
            this.ReportName = "CNBPF";   
            
        }


		public override SAExcelApplication GenerateWorkBook() 
		{
           
            string sql, sql2, sql3, sql4, sql5, sql6;
            DataSet dsTable3, dsTable4, dsTable5, dsTable6, dsTable7, dsTable8;

            int fyear2 = Convert.ToInt32(this.TimeIn.Split(new Char[] { ',' })[0]); //Selected Year

            if (fyear2 >2020)
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CNBPF2021.xlsx");
            else 
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CNBPF.xlsx");
            //this.ElementList = "1723,1742,1704,5712,4902,4709,5904,5750";
           
            string fyear = this.TimeIn.Split(new Char[] { ',' })[0]; //Selected Year
            string con = NdbConfiguration.ConnectionString;
            string[] locationIn = this.LocationIn.Split(new Char[] { ',' }); //Selected Location
            regionId = Convert.ToInt32(locationIn[0].ToString());

            int cyYear = Convert.ToInt32(fyear);
            int prYear = cyYear - 1;    //Previous FY
            int cutoff = lookup.GetNdbCutOffTime("Preload");    //cutoff time for Preload
            int cyMonth = cyYear * 100 + 09;    //end month
            if (cyMonth > cutoff)
                cyMonth = cutoff;
            int prMonth = prYear * 100 + 10;    //start month
            int pr2Year = prYear - 1;       //second pre year
            int pr2Month = pr2Year * 100 + 10;  //24 month start month
            int pr2MonthE = prYear * 100 + 9; //first year end month
            //Region Name
            sql3 = "SELECT Name, Shortname from TRegion where regionid = " + regionId;
            DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql3);
            //Participated Agency
            sql4 = "Select DISTINCT AgencyId, StateId, Name  from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + cyMonth + "and CYMonthEnd >= " + pr2Month + ") and StateId in (select StateId from TState where RegionId = " + regionId + ')';
            DataSet dsST = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql4);
            
            int stNumber = dsST.Tables[0].Rows.Count;
            
            //for Common rate
            sql = "select TOP 1 StateId from TRateGroup_State where RateGroupId = 1 and CYMonthStart<" + cyMonth;
            DataSet CoST = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            int ComST = Convert.ToInt32(CoST.Tables[0].Rows[0][0].ToString());
            DataSet dsTable1 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST)); //Common rate FY
            xlw.set_DataSource("dsTable1", 65000, dsTable1);
            
            DataSet dsTable2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, ComST)); //PreFY Common rate
           
            xlw.set_DataSource("dsTable2", 65000, dsTable2);
            //Place hold for 3 special rate
            dsTable3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            dsTable4 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            dsTable5 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            dsTable6 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            dsTable7 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            dsTable8 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            //dsTable9 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));
            //dsTable10 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST));

            ////Meal count
            //sql6 = "select TOP 1 StateId from TRateGroup_State where RateGroupId = 1 and CYMonthStart<" + cyMonth;
            //DataSet ML = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql6);
            //int ComST2 = Convert.ToInt32(ML.Tables[0].Rows[0][0].ToString());
            //dsTable9 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, ComST2)); 
            //xlw.set_DataSource("dsTable9", 65000, dsTable9);


            //Special rate State
            sql2 = "select stateId, Name, ShortName from Tstate where stateId in (select stateid from TRateGroup_State where RateGroupId!=1 and  StateId in (select StateId from TState where RegionId =" + regionId + ") and CYMonthStart< " + cyMonth + ")";
            DataSet SpST = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2);
            int STN = SpST.Tables[0].Rows.Count;
            int SPST=1, SPST2=1, SPST3=1;
            sql5 = "select cymonth, description from tcymonth where fiscalyear in (" + prYear + "," + cyYear + ")"; //List two years' month
            DataSet fyMonth = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql5);
            
            if (STN == 1)   //One special state rate
            {
                SPST = Convert.ToInt32(SpST.Tables[0].Rows[0][0].ToString());
                dsTable3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST));
                dsTable4 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST));
            }
            if (STN==2)
            {
                    SPST = Convert.ToInt32(SpST.Tables[0].Rows[0][0].ToString());
                    dsTable3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST));
                    dsTable4 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST));
                    SPST2 = Convert.ToInt32(SpST.Tables[0].Rows[1][0].ToString());
                    dsTable5 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST2));
                    dsTable6 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST2));
                  
            }
            if(STN==3)
            {
                    SPST = Convert.ToInt32(SpST.Tables[0].Rows[0][0].ToString());
                    dsTable3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST));
                    dsTable4 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST));
                    SPST2 = Convert.ToInt32(SpST.Tables[0].Rows[1][0].ToString());
                    dsTable5 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST2));
                    dsTable6 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST2));
                    SPST3 = Convert.ToInt32(SpST.Tables[0].Rows[2][0].ToString());
                    dsTable7 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(prYear, SPST3));
                    dsTable8 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, SPST3));
             }
          
            xlw.set_DataSource("dsTable3", 65000, dsTable3);
            xlw.set_DataSource("dsTable4", 65000, dsTable4);
            xlw.set_DataSource("dsTable5", 65000, dsTable5);
            xlw.set_DataSource("dsTable6", 65000, dsTable6);
            xlw.set_DataSource("dsTable7", 65000, dsTable7);
            xlw.set_DataSource("dsTable8", 65000, dsTable8);
            

            xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

            if (fyear2 > 2020)
            {

                if (STN == 0)   //Remove extra sheets
                {
                    xlApp.wb.Worksheets.Delete("S3");
                    xlApp.wb.Worksheets.Delete("S4");
                    xlApp.wb.Worksheets.Delete("S5");
                    xlApp.wb.Worksheets.Delete("S6");
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(4);
                    mergeCells(5);
                }
                if (STN == 1)
                {
                    xlApp.wb.Worksheets.Delete("S5");
                    xlApp.wb.Worksheets.Delete("S6");
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(4);
                    mergeCells(5);
                    mergeCells(6);
                    mergeCells(7);
                    xlApp.wb.Worksheets[5].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[6].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[5].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[6].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[5].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[6].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();

                }
                if (STN == 2)
                {
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(4);
                    mergeCells(5);
                    mergeCells(6);
                    mergeCells(7);
                    mergeCells(8);
                    mergeCells(9);
                    xlApp.wb.Worksheets[5].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[6].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[7].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[8].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[5].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[6].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[7].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[8].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[5].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[6].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[7].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[8].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();

                }

                if (STN == 3)
                {
                    mergeCells(4);
                    mergeCells(5);
                    mergeCells(6);
                    mergeCells(7);
                    mergeCells(8);
                    mergeCells(9);
                    mergeCells(10);
                    mergeCells(11);
                    xlApp.wb.Worksheets[5].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[6].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[7].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[8].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[9].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[2][2].ToString();
                    xlApp.wb.Worksheets[10].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[2][2].ToString();
                    xlApp.wb.Worksheets[5].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[6].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[7].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[8].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[9].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[10].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[5].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[6].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[7].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[8].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[9].Cells[0, 3].Value = SpST.Tables[0].Rows[2][1].ToString();
                    xlApp.wb.Worksheets[10].Cells[0, 3].Value = SpST.Tables[0].Rows[2][1].ToString();
                }

                xlApp.wb.Worksheets[1].Name = "FY " + prYear.ToString().Substring(2) + " Meal counts " + dsRegion.Tables[0].Rows[0][1].ToString();
                xlApp.wb.Worksheets[2].Name = "FY " + cyYear.ToString().Substring(2) + " Meal counts " + dsRegion.Tables[0].Rows[0][1].ToString();
                xlApp.wb.Worksheets[1].Cells[0, 0].Value = "Program Year " + prYear;
                xlApp.wb.Worksheets[2].Cells[0, 0].Value = "Program Year " + cyYear;

                xlApp.wb.Worksheets[3].Name = "FY " + prYear.ToString().Substring(2) + " Rate - Common";
                xlApp.wb.Worksheets[4].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - Common";
                xlApp.wb.Worksheets[3].Cells[0, 0].Value = "Program Year " + prYear;
                xlApp.wb.Worksheets[4].Cells[0, 0].Value = "Program Year " + cyYear;
                xlApp.wb.Worksheets[0].Name = dsRegion.Tables[0].Rows[0][1].ToString();
                xlApp.wb.Worksheets[0].Cells[3, 2].Value = "FY " + prYear + " - FY " + cyYear;
                xlApp.wb.Worksheets[0].Cells[6, 0].Value = dsRegion.Tables[0].Rows[0][0].ToString();
            }
            else
            {
                if (STN == 0)   //Remove extra sheets
                {
                    xlApp.wb.Worksheets.Delete("S3");
                    xlApp.wb.Worksheets.Delete("S4");
                    xlApp.wb.Worksheets.Delete("S5");
                    xlApp.wb.Worksheets.Delete("S6");
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(2);
                    mergeCells(3);
                }
                if (STN == 1)
                {
                    xlApp.wb.Worksheets.Delete("S5");
                    xlApp.wb.Worksheets.Delete("S6");
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(2);
                    mergeCells(3);
                    mergeCells(4);
                    mergeCells(5);
                    xlApp.wb.Worksheets[3].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[4].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[3].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[4].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[3].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[4].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();

                }
                if (STN == 2)
                {
                    xlApp.wb.Worksheets.Delete("S7");
                    xlApp.wb.Worksheets.Delete("S8");
                    mergeCells(2);
                    mergeCells(3);
                    mergeCells(4);
                    mergeCells(5);
                    mergeCells(6);
                    mergeCells(7);
                    xlApp.wb.Worksheets[3].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[4].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[5].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[6].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[3].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[4].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[5].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[6].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[3].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[4].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[5].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[6].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();

                }

                if (STN == 3)
                {
                    mergeCells(2);
                    mergeCells(3);
                    mergeCells(4);
                    mergeCells(5);
                    mergeCells(6);
                    mergeCells(7);
                    mergeCells(8);
                    mergeCells(9);
                    xlApp.wb.Worksheets[3].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[4].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[0][2].ToString();
                    xlApp.wb.Worksheets[5].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[6].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[1][2].ToString();
                    xlApp.wb.Worksheets[7].Name = "FY " + prYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[2][2].ToString();
                    xlApp.wb.Worksheets[8].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - " + SpST.Tables[0].Rows[2][2].ToString();
                    xlApp.wb.Worksheets[3].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[4].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[5].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[6].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[7].Cells[0, 0].Value = "Program Year " + prYear;
                    xlApp.wb.Worksheets[8].Cells[0, 0].Value = "Program Year " + cyYear;
                    xlApp.wb.Worksheets[3].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[4].Cells[0, 3].Value = SpST.Tables[0].Rows[0][1].ToString();
                    xlApp.wb.Worksheets[5].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[6].Cells[0, 3].Value = SpST.Tables[0].Rows[1][1].ToString();
                    xlApp.wb.Worksheets[7].Cells[0, 3].Value = SpST.Tables[0].Rows[2][1].ToString();
                    xlApp.wb.Worksheets[8].Cells[0, 3].Value = SpST.Tables[0].Rows[2][1].ToString();
                }

                xlApp.wb.Worksheets[1].Name = "FY " + prYear.ToString().Substring(2) + " Rate - Common";
                xlApp.wb.Worksheets[2].Name = "FY " + cyYear.ToString().Substring(2) + " Rate - Common";
                xlApp.wb.Worksheets[1].Cells[0, 0].Value = "Program Year " + prYear;
                xlApp.wb.Worksheets[2].Cells[0, 0].Value = "Program Year " + cyYear;
                xlApp.wb.Worksheets[0].Name = dsRegion.Tables[0].Rows[0][1].ToString();
                xlApp.wb.Worksheets[0].Cells[3, 2].Value = "FY " + prYear + " - FY " + cyYear;
                xlApp.wb.Worksheets[0].Cells[6, 0].Value = dsRegion.Tables[0].Rows[0][0].ToString();
            }

            for (int ss = 0; ss < stNumber; ss++)   //Loop for each Agency
            {
                string AgencyId = dsST.Tables[0].Rows[ss][0].ToString();
                //xlApp.wb.Worksheets[0].Cells[9 + ss * 13, 0].Value = dsST.Tables[0].Rows[ss][0].ToString() + " " + dsST.Tables[0].Rows[ss][2].ToString();
                string FPRSId = dsST.Tables[0].Rows[ss][0].ToString() + " " + dsST.Tables[0].Rows[ss][2].ToString();
                xlApp.wb.Worksheets[0].Cells[9 + ss * 13, 0].Value = FPRSId;

                xlApp.wb.Worksheets[0].Cells[11 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[12 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[13 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[14 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[15 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[16 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[17 + ss * 13, 0].Value = FPRSId;
                xlApp.wb.Worksheets[0].Cells[18 + ss * 13, 0].Value = FPRSId;


                string sqld= null;
               

                for (int mn = 0; mn < 24; mn++) //Loop 24 month
                {
                    string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();

                    if (fyear2 > 2020)
                        //sqld = sqld + "select ElementId, CellValue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5746') and AgencyId = " + AgencyId + " and cymonth = " + cymn;
                        sqld = sqld + "select ElementId, CellValue from s2..TMeasure where elementid in ('60062','60066','1704','5712','4902', '4709','5904','5746') and AgencyId = " + AgencyId + " and cymonth = " + cymn;
                    else
                        sqld = sqld + "select ElementId, CellValue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5746') and AgencyId = " + AgencyId + " and cymonth = " + cymn;

                   
                }



                DataSet stData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqld); //24 month Agency Data

                for (int mn = 0; mn < 24; mn++) //Loop 24 month
                {
                    xlApp.wb.Worksheets[0].Cells[10 + ss * 13, mn + 2].Value = fyMonth.Tables[0].Rows[mn][1].ToString().Substring(0, 3) + " " + fyMonth.Tables[0].Rows[mn][1].ToString().Substring(fyMonth.Tables[0].Rows[mn][1].ToString().Length - 4, 4);
                    string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();

                    if (Convert.ToInt32(cymn) <= cutoff)
                    {
                        //string sqld = "select ElementId, CellValue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5750') and AgencyId = " + AgencyId + " and cymonth = " + cymn;
                        //DataSet stData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqld);
                        int stdn = stData.Tables[mn].Rows.Count;
                        for (int std = 0; std < stdn; std++)
                        {
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("1723")|| stData.Tables[mn].Rows[std][0].ToString().Equals("60062"))
                                xlApp.wb.Worksheets[0].Cells[11 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("1742")|| stData.Tables[mn].Rows[std][0].ToString().Equals("60066"))
                                xlApp.wb.Worksheets[0].Cells[12 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("1704"))
                                xlApp.wb.Worksheets[0].Cells[13 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("5712"))
                                xlApp.wb.Worksheets[0].Cells[14 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("4902"))
                                xlApp.wb.Worksheets[0].Cells[15 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("4709"))
                                xlApp.wb.Worksheets[0].Cells[16 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("5904"))
                                xlApp.wb.Worksheets[0].Cells[17 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                            if (stData.Tables[mn].Rows[std][0].ToString().Equals("5746"))
                                xlApp.wb.Worksheets[0].Cells[18 + ss * 13, mn + 2].Value = Convert.ToDecimal(stData.Tables[mn].Rows[std][1].ToString());
                        }
                    }

                }
            }

            string sqldr = null;


            for (int mn = 0; mn < 24; mn++) //Loop 24 month
            {
                string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();
                //sqldr = sqldr + " select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5746') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + cyMonth + "and CYMonthEnd >= " + pr2Month + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId ";
                if (fyear2 > 2020)
                    //sqld = sqld + "select ElementId, CellValue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5746') and AgencyId = " + AgencyId + " and cymonth = " + cymn;
                    sqldr = sqldr + " select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('60062','60066','1704','5712','4902', '4709','5904','5746') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + cyMonth + "and CYMonthEnd >= " + pr2Month + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId ";
                else
                    sqldr = sqldr + " select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5746') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + cyMonth + "and CYMonthEnd >= " + pr2Month + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId ";
            }
            DataSet reData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqldr);

            for (int mn = 0; mn < 24; mn++) //Region total
            {
                xlApp.wb.Worksheets[0].Cells[270, mn + 2].Value = fyMonth.Tables[0].Rows[mn][1].ToString().Substring(0, 3) + " " + fyMonth.Tables[0].Rows[mn][1].ToString().Substring(fyMonth.Tables[0].Rows[mn][1].ToString().Length - 4, 4);
                string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();
                if (Convert.ToInt32(cymn) <= cutoff)
                {
                    //string sqldr = "select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5750') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart< " + cyMonth + "and CYMonthEnd > " + cyMonth + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId";
                    //DataSet reData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqldr);
                    int redn = reData.Tables[mn].Rows.Count;
                    for (int red = 0; red < redn; red++)
                    {
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("1723") || reData.Tables[mn].Rows[red][0].ToString().Equals("60062"))
                            xlApp.wb.Worksheets[0].Cells[271, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("1742") || reData.Tables[mn].Rows[red][0].ToString().Equals("60066"))
                            xlApp.wb.Worksheets[0].Cells[272, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("1704"))
                            xlApp.wb.Worksheets[0].Cells[273, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("5712"))
                            xlApp.wb.Worksheets[0].Cells[274, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("4902"))
                            xlApp.wb.Worksheets[0].Cells[275, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("4709"))
                            xlApp.wb.Worksheets[0].Cells[276, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("5904"))
                            xlApp.wb.Worksheets[0].Cells[277, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                        if (reData.Tables[mn].Rows[red][0].ToString().Equals("5746"))
                            xlApp.wb.Worksheets[0].Cells[278, mn + 2].Value = Convert.ToDecimal(reData.Tables[mn].Rows[red][1].ToString());
                    }
                }
           
            }

            for (int est = 20; stNumber < est; est--)   //remove extra row for Agency
            {
                    xlApp.wb.Worksheets[0].DeleteRows(9 + (est - 1) * 13, 13);
            }

            //Pre-FY Meal Count
            string sqlml = null;

            for (int mn = 0; mn < 12; mn++) //Loop 12 month
            {
                string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();
                
                  sqlml = sqlml + " select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1011', '1012', '1013', '1042', '1043', '1041', '240014', '240059', '1072', '1073', '1071', '1086', '1087', '1744', '240089', '1701', '1702','5079', '5097', '5115', '5133', '5151', '5169', '5243', '5264', '5285', '5187', '5205', '5223', '5080', '5081','5082','5134','5135','5136','5188','5189','5190','5245','5246','5247','5001','5002','5003','5004','4705','4706','4707','4708','4006','401','4018','4024', '4005','4011','4017','4023','4035','4042','4048','4054','1029','1314') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + pr2MonthE + "and CYMonthEnd >= " + pr2Month + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId";
               
            }

            DataSet mlData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlml);

            for (int mn = 0; mn < 12; mn++) //Pre-FY
            {
                //xlApp.wb.Worksheets[0].Cells[270, mn + 2].Value = fyMonth.Tables[0].Rows[mn][1].ToString().Substring(0, 3) + " " + fyMonth.Tables[0].Rows[mn][1].ToString().Substring(fyMonth.Tables[0].Rows[mn][1].ToString().Length - 4, 4);
                string cymn = fyMonth.Tables[0].Rows[mn][0].ToString();
                if (Convert.ToInt32(cymn) <= cutoff)
                {
                    //string sqldr = "select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5750') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart< " + cyMonth + "and CYMonthEnd > " + cyMonth + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId";
                    //DataSet reData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqldr);
                    int mldn = mlData.Tables[mn].Rows.Count;
                    for (int mld = 0; mld < mldn; mld++)
                    {
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1011"))
                            xlApp.wb.Worksheets[1].Cells[2, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1012"))
                            xlApp.wb.Worksheets[1].Cells[3, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1013"))
                            xlApp.wb.Worksheets[1].Cells[4, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1042"))
                            xlApp.wb.Worksheets[1].Cells[5, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1043"))
                            xlApp.wb.Worksheets[1].Cells[6, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1041"))
                            xlApp.wb.Worksheets[1].Cells[7, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("240014"))
                            xlApp.wb.Worksheets[1].Cells[8, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("240059"))
                            xlApp.wb.Worksheets[1].Cells[9, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1072"))
                            xlApp.wb.Worksheets[1].Cells[10, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1073"))
                            xlApp.wb.Worksheets[1].Cells[11, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1071"))
                            xlApp.wb.Worksheets[1].Cells[12, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1086"))
                            xlApp.wb.Worksheets[1].Cells[13, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1087"))
                            xlApp.wb.Worksheets[1].Cells[14, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1744"))
                            xlApp.wb.Worksheets[1].Cells[15, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("240089"))
                            xlApp.wb.Worksheets[1].Cells[16, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1701"))
                            xlApp.wb.Worksheets[1].Cells[17, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1702"))
                            xlApp.wb.Worksheets[1].Cells[18, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5079"))
                            xlApp.wb.Worksheets[1].Cells[19, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5097"))
                            xlApp.wb.Worksheets[1].Cells[20, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5115"))
                            xlApp.wb.Worksheets[1].Cells[21, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5133"))
                            xlApp.wb.Worksheets[1].Cells[22, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5151"))
                            xlApp.wb.Worksheets[1].Cells[23, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5169"))
                            xlApp.wb.Worksheets[1].Cells[24, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5243"))
                            xlApp.wb.Worksheets[1].Cells[25, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5264"))
                            xlApp.wb.Worksheets[1].Cells[26, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5285"))
                            xlApp.wb.Worksheets[1].Cells[27, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5187"))
                            xlApp.wb.Worksheets[1].Cells[28, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5205"))
                            xlApp.wb.Worksheets[1].Cells[29, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5223"))
                            xlApp.wb.Worksheets[1].Cells[30, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5080"))
                            xlApp.wb.Worksheets[1].Cells[31, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5081"))
                            xlApp.wb.Worksheets[1].Cells[32, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5082"))
                            xlApp.wb.Worksheets[1].Cells[33, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5134"))
                            xlApp.wb.Worksheets[1].Cells[34, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5135"))
                            xlApp.wb.Worksheets[1].Cells[35, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5136"))
                            xlApp.wb.Worksheets[1].Cells[36, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5188"))
                            xlApp.wb.Worksheets[1].Cells[37, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5189"))
                            xlApp.wb.Worksheets[1].Cells[38, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5190"))
                            xlApp.wb.Worksheets[1].Cells[39, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5245"))
                            xlApp.wb.Worksheets[1].Cells[40, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5246"))
                            xlApp.wb.Worksheets[1].Cells[41, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5247"))
                            xlApp.wb.Worksheets[1].Cells[42, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5001"))
                            xlApp.wb.Worksheets[1].Cells[43, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5002"))
                            xlApp.wb.Worksheets[1].Cells[44, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5003"))
                            xlApp.wb.Worksheets[1].Cells[45, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("5004"))
                            xlApp.wb.Worksheets[1].Cells[46, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4705"))
                            xlApp.wb.Worksheets[1].Cells[47, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4706"))
                            xlApp.wb.Worksheets[1].Cells[48, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4707"))
                            xlApp.wb.Worksheets[1].Cells[49, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4708"))
                            xlApp.wb.Worksheets[1].Cells[50, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4006"))
                            xlApp.wb.Worksheets[1].Cells[51, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4012"))
                            xlApp.wb.Worksheets[1].Cells[52, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4018"))
                            xlApp.wb.Worksheets[1].Cells[53, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4024"))
                            xlApp.wb.Worksheets[1].Cells[54, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4005"))
                            xlApp.wb.Worksheets[1].Cells[55, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4011"))
                            xlApp.wb.Worksheets[1].Cells[56, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4017"))
                            xlApp.wb.Worksheets[1].Cells[57, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4023"))
                            xlApp.wb.Worksheets[1].Cells[58, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4035"))
                            xlApp.wb.Worksheets[1].Cells[59, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4042"))
                            xlApp.wb.Worksheets[1].Cells[60, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4048"))
                            xlApp.wb.Worksheets[1].Cells[61, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("4054"))
                            xlApp.wb.Worksheets[1].Cells[62, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1029"))
                            xlApp.wb.Worksheets[1].Cells[63, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                        if (mlData.Tables[mn].Rows[mld][0].ToString().Equals("1314"))
                            xlApp.wb.Worksheets[1].Cells[64, mn + 3].Value = Convert.ToDecimal(mlData.Tables[mn].Rows[mld][1].ToString());
                    }
                }

            }

            //Current FY Meal Count
            string sqlml2 = null;

            for (int mn = 0; mn < 12; mn++) //Loop 12 month
            {
                string cymn = fyMonth.Tables[0].Rows[mn + 12][0].ToString();

                sqlml2 = sqlml2 + " select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1011', '1012', '1013', '1042', '1043', '1041', '240014', '240059', '1072', '1073', '1071', '1086', '1087', '1744', '240089', '1701', '1702','5079', '5097', '5115', '5133', '5151', '5169', '5243', '5264', '5285', '5187', '5205', '5223', '5080', '5081','5082','5134','5135','5136','5188','5189','5190','5245','5246','5247','5001','5002','5003','5004','4705','4706','4707','4708','4006','401','4018','4024', '4005','4011','4017','4023','4035','4042','4048','4054','1029','1314') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart<= " + cyMonth + "and CYMonthEnd >= " + prMonth + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId";

            }

            DataSet mlData2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlml2);

            for (int mn = 0; mn < 12; mn++) //Current FY
            {
                //xlApp.wb.Worksheets[0].Cells[270, mn + 2].Value = fyMonth.Tables[0].Rows[mn][1].ToString().Substring(0, 3) + " " + fyMonth.Tables[0].Rows[mn][1].ToString().Substring(fyMonth.Tables[0].Rows[mn][1].ToString().Length - 4, 4);
                string cymn = fyMonth.Tables[0].Rows[mn + 12][0].ToString();
                if (Convert.ToInt32(cymn) <= cutoff)
                {
                    //string sqldr = "select ElementId, sum(CellValue) totalvalue from s2..TMeasure where elementid in ('1723','1742','1704','5712','4902', '4709','5904','5750') and cymonth = " + cymn + " and AgencyId in (Select DISTINCT AgencyId from TAgency where AgencyId in (select DISTINCT AgencyId from TAgency_Program_FormWhen where formid in ('10', '44', '418')  and CYMonthStart< " + cyMonth + "and CYMonthEnd > " + cyMonth + ") and StateId in (select StateId from TState where RegionId = " + regionId + ")) group by ElementId order by ElementId";
                    //DataSet reData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqldr);
                    int mldn = mlData2.Tables[mn].Rows.Count;
                    for (int mld = 0; mld < mldn; mld++)
                    {
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1011"))
                            xlApp.wb.Worksheets[2].Cells[2, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1012"))
                            xlApp.wb.Worksheets[2].Cells[3, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1013"))
                            xlApp.wb.Worksheets[2].Cells[4, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1042"))
                            xlApp.wb.Worksheets[2].Cells[5, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1043"))
                            xlApp.wb.Worksheets[2].Cells[6, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1041"))
                            xlApp.wb.Worksheets[2].Cells[7, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("240014"))
                            xlApp.wb.Worksheets[2].Cells[8, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("240059"))
                            xlApp.wb.Worksheets[2].Cells[9, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1072"))
                            xlApp.wb.Worksheets[2].Cells[10, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1073"))
                            xlApp.wb.Worksheets[2].Cells[11, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1071"))
                            xlApp.wb.Worksheets[2].Cells[12, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1086"))
                            xlApp.wb.Worksheets[2].Cells[13, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1087"))
                            xlApp.wb.Worksheets[2].Cells[14, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1744"))
                            xlApp.wb.Worksheets[2].Cells[15, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("240089"))
                            xlApp.wb.Worksheets[2].Cells[16, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1701"))
                            xlApp.wb.Worksheets[2].Cells[17, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1702"))
                            xlApp.wb.Worksheets[2].Cells[18, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5079"))
                            xlApp.wb.Worksheets[2].Cells[19, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5097"))
                            xlApp.wb.Worksheets[2].Cells[20, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5115"))
                            xlApp.wb.Worksheets[2].Cells[21, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5133"))
                            xlApp.wb.Worksheets[2].Cells[22, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5151"))
                            xlApp.wb.Worksheets[2].Cells[23, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5169"))
                            xlApp.wb.Worksheets[2].Cells[24, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5243"))
                            xlApp.wb.Worksheets[2].Cells[25, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5264"))
                            xlApp.wb.Worksheets[2].Cells[26, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5285"))
                            xlApp.wb.Worksheets[2].Cells[27, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5187"))
                            xlApp.wb.Worksheets[2].Cells[28, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5205"))
                            xlApp.wb.Worksheets[2].Cells[29, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5223"))
                            xlApp.wb.Worksheets[2].Cells[30, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5080"))
                            xlApp.wb.Worksheets[2].Cells[31, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5081"))
                            xlApp.wb.Worksheets[2].Cells[32, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5082"))
                            xlApp.wb.Worksheets[2].Cells[33, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5134"))
                            xlApp.wb.Worksheets[2].Cells[34, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5135"))
                            xlApp.wb.Worksheets[2].Cells[35, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5136"))
                            xlApp.wb.Worksheets[2].Cells[36, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5188"))
                            xlApp.wb.Worksheets[2].Cells[37, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5189"))
                            xlApp.wb.Worksheets[2].Cells[38, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5190"))
                            xlApp.wb.Worksheets[2].Cells[39, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5245"))
                            xlApp.wb.Worksheets[2].Cells[40, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5246"))
                            xlApp.wb.Worksheets[2].Cells[41, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5247"))
                            xlApp.wb.Worksheets[2].Cells[42, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5001"))
                            xlApp.wb.Worksheets[2].Cells[43, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5002"))
                            xlApp.wb.Worksheets[2].Cells[44, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5003"))
                            xlApp.wb.Worksheets[2].Cells[45, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("5004"))
                            xlApp.wb.Worksheets[2].Cells[46, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4705"))
                            xlApp.wb.Worksheets[2].Cells[47, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4706"))
                            xlApp.wb.Worksheets[2].Cells[48, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4707"))
                            xlApp.wb.Worksheets[2].Cells[49, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4708"))
                            xlApp.wb.Worksheets[2].Cells[50, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4006"))
                            xlApp.wb.Worksheets[2].Cells[51, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4012"))
                            xlApp.wb.Worksheets[2].Cells[52, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4018"))
                            xlApp.wb.Worksheets[2].Cells[53, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4024"))
                            xlApp.wb.Worksheets[2].Cells[54, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4005"))
                            xlApp.wb.Worksheets[2].Cells[55, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4011"))
                            xlApp.wb.Worksheets[2].Cells[56, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4017"))
                            xlApp.wb.Worksheets[2].Cells[57, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4023"))
                            xlApp.wb.Worksheets[2].Cells[58, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4035"))
                            xlApp.wb.Worksheets[2].Cells[59, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4042"))
                            xlApp.wb.Worksheets[2].Cells[60, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4048"))
                            xlApp.wb.Worksheets[2].Cells[61, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("4054"))
                            xlApp.wb.Worksheets[2].Cells[62, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1029"))
                            xlApp.wb.Worksheets[2].Cells[63, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                        if (mlData2.Tables[mn].Rows[mld][0].ToString().Equals("1314"))
                            xlApp.wb.Worksheets[2].Cells[64, mn + 3].Value = Convert.ToDecimal(mlData2.Tables[mn].Rows[mld][1].ToString());
                    }
                }

            }

            return xlApp;
		}

	
		private string GetRate(int cyYear, int stateId) 
		{
			
			StringBuilder sql = new StringBuilder(@"
				SELECT R.Name, RC.Description CategoryDescription,
					RI.RateItemId, 
					RI.Description RateItemDescription, 
					SUM(CASE WHEN R.CalendarMonth= 10 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 11 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 12 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 1 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 2 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 3 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 4 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 5 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 6 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 7 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 8 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 9 THEN R.Value ELSE NULL END)
				FROM TRateItem RI INNER JOIN TRateCategory RC ON RC.RateCategoryId = RI.RateCategoryId 
					LEFT JOIN 
					( SELECT DISTINCT R.RateItemId, T.CYMonth, T.CalendarMonth, R.Value, S.Name
					FROM TRate R
						INNER JOIN TRateGroup RG ON RG.RateGroupId = R.RateGroupId
						INNER JOIN TRateGroup_State RGS ON RGS.RateGroupId = RG.RateGroupId
							INNER JOIN TState S ON RGS.StateId = S.StateId AND S.StateId = $STATE$
						INNER JOIN TCYMonth T ON T.CYMonth BETWEEN R.CYMonthStart AND R.CYMonthEnd AND T.FiscalYear = $YEAR$ AND T.CYMonth BETWEEN RGS.CYMonthStart AND RGS.CYMonthEnd
					) R ON RI.RateItemId = R.RateItemId
				GROUP BY R.Name , RC.Description ,RI.RateItemId, RI.Description 
				ORDER BY RI.RateItemId ");


			sql.Replace("$STATE$", stateId.ToString());
			sql.Replace("$YEAR$", cyYear.ToString());

			return sql.ToString();
		}

    //    private string GetMealCount(int cyYear, int regionId)
    //    {

    //        StringBuilder sql = new StringBuilder(@"
				//SELECT R.Name, RC.Description CategoryDescription,
				//	RI.RateItemId, 
				//	RI.Description RateItemDescription, 
				//	SUM(CASE WHEN R.CalendarMonth= 10 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 11 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 12 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 1 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 2 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 3 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 4 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 5 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 6 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 7 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 8 THEN R.Value ELSE NULL END),
				//	SUM(CASE WHEN R.CalendarMonth= 9 THEN R.Value ELSE NULL END)
				//FROM TRateItem RI INNER JOIN TRateCategory RC ON RC.RateCategoryId = RI.RateCategoryId 
				//	LEFT JOIN 
				//	( SELECT DISTINCT R.RateItemId, T.CYMonth, T.CalendarMonth, R.Value, S.Name
				//	FROM TRate R
				//		INNER JOIN TRateGroup RG ON RG.RateGroupId = R.RateGroupId
				//		INNER JOIN TRateGroup_State RGS ON RGS.RateGroupId = RG.RateGroupId
				//			INNER JOIN TState S ON RGS.StateId = S.StateId AND S.RegionId = $Region$
				//		INNER JOIN TCYMonth T ON T.CYMonth BETWEEN R.CYMonthStart AND R.CYMonthEnd AND T.FiscalYear = $YEAR$ AND T.CYMonth BETWEEN RGS.CYMonthStart AND RGS.CYMonthEnd
				//	) R ON RI.RateItemId = R.RateItemId
				//GROUP BY R.Name , RC.Description ,RI.RateItemId, RI.Description 
				//ORDER BY RI.RateItemId ");


    //        sql.Replace("$Region$", regionId.ToString());
    //        sql.Replace("$YEAR$", cyYear.ToString());

    //        return sql.ToString();
    //    }

        private void addDataSource ( SAExcelTemplateDotNet xlw, DataSet ds)
		{
			object[,] empData = new Object[1, 45];
			for ( int i = 0; i < 45; i++)
				empData[0,i] = " ";
				
			if ( ds.Tables[0].Rows.Count < 1 )
				xlw.set_DataSource("",10, empData);
			else
				xlw.set_DataSource("", 65000, ds);
		}

        //for each Page
		private void mergeCells(int pg){

			SAWorksheet sheet = xlApp.Worksheets[pg];
           
			string tmp= "";
			int count = 0;
			
			for ( int i= 3; i<200; i++)
			{
				string testStr= sheet.Cells[i,1].Value.ToString();
				if(testStr.Equals("USDA/FNS Rate Table"))
					break;
				if(testStr.Equals(tmp))
					count = count+1;
				else
				{
					for (int ii=i-1; ii > i-count;ii--)
						sheet.Cells[ii,1].ClearContents();
					if (count >0) sheet.Cells.MergeCells(i-count,1,count,1);

					tmp=testStr;
					count = 1;
				}
			
			}
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			cyYear = cm;
		}

        
		protected override  void GetLocationList()
		{
		;
		}


	}
}
