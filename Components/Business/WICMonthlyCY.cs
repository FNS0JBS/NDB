using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Configuration;

namespace Ndb8.Business {
	/// <summary>
	/// FSP Canned Report: KD2 Summary
    /// Update: Include all years back to 1989 into the report, which include FNS498 and FNS798.
	/// </summary>
    
	public class NdbWICMthlyCY : NdbReport{
		#region Report data member 

		private int elementCount= 11;
		string[] monthName = new string[] {"January","February","March", "April", "May", "June","July", "August", "September", "October","November","December"};

		private int columnNumber;	
		protected string[] elementArray;
		protected string[] timeIdArray;
		private int ReportYear;

		private string selectRegion = @" 
			SELECT LocationId, S.StateId,
				CASE WHEN LocationId LIKE '%990%' THEN (SST.Name+', '+S.ShortName) 
					 WHEN LocationId = '7591701' THEN SST.Name
					 ELSE S.Name END AName,
				CASE WHEN LocationId LIKE '%990%' THEN 1 ELSE 0 END AFlag
				$ElementTimeList$
			FROM TAgency_Program_FormWhen APFW LEFT OUTER JOIN @MeasureTime M ON CAST(APFW.AgencyId AS VARCHAR(20))= CAST(M.LocationId AS VARCHAR(20))
				INNER JOIN TAgency A ON A.AgencyId = APFW.AgencyId
				LEFT OUTER JOIN TSubState SST ON A.AgencyId =SST.SubStateId
				INNER JOIN TState S ON A.StateId = S.StateId
			WHERE APFW.FormId = '798' AND APFW.CYMonthEnd >=$CYMonthEnd$ --AND APFW.AgencyId NOT LIKE '75%' 
				AND S.RegionId = $RegionId$
			GROUP BY LocationId, SST.Name, S.ShortName, S.Name,S.StateId
			ORDER BY AFlag, S.StateId, AName

			SELECT LocationId, '0' As StateId, R.Name As  AName,0 As AFlag
				$ElementTimeList$
			FROM  @MeasureTime M INNER JOIN TRegion R ON CAST(M.LocationId AS VARCHAR(20)) = CAST(R.RegionId AS VARCHAR(20))
			WHERE R.RegionId =$RegionId$
			GROUP BY LocationId, R.Name
		";

		private string selectUS = @" 
			SELECT LocationId, '0' As StateId,'TOTAL' As  AName,0 As AFlag $ElementTimeList$
			FROM  @MeasureTime M  WHERE LocationId = 0 GROUP BY LocationId
		";

		#endregion

		public NdbWICMthlyCY() {
			this.ReportName = "WIC Monthly CY";
		}

		protected void init(){
			this.DataBaseName = NdbConstant.DB_PRELOAD;
            if(ReportYear >= 2010)  //FNS798X2
            {
                //this.ElementList = "48028,48780,48032,48752,48753,48754,48755,48707,48026,48013,48549";
                this.ElementList = "48028, 48132, 48134, 48780, 48032, 48752, 48136, 48138, 48140, 48753, 48754, 48755, 48707, 48026, 48013, 48549";
            }
            else if ((ReportYear >= 1993) && (ReportYear <= 2009))  //FNS498X2 + FNS798X2
            {
                this.ElementList = "48028, 48030, 48032, 48034, 48036, 48038, 48040, 48707, 48026, 48013, 48549";
            }
            else if (ReportYear <= 1992)    //FNS498X2
            {
                this.ElementList = "48028, 48030, 48032, 46079, 46081, 46083, 46085, 48707, 48026, 48013, 48549";
            }

			this.elementArray = this.ElementList.Split(new Char[]{','});
			//GetTimeList();
			GetLocationList();
		}


		public override SAExcelApplication GenerateWorkBook()
        {
            init();

			//xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICMonthlyCY_"+this.columnNumber.ToString()+".xls");

            if (ReportYear < 2010)
            {
                elementCount = 11;
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICMonthlyCY_" + this.columnNumber.ToString() + ".xlsx");
            }
            else if (ReportYear < 2012)
            {
                elementCount = 16;
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICMonthlyCY_M" + this.columnNumber.ToString() + ".xlsx");
            }
            else
            {
                elementCount = 16;
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICMonthlyCY_N" + this.columnNumber.ToString() + ".xlsx");
            }

            process();

			return xlApp;
		}


		protected void process(){

            addReportData();
            addReportConstant();

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenInPlace,0);
		}

		protected void addReportConstant(){

			string FYString = lookup.GetFiscalYear(Convert.ToInt32(this._timeIn)).ToString();
			string CMString = monthName[(Convert.ToInt32(this._timeIn)%100)-1];
			string DateAsOfString = "Data as of " + System.DateTime.Today.Date.ToString("MMMM dd, yyyy");
            xlw.set_DataSource("FY", 1, "FISCAL YEAR " + FYString);
            xlw.set_DataSource("DA", 1, DateAsOfString);
            xlw.set_DataSource("CM", 1, "Cumulative Cost:\n October-" + CMString);
            //xlw.set_DataSource("Note1", 1, "This month's release provides data for October through " + CMString + " of FY " + FYString + ".  They are preliminary and");
            //xlw.set_DataSource("Note2", 1, "are subject to revision.  " + DateAsOfString);
            xlw.set_DataSource("Note1", 1, "This file contains data for October through " + CMString + " of FY " + FYString + ".");
            xlw.set_DataSource("Note2", 1, DateAsOfString);
        }

		protected void addReportData(){
			DataSet AllData= GetAllData();
            
            //catch agency name missed with in AllData dataset tables while FNS498 be used
            if (ReportYear <= 2000)
            {
                for (int i = 0; i < AllData.Tables.Count; i++)
                {
                    if (AllData.Tables[i].Rows.Count > 1)
                        for (int j = 0; j < AllData.Tables[i].Rows.Count; j++)
                        {
                            if (AllData.Tables[i].Rows[j][2].ToString() == "")
                            {
                                AllData.Tables[i].Rows[j][2] = GetAgencyNameById(AllData.Tables[i].Rows[j][0].ToString().Trim());
                            }
                        }
                }
            }

            for(int i= 0; i<15;i++)
            {
				DataSet bindData = new DataSet();
				bindData.Merge(AllData.Tables[i]);
                addDataSource(bindData, i);
			}
		}

        private string GetAgencyNameById(string AgencyId)
        {
            string agencyname = "";

            using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
            {
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = cn;
                    cmd.CommandText = "Select Distinct Shortname From TAgency Where AgencyId = '" + AgencyId + "'";
                    cn.Open();

                    SqlDataReader dr = cmd.ExecuteReader();
                    if (dr.Read())
                        agencyname = dr[0].ToString().Trim();

                    dr.Close();
                }
            }

            return agencyname;
        }

		public void addDataSource ( DataSet ds, int c) {
			
			object[,] empData = new Object[1, 45];
			for ( int i = 0; i < 45; i++)
				empData[0,i] = " ";

            if (ds.Tables[0].Rows.Count < 1)
                xlw.set_DataSource("", 10, empData);
            else
                xlw.set_DataSource("", 65000, ds);
		}


		protected DataSet GetAllData(){
			NdbQuery ndbQuery = new NdbQuery(NdbConstant.DB_PRELOAD, this.ElementList, this.TimeList, this.LocationList);

            StringBuilder sqlData = new StringBuilder();
			for(int i= -8; i<=-2; i++)
				sqlData.Append(selectRegion.Replace("$RegionId$",i.ToString()));
            sqlData.Append(selectUS);
			sqlData.Replace("$CYMonthEnd$", this._timeIn);
			sqlData.Replace("$ElementTimeList$", GetSqlColumnList());
			
            //return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql+sqlData.ToString());

            string ndbQuerySql = "";

            //update formula if selecte report year before 1992
            if (ReportYear <= 1992)
                ndbQuerySql = ndbQuery.Sql.Replace("48756", "46085");
            else
                ndbQuerySql = ndbQuery.Sql;
                    
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuerySql.ToString() + sqlData.ToString());
		}


		protected string GetSqlColumnList(){

			StringBuilder sqlColumn= new StringBuilder();

			for (int j=0; j<this.elementCount-1;j++)
				for(int i= this.columnNumber-1;i>=0;i--)
					sqlColumn.Append(",SUM(CASE WHEN TimeId= "+ this.timeIdArray[i]+" AND ElementId= "+ this.elementArray[j]+" THEN CellValue ELSE null END)");
			sqlColumn.Append(",SUM(CASE WHEN ElementId= "+ this.elementArray[this.elementCount-1]+" THEN CellValue ELSE null END)");
			return sqlColumn.ToString();
		}


		protected override void GetTimeList() {
			int iTimein=lookup.GetNdbCutOffTime(NdbConstant.DB_PRELOAD);
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			ReportYear=Convert.ToInt32(timeIn[0]);
            int iSelectTimeIn=Convert.ToInt32(Convert.ToString(Convert.ToInt32(timeIn[0]))+"09");
			if (iTimein>iSelectTimeIn)
			{
				this._timeIn=iSelectTimeIn.ToString();
			}
			else 
			{
				this._timeIn=iTimein.ToString();
			}
			
			int tmpInt = (Convert.ToInt32(this._timeIn) % 100);
			this.columnNumber = (tmpInt >9)?(tmpInt-9):(tmpInt+3);
			this._timeList = lookup.GetCYMonthList(Convert.ToInt32(this._timeIn),1-this.columnNumber);
			this.timeIdArray= this._timeList.Split(new Char[]{','});
		}

		protected override void GetLocationList() {
			this._locationList = GetAgencyList()+"-8,-7,-6,-5,-4,-3,-2,0";
		}

		protected string GetAgencyList() {

			StringBuilder str = new StringBuilder();

			string sql = "SELECT AgencyId FROM TAgency_Program_FormWhen WHERE FormId = '798' AND CYMonthEnd >=" + this._timeIn;

            //if ReportYear <= 2000 using FNS498 replace FNS798 and make sure appropriate form be used
            if (ReportYear <= 2000)
            {
                selectRegion = selectRegion.Replace("798", "498");
                sql = sql.Replace("798", "498");
            }

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql) ) {
				while (reader.Read()) 
					str.Append(reader.GetString(0).Trim() + ",");
				reader.Close();
			}
			return str.ToString();
		}
	}
}
