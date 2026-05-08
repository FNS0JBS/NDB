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
	/// <summary>
	/// Summary description for FSP17.
	/// </summary>
	public class NdbSNAR123R3: NdbReport 
	{
		protected int cyMonth;
		
		public NdbSNAR123R3()
		{
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR123R3.xlsx");

			string con = NdbConfiguration.ConnectionString;
			DataSet[] dsTable = new DataSet[7];
			for ( int i = -8 ; i <= -2; i++)
			{
				dsTable[i+8] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetSNAR123(cyMonth, i));
				addDataSource(xlw,dsTable[i+8]);  
			}

			putHeader();

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			xlApp.Worksheets[1].PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
			xlApp.Worksheets[2].PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			return xlApp;
		}

	
		private string GetSNAR123(int cyMonth, int regionId) 
		{

			//updated by JB on Feb 20th, 2006 add submissiontypeid as condition

			//=====================temporary solution for WIC123 DC 2 Agency problem=================== AND NOT (AgencyId = '1192901' AND $CM$ > 200309)
	StringBuilder sql = new StringBuilder(@"
			SELECT M.AGENCYID, CASE WHEN (M.AGENCYID LIKE '__99%') THEN 1 ELSE 0 END, 
				CASE WHEN (M.AGENCYID LIKE '__99%') THEN A.Name ELSE S.Name END, 	
				SUM(CASE WHEN ELEMENTID = $E0$ THEN CELLVALUE ELSE NULL END)/$DIV$,
				SUM(CASE WHEN ELEMENTID = $E1$ THEN CELLVALUE ELSE NULL END)/$DIV$, 
				SUM(CASE WHEN ELEMENTID = $E2$ THEN CELLVALUE ELSE NULL END)/$DIV$, 
				SUM(CASE WHEN ELEMENTID = $E3$ THEN CELLVALUE ELSE NULL END)/$DIV$, 
				SUM(CASE WHEN ELEMENTID = $E4$ AND CYMONTH = $CM$ THEN CELLVALUE ELSE NULL END), 
				SUM(CASE WHEN ELEMENTID = $E5$ THEN CELLVALUE ELSE NULL END)/$DIV$, 
				SUM(CASE WHEN ELEMENTID = $E6$ AND CYMONTH = $CM$ THEN CELLVALUE ELSE NULL END)/$DIV$,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E0$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  , 
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E1$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  ,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E2$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  ,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E3$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  ,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E4$ AND CYMONTH = $CM$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  ,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E5$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  ,
			CASE WHEN SUM(CASE WHEN ELEMENTID = $E6$ AND CYMONTH = $CM$ THEN IsEstimate ELSE NULL END) > 0 THEN 'E'  ELSE '' END  

			FROM ( SELECT  S.AgencyId, PFFC.ElementId, DBO.FGetCYMonth(S.ForCYMonth, FC.PointOfTimeId) CYMonth, CellValue, (CASE SubmissionTypeId  WHEN 'ESTIMATE' THEN 1 ELSE 0 END) IsEstimate
				   FROM  (  SELECT S.*
                            FROM ( SELECT AgencyId, ProgramId, ForCYMonth, MAX(OnCYMonth) Max_CYMonth FROM TSubmission798 WHERE ForCYMonth = $CM$ AND StatusId = 'P' GROUP BY AgencyId, ProgramId, ForCYMonth ) S1
								INNER JOIN 
								(SELECT AgencyId, ProgramId, ForCYMonth, MAX(OnCYMonth) Max_CYMonth, MAX(Revision*10 + CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) Max_Revision FROM TSubmission798 WHERE ForCYMonth = $CM$ AND StatusId = 'P' GROUP BY AgencyId, ProgramId, ForCYMonth, OnCYMonth) S2 ON S1.AgencyId = S2.AgencyId AND S1.ProgramId = S2.ProgramId AND S1.Max_CYMonth = S2.Max_CYMonth 
								INNER JOIN  TSubmission798 S ON S2.AgencyId = S.AgencyId AND S2.ProgramId = S.ProgramId AND S2.ForCYMonth = S.ForCYMonth AND S2.Max_CYMonth = S.OnCYMonth AND S2.Max_Revision = (S.Revision*10 + CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end)   --AND NOT (S.AgencyId = '1192901' AND $CM$ > 200309)
				
							UNION ALL

						SELECT * FROM TSubmissionEstimate WHERE FormId = '798' AND ForCYMonth = $CM$ --AND NOT (AgencyId = '1192901' AND $CM$ > 200309)
						) S
						INNER JOIN (	SELECT * FROM TSubmissionData798 
										UNION ALL
	 									SELECT * FROM TSubmissionEstimateData
									) SD  ON S.SubmissionId = SD.SubmissionId
						INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
						INNER JOIN TPROGRAM_FORM_FORMCELL FC ON PFFC.FormCellId = FC.FormCellId
				WHERE PFFC.ElementId IN ($E0$, $E1$, $E2$, $E3$, $E5$, $E6$) 
				) M INNER JOIN TAGENCY A  ON M.AgencyId = A.AgencyId INNER JOIN TSTATE S ON A.STATEID = S.STATEID 
			WHERE (M.CYMONTH BETWEEN $CMSTART$ AND $CM$) AND S.REGIONID = $LOCATION$ 
			GROUP BY M.AGENCYID, A.Name, S.Name 
			ORDER BY M.AgencyId
		");




			string[] elementIds = {"48034","48036", "48038", "48040", "48040", "48026", "48049"};
			for ( int i = 0 ; i<7; i++)
				sql.Replace("$E"+i.ToString()+"$", elementIds[i]);

			int iMonth = cyMonth % 100; 			int divMonth = 12; 			int cyStart = cyMonth;
			
			if (iMonth > 9 ){
				divMonth = (cyMonth % 100)-9;
				cyStart = (cyMonth/100)*100+10;
			}
			else{
				divMonth = (cyMonth % 100) +3;
				cyStart = (cyMonth/100-1)*100+10;
			}

			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$CMSTART$", cyStart.ToString());
			sql.Replace("$LOCATION$", regionId.ToString());
			sql.Replace("$DIV$", divMonth.ToString());

			string temp = sql.ToString();

			return sql.ToString();
		}


		private void putHeader()
		{
			int iMonth = cyMonth % 100;
			string sMonth = (new DateTime(1900,iMonth,1)).ToString("MMMM").ToUpper();
			string sFY = (iMonth >9)?(cyMonth/100+1).ToString():(cyMonth/100).ToString();
			xlw.set_DataSource("sDATE",1,"Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString());
			xlw.set_DataSource("sTIME",1,"Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString());
			xlw.set_DataSource("FORCYMONTH",1,"FOR "+sMonth + " " + (cyMonth/100).ToString());
			xlw.set_DataSource("FY",1,"FISCAL YEAR " + sFY);
		}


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


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			cyMonth = cm;
		}


		protected override  void GetLocationList()
		{
				;
		}


	}
}
