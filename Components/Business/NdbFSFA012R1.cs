using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSFA012R1 : NdbReport 
	{

		string con = NdbConfiguration.ConnectionString;
		
		int yearASint;
		string yearStr;
		string previousYear;
		string previousYearSept;
		string projectStr;
		string locationStr;
		string CYMonthStart,CYMonthEnd;

		SAWorksheet sheet;
		int worksheetCount;

		string FYHeader_1 = "";
		string FYHeader_2 = "";
		string FYHeader_3 = "";
		string elementIds_366a1;
		string elementIds_366a2;
		string elementIds_269fs;
		string elementIds_269fsAcc;
		string ebt366a1; 
		string ebt366a2;


		public NdbFSFA012R1() 
		{
			this.ReportName = "FSFA012R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			DateTime runtime = DateTimeConversion.UTCConversion.ConvertUTCToEST();
			yearStr = this.TimeIn.Split(new Char[]{','})[0];
			yearASint = Convert.ToInt32(yearStr);
			previousYear = Convert.ToString(yearASint-1);
			CYMonthStart = previousYear + "10";	
			CYMonthEnd = yearStr + "09";
			//monthList = CYMonthStart + "," + yearStr + "03," + yearStr + "06," + CYMonthEnd;
			previousYearSept = Convert.ToString(yearASint-1) + "09";

			projectStr = this.ProjectIn.Split(new Char[]{','})[0];
			if (this.LocationList == "X")
				locationStr = "-10";
			else
				locationStr = this.LocationList;

			int locationId = Convert.ToInt32(locationStr);
			
			FYHeader_1 = "COMPARSION OF CURRENT FISCAL YEAR "  + "("+ yearStr +")" + " TO PRIOR FISCAL YEAR " + "(" + previousYear + ")" + " DATA";
			FYHeader_2 = "FNS-366A (" + yearStr + " AND " + previousYear + " )" + " AND SF-269 (" + yearStr + " AND " + previousYear + " )" + " DATA";
			FYHeader_3 = "FISCAL YEAR : " + yearStr; 
            

		
			//sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +	CYMonthEnd + "'";

			if(yearASint>2009 && yearASint<2012)
			{
				elementIds_366a1 = "28001,28009,28017,28025,28033,28041,28049,28057,28065,28073,28081,28089,28097,28105,28113,28121,28129,28137,28145,28153,28161,28169,28177,28185,28193,28201,28209,28217,1,28233" ;
				elementIds_366a2 = "28002,28003,28010,28011,28018,28019,28026,28027,28034,28035,28042,28043,28050,28051,28058,28059,28066,28067,28074,28075,28082,28083,28090,28091,28098,28099,28106,28107,28114,28115,28122,28123,28130,28131,28138,28139,28146,28147,28154,28155,28162,28163,28170,28171,28178,28179,28186,28187,28194,28195,28202,28203,28210,28211,28218,28219,1,2,28234,28235" ;
				elementIds_269fs = "27321,27322,27323,27324,27325,27326,27327,27328,27329,27330,27331,27332,27333,27334,27335,27336,27337,27338,27339,27340,27341,27342,27343,27344,27345,27346,27347,27348,27453,27350,27351,27352";
			 elementIds_269fsAcc = "27551,27552,27553,27554,27555,27556,27557,27558,27559,27560,27631,27632,27633,27634,27635,27636,27637,27638,27639,27640,27806,27807,27808,27809,27810,27811,27812,27813,27870,27814,27843,27844";

				ebt366a1 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28185,24,28201,25,26,27,27351";
				ebt366a2 = "1,51,2,52,3,53,4,54,5,55,6,56,7,57,8,58,9,59,10,60,11,61,12,62,13,63,14,64,15,65,16,66,17,67,18,68,19,69,20,70,21,71,22,72,23,73,28186,28187,24,74,28202,28203,25,75,26,76,27,77,27343,27344";
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1_10.xlsx",false);
			
			}
			
			
			if ( yearASint > 2002 && yearASint!=2010 && yearASint!= 2011)
			{
				elementIds_366a1 = "28001,28009,28017,28025,28033,28041,28049,28057,28065,28073,28081,28089,28097,28105,28113,28121,28129,28137,28145,28153,28161,28169,28177,28185,28193,28201,28209,28217,28233" ;
				elementIds_366a2 = "28002,28003,28010,28011,28018,28019,28026,28027,28034,28035,28042,28043,28050,28051,28058,28059,28066,28067,28074,28075,28082,28083,28090,28091,28098,28099,28106,28107,28114,28115,28122,28123,28130,28131,28138,28139,28146,28147,28154,28155,28162,28163,28170,28171,28178,28179,28186,28187,28194,28195,28202,28203,28210,28211,28218,28219,28234,28235" ;
				elementIds_269fs = "27321,27322,27323,27324,27325,27326,27327,27328,27329,27330,27331,27332,27333,27334,27335,27336,27337,27338,27339,27340,27341,27342,27343,27344,27345,27346,27347,27348,27350,27351,27352";
				elementIds_269fsAcc = "27551,27552,27553,27554,27555,27556,27557,27558,27559,27560,27631,27632,27633,27634,27635,27636,27637,27638,27639,27640,27806,27807,27808,27809,27810,27811,27812,27813,27814,27843,27844";

				ebt366a1 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28185,24,28201,25,26,27";
				ebt366a2 = "1,51,2,52,3,53,4,54,5,55,6,56,7,57,8,58,9,59,10,60,11,61,12,62,13,63,14,64,15,65,16,66,17,67,18,68,19,69,20,70,21,71,22,72,23,73,28186,28187,24,74,28202,28203,25,75,26,76,27,77";
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1.xlsx",false);

				

			}
			else if ( yearASint > 1993 && yearASint < 2003 ) 
			{
				elementIds_366a1 = "28001,28009,28017,28025,28033,28041,28049,28057,28065,28073,28081,28089,28097,28105,28113,28121,28129,28137,28145,28153,28161,28169,28177,28185,28193,28201,28209,28233" ;
				elementIds_366a2 = "28002,28003,28010,28011,28018,28019,28026,28027,28034,28035,28042,28043,28050,28051,28058,28059,28066,28067,28074,28075,28082,28083,28090,28091,28098,28099,28106,28107,28114,28115,28122,28123,28130,28131,28138,28139,28146,28147,28154,28155,28162,28163,28170,28171,28178,28179,28186,28187,28194,28195,28202,28203,28210,28211,28234,28235" ;  
				elementIds_269fs = "27321,27322,27323,27324,27325,27326,27327,27328,27329,27330,27331,27332,27333,27334,27335,27336,27337,27338,27339,27340,27341,27342,27343,27344,27345,27346,27347,27350";
				elementIds_269fsAcc = "27551,27552,27553,27554,27555,27556,27557,27558,27559,27560,27631,27632,27633,27634,27635,27636,27637,27638,27639,27640,27806,27807,27808,27809,27810,27811,27812,27814";
				ebt366a1 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28185,24,28201,25,26";
				ebt366a2 = "1,51,2,52,3,53,4,54,5,55,6,56,7,57,8,58,9,59,10,60,11,61,12,62,13,63,14,64,15,65,16,66,17,67,18,68,19,69,20,70,21,71,22,72,23,73,28186,28187,24,74,28202,28203,25,75,26,76";
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1_94to02.xlsx",false);
			}
			else if (yearASint > 1991 && yearASint < 1994)
			{
				elementIds_366a1 = "28001,28009,28017,28025,28041,28169,28049,28057,28065,28073,28081,28089,28097,28105,28113,28145,28177,28161,28121,28209,28153" ;
				elementIds_366a2 = "28002,28003,28010,28011,28018,28019,28026,28027,28042,28043,28170,28171,28050,28051,28058,28059,28066,28067,28074,28075,28082,28083,28090,28091,28098,28099,28106,28107,28114,28115,28146,28147,28178,28179,28162,28163,28122,28123,28210,28211,28154,28155" ;  
				elementIds_269fs = "27321,27322,27323,27324,27326,27342,27327,27328,27329,27330,27331,27332,27333,27334,27335,27339,27343,27341,27336,27349,27340";
				elementIds_269fsAcc = "27551,27552,27553,27554,27556,27807,27557,27558,27559,27560,27631,27632,27633,27634,27635,27639,27808,27806,27636,27812,27640";
				//No ebt sheet
				//ebt366a1 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28185,24,28201,25,26,27";
				//ebt366a2 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28186,24,28202,25,26,27";
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1_92to93.xlsx",false);

			}				
			else if (yearASint > 1987 && yearASint < 1992) 
			{
				elementIds_366a1 = "28001,28009,28017,28025,28041,28177,28057,28065,28049,28073,28081,28089,28097,28105,28113,28145,28241,28249,28161,28209,28153" ;
				elementIds_366a2 = "28002,28003,28010,28011,28018,28019,28026,28027,28042,28043,28178,28179,28058,28059,28066,28067,28050,28051,28074,28075,28082,28083,28090,28091,28098,28099,28106,28107,28114,28115,28146,28147,28242,28243,28250,28251,28162,28163,28210,28211,28154,28155" ;  
				elementIds_269fs = "27321,27322,27323,27324,27326,27343,27328,27329,27327,27330,27331,27332,27333,27334,27335,27339,27437,27438,27341,27347";
				elementIds_269fsAcc = "27551,27552,27553,27554,27556,27808,27558,27559,27557,27560,27631,27632,27633,27634,27635,27639,27859,27860,27806,27812";
				//ebt366a1 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28185,24,28201,25,26,27";
				//ebt366a2 = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,28186,24,28202,25,26,27";
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1_88to91.xlsx",false);
			}
			
			//xlApp = new SAExcelApplication();
			//xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA012R1.xls",false);

//**********New Stuff Added below

			if (locationId > 0)
			{			//one state and region total 
				AddState(locationStr, projectStr);		//single state

				DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, "select RegionId from tstate where stateid ="+locationStr);
				string regionId = ds.Tables[0].Rows[0]["RegionId"].ToString();
				AddLocation(projectStr, regionId, 0);                   //add this region
			}
			else if (locationId == -10) 
			{
				for (int i=-8; i<0; i++)
				{
					AddRegion(projectStr, i.ToString());	
				}
			}
			else if (locationId < 0) 
			{		//all states in the region and region total
				AddRegion(projectStr, locationStr);	
			}
			
			AddLocation(projectStr, "0", 0);		//US total	
						
		TimeSpan totaltime = DateTimeConversion.UTCConversion.ConvertUTCToEST()-runtime ;
			if ( worksheetCount== 0 ) // Clearing the whole sheet and displaying no data message
			{
				sheet = createOneSheet();
				for ( int rowcount=6; rowcount<223; rowcount++)
				{
					for ( int colcount=1; colcount<11; colcount++)
					{
						sheet.Cells[rowcount,colcount].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgNone);
						sheet.Cells[rowcount,colcount].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
						sheet.Cells[rowcount,colcount].ClearContents();					
					}
				}
			
				sheet.Cells[2,3].Value = FYHeader_1;
				sheet.Cells[3,3].Value = FYHeader_2;
				sheet.Cells[4,4].Value = FYHeader_3;
				sheet.Cells[1,9].Value = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
				sheet.Cells[2,9].Value = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();

				sheet.Cells[6,2].Format.Font.Bold = 1;
				sheet.Cells[6,2].Value = " NO DATA FOR THE CURRENT SELECTION";
				DataSet dslocName = SqlAccess.ExecuteDataset(con, CommandType.Text, GetLocName(locationStr));
				if (dslocName.Tables[0].Rows.Count>0)
				sheet.Cells[2,1].Value = dslocName.Tables[0].Rows[0]["Name"].ToString();
				DataSet dsProgName = SqlAccess.ExecuteDataset(con, CommandType.Text, "Select Description from TProgram where ProgramId = '" + projectStr +"'");
				sheet.Cells[3,1].Value = dsProgName.Tables[0].Rows[0]["Description"].ToString();						
			}
			
//xlApp.Worksheets[1].Cells[5,1].Value = totaltime.Minutes.ToString() +":"+totaltime.Seconds.ToString()+"  "+ xlApp.Worksheets.Count;
			
		return xlApp;
	}

		private void AddState(string locationId, string projectId)
		{
			DataSet dsAgencys  = CheckAgenciesIdforState(locationId);
			DataTable dtAgencys = dsAgencys.Tables[0];
			int agencyCount = dtAgencys.Rows.Count;

			for ( int i = 0; i<dtAgencys.Rows.Count; i++ )
			{
				//Check the ProgramId
				AddLocation(projectId, dtAgencys.Rows[i]["AgencyId"].ToString(), agencyCount);
			}
		}

		private void AddLocation(string projectId, string locationId, int agencyCount){
			int isDemo = 0;
			int isOper = 0;
			DataSet dsProgram = CheckProgramIds( locationId, projectId );
			if ( dsProgram.Tables[0].Rows.Count !=0) {
				for ( int j = 0; j<dsProgram.Tables[0].Rows.Count; j++ ) {	
					string dsProgramId = dsProgram.Tables[0].Rows[j]["ProgramId"].ToString();
					string ProgramDesc = dsProgram.Tables[0].Rows[j]["ProgramDesc"].ToString();
//					if (dsProgramId == "FSP.FSPO1.FS")
					if (dsProgramId == "SNAP-OP")
						AddSheet(locationId,  dsProgramId, elementIds_366a1, elementIds_366a2, agencyCount, ProgramDesc);
					else if ((Convert.ToInt32(locationId)>100)||(projectId!="ALL"))						
						AddSheet(locationId,  dsProgramId, elementIds_366a1, elementIds_366a2, agencyCount, ProgramDesc);
					
//					if (dsProgramId.Substring(7,1) == "O")
					if (dsProgramId.EndsWith("OP"))
						isOper++;
					else 
						isDemo++;
				}					
			}
			if ((projectId == "ALL")&&(Convert.ToInt32(locationId)>100)) {
				if (isOper>0)
					AddSheet(locationId, "Operational Project", elementIds_366a1, elementIds_366a2, agencyCount, "OPERATIONAL PROJECTS TOTAL");
				if (isDemo>0)
					AddSheet(locationId, "Demo Project", elementIds_366a1, elementIds_366a2, agencyCount,"DEMONSTRATION PROJECTS TOTAL");
			}
			else if (Convert.ToInt32(locationId)<100){
				if (isOper>0)
					AddSheet(locationId, "Operational Project", elementIds_366a1, elementIds_366a2, 0,"OPERATIONAL PROJECTS TOTAL");
				if (isDemo>0)
					AddSheet(locationId, "Demo Project", elementIds_366a1, elementIds_366a2, 0,"DEMONSTRATION PROJECTS TOTAL");
				if ((isOper+isDemo)>0)
					AddSheet(locationId, "Grand Total", elementIds_366a1, elementIds_366a2, 0,"GRAND TOTAL");
			}
		}

		private void AddSheet(string locationId, string programId, string elementIds_366a1, string elementIds_366a2, int agencyCount,string progDesc){

			sheet = createOneSheet();
            //sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
            ////sheet.PageSetup.LeftFooter = @"For Note see last page"Source: National Data Bank(NDB),USDA/Food and Nutrition Service";
            //sheet.PageSetup.LeftFooter = "For Note see last page" + "\n" + FOOTER_LEFT;
            //sheet.PageSetup.CenterFooter = FOOTER_CENTER;

			string parentName, locationName, locationShort;
            DataSet dsLocationName;
			if (locationId.Length>3)
				dsLocationName = SqlAccess.ExecuteDataset(con, CommandType.Text, GetParent(locationId));
			else 
				dsLocationName = SqlAccess.ExecuteDataset(con, CommandType.Text, GetLocationName(locationId));
			DataTable dtLocationName = dsLocationName.Tables[0];

			locationShort = (locationId =="0")? "U.S." : dtLocationName.Rows[0]["ShortName"].ToString();
			locationName = (locationId =="0")? "U.S." : dtLocationName.Rows[0]["LocationName"].ToString();
			parentName = (locationId =="0")? "" : dtLocationName.Rows[0]["ParentName"].ToString();
			
			if (agencyCount > 1)//deals one state which has two agencies
			{
//			sheet.Name = locationShort+dtLocationName.Rows[0]["LocationId"].ToString()+"("+programId+")";
				sheet.Name = locationShort + dtLocationName.Rows[0]["LocationId"].ToString() + "(" + ConvertDisplay.SwitchDisplay(programId.ToString(), 0, "ProgramId") + ")";
			}
			else 
			{
//			sheet.Name = locationShort+"("+programId+")";
				sheet.Name = locationShort + "(" + ConvertDisplay.SwitchDisplay(programId.ToString(), 0, "ProgramId") + ")";
			}
			
			sheet.Cells[2,3].Value = FYHeader_1;
			sheet.Cells[3,3].Value = FYHeader_2;
			sheet.Cells[4,4].Value = FYHeader_3;
			sheet.Cells[1,9].Value = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,9].Value = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			
			sheet.Cells[2,1].Value = parentName;
			// displaying 7 digit code for states
			if ( Convert.ToInt32(locationId) > 100 )
			{
				locationName = locationName + " " + locationId.Substring(0,2)+"-" + locationId.Substring(2,3)+"-"+locationId.Substring(5,2); 
			}
			sheet.Cells[3,1].Value = locationName;
			//sheet.Cells[3,1].Value = (agencyCount > 1)?dtLocationName.Rows[0]["AgencyName"].ToString():locationName;
			
			sheet.Cells[4,1].Value = progDesc;

			populate366a(locationId, programId, elementIds_366a1, elementIds_366a2);
//            if (programId != "FSP.EBTO1.EB" )
//			{
			populate269fs(locationId, programId, elementIds_269fs, elementIds_269fsAcc);
//			}

		}

		private void AddRegion(string projectStr, string locationId)
		{
			DataSet ds = GetStates(locationId);
			DataTable dt = ds.Tables[0];
			int rowCount = dt.Rows.Count;
			for (int i=0; i<rowCount; i++)
			{
				AddState(dt.Rows[i]["StateId"].ToString(), projectStr);
			}
			AddLocation(projectStr, locationId, 0);
		}

		private DataSet GetStates(string regionId)
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT S.StateId, S.ShortName StateShort, S.Name StateName, R.RegionId, R.ShortName RegionShort, R.Name RegionName
				FROM TState S 
				INNER JOIN TRegion R ON R.RegionId = S.RegionId 
				WHERE R.RegionId = $REGIONID$");
			sql.Replace("$REGIONID$", regionId);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString());
		}

		private DataSet CheckProgramIds( string pass_locationId, string projectId )
		{
			StringBuilder programIds = new StringBuilder(@"select distinct APFW.ProgramId ProgramId,P.Description ProgramDesc  
									FROM TAgency_Program_FormWhen APFW
									INNER JOIN TProgram P ON APFW.ProgramId=P.ProgramId
									INNER JOIN TAgency A ON APFW.AgencyId=A.AgencyId 
									$LocJoin$
									WHERE APFW.FormId in( '269fs','366a')
									$LocCondition$ $ProjectCondition$
									AND (APFW.cymonthstart <=  $CYMONTHEND$ and APFW.cymonthend >= $CYMONTHSTART$) 							
									Order by  APFW.ProgramId");

			programIds.Replace("$CYMONTHEND$", CYMonthEnd.ToString());
			programIds.Replace("$CYMONTHSTART$", CYMonthStart.ToString());
			if (Convert.ToInt32(pass_locationId)==0)
			{
				programIds.Replace("$LocJoin$", "");
				programIds.Replace("$LocCondition$", "");
			}
			else if (Convert.ToInt32(pass_locationId)<0)
			{
				programIds.Replace("$LocJoin$", "INNER JOIN TState TS ON A.StateId = TS.StateId");
				programIds.Replace("$LocCondition$", "AND TS.RegionId = " + pass_locationId);
			}
			else
			{
				programIds.Replace("$LocJoin$", "");
				programIds.Replace("$LocCondition$", " AND A.AgencyId = '" + pass_locationId+"'");
			}

			if (projectId == "ALL")
				programIds.Replace("$ProjectCondition$", "");
			else 
				programIds.Replace("$ProjectCondition$", " AND P.ProgramId = '"+projectId+"'");

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, programIds.ToString());
		}
		

		//Checking Agenices in one state
		private DataSet CheckAgenciesIdforState ( string pass_State )
		{
			string AID_for_State = "select distinct A.StateId,cast(A.AGENCYID as char) AgencyId " +
									"FROM TAgency_Program_FormWhen APFW,TAgency A " +
									"WHERE APFW.AgencyId=A.AgencyId " +
									"AND A.StateId = '" + pass_State + 
									"' AND APFW.FormId in( '269fs','366a') " +
									"AND (APFW.cymonthstart <=  '$CYMONTHEND$' and APFW.cymonthend >= '$CYMONTHSTART$')	" +							
									"Order by  AGENCYID";
		
			AID_for_State = AID_for_State.Replace("$CYMONTHEND$", CYMonthEnd.ToString());
			AID_for_State = AID_for_State.Replace("$CYMONTHSTART$", CYMonthStart.ToString());

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AID_for_State);
		}	

		private void populate269fs(string pass_agencyid, string pass_progId, string pass_elementids1, string pass_elementidAcc)
		{
			// 
			string sqlfor269fs_CYQtr = GetSql269fs(pass_elementids1, pass_agencyid, yearStr, pass_progId, 0);
			string sqlfor269fs_PYQtr = GetSql269fs(pass_elementids1, pass_agencyid, previousYear, pass_progId, 0);
			string sqlfor269fs_CYear = GetSql269fsAcc(pass_elementidAcc, pass_agencyid, yearStr, pass_progId);
			string sqlfor269fs_PYear = GetSql269fsAcc(pass_elementidAcc, pass_agencyid, previousYear, pass_progId);
			DataSet ds269fs_CYQtr =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor269fs_CYQtr);
			DataSet ds269fs_CYear =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor269fs_CYear);
			DataSet ds269fs_PYQtr =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor269fs_PYQtr);
			DataSet ds269fs_PYear =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor269fs_PYear);
			DataTable dt269fs_CYQtr = ds269fs_CYQtr.Tables[0];
			DataTable dt269fs_CYear = ds269fs_CYear.Tables[0];
			DataTable dt269fs_PYQtr = ds269fs_PYQtr.Tables[0];
			DataTable dt269fs_PYear = ds269fs_PYear.Tables[0];
			int rowno=0;


			if (pass_progId != "FSP.EBTO1.EB")
			{
				for ( int i = 0; i < dt269fs_CYQtr.Rows.Count; i++ )
				{
					if ( i%4==3)
					{
						if((dt269fs_CYQtr.Rows[i]["elementid"].ToString() != "27344") && (dt269fs_CYQtr.Rows[i]["elementid"].ToString() != "27346"))
						{
							sheet.Cells[rowno+8,5].Value = dt269fs_CYQtr.Rows[i][3];
							sheet.Cells[rowno+8,6].Value = dt269fs_PYQtr.Rows[i][3];
							//Cheching for zeros
							if ( Convert.ToInt64(dt269fs_CYQtr.Rows[i][3]) == 0 )
							{						
								sheet.Cells[rowno+8,5].Value = "";
							}
							if ( Convert.ToInt64(dt269fs_PYQtr.Rows[i][3]) == 0 )
							{
								sheet.Cells[rowno+8,6].Value = "";						
							}
						}
						else
						{
							sheet.Cells[rowno+8,5].Value = "";
							sheet.Cells[rowno+8,6].Value = "";
						}
						rowno = rowno +4;
					
					}
					else
					{	
						if((dt269fs_CYQtr.Rows[i]["elementid"].ToString() != "27344") && (dt269fs_CYQtr.Rows[i]["elementid"].ToString() != "27346"))
						{
							sheet.Cells[rowno+8,5].Value = dt269fs_CYQtr.Rows[i][3];
							sheet.Cells[rowno+8,6].Value = dt269fs_PYQtr.Rows[i][3];
							//Checking for zeros
							if ( Convert.ToInt64(dt269fs_CYQtr.Rows[i][3]) == 0 )
							{						
								sheet.Cells[rowno+8,5].Value = "";
							}
							if ( Convert.ToInt64(dt269fs_PYQtr.Rows[i][3]) == 0 )
							{
								sheet.Cells[rowno+8,6].Value = "";						
							}
						}
						else
						{
							sheet.Cells[rowno+8,5].Value = "";
							sheet.Cells[rowno+8,6].Value = "";
						}
						rowno++;
					}
				}
				for ( int i = 0; i < ds269fs_CYear.Tables[0].Rows.Count; i++ )
				{
					if((dt269fs_CYear.Rows[i]["elementid"].ToString() != "27809") && (dt269fs_CYear.Rows[i]["elementid"].ToString() != "27811"))
					{
						sheet.Cells[7*i+12,5].Value = dt269fs_CYear.Rows[i][3];
						sheet.Cells[7*i+12,6].Value = dt269fs_PYear.Rows[i][3];
						//Cheching for zeros
						if ( Convert.ToInt64(dt269fs_CYear.Rows[i][3]) == 0 )
						{						
							sheet.Cells[7*i+12,5].Value = "";
						}
						if ( Convert.ToInt64(dt269fs_PYear.Rows[i][3]) == 0 )
						{
							sheet.Cells[7*i+12,6].Value = "";						
						}
					}
					else
					{
						sheet.Cells[7*i+12,5].Value = "";
						sheet.Cells[7*i+12,6].Value = "";
					}
				}
			}



//			if ((pass_progId != "FSP.FSPO1.FS")&&(yearASint > 1993)){
			if ((yearASint > 1993)){

				if( Convert.ToInt32(dt269fs_CYQtr.Rows[92][3]) == 0 )
				{
					sheet.Cells[169,5].Value = "";
				}
				else
				{
					sheet.Cells[169,5].Value = dt269fs_CYQtr.Rows[92][3];
				}
				if( Convert.ToInt32(dt269fs_CYQtr.Rows[93][3]) == 0 )
				{
					sheet.Cells[170,5].Value = "";
				}
				else
				{
					sheet.Cells[170,5].Value = dt269fs_CYQtr.Rows[93][3];
				}
				if( Convert.ToInt32(dt269fs_CYQtr.Rows[94][3]) == 0 )
				{
					sheet.Cells[171,5].Value = "";
				}
				else
				{
					sheet.Cells[171,5].Value = dt269fs_CYQtr.Rows[94][3];
				}
				if( Convert.ToInt32(dt269fs_CYQtr.Rows[95][3]) == 0 )
				{
					sheet.Cells[172,5].Value = "";
				}
				else
				{
					sheet.Cells[172,5].Value = dt269fs_PYQtr.Rows[95][3];
				}
				//FOR ACCUM ROW
				if( Convert.ToInt32(dt269fs_CYear.Rows[23][3]) == 0 )
				{
					sheet.Cells[173,5].Value = "";
				}
				else
				{
					sheet.Cells[173,5].Value = dt269fs_CYear.Rows[23][3];
				}
//				sheet.Cells[169,5].Value = dt269fs_CYQtr.Rows[92][3];
//				sheet.Cells[170,5].Value = dt269fs_CYQtr.Rows[93][3];
//				sheet.Cells[171,5].Value = dt269fs_CYQtr.Rows[94][3];
//				sheet.Cells[172,5].Value = dt269fs_CYQtr.Rows[95][3];
				//sheet.Cells[173,5].Value = dt269fs_CYear.Rows[23][3];
				
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[92][3]) ==0)
				{
					sheet.Cells[169,6].Value="";
				}
				else
				{
					sheet.Cells[169,6].Value = dt269fs_PYQtr.Rows[92][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[93][3]) ==0)
				{
					sheet.Cells[170,6].Value="";
				}
				else
				{
					sheet.Cells[170,6].Value = dt269fs_PYQtr.Rows[93][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[94][3]) ==0)
				{
					sheet.Cells[171,6].Value="";
				}
				else
				{
					sheet.Cells[171,6].Value = dt269fs_PYQtr.Rows[94][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[95][3]) ==0)
				{
					sheet.Cells[172,6].Value="";
				}
				else
				{
					sheet.Cells[172,6].Value = dt269fs_PYQtr.Rows[95][3];
				}
				if(Convert.ToInt32(dt269fs_PYear.Rows[23][3]) ==0)
				{
					sheet.Cells[173,6].Value="";
				}
				else
				{
					sheet.Cells[173,6].Value = dt269fs_PYear.Rows[23][3];
				}
				
				
//				sheet.Cells[170,6].Value = dt269fs_PYQtr.Rows[93][3];
//				sheet.Cells[171,6].Value = dt269fs_PYQtr.Rows[94][3];
//				sheet.Cells[172,6].Value = dt269fs_PYQtr.Rows[95][3];
//				sheet.Cells[173,6].Value = dt269fs_PYear.Rows[23][3];
				if(Convert.ToInt32(dt269fs_CYQtr.Rows[100][3])==0)
				{
					sheet.Cells[183,5].Value="";
				}
				else
				{
					sheet.Cells[183,5].Value = dt269fs_CYQtr.Rows[100][3];
				}
				if(Convert.ToInt32(dt269fs_CYQtr.Rows[101][3])==0)
				{
					sheet.Cells[184,5].Value="";
				}
				else
				{
					sheet.Cells[184,5].Value = dt269fs_CYQtr.Rows[101][3];
				}
				if(Convert.ToInt32(dt269fs_CYQtr.Rows[102][3])==0)
				{
					sheet.Cells[185,5].Value="";
				}
				else
				{
					sheet.Cells[185,5].Value = dt269fs_CYQtr.Rows[102][3];
				}
				if(Convert.ToInt32(dt269fs_CYQtr.Rows[103][3])==0)
				{
					sheet.Cells[186,5].Value="";
				}
				else
				{
					sheet.Cells[186,5].Value = dt269fs_CYQtr.Rows[103][3];
				}
				if(Convert.ToInt32(dt269fs_CYear.Rows[25][3])==0)
				{
					sheet.Cells[187,5].Value="";
				}
				else
				{
					sheet.Cells[187,5].Value = dt269fs_CYear.Rows[25][3];
				}

				
//				sheet.Cells[184,5].Value = dt269fs_CYQtr.Rows[101][3];
//				sheet.Cells[185,5].Value = dt269fs_CYQtr.Rows[102][3];
//				sheet.Cells[186,5].Value = dt269fs_CYQtr.Rows[103][3];
//				sheet.Cells[187,5].Value = dt269fs_CYear.Rows[25][3];
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[100][3])==0)
				{
					sheet.Cells[183,6].Value ="";
				}
				else
				{
					sheet.Cells[183,6].Value = dt269fs_PYQtr.Rows[100][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[101][3])==0)
				{
					sheet.Cells[184,6].Value ="";
				}
				else
				{
					sheet.Cells[184,6].Value = dt269fs_PYQtr.Rows[101][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[102][3])==0)
				{
					sheet.Cells[185,6].Value ="";
				}
				else
				{
					sheet.Cells[185,6].Value = dt269fs_PYQtr.Rows[102][3];
				}
				if(Convert.ToInt32(dt269fs_PYQtr.Rows[103][3])==0)
				{
					sheet.Cells[186,6].Value = "";
				}
				else
				{
					sheet.Cells[186,6].Value = dt269fs_PYQtr.Rows[103][3];
				}
				if(Convert.ToInt32(dt269fs_PYear.Rows[25][3])==0)
				{
					sheet.Cells[187,6].Value = "";
				}
				else
				{
					sheet.Cells[187,6].Value = dt269fs_PYear.Rows[25][3];
				}

				
				

				
//				sheet.Cells[184,6].Value = dt269fs_PYQtr.Rows[101][3];
//				sheet.Cells[185,6].Value = dt269fs_PYQtr.Rows[102][3];
//				sheet.Cells[186,6].Value = dt269fs_PYQtr.Rows[103][3];
//				sheet.Cells[187,6].Value = dt269fs_PYear.Rows[25][3];
			}
			
		}

		private void populate366a( string locationId, string pass_progId, string pass_elementids1, string pass_elementids2)
		{
			
			int sheetrow3 ;

			//CER 1681
			if ( yearASint > 2009 && yearASint<2012)
			{
			sheetrow3 = 211;
			}


			else if ( yearASint > 2002 && yearASint!=2010 && yearASint!= 2011)	//previously 2002
			{		
				sheetrow3 = 204;
			}
			else if (yearASint > 1993 && yearASint < 2003)
			{
				sheetrow3 = 197;
			}
			else
			{
				sheetrow3 = 0;

			}
			
			string progId;
			if ((  pass_progId == "FSP.EBTO1.EB" ) && (yearASint>1993))
			{
//				progId = "FSP.FSPO1.FS";
				progId = "SNAP-OP";
				pass_elementids1 = ebt366a1;
				pass_elementids2 = ebt366a2;
			}
			else {
				progId = pass_progId;				
			}

			string sqlfor366acol1;
			string sqlfor366acol2;
			string sqlfor366acol3;
			
			sqlfor366acol1 = GetSql366a(pass_elementids1, locationId, yearASint, progId, 1);
			sqlfor366acol2 = GetSql366a(pass_elementids2, locationId, yearASint, progId, 2);
			sqlfor366acol3 = GetSql366a(pass_elementids2, locationId, yearASint-1, progId, 3);
			//dataset should have ??? rows
			DataSet ds366acol1 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol1 );
			DataSet ds366acol2 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol2 );
			DataSet ds366acol3 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol3 );

			if ((pass_progId == "Operational Project") && (yearASint>1993))
			{
//				sqlfor366acol1 = GetSql366a( ebt366a1, locationId, yearASint, "FSP.FSPO1.FS", 1);
//				sqlfor366acol2 = GetSql366a( ebt366a2, locationId, yearASint, "FSP.FSPO1.FS", 2);
//				sqlfor366acol3 = GetSql366a( ebt366a2, locationId, yearASint-1, "FSP.FSPO1.FS", 3);
				sqlfor366acol1 = GetSql366a( ebt366a1, locationId, yearASint, "SNAP-OP", 1);
				sqlfor366acol2 = GetSql366a( ebt366a2, locationId, yearASint, "SNAP-OP", 2);
				sqlfor366acol3 = GetSql366a( ebt366a2, locationId, yearASint-1, "SNAP-OP", 3);
				DataSet ds366aebt1 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol1 );
				DataSet ds366aebt2 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol2 );
				DataSet ds366aebt3 =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor366acol3 );
				for (int x=0; x<ds366aebt1.Tables[0].Rows.Count; x++){
                    ds366acol1.Tables[0].Rows[x]["col1"] = 	Convert.ToInt32(ds366acol1.Tables[0].Rows[x]["col1"]) + Convert.ToInt32(ds366aebt1.Tables[0].Rows[x]["col1"]);															  
					ds366acol2.Tables[0].Rows[x]["col1"] = 	Convert.ToInt32(ds366acol2.Tables[0].Rows[x]["col1"]) + Convert.ToInt32(ds366aebt2.Tables[0].Rows[x]["col1"]);
					ds366acol3.Tables[0].Rows[x]["col1"] = 	Convert.ToInt32(ds366acol3.Tables[0].Rows[x]["col1"]) + Convert.ToInt32(ds366aebt3.Tables[0].Rows[x]["col1"]);
				}
			}
			int row = 0; //for 1st qtr
			int row2 = 0;//for other qtr and acc

			for ( int i = 0; i < ds366acol1.Tables[0].Rows.Count; i++ )
			{

				if ( i%4 == 0 )//take care of first qtr
				{
					//Checking zeros for three columns
					if ( Convert.ToInt32(ds366acol1.Tables[0].Rows[i]["col1"]) != 0 )
					{
						sheet.Cells[8+row,2].Value = ds366acol1.Tables[0].Rows[i]["col1"];
					}
					if ( Convert.ToInt32(ds366acol2.Tables[0].Rows[i]["col1"]) != 0 )
					{
						sheet.Cells[8+row,3].Value = ds366acol2.Tables[0].Rows[i]["col1"];
					}
					if ( Convert.ToInt32(ds366acol3.Tables[0].Rows[i]["col1"]) != 0 )
					{
						sheet.Cells[8+row,4].Value = ds366acol3.Tables[0].Rows[i]["col1"];
					}
					row = row + 7;
				}
				else//take care other qtr and acc
				{//get acc number
					ds366acol1.Tables[0].Rows[i]["col1"] = Convert.ToInt64(ds366acol1.Tables[0].Rows[i]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[i-1]["col1"]);
					ds366acol2.Tables[0].Rows[i]["col1"] = Convert.ToInt64(ds366acol2.Tables[0].Rows[i]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[i-1]["col1"]);
					ds366acol3.Tables[0].Rows[i]["col1"] = Convert.ToInt64(ds366acol3.Tables[0].Rows[i]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[i-1]["col1"]);
					
					//Checking zeros for three columns
					if ( Convert.ToInt64(ds366acol1.Tables[0].Rows[i]["col1"]) != 0)
					{																   
						sheet.Cells[row2+9,2].Value = ds366acol1.Tables[0].Rows[i]["col1"];
					}
					if ( Convert.ToInt64(ds366acol2.Tables[0].Rows[i]["col1"]) != 0)
					{
						sheet.Cells[row2+9,3].Value = ds366acol2.Tables[0].Rows[i]["col1"];
					}
					if ( Convert.ToInt64(ds366acol3.Tables[0].Rows[i]["col1"]) != 0)
					{
						sheet.Cells[row2+9,4].Value = ds366acol3.Tables[0].Rows[i]["col1"];
					}
					if ( i%4 == 3 )					{							
						sheet.Cells[row2+9+1,2].Value = sheet.Cells[row2+9,2].Value;
						sheet.Cells[row2+9+1,3].Value = sheet.Cells[row2+9,3].Value;
						sheet.Cells[row2+9+1,4].Value = sheet.Cells[row2+9,4].Value;
						row2 = row2 + 5;
					}
					else{
						row2++;
					}
				}
			}// closing for loop
		
			if (pass_progId == "FSP.EBTO1.EB" || pass_progId == "Operational Project"){
				if (yearASint > 1993)
				{
					//for (int m = 0;m<5;m++){
					//sheet.Cells[sheetrow3,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[91][3]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[99][3]);
					// 366acol1
					sheet.Cells[sheetrow3,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[92]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[100]["col1"]);
					sheet.Cells[sheetrow3+1,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[93]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[101]["col1"]);
					sheet.Cells[sheetrow3+2,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[94]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[102]["col1"]);
					sheet.Cells[sheetrow3+3,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[103]["col1"]);
					sheet.Cells[sheetrow3+4,2].Value = Convert.ToInt64(ds366acol1.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol1.Tables[0].Rows[103]["col1"]);
					// 366acol2
					sheet.Cells[sheetrow3,3].Value = Convert.ToInt64(ds366acol2.Tables[0].Rows[92]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[100]["col1"]);
					sheet.Cells[sheetrow3+1,3].Value = Convert.ToInt64(ds366acol2.Tables[0].Rows[93]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[101]["col1"]);
					sheet.Cells[sheetrow3+2,3].Value = Convert.ToInt64(ds366acol2.Tables[0].Rows[94]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[102]["col1"]);
					sheet.Cells[sheetrow3+3,3].Value = Convert.ToInt64(ds366acol2.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[103]["col1"]);
					sheet.Cells[sheetrow3+4,3].Value = Convert.ToInt64(ds366acol2.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol2.Tables[0].Rows[103]["col1"]);
					// 366acol3
					sheet.Cells[sheetrow3,4].Value = Convert.ToInt64(ds366acol3.Tables[0].Rows[92]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[100]["col1"]);
					sheet.Cells[sheetrow3+1,4].Value = Convert.ToInt64(ds366acol3.Tables[0].Rows[93]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[101]["col1"]);
					sheet.Cells[sheetrow3+2,4].Value = Convert.ToInt64(ds366acol3.Tables[0].Rows[94]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[102]["col1"]);
					sheet.Cells[sheetrow3+3,4].Value = Convert.ToInt64(ds366acol3.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[103]["col1"]);
					sheet.Cells[sheetrow3+4,4].Value = Convert.ToInt64(ds366acol3.Tables[0].Rows[95]["col1"]) + Convert.ToInt64(ds366acol3.Tables[0].Rows[103]["col1"]);
					
					int col_Number=2;
					//Checking zeros and making it equal blank
					for( int row_Number = 0; row_Number<5; row_Number++)
					{
						if(Convert.ToInt32(sheet.Cells[sheetrow3+row_Number,2].Value) == 0)
						{
							sheet.Cells[sheetrow3+row_Number,2].Value="";
						}
						if(Convert.ToInt32(sheet.Cells[sheetrow3+row_Number,3].Value) == 0)
						{
							sheet.Cells[sheetrow3+row_Number,3].Value="";
						}
						if(Convert.ToInt32(sheet.Cells[sheetrow3+row_Number,4].Value) == 0)
						{
							sheet.Cells[sheetrow3+row_Number,4].Value="";
						}
						col_Number++;

					}		

				}




			}
				


		}// Closing function

        //private void Sheetfooter()
        //{
        //    sheet.PageSetup.LeftFooter = FOOTER_LEFT;
        //    sheet.PageSetup.CenterFooter = FOOTER_CENTER;
        //    sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
        //}

		private SAWorksheet createOneSheet()
		{
			if (worksheetCount > 0)
				xlApp.Worksheets[worksheetCount].Copy();
			worksheetCount++;
			sheet = xlApp.Worksheets[worksheetCount];
			sheet.PageSetup.HeaderMargin = 0.25;
            //sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
            ////sheet.PageSetup.LeftFooter = @"For Note see last page"Source: National Data Bank(NDB),USDA/Food and Nutrition Service";
            //sheet.PageSetup.LeftFooter = "For Note see last page" + "\n" + FOOTER_LEFT;
            //sheet.PageSetup.CenterFooter = FOOTER_CENTER;
            ////int abc = xlApp.Worksheets.Count;

            sheet.ShowGridlines = 0;
            sheet.Cells[2, 1].Value = "";
            sheet.Cells[3, 1].Value = "";
            sheet.Cells[4, 1].Value = "";
            for (int rowClear = 8; rowClear < 223; rowClear++)
            {
                if ((rowClear - 8) % 7 < 5)
                {
                    for (int k = 2; k < 7; k++)
                    {
                        sheet.Cells[rowClear, k].Value = "";
                    }
                }

            }
			//if (worksheetCount > 1)
            sheet.PageSetup.SetPrintTitleRows(1, 5);

			//Sheetfooter();
            if(yearASint>2009 && yearASint<2012)
                sheet.Cells[231,1].Value = "NOTE: CUMULATIVE FNS-366A BUDGET REQUEST DATA FOR FY "+previousYear+" AND " +yearStr+" AND BUDGET APPROVED DATA FOR FY " +previousYear+" AND " +yearStr+ 
                    " AND TOTAL FEDERAL SHARE OF OUTLAYS AND UNLIQUIDATED OBLIGATIONS (LINE K) FROM SF-269(FS) FOR FY "+previousYear+" AND " + yearStr;

            if ( yearASint > 2002 && yearASint!=2010 && yearASint!= 2011)
            {
                //223
                sheet.Cells[224,1].Value = "NOTE: CUMULATIVE FNS-366A BUDGET REQUEST DATA FOR FY "+previousYear+" AND " +yearStr+" AND BUDGET APPROVED DATA FOR FY " +previousYear+" AND " +yearStr+ 
                    " AND TOTAL FEDERAL SHARE OF OUTLAYS AND UNLIQUIDATED OBLIGATIONS (LINE K) FROM SF-269(FS) FOR FY "+previousYear+" AND " + yearStr;
            }
            else if ( yearASint > 1993 && yearASint < 2003 ) 
            {
                sheet.Cells[203,1].Value = "NOTE: CUMULATIVE FNS-366A BUDGET REQUEST DATA FOR FY "+previousYear+" AND " +yearStr+" AND BUDGET APPROVED DATA FOR FY " +previousYear+" AND " +yearStr+ 
                    " AND TOTAL FEDERAL SHARE OF OUTLAYS AND UNLIQUIDATED OBLIGATIONS (LINE K) FROM SF-269(FS) FOR FY "+previousYear+" AND " + yearStr;
            }
            else if (yearASint > 1991 && yearASint < 1994)
            {
                sheet.Cells[154,1].Value =  "NOTE: CUMULATIVE FNS-366A BUDGET REQUEST DATA FOR FY "+previousYear+" AND " +yearStr+" AND BUDGET APPROVED DATA FOR FY " +previousYear+" AND " +yearStr+ 
                    " AND TOTAL FEDERAL SHARE OF OUTLAYS AND UNLIQUIDATED OBLIGATIONS (LINE K) FROM SF-269(FS) FOR FY "+previousYear+" AND " + yearStr;
            }
            else if (yearASint > 1987 && yearASint < 1992) 
            {
                sheet.Cells[154,1].Value =  "NOTE: CUMULATIVE FNS-366A BUDGET REQUEST DATA FOR FY "+previousYear+" AND " +yearStr+" AND BUDGET APPROVED DATA FOR FY " +previousYear+" AND " +yearStr+ 
                    " AND TOTAL FEDERAL SHARE OF OUTLAYS AND UNLIQUIDATED OBLIGATIONS (LINE K) FROM SF-269(FS) FOR FY "+previousYear+" AND " + yearStr;
            }


				
			return sheet;
		}



		protected override void GetTimeList() {
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string reportHeader = timeStr;
			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
		}


		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		private string GetSql366a(string pass_elementids, string pass_locationid, int yearASint, string pass_progId, int colFlag)
		{
			StringBuilder sql366a = new StringBuilder (@"Select id, CYMonth, sum(col1) col1            
				from(             
					Select e.id, e.elementid, case e.CYMonth%100 when 12 then 1 when 3 then 2 when 6 then 3 else 4 end CYMONTH, isnull(SUM(tm.cellvalue), 0) col1             
					from (select * from $DB$.dbo.tmeasure028 Where IsSystemEstimate ='0' AND IsUserEstimate = '0'  $program_location$  ) tm             
					right join (select $OrderId$ id, el.part_string elementid, cm.cymonth cymonth            
						from dbo.Fsplit('$pass_elementids$',',') el            
						cross join (select max(cymonth) cymonth from tcymonth            
							where fiscalyear in ($yearASint$)            
							group by fiscalyear, fiscalquarter) cm             
					) e            
					on e.elementid = tm.elementid and tm.cymonth = e.cymonth             
					group by e.id, e.CYMonth%100, e.elementid 
				) m 
				group by id, CYMonth
				order by id, CYMonth"
			);

			sql366a.Replace("$DB$",SqlAccess.SqlDB_Analysis);



			if(colFlag == 1)
				sql366a.Replace("$OrderId$", " el.id ");
			else
				sql366a.Replace("$OrderId$", " case el.id%2 when 0 then el.id-1 else el.id end ");

			if (pass_progId.Substring(0,3) == "FSP") 
			{
				if (Convert.ToInt32(pass_locationid) == 0)
					sql366a.Replace("$program_location$"," AND programid = '" + pass_progId + "'");
				else if (Convert.ToInt32(pass_locationid) < 0)
					sql366a.Replace("$program_location$"," AND regionid = " + pass_locationid + " and programid = '" + pass_progId + "'");
				else 
					sql366a.Replace("$program_location$"," AND agencyid = '" + pass_locationid + "' and programid = '" + pass_progId + "'");
			}
			else if (pass_progId == "Operational Project")
			{
				if (Convert.ToInt32(pass_locationid) == 0)
//					sql366a.Replace("$program_location$"," AND programid <> 'FSP.FSPO1.FS' and programid not like '_______D____'");
					sql366a.Replace("$program_location$"," AND programid <> 'SNAP-OP' and programid not like '_______D____'");
				else if (Convert.ToInt32(pass_locationid) < 0)
//					sql366a.Replace("$program_location$"," AND regionid = " + pass_locationid + " and programid <> 'FSP.FSPO1.FS' and programid not like '_______D____'");
					sql366a.Replace("$program_location$"," AND regionid = " + pass_locationid + " and programid <> 'SNAP-OP' and programid not like '_______D____'");
				else 
//					sql366a.Replace("$program_location$"," AND agencyid = '" + pass_locationid + "' and programid <> 'FSP.FSPO1.FS' and programid not like '_______D____'");
					sql366a.Replace("$program_location$"," AND agencyid = '" + pass_locationid + "' and programid <> 'SNAP-OP' and programid not like '_______D____'");
			}
			else if (pass_progId == "Demo Project"){
				if (Convert.ToInt32(pass_locationid) == 0)
					sql366a.Replace("$program_location$"," AND programid like '_______D____'");
				else if (Convert.ToInt32(pass_locationid) < 0)
					sql366a.Replace("$program_location$"," AND regionid = " + pass_locationid + " and programid like '_______D____'");
				else 
					sql366a.Replace("$program_location$"," AND agencyid = '" + pass_locationid + "' and programid like '_______D____'");
			}
			else //all program
			{
				if (Convert.ToInt32(pass_locationid) == 0)
					sql366a.Replace("$program_location$","");
				else if (Convert.ToInt32(pass_locationid) < 0)
					sql366a.Replace("$program_location$"," AND regionid = " + pass_locationid);
				else 
					sql366a.Replace("$program_location$"," AND agencyid = '" + pass_locationid + "'");
			}

			sql366a.Replace("$pass_elementids$",pass_elementids);
			sql366a.Replace("$yearASint$",yearASint.ToString());
			
			return sql366a.ToString();
		}

		private string GetSql269fs(string pass_elementids, string pass_locationid, string fiscalYear, string pass_progId, int isYearAcc)
		{
//			sum(case when o.cymonth > $previousYearSept$ then cellvalue else 0 end) col1,
//			sum(case when o.cymonth <= $previousYearSept$ then cellvalue else 0 end) col2 
			StringBuilder sql269fs = new StringBuilder(@"
				select O.orderId, o.elementid, case o.CYMonth%100 when 12 then 1 when 3 then 2 when 6 then 3 else 4 end CYMONTH, isnull(sum(cellvalue),0)  
				from tsubmission269fs sub 
				inner join (Select agencyid, forcymonth, programid, submissiontypeid, max(revision) revision 
						from  tsubmission269fs 
							where StatusId = 'P' 
							AND ForCYMonth in (select max(cymonth) cymonth from tcymonth where $timeCondition$ group by fiscalyear, fiscalquarter) 
							$locationCondition$
						and submissiontypeid = '$Type$' 
							$programCondition$
						group by agencyid, forcymonth, programid, submissiontypeid) ms
				on ms.agencyid = sub.agencyid 
				and ms.forcymonth = sub.forcymonth
				and ms.submissiontypeid = sub.submissiontypeid
				and ms.revision = sub.revision 
				and ms.programid = sub.programid 
				inner join tsubmissiondata269fs d on d.submissionid = sub.submissionid 
				right join (select distinct el.id orderId, PFC.FormCellId, el.part_string elementid, cm.cymonth cymonth 
					from TProgram_Form_FormCell PFC
					inner join TFormCell FC ON FC.FormCellId = PFC.FormCellId
					inner join (select Version from tformversion where $YEAREND$ between CYMonthStart and CYMonthEnd and formid = '269fs') FV on FV.Version = FC.Version
					right join dbo.Fsplit('$pass_elementids$',',') el on PFC.ElementId = el.part_string					
					cross join (select max(cymonth) cymonth from tcymonth 
						where $timeCondition$
						group by fiscalyear, fiscalquarter
					) cm ) O  
				on o.cymonth = ms.forcymonth and d.FormCellId=o.FormCellId
				group by o.cymonth%100,o.elementid, O.orderId
				order by O.orderId, CYMONTH
				");

			sql269fs.Replace("$pass_elementids$",pass_elementids);
			sql269fs.Replace("$YEAREND$",fiscalYear+"09");
			//sql269fs.Replace("$FISCALYEAR$",fiscalYear);
			
			if (isYearAcc == 0)
			{	sql269fs.Replace("$Type$","INITIAL");
				sql269fs.Replace("$timeCondition$"," fiscalyear = "+fiscalYear);
				//sql269fsRows.Replace("$yearStr$",yearStr);
			}
			else
			{
				sql269fs.Replace("$Type$","CLOSE");
				sql269fs.Replace("$timeCondition$"," cymonth ="+fiscalYear+"09");
			}
			
			if (Convert.ToInt32(pass_locationid)>0 )
				sql269fs.Replace("$locationCondition$", " and agencyid = '"+pass_locationid+"'");
			else if (Convert.ToInt32(pass_locationid)==0)
				sql269fs.Replace("$locationCondition$", " ");
			else
				sql269fs.Replace("$locationCondition$", " and agencyid in (select a.agencyid from tagency A inner join tstate S on s.stateid = a.stateid where s.regionid = "+pass_locationid+")");

			if ((pass_progId == "FSP.EBTO1.EB") && (yearASint > 1993))
//				sql269fs.Replace("$programCondition$", " and programid = 'FSP.FSPO1.FS'"); 
				sql269fs.Replace("$programCondition$", " and programid = 'SNAP-OP'"); 
			 
			else if (pass_progId == "Grand Total")
				sql269fs.Replace("$programCondition$", " "); 
			else if (pass_progId == "Operational Project")
//				sql269fs.Replace("$programCondition$", " and (programid like '_______O____' and programid <> 'FSP.FSPO1.FS' and programid <> 'FSP.EBTO1.EB')");
				sql269fs.Replace("$programCondition$", " and (programid like '_______O____' and programid <> 'SNAP-OP' and programid <> 'FSP.EBTO1.EB')");
			else if (pass_progId == "FSP.PCOD1.CA")
				sql269fs.Replace("$programCondition$", " and programid like '_______D____'");
			else 
				sql269fs.Replace("$programCondition$", " and programid = '"+pass_progId+"'");

			return sql269fs.ToString();			
				
		}

		private string GetSql269fsAcc(string pass_elementids, string pass_locationid, string fiscalYear, string pass_progId)
		{
			StringBuilder sql269fs = new StringBuilder(@"
				select o.id orderid, o.part_string elementid, 'Acc' cymonth, isnull(sum(td.cellvalue),0) cellvalue 
				from (select * from s1..tmeasure027 
					where fiscalyear = $FISCALYEAR$ 
					$programCondition$
					$locationCondition$ 
					and IsSystemEstimate = 0
					and elementid in ($pass_elementids$) 
				) td 
				right join dbo.Fsplit('$pass_elementids$',',') o
				on td.elementid=o.part_string
				group by o.id , o.part_string
				order by o.id
				");

			sql269fs.Replace("$pass_elementids$",pass_elementids);
			sql269fs.Replace("$FISCALYEAR$", fiscalYear);


			if (Convert.ToInt32(pass_locationid)>0 )
				sql269fs.Replace("$locationCondition$", " and agencyid = '"+pass_locationid+"'");
			else if (Convert.ToInt32(pass_locationid)==0)
				sql269fs.Replace("$locationCondition$", " ");
			else
				sql269fs.Replace("$locationCondition$", " and agencyid in (select a.agencyid from tagency A inner join tstate S on s.stateid = a.stateid where s.regionid = "+pass_locationid+")");
			
			if ((pass_progId == "FSP.EBTO1.EB") && (yearASint > 1993))
//				sql269fs.Replace("$programCondition$", " and programid = 'FSP.FSPO1.FS'"); 
				sql269fs.Replace("$programCondition$", " and programid = 'SNAP-OP'"); 
			
			else if (pass_progId == "Grand Total")
				sql269fs.Replace("$programCondition$", " "); 
			else if (pass_progId == "Operational Project")
//				sql269fs.Replace("$programCondition$", " and (programid like '_______O____' and programid <> 'FSP.FSPO1.FS' and programid <> 'FSP.EBTO1.EB')");
				sql269fs.Replace("$programCondition$", " and (programid like '_______O____' and programid <> 'FSP.FSPO1.FS' and programid <> 'FSP.EBTO1.EB')");
			else if (pass_progId == "FSP.PCOD1.CA")
				sql269fs.Replace("$programCondition$", " and programid like '_______D____'");
			else 
				sql269fs.Replace("$programCondition$", " and programid = '"+pass_progId+"'");
			
			return sql269fs.ToString();			
				
		}


		private string GetParent(string locationId)
		{
			StringBuilder sql = new StringBuilder(@"select A.AgencyId LocationId, A.Name AgencyName, S.Name LocationName, S.ShortName ShortName, R.RegionId ParentId, R.Name ParentName 
				FROM TAgency A 
				INNER JOIN TState S ON A.StateId = S.StateId
				INNER JOIN TRegion R ON R.RegionId = S.RegionId
				WHERE A.AgencyId = '$LOCATIONID$'");
			sql.Replace("$LOCATIONID$",locationId);
			return sql.ToString();
		}

		private string GetLocationName(string locationId)
		{
			StringBuilder sql = new StringBuilder(@"select R.RegionId LocationId, R.Name LocationName, R.ShortName ShortName, '' ParentId, '' ParentName 
				FROM TRegion R 
				WHERE R.RegionId = $LOCATIONID$");
			sql.Replace("$LOCATIONID$",locationId);
			return sql.ToString();
		}

		
		private string GetLocName(string locationId)
		{
			StringBuilder sql = new StringBuilder(@"select Name FROM TRegion where regionid = $LOCATIONID$
				union select Name FROM TState WHERE StateId = $LOCATIONID$");
			sql.Replace("$LOCATIONID$",locationId);
			return sql.ToString();
		}



	}
}