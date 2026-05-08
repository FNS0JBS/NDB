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

	public class NdbSNCT024R1 : NdbReport 
	{

		ArrayList AgencyArray = new ArrayList();
//		DataView dv;
		
		int statecount;
		int state_count;
		string state_name;
		string locationStr;
		int reportYear;
		string MonthAbbr;
		string form_CellId;
		ArrayList nonITOArray = new ArrayList();
		ArrayList ITOArray = new ArrayList();
		int MonthCount;
		int month_Count;
		string[] tmpStr;
		decimal[] a = new decimal[12];
		decimal[] b = new decimal[12];
		decimal[] col18val = new decimal[12]; 

		
		
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		
		
		string  cymonthJuly;
		
		
		
		string CYMonthStart,CYMonthEnd;

		
		string year;
		
		
		int [] couponTotal = new int[36];
		int [] couponStateTotal = new int[36];
		int [] couponRegionTotal = new int[36];
		double [] coupon_US_Total = new double[36];
		string monthbymonth = ""; 
		
		string formcell_Id;
		string Element_Id;
		SAWorksheet Oct,OctRegion,Nov,NovRegion,Dec,DecRegion,Jan,JanRegion,Feb,FebRegion,Mar,MarRegion;//sheet,
		SAWorksheet Apr,AprRegion,May,MayRegion,Jun,JunRegion,Jul,JulRegion,Aug,AugRegion,Sep,SepRegion;
		SAWorksheet OctUS,NovUS,DecUS,JanUS,FebUS,MarUS,AprUS,MayUS,JunUS,JulUS,AugUS,SepUS;
		int worksheetCount;
		int clearRow;
		int OctSheet,NovSheet,DecSheet,JanSheet,FebSheet,MarSheet,AprSheet,MaySheet,JunSheet,JulSheet,AugSheet,SepSheet;
		int RegionOctSheet,RegionNovSheet,RegionDecSheet,RegionJanSheet,RegionFebSheet,RegionMarSheet,RegionAprSheet;
		int RegionMaySheet,RegionJunSheet,RegionJulSheet,RegionAugSheet,RegionSepSheet;
		int USOctSheet,USNovSheet,USDecSheet,USJanSheet,USFebSheet,USMarSheet,USAprSheet,USMaySheet,USJunSheet;
		int USJulSheet,USAugSheet,USSepSheet;
		

		string FYHeader = "";

		public NdbSNCT024R1() 
		{
			//this.ReportName = "SC12";
			this.ReportName = "SNCT024R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{

			string sqlHeaderLoc, Region;//,State;
			
			MonthCount = 12;			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;		
			
			reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = reportYear.ToString() + "10";
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
				}				


				CYMonthEnd = timeStr;
				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr +" "+ reportYear.ToString();
			}		

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";
			
			for ( int monthGroup = Convert.ToInt32(CYMonthStart); monthGroup <= Convert.ToInt32(CYMonthEnd); monthGroup++)
			{
				monthbymonth = monthbymonth + monthGroup + ",";
				//int len = monthbymonth.Length;
				if ( (monthGroup % 100) ==12 )
				{
					monthGroup = monthGroup + 88;
				}
			}


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT024R1.xlsx",false);

			/*
			 * 
			 */
			locationStr = this.LocationIn.Split(new Char[]{','})[0];

			
			if ( locationStr == "X")
			{	
				Region_Populate("-8");
				RegionTotalSheet("-8","Region");
				Region_Populate("-7");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-7","Region");
				
				Region_Populate("-6");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-6","Region");
				
				Region_Populate("-5");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-5","Region");

				Region_Populate("-4");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-4","Region");
				Region_Populate("-3");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-3","Region");
				Region_Populate("-2");
				RegionOctSheet=0; RegionNovSheet=0;RegionDecSheet=0;RegionJanSheet=0;RegionFebSheet=0;RegionMarSheet=0;
				RegionAprSheet=0;RegionMaySheet=0;RegionJunSheet=0;RegionJulSheet=0;RegionAugSheet=0;RegionSepSheet=0;
				RegionTotalSheet("-2","Region");
				USTotal();

						

			}  //for individual states
			else if ( Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr) < 80 )
			{	
				//SQL for  NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				//first Query
				
				 /*string StateSql = "Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue),t3.FOODGROUPID, " +
								 " agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename, " +
								 " STATEID 	FROM DBO.FGETRECENTSUBMISSION('153',"+ CYMonthStart+ " , " + CYMonthEnd + ") " +
								 " WHERE StateID='" + locationStr + " ') T1 " +
								 " inner join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId 	inner JOIN " +
								 " ( Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupid from TCOMMODITY TC 	inner join TFoodGroup_CommodityCategory FCC " +
								 " ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart +
								 " AND FCC.PROGRAMID='CSFP'	) T3 on T2.LookupId = T3.CommodityCode 	AND RIGHT(T2.FORMCELLID,2) IN ('15','13')  " +
								 " GROUP BY  FORCYMONTH,FORMCELLID,t3.FOODGROUPID,agencyid,agencyname,statename,STATEID "+
								 " ORDER BY STATEID,FORCYMONTH,agencyid,t3.FOODGROUPID ASC";*/

				/*string StateSql = " Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue),t3.FOODGROUPCODE, " +
								" agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename, " +
								" STATEID   FROM DBO.FGETRECENTSUBMISSION('153', " + CYMonthStart + " , " + CYMonthEnd + " )  WHERE StateID=' " + locationStr + " ') T1  "+ 
								" inner join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId    inner JOIN  " +
								" ( Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC   " +
								" inner join (Select FGFC.FoodGroupFactorId,FGFC.CommodityId,FG.ProgramId,FG.FoodGroupcode, " +
								" FGF.CYMonthStart,FGF.CYMonthEnd from TFoodGroupFactor_Commodity FGFC inner join TFoodGroupFactor FGF " +
								" On FGFC.FoodGroupFactorId = FGF.FoodGroupFactorId AND  FGF.CYMonthStart <=  " + CYMonthEnd + " AND " +
								" FGF.CYMonthEnd >=  " + CYMonthStart + " INNER JOIN TFoodGroup FG ON FGF.FoodGroupId = FG.FoodGroupId " +
								" AND FGF.CYMonthStart <=  " + CYMonthEnd + " AND FGF.CYMonthEnd >=  " + CYMonthStart + " ) FCC " +
								" ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= "+ CYMonthEnd + " AND FCC.CYMonthEnd >= "+ CYMonthStart + 
								" AND FCC.PROGRAMID='CSFP'   ) T3 " +
								" on T2.LookupId = T3.CommodityCode    AND RIGHT(T2.FORMCELLID,2) IN ('15','13')  " +
								" GROUP BY  FORCYMONTH,FORMCELLID,t3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID " +
								" ORDER BY STATEID,FORCYMONTH,agencyid,t3.FOODGROUPCODE ASC";*/
				
				string StateSql = "Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue),t3.FOODGROUPCODE, " +
								" agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname, " +
								" statename,  STATEID " +
                                "  FROM (SELECT TS.*, TSD.ROWIDENTIFIER, TSD.LOOKUPID,TSD.FORMCELLID, TSD.CELLVALUE, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID " +
                "        FROM ( (select RI.SUBMISSIONID,RI.FORCYMONTH,  RI.OnCYMonth, RI.AGENCYID,  RI.WEIGHT,   RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION " +
                "                 FROM  (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  " +
                "                         (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION)  " +
                "                else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION," +
               "                 TS.FORCYMONTH,TS.ONCYMonth,  TS.Version  " +
               "        FROM (select SubmissionTypeID, AgencyID, ProgramID, formID, StatusID,ForCYmonth, OnCymonth, SubmissionID, Version, Revision  " +
               "         from TSUBMISSION153 " +
               "           where ForCYMonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and StatusID='P' and programID='CSFP' and formID='153'  " +
               "           )TS,  " +
              "           (SELECT APFW.AgencyId " +
              "			   FROM " +
              "            (Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CSFP'  AND " + CYMonthEnd + "  between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
              "                 INNER JOIN  TAgency  A  " +
             "                  ON APFW.AgencyId = A.AgencyId " +
              "            ) AG WHERE  TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CSFP' and TS.formID='153' And (TS.StatusId = 'P' ) AND TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +
             "         )RI,  " +
             "   (    " +
            " select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM " +
            "  (SELECT   TS.AGENCYID, TS.ForCYMonth, " +
            " 		 (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) " +
            "               else (ONCYMONTH*10 + REVISION) end) weight " +
            " 			FROM TSUBMISSION153 TS,   " +
            "			(SELECT APFW.AgencyId FROM " +
            "			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CSFP' AND " + CYMonthEnd + " between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
            "			INNER JOIN  TAgency  A		" +
            "            ON APFW.AgencyId = A.AgencyId  " +
            "			) AG  " +
            "  WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CSFP'  And TS.StatusId = 'P' and TS.FormID='153' and TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +

            " ) MX GROUP BY ForCYMonth, AGENCYID " +
            " ) MA  " +
            " WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth " +
            " ) TS	" +
            " INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID " +
            " INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID " +
            " INNER JOIN TSubmissionDataRow153 TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID )) temp " + 
                                "   WHERE StateID=' " +  locationStr +" ') T1 " +
								" inner join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId  " +
								" inner JOIN  " +
								"	( Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC  " +
								" inner join " +
								"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
								//"	CC.CYMonthStart,CC.CYMonthEnd "+
								" from TFoodGroupFactor FGF " +
								"	INNER JOIN TFoodGroup FG "+
										"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
								//"	INNER JOIN TCommodityCategory CC "+
								//		"	ON FGF.CommodityId = CC.CommodityId " +
								//	"	AND CC.ProgramId = 'CSFP' " +
					//AND FGF.CYMonthStart <= " + CYMonthEnd + " AND FGF.CYMonthEnd >=  " + CYMonthStart +
								"	) FCC " +
								" ON TC.CommodityId = FCC.CommodityId  " +
								// " AND FCC.CYMonthStart <=  " + CYMonthEnd + " AND FCC.CYMonthEnd >=  " +CYMonthStart +
								" AND FCC.PROGRAMID='CSFP'   ) T3 on T2.LookupId = T3.CommodityCode AND RIGHT(T2.FORMCELLID,2) IN ('15','13') " +
								" GROUP BY  FORCYMONTH,FORMCELLID,t3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID " +
								" ORDER BY STATEID,FORCYMONTH,agencyid,t3.FOODGROUPCODE ASC";
				 
				DataSet dsStateSql = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateSql);
				DataView dvStateSql = dsStateSql.Tables[0].DefaultView;
				//Second Query
				/* string ValueOf = "DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10), PerUnitCost DECIMAL(9,5), "+
								" CYMonthStart INT, CYMonthEnd INT ) "+
								" INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), "+
								" CP.CYMonthStart, CP.CYMonthEnd FROM TFoodGroup_CommodityCategory FCC INNER JOIN TCommodity C " +
								" ON FCC.CommodityId = C.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd + " AND FCC.CYMonthEnd >=  " + CYMonthStart +
								" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP 	ON C.CommodityId = CP.CommodityId " +
								" AND CP.CYMonthStart <=" + CYMonthEnd + " AND CP.CYMonthEnd >= " +CYMonthStart +
                    			" Select TCY.AgencyId,TF.StateId,TCY.AgencyId,TCY.CYMonth FORCYMONTH,TF.ElementId, " +
								" sum(Value),CG.FoodGroupId,TF.Name FROM ( " +
								" SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId,  " +
								" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M " +
								" INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode "+
								" AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
								" AND M.IsSystemEstimate = 0 INNER JOIN TAgency A " +
								" ON M.AgencyId = A.AgencyId WHERE M.AgencyId " +
								" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
								" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
								" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
								" INNER JOIN TState S ON A.StateId = S.StateId	AND S.StateId = '" +locationStr +"' " +
								" ) AND M.CYMonth BETWEEN " + CYMonthStart + " and " +  CYMonthEnd + " AND M.ElementId IN (8021, 8029) " +
								" )TF 	inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupid 	from TCOMMODITY TC " +
								" inner join TFoodGroup_CommodityCategory FCC ON TC.CommodityId = FCC.CommodityId 	AND FCC.CYMonthStart <= " +CYMonthEnd +
								" AND FCC.CYMonthEnd >= " +CYMonthStart + " AND FCC.PROGRAMID='CSFP') CG ON TF.LookUpId = CG.CommodityCode" +
								" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId " + 
								" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
								" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
								" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
								" INNER JOIN TState S ON A.StateId = S.StateId	AND S.StateId = '" +locationStr +"' " +
								" ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY ON " +
								" TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId " +
								" GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPID ORDER BY FORCYMONTH";//StateId";*/
				
				//Commented on 23 june to FIX CER 1370 BY STEVE
				/*
				string ValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10), PerUnitCost DECIMAL(9,5), " + 
								" CYMonthStart INT, CYMonthEnd INT )  INSERT INTO @TPerUnitCost " +
								" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  CP.CYMonthStart, " +
								" CP.CYMonthEnd FROM ( " +
								" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
								//" CC.CYMonthStart,CC.CYMonthEnd "+
								" from TFoodGroupFactor FGF " +
									" INNER JOIN TFoodGroup FG "+
											" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
								//	" INNER JOIN TCommodityCategory CC "+
								//			" ON FGF.CommodityId = CC.CommodityId " +
								//		" AND CC.ProgramId = 'CSFP'  " +
					//AND FGF.CYMonthStart <= "+ CYMonthEnd + " AND FGF.CYMonthEnd >= " + CYMonthStart +
								" ) FCC " +
								" INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
								//" AND FCC.CYMonthStart <=  " + CYMonthEnd + " AND " +
								//" FCC.CYMonthEnd >=  " + CYMonthStart + 
								" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP   ON C.CommodityId = CP.CommodityId  " +
								" AND CP.CYMonthStart <= " +  CYMonthEnd + " AND CP.CYMonthEnd >= " + CYMonthStart +
								" Select TCY.AgencyId,TF.StateId,TCY.AgencyId,TCY.CYMonth FORCYMONTH,TF.ElementId,  sum(Value), " +
								" CG.FoodGroupCode,TF.Name FROM (  SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId,  " +
								" M.LookupId,   (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M  " +
								" INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode  AND M.CYMonth "+
								" BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd  AND M.IsSystemEstimate = 0 INNER JOIN TAgency A " +
								" ON M.AgencyId = A.AgencyId WHERE M.AgencyId  IN (SELECT APFW.AgencyId FROM " +
								" TAgency_Program_FormWhen APFW   INNER JOIN TAgency A    ON APFW.AgencyId = A.AgencyId AND " +
								" APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + " AND " +
								" APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId   AND S.StateId = ' " +locationStr + "'  )  " +
								" AND M.CYMonth BETWEEN  " + CYMonthStart + "  and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)  )TF  " +
								" inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode    from TCOMMODITY TC " +
								" inner join  " +
								" ( " +
									" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
									//" CC.CYMonthStart,CC.CYMonthEnd "+
									" from TFoodGroupFactor FGF " +
									" INNER JOIN TFoodGroup FG "+
									" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
								//	" INNER JOIN TCommodityCategory CC "+
								//	" ON FGF.CommodityId = CC.CommodityId " +
								//	" AND CC.ProgramId = 'CSFP' " +
					//AND FGF.CYMonthStart <= "+ CYMonthEnd + " AND FGF.CYMonthEnd >= " + CYMonthStart +
								" ) FCC ON TC.CommodityId = FCC.CommodityId " +
								//AND FCC.CYMonthStart <=  " + CYMonthEnd + " AND FCC.CYMonthEnd >=  " + CYMonthStart + 
								" AND FCC.PROGRAMID='CSFP') CG  " +
								" ON TF.LookUpId = CG.CommodityCode RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
								" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
								" AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart + " INNER JOIN TState S " +
								" ON A.StateId = S.StateId   AND S.StateId = ' " + locationStr + "'  ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY  " +
								" ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE " +
								"ORDER BY FORCYMONTH ";
								*/
				//New query added on 23 june to FIX CER 1370 BY STEVE
				string ValueOf=" DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select TCY.AgencyId,TF.StateId,TCY.AgencyId,TCY.CYMonth FORCYMONTH,TF.ElementId,  sum(Value), " +
					" CG.FOODGroupcode,TF.Name  " +
					" FROM  " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.StateId ='" +locationStr + "'  " +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.StateId = '" +locationStr + "'  " +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE  " +
					"			ORDER BY FORCYMONTH";   
								
				
				DataSet dsValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ValueOf);
				DataView dvValueOf = dsValueOf.Tables[0].DefaultView;
				//Third Query
				/*string EBF_ValueOf=" DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
								   	" CYMonthEnd int ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
									" CP.CYMonthStart, CP.CYMonthEnd FROM TFoodGroup_CommodityCategory FCC INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
									" AND FCC.CYMonthStart <= " +CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart + " AND FCC.ProgramId = 'CSFP' " +
									" AND FCC.EntitlementCategoryCode IN ('E','B','F') INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId " +
									" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= "+ CYMonthStart +
									" ORDER BY C.CommodityId, CP.CYMonthStart, CP.CYMonthEnd" + 
									" Select cc.EntitlementCategoryCode ,TF.Name,TF.AgencyId,TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue" +
									" FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
									" PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
									" AND M.IsSystemEstimate = 0 " +
									" INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
									" INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd +
	 								" AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId AND S.StateId = '"+ locationStr +"' ) AND M.CYMonth BETWEEN " +
									 CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)) TF INNER JOIN (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupid,FCC.EntitlementCategoryCode, " +
									" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd	from TCOMMODITY TC inner join TFoodGroup_CommodityCategory FCC ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd +
									" AND FCC.CYMonthEnd >= " +CYMonthStart + "	AND FCC.PROGRAMID='CSFP') cc ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B') AND cc.ProgramId = 'CSFP' " +
									" AND cc.CYMonthStart <=" + CYMonthEnd + " AND cc.CYMonthEnd >= " + CYMonthStart + " GROUP BY AgencyId,Name,CYMonth,ElementId,cc.EntitlementCategoryCode ORDER BY CYMonth,cc.EntitlementCategoryCode";*/

				//Commented on 23 june to FIX CER 1370 BY STEVE		
							
				/*
				string EBF_ValueOf = " DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
									" CYMonthEnd int ) INSERT INTO @TPerUnitCost " +
									" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  CP.CYMonthStart, CP.CYMonthEnd FROM " +
									" ( " +
										" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
										" CC.CYMonthStart,CC.CYMonthEnd "+
										" from TFoodGroupFactor FGF " +
										" INNER JOIN TFoodGroup FG "+
										" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
										" INNER JOIN TCommodityCategory CC "+
										" ON FGF.CommodityId = CC.CommodityId " +
										" AND CC.ProgramId = 'CSFP'  " +
										" AND CC.CYMonthStart <= "+ CYMonthEnd + " AND CC.CYMonthEnd >= " + CYMonthStart +
										" AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
									" AND FCC.CYMonthStart <=  " + CYMonthEnd + " AND FCC.CYMonthEnd >=  " + CYMonthStart +
									" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP   ON C.CommodityId = CP.CommodityId  " +
									" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= " + CYMonthStart + 
									" Select cc.EntitlementCategoryCode ,TF.Name,TF.AgencyId,TF.CYMonth FORCYMONTH,TF.ElementId, " +
									" sum(Value) cellvalue FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
									" (M.CellValue*PUC.PerUnitCost) AS Value,   PUC.PerUnitCost FROM S1..TMeasure08 M INNER " +
									" JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart " +
									" AND PUC.CYMonthEnd  AND M.IsSystemEstimate = 0  INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId " +
									" WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW  INNER JOIN  " +
									" TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND " +
									" APFW.CYMonthStart <=  " + CYMonthEnd + " AND APFW.CYMonthEnd >=  " + CYMonthStart + " INNER JOIN TState S " +
									" ON A.StateId = S.StateId AND S.StateId = ' " +locationStr + " ' ) AND M.CYMonth BETWEEN " + CYMonthStart + "  and  " + CYMonthEnd +
									" AND M.ElementId IN (8021, 8029)) TF INNER JOIN " +
									" (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode,FCC.EntitlementCategoryCode, " +
									" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd   from TCOMMODITY TC inner join " +
									" ( " +
									" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
									" CC.CYMonthStart,CC.CYMonthEnd ,CC.EntitlementCategoryCode "+
									" from TFoodGroupFactor FGF " +
									" INNER JOIN TFoodGroup FG "+
									" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
									" INNER JOIN TCommodityCategory CC "+
									" ON FGF.CommodityId = CC.CommodityId " +
									" AND CC.ProgramId = 'CSFP' " +
									" AND CC.CYMonthStart <= "+ CYMonthEnd + " AND CC.CYMonthEnd >= " + CYMonthStart +
									" AND CC.EntitlementCategoryCode IN ('E','B','F') )FCC " +
									" ON TC.CommodityId = FCC.CommodityId " +
									" AND FCC.CYMonthStart <= " +CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart +
									" AND FCC.PROGRAMID='CSFP') cc " +
									" ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B')  " +
									" AND cc.ProgramId = 'CSFP'  AND cc.CYMonthStart <= " +CYMonthEnd + " AND cc.CYMonthEnd >=  " +CYMonthStart + 
									" GROUP BY AgencyId,Name,CYMonth,ElementId,cc.EntitlementCategoryCode " +
									" ORDER BY CYMonth,cc.EntitlementCategoryCode";
									*/

				//New query added on 23 june to FIX CER 1370 BY STEVE
				string EBF_ValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select cc.EntitlementCategoryCode ,TF.Name,TF.AgencyId,TF.CYMonth FORCYMONTH, " +
					" TF.ElementId, sum(Value) cellvalue " +
					" FROM " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.StateId ='" +locationStr + "'  " +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.StateId = '" +locationStr + "'  " +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			inner join TCommodityCategory CC  " +  
					"	on CG.CommodityId = CC.CommodityId and TF.CYMonth BETWEEN CC.CYMonthStart and CC.CYMonthend  " +
					"	AND CC.EntitlementCategoryCode IN ('E','F','B') AND CC.ProgramId = 'CSFP'  " +
					"	GROUP BY  TF.AgencyId,TF.Name,TF.CYMonth,TF.ElementId,cc.EntitlementCategoryCode  " +
					"	ORDER BY TF.CYMonth,TF.agencyid,cc.EntitlementCategoryCode";   


				DataSet dsEBF_ValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, EBF_ValueOf);
				DataView dvEBF_ValueOf = dsEBF_ValueOf.Tables[0].DefaultView;


				DataSet dsgetAgencies = GetAgencyIdforStateOnly (locationStr);
				statecount= 0 ;
				for ( int a=0; a<dsgetAgencies.Tables[0].Rows.Count; a++)
				{
					OctSheet = 0;NovSheet = 0;DecSheet = 0;JanSheet = 0;FebSheet =0;MarSheet =0;
					AprSheet =0;MaySheet =0;JunSheet =0;JulSheet =0;AugSheet =0;SepSheet =0;
					if(dsgetAgencies.Tables[0].Rows.Count >1)
					{
						statecount++;
						state_name = dsgetAgencies.Tables[0].Rows[a][4].ToString() + "_" +statecount;
					}
					else{state_name = dsgetAgencies.Tables[0].Rows[a][4].ToString();}
					// FUNCTION TO Populate NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
					BindStateData(dvStateSql,dsgetAgencies.Tables[0].Rows[a][1].ToString() ,state_name, "Units");
				
					// FUNCTION TO Populate VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
					BindStateData(dvValueOf,dsgetAgencies.Tables[0].Rows[a][1].ToString() ,state_name, "Valueof");
				
					// FUNCTION TO Populate E/B/F VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
					BindStateData(dvEBF_ValueOf,dsgetAgencies.Tables[0].Rows[a][1].ToString() ,state_name, "EBFValueof");
				}				
				RegionTotalSheet(locationStr,"state");
				USTotal();

				

							
			}
				//for states included inside DOD
			else if ( Convert.ToInt32(locationStr) > 79 && Convert.ToInt32(locationStr) <100 )
			{
				
				

			}				
			else if (Convert.ToInt32(locationStr) < 0) 
			{

				sqlLocation = "RegionId = " + locationStr;
			
				sqlHeaderLoc = "SELECT Name FROM TRegion WHERE RegionId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				//State ="";

				//DOD Region
				if ( Convert.ToInt32(locationStr)==-1)
				{
					
				}
				
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					Region_Populate(locationStr);									
					RegionTotalSheet("-2","Region");
					USTotal();

				}//End Of Western Region

				//Mountain Plains
				if(Convert.ToInt32(locationStr)==-3)
				{
					Region_Populate(locationStr);
					RegionTotalSheet("-3","Region");
					USTotal();
				

				}//End Of Mountain Plains Region			
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{
					Region_Populate(locationStr);
					RegionTotalSheet("-4","Region");
					USTotal();
									
					
				}//End of Southwest Region.

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{					
				Region_Populate(locationStr);
				RegionTotalSheet("-5","Region");
				USTotal();

				}//End of Midwest Region


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{	
					Region_Populate(locationStr);
					RegionTotalSheet("-6","Region");
					USTotal();
					
				}//End Of SouthEast Region



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{
					Region_Populate(locationStr);
					RegionTotalSheet("-7","Region");
					USTotal();
					
							
				}// End of MidAtlantic Region

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					Region_Populate(locationStr);
					RegionTotalSheet(locationStr,"Region");
					USTotal();
					
					
				}//End of Northeast Region
				//END OF "IF" LOOP
			}//END OF "ELSE IF" LOOP
			
				// US Only
			else
			{
				USTotal();			
				
			}
				
			//SetFooter();
			//			sheet.PageSetup.HeaderMargin = 0.25;
			//			sheet.PageSetup.LeftHeader = @"&""Arial""&L&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			//			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			//			sheet.PageSetup.CenterFooter= FOOTER_CENTER;
			//SoftArtisans.ExcelWriter.SACells cells = xlApp.Worksheets[tabIndex].Cells;
			//cells[3,1].Value = getElementDescription(this.ElementList.ToUpper());
			//formatDecimalElements();
			return xlApp;
		}
		private void Region_Populate(string locationStr)
		{
			string RegionSql = "Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue),t3.FOODGROUPCODE, " +
				" agencyname,statename from 	(SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename, " +
				" STATEID " +
                                      "  FROM (SELECT TS.*, TSD.ROWIDENTIFIER, TSD.LOOKUPID,TSD.FORMCELLID, TSD.CELLVALUE, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID " +
                "        FROM ( (select RI.SUBMISSIONID,RI.FORCYMONTH,  RI.OnCYMonth, RI.AGENCYID,  RI.WEIGHT,   RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION " +
                "                 FROM  (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  " +
                "                         (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION)  " +
                "                else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION," +
               "                 TS.FORCYMONTH,TS.ONCYMonth,  TS.Version  " +
               "        FROM (select SubmissionTypeID, AgencyID, ProgramID, formID, StatusID,ForCYmonth, OnCymonth, SubmissionID, Version, Revision  " +
               "         from TSUBMISSION153 " +
               "           where ForCYMonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and StatusID='P' and programID='CSFP' and formID='153'  " +
               "           )TS,  " +
              "           (SELECT APFW.AgencyId " +
              "			   FROM " +
              "            (Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CSFP'  AND " + CYMonthEnd + "  between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
              "                 INNER JOIN  TAgency  A  " +
             "                  ON APFW.AgencyId = A.AgencyId " +
              "            ) AG WHERE  TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CSFP' and TS.formID='153' And (TS.StatusId = 'P' ) AND TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +
             "         )RI,  " +
             "   (    " +
            " select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM " +
            "  (SELECT   TS.AGENCYID, TS.ForCYMonth, " +
            " 		 (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) " +
            "               else (ONCYMONTH*10 + REVISION) end) weight " +
            " 			FROM TSUBMISSION153 TS,   " +
            "			(SELECT APFW.AgencyId FROM " +
            "			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CSFP' AND " + CYMonthEnd + " between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
            "			INNER JOIN  TAgency  A		" +
            "            ON APFW.AgencyId = A.AgencyId  " +
            "			) AG  " +
            "  WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CSFP'  And TS.StatusId = 'P' and TS.FormID='153' and TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +

            " ) MX GROUP BY ForCYMonth, AGENCYID " +
            " ) MA  " +
            " WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth " +
            " ) TS	" +
            " INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID " +
            " INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID " +
            " INNER JOIN TSubmissionDataRow153 TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID )) temp " + 
				" WHERE RegionID='" + locationStr + "') T1 inner join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId  " +
				" inner JOIN ( Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC inner join " +
				"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
				" from TFoodGroupFactor FGF " +
				"	INNER JOIN TFoodGroup FG "+
				"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
				"	) FCC " +
				" ON TC.CommodityId = FCC.CommodityId " +
				" AND FCC.PROGRAMID='CSFP' ) T3 on T2.LookupId = T3.CommodityCode AND RIGHT(T2.FORMCELLID,2) IN ('15','13') " +
				" GROUP BY  FORCYMONTH,FORMCELLID,t3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID " +
				" ORDER BY STATEID,FORCYMONTH,agencyid,t3.FOODGROUPCODE ASC";

			DataSet dsRegionSql = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionSql);
			DataView dvRegionSql = dsRegionSql.Tables[0].DefaultView;

			//commented on June 21		
			/*
			string RegionValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),  " +
				" CYMonthStart INT, CYMonthEnd INT ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
				" CP.CYMonthStart, CP.CYMonthEnd FROM " +
				" ( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode  " +
				" from TFoodGroupFactor FGF     INNER JOIN TFoodGroup FG  " +
				" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
				"   ) FCC " + 
				" INNER JOIN TCommodity C  " +
				" ON FCC.CommodityId = C.CommodityId " +
				//" AND FCC.CYMonthStart <= " +CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart +
				" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId AND CP.CYMonthStart <= " + CYMonthEnd +
				" AND CP.CYMonthEnd >= " +CYMonthStart + " Select TCY.AgencyId,TF.StateId,TCY.AgencyId,TCY.CYMonth FORCYMONTH,TF.ElementId, " +
				" sum(Value),CG.FOODGroupcode,TF.Name FROM ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId,  " +
				" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode  " +
				" AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0 INNER JOIN TAgency A ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN " +
				" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
				" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " +CYMonthEnd + " AND APFW.CYMonthEnd >= " + CYMonthStart +
				" INNER JOIN TState S ON A.StateId = S.StateId	AND S.RegionId ='" +locationStr + "' " +
				"  ) AND M.CYMonth BETWEEN " + CYMonthStart + " and " + CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
				" )TF inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC inner join " +
				" ( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					//" CC.CYMonthStart,CC.CYMonthEnd  " +
					" from TFoodGroupFactor FGF     INNER JOIN TFoodGroup FG  " +
					" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
					//" INNER JOIN TCommodityCategory CC     ON FGF.CommodityId = CC.CommodityId  " +
				//	" AND CC.ProgramId = 'CSFP' AND FGF.CYMonthStart <=  " + CYMonthEnd + " AND FGF.CYMonthEnd >=  " + CYMonthStart + 
				"    ) FCC " + 
				" ON TC.CommodityId = FCC.CommodityId " +
				//" AND FCC.CYMonthStart <= " +CYMonthEnd + "	AND FCC.CYMonthEnd >= " + CYMonthStart + 
				" AND FCC.PROGRAMID='CSFP') CG " +	
				" ON TF.LookUpId = CG.CommodityCode " +
				" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId " + 
				" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
				" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
				" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
				" INNER JOIN TState S ON A.StateId = S.StateId	AND S.RegionId = '" +locationStr +"' " +
				" ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY ON " +
				" TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId " +
				" GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE ORDER BY FORCYMONTH";
				*/
				//GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE
			
			//New query added on 23 june to FIX CER 1370 BY STEVE
			string RegionValueOf=" DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
								 " CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
								" INSERT INTO @TPerUnitCost  " +
								 " SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
								 " CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
								" FROM   " +
								 " (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
								 " fgf.cymonthend    from tfoodgroup fg   " +
									 " inner join tfoodgroupfactor fgf   " +
								 " on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
								 " and programid = 'CSFP' " +
								 " ) A   " +
								 "	inner join TCommodity C " +   
								 "	on C.CommodityId = A.CommodityId   " +
								 "	inner join TCommodityPrice CP     " +
								 "	on C.CommodityId = CP.CommodityId  " +
								 "	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
								 " Select TCY.AgencyId,TF.StateId,TCY.AgencyId,TCY.CYMonth FORCYMONTH,TF.ElementId,  sum(Value), " +
								 " CG.FOODGroupcode,TF.Name  " +
								" FROM  " +
								" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
								" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
								" FROM S1..TMeasure008 M  " +
									"	INNER JOIN @TPerUnitCost PUC " +
									"	ON M.LookupId = PUC.CommodityCode  " +
										"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
										" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
										 " WHERE M.AgencyId " +
								 " IN  " +
								" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
									 "	INNER JOIN TAgency A  " +
									 "	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
									 "	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
									 "	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId ='" +locationStr + "'  " +
								" ) " +
								 " AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
								" )TF " +
								" inner join " +
								" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
								" FROM    " +
								" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
								" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
								" from tfoodgroup fg     " +
									" inner join tfoodgroupfactor fgf     " +
										 " on fg.foodgroupid = fgf.foodgroupid " +
									" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
								" ) A " +
									" inner join TCommodity C   " +
										" on C.CommodityId = A.CommodityId  " +
								" ) CG  ON TF.LookUpId = CG.CommodityCode " +
							" RIGHT JOIN  " +
							 "	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
							 "	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
							 "			INNER JOIN TAgency A   " +
							 "			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
							 "			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
							 "			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = '" +locationStr + "'  " +
								 " ) " +
							"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
							"	) TCY " +
							"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
							"			GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE  " +
							"			ORDER BY FORCYMONTH";   
			DataSet dsRegionValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionValueOf);
			DataView dvRegionValueOf = dsRegionValueOf.Tables[0].DefaultView;

			
			//commented on June 21
			/*
			string RegionEBF_ValueOf=" DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
				" CYMonthEnd int ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
				" CP.CYMonthStart, CP.CYMonthEnd FROM " +
				" ( " +
										" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
										" CC.CYMonthStart,CC.CYMonthEnd "+
										" from TFoodGroupFactor FGF " +
										" INNER JOIN TFoodGroup FG "+
										" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
										" INNER JOIN TCommodityCategory CC "+
										" ON FGF.CommodityId = CC.CommodityId " +
										" AND CC.ProgramId = 'CSFP' AND CC.CYMonthStart <= "+ CYMonthEnd + " AND CC.CYMonthEnd >= " + CYMonthStart +
										" AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
				" INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
				" AND FCC.CYMonthStart <= " +CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart + " AND FCC.ProgramId = 'CSFP' " +
				" INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId " +
				" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= "+ CYMonthStart +
				 
				" Select cc.EntitlementCategoryCode ,TF.Name,TF.AgencyId,TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue" +
				" FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
				" PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
				" AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
				" INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd +
				" AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId AND S.RegionId = '"+ locationStr +"' ) AND M.CYMonth BETWEEN " +
				CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)) TF INNER JOIN (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode,FCC.EntitlementCategoryCode, " +
				" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd	from TCOMMODITY TC inner join " +
				" ( " +
				" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
				" CC.CYMonthStart,CC.CYMonthEnd,CC.EntitlementCategoryCode "+
				" from TFoodGroupFactor FGF " +
				" INNER JOIN TFoodGroup FG "+
				" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
				" INNER JOIN TCommodityCategory CC "+
				" ON FGF.CommodityId = CC.CommodityId " +
				" AND CC.ProgramId = 'CSFP' AND CC.CYMonthStart <= "+ CYMonthEnd + " AND CC.CYMonthEnd >= " + CYMonthStart +
				" AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
				" ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd +
				" AND FCC.CYMonthEnd >= " +CYMonthStart + "	AND FCC.PROGRAMID='CSFP') cc ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B') AND cc.ProgramId = 'CSFP' " +
				" AND cc.CYMonthStart <=" + CYMonthEnd + " AND cc.CYMonthEnd >= " + CYMonthStart + " GROUP BY AgencyId,Name,CYMonth,ElementId,cc.EntitlementCategoryCode " +
				" ORDER BY CYMonth,agencyid,cc.EntitlementCategoryCode"; */

			//New query added on 23 june to FIX CER 1370 BY STEVE
			string RegionEBF_ValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
				" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
				" INSERT INTO @TPerUnitCost  " +
				" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
				" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
				" FROM   " +
				" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
				" fgf.cymonthend    from tfoodgroup fg   " +
				" inner join tfoodgroupfactor fgf   " +
				" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
				" and programid = 'CSFP' " +
				" ) A   " +
				"	inner join TCommodity C " +   
				"	on C.CommodityId = A.CommodityId   " +
				"	inner join TCommodityPrice CP     " +
				"	on C.CommodityId = CP.CommodityId  " +
				"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
				" Select cc.EntitlementCategoryCode ,TF.Name,TF.AgencyId,TF.CYMonth FORCYMONTH, " +
				" TF.ElementId, sum(Value) cellvalue " +
				" FROM " +
				" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
				" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
				" FROM S1..TMeasure008 M  " +
				"	INNER JOIN @TPerUnitCost PUC " +
				"	ON M.LookupId = PUC.CommodityCode  " +
				"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
				" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
				" WHERE M.AgencyId " +
				" IN  " +
				" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
				"	INNER JOIN TAgency A  " +
				"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
				"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
				"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId ='" +locationStr + "'  " +
				" ) " +
				" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
				" )TF " +
				" inner join " +
				" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
				" FROM    " +
				" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
				" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
				" from tfoodgroup fg     " +
				" inner join tfoodgroupfactor fgf     " +
				" on fg.foodgroupid = fgf.foodgroupid " +
				" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
				" ) A " +
				" inner join TCommodity C   " +
				" on C.CommodityId = A.CommodityId  " +
				" ) CG  ON TF.LookUpId = CG.CommodityCode " +
				" RIGHT JOIN  " +
				"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
				"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
				"			INNER JOIN TAgency A   " +
				"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
				"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
				"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = '" +locationStr + "'  " +
				" ) " +
				"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
				"	) TCY " +
				"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
				"			inner join TCommodityCategory CC  " +  
				"	on CG.CommodityId = CC.CommodityId and TF.CYMonth BETWEEN CC.CYMonthStart and CC.CYMonthend  " +
				"	AND CC.EntitlementCategoryCode IN ('E','F','B') AND CC.ProgramId = 'CSFP'  " +
				"	GROUP BY  TF.AgencyId,TF.Name,TF.CYMonth,TF.ElementId,cc.EntitlementCategoryCode  " +
				"	ORDER BY TF.CYMonth,TF.agencyid,cc.EntitlementCategoryCode";   

			DataSet dsRegionEBF_ValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionEBF_ValueOf);
			DataView dvRegionEBF_ValueOf = dsRegionEBF_ValueOf.Tables[0].DefaultView;
			
			string statesInRegion = "Select StateId from TState Where Regionid='"+locationStr+"'";	
			DataSet dsstatesInRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statesInRegion);
			for( int l=0;l<dsstatesInRegion.Tables[0].Rows.Count;l++)
			{				
				//string StatesInRegion = "Select StateId from TState where RegionId=" + locationStr;
				string AgenciesInRegion = " SELECT APFW.AgencyId,A.State  FROM TAgency_Program_FormWhen APFW " +
					" INNER JOIN TAgency A  ON APFW.AgencyId = A.AgencyId " +
					" AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' " +
					" AND APFW.CYMonthStart <= " + CYMonthEnd + " AND APFW.CYMonthEnd >= " + CYMonthStart +
					" INNER JOIN TState S ON A.StateId = S.StateId  AND S.StateId = '" + dsstatesInRegion.Tables[0].Rows[l][0]+ "'";
				DataSet dsAgenciesInRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AgenciesInRegion);
				state_count= 0 ;
				for ( int m=0; m<dsAgenciesInRegion.Tables[0].Rows.Count; m++)
				{
					
					OctSheet = 0;NovSheet = 0;DecSheet = 0;JanSheet = 0;FebSheet =0;MarSheet =0;
					AprSheet =0;MaySheet =0;JunSheet =0;JulSheet =0;AugSheet =0;SepSheet =0;
					if(dsAgenciesInRegion.Tables[0].Rows.Count >1)
					{
						state_count++;
						state_name = dsAgenciesInRegion.Tables[0].Rows[m][1].ToString() + "_" +state_count;
					}
					else{state_name = dsAgenciesInRegion.Tables[0].Rows[m][1].ToString();}
					BindStateData(dvRegionSql,dsAgenciesInRegion.Tables[0].Rows[m][0].ToString(),state_name,"Units");//dsAgenciesInRegion.Tables[0].Rows[r][1].ToString()
					BindStateData(dvRegionValueOf,dsAgenciesInRegion.Tables[0].Rows[m][0].ToString(),state_name,"Valueof");
					BindStateData(dvRegionEBF_ValueOf,dsAgenciesInRegion.Tables[0].Rows[m][0].ToString(),state_name,"EBFValueof");
						
				}
			}
			RegionTotalSheet(locationStr,"Region");
			USTotal();
					
		}
		private void RegionTotalSheet (string locationStr,string locId)
		{
			
			//FUNCTION TO Populate Region Total-- NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
			if( locId == "state")
			{
				string RId = "Select TR.Name,TR.Shortname from TState TS " +
					" join TRegion TR on TS.RegionId = TR.RegionId " +
					" where StateId='" +locationStr + "'";
				DataSet dsRId = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RId);			
				

				string RegionNumberOfUnits = "Select FORCYMONTH,FORCYMONTH,FORCYMONTH,FORMCELLID,sum(cellvalue),FOODGROUPCODE,FOODGROUPCODE,FOODGROUPCODE  " +
					" from ( Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue) cellvalue,T3.FOODGROUPCODE ,  " +
					" agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename,STATEID  "+
					"  FROM (SELECT TS.*, TSD.ROWIDENTIFIER, TSD.LOOKUPID,TSD.FORMCELLID, TSD.CELLVALUE, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID " +
                "        FROM ( (select RI.SUBMISSIONID,RI.FORCYMONTH,  RI.OnCYMonth, RI.AGENCYID,  RI.WEIGHT,   RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION " + 
	            "                 FROM  (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  " + 
			    "                         (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION)  " +                    
                "                else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION," +
			   "                 TS.FORCYMONTH,TS.ONCYMonth,  TS.Version  " + 
               "        FROM (select SubmissionTypeID, AgencyID, ProgramID, formID, StatusID,ForCYmonth, OnCymonth, SubmissionID, Version, Revision  " + 
               "         from TSUBMISSION153 " + 
               "           where ForCYMonth BETWEEN " + CYMonthStart+ " AND " + CYMonthEnd + " and StatusID='P' and programID='CSFP' and formID='153'  " +            
               "           )TS,  " + 
			  "           (SELECT APFW.AgencyId " + 
              "			   FROM " + 
			  "            (Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CSFP'  AND " + CYMonthEnd + "  between CYMonthStart AND CYMonthEnd and formID='153') APFW " + 
			  "                 INNER JOIN  TAgency  A  " + 
			 "                  ON APFW.AgencyId = A.AgencyId " + 
			  "            ) AG WHERE  TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CSFP' and TS.formID='153' And (TS.StatusId = 'P' ) AND TS.FORCYMONTH BETWEEN " +CYMonthStart + " AND " + CYMonthEnd +" and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " +CYMonthEnd +  
		     "         )RI,  "  + 
		     "   (    " +
			" select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM " + 
			"  (SELECT   TS.AGENCYID, TS.ForCYMonth, " + 
			" 		 (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) " +                            
            "               else (ONCYMONTH*10 + REVISION) end) weight " + 
			" 			FROM TSUBMISSION153 TS,   " + 
			"			(SELECT APFW.AgencyId FROM " + 
			"			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CSFP' AND " + CYMonthEnd+ " between CYMonthStart AND CYMonthEnd and formID='153') APFW " + 
			"			INNER JOIN  TAgency  A		" +       
			"            ON APFW.AgencyId = A.AgencyId  " + 					
			"			) AG  " + 
			"  WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CSFP'  And TS.StatusId = 'P' and TS.FormID='153' and TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd  + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " +CYMonthEnd + 			
						
			" ) MX GROUP BY ForCYMonth, AGENCYID " + 
			" ) MA  " + 
			" WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth " + 
            " ) TS	" +
            " INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID " + 
            " INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID " + 
            " INNER JOIN TSubmissionDataRow153 TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID )) temp " + 
             "	WHERE RegionID=(Select RegionId from TState where StateId=' " + locationStr + "')) T1  " +
					" join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode " +
					" from TCOMMODITY TC inner join " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					//"	CC.CYMonthStart,CC.CYMonthEnd "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					//"	INNER JOIN TCommodityCategory CC "+
					//"	ON FGF.CommodityId = CC.CommodityId " +
					//"	AND CC.ProgramId = 'CSFP' " +
					//AND FGF.CYMonthStart <= " + CYMonthEnd + " AND FGF.CYMonthEnd >=  " + CYMonthStart +
					"	) FCC " +
					" ON TC.CommodityId = FCC.CommodityId  " +
					//" AND FCC.CYMonthStart <= " + CYMonthEnd +
					//" AND FCC.CYMonthEnd >= " +CYMonthStart + 
					" AND FCC.PROGRAMID='CSFP' ) T3 on T2.LookupId = T3.CommodityCode AND RIGHT(T2.FORMCELLID,2) IN ('15','13') " +
					" GROUP BY  FORCYMONTH,FORMCELLID,T3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID ) tf group by FORCYMONTH,FORMCELLID,tf.FOODGROUPCODE  " +
					" ORDER BY tf.FOODGROUPCODE,tf.FORCYMONTH,FORMCELLID";

				DataSet dsRegionNumberOfUnits = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionNumberOfUnits);
				DataView dvRegionNumberOfUnits = dsRegionNumberOfUnits.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRegionNumberOfUnits,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"Units");

				
				//Commented on 23 June 2006
				/*
				string RegionValueOf = "DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),  CYMonthStart INT, " +
					" CYMonthEnd INT ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
					" CP.CYMonthStart, CP.CYMonthEnd FROM  ( " +
					" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					//" CC.CYMonthStart,CC.CYMonthEnd "+
					" from TFoodGroupFactor FGF " +
					" INNER JOIN TFoodGroup FG "+
					" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
				//	" INNER JOIN TCommodityCategory CC "+
				//	" ON FGF.CommodityId = CC.CommodityId " +
				//	" AND CC.ProgramId = 'CSFP'  " +
					//AND FGF.CYMonthStart <= "+ CYMonthEnd + " AND FGF.CYMonthEnd >= " + CYMonthStart +
					" ) FCC " +
					" INNER JOIN TCommodity C " +
					" ON FCC.CommodityId = C.CommodityId AND " +
					//FCC.CYMonthStart <= " + CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart + " AND " +
					"  FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId AND CP.CYMonthStart <= " +CYMonthEnd +
					" AND CP.CYMonthEnd >= " +CYMonthStart +" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
					" TF.ElementId, sum(Value),CG.FOODGroupCode FROM ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId,  " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode " +
					" AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId " +
					" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
					" AND S.RegionId = ( Select RegionId from TState where stateid='" +locationStr +"')) AND M.CYMonth BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd + " AND M.ElementId IN (8021, 8029) " +
					" )TF inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC " +
					" inner join " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					//"	CC.CYMonthStart,CC.CYMonthEnd "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					//"	INNER JOIN TCommodityCategory CC "+
					//"	ON FGF.CommodityId = CC.CommodityId " +
					//"	AND CC.ProgramId = 'CSFP' " +
					//AND FGF.CYMonthStart <= " + CYMonthEnd + " AND FGF.CYMonthEnd >=  " + CYMonthStart +
					"	) FCC " +
					" ON TC.CommodityId = FCC.CommodityId AND  " +
					//FCC.CYMonthStart <= " +CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart + " AND
					" FCC.PROGRAMID='CSFP') CG " +	
					" ON TF.LookUpId = CG.CommodityCode " + 
					" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId " + 
					" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
					" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
					" INNER JOIN TState S ON A.StateId = S.StateId	AND S.RegionId = ( Select RegionId from TState where stateid='" +locationStr +"') " +
					" ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY ON " +
					" TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId " +
					" GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE ORDER BY FORCYMONTH";
					*/
				//Group by TCY.AgencyId,StateId,Name,

				//New query added on 23 june to FIX CER 1370 BY STEVE
				//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				string RegionValueOf=" DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
					" TF.ElementId, sum(Value),CG.FOODGroupcode " +
					" FROM  " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = (Select RegionId from TState where stateid='" +locationStr +"')" +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId =  ( Select RegionId from TState where stateid='" +locationStr +"') "  +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE " +
                    "			ORDER BY  TCY.CYMonth ";   


				DataSet dsRegionValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionValueOf);
				DataView dvRegionValueOf = dsRegionValueOf.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRegionValueOf,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"Valueof");
				
				//Commented on 23 June 2006
				/*
				string RTotalEBF_ValueOf=" DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
					" CYMonthEnd int ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
					" CP.CYMonthStart, CP.CYMonthEnd FROM  " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
					"	CC.CYMonthStart,CC.CYMonthEnd "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	INNER JOIN TCommodityCategory CC "+
					"	ON FGF.CommodityId = CC.CommodityId " +
					"	AND CC.ProgramId = 'CSFP' " +
					" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
					"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
					" INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
					" AND FCC.CYMonthStart <= " +CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart + 
					" AND FCC.ProgramId = 'CSFP' " +
					" INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId " +
					" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= "+ CYMonthStart +
					" ORDER BY C.CommodityId, CP.CYMonthStart, CP.CYMonthEnd" + 
					" Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode,TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue" +
					" FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
					" PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
					" AND M.IsSystemEstimate = 0  INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
					" INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd +
					" AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId AND S.RegionId =(Select RegionId from TState where StateId = '"+ locationStr +"') ) AND M.CYMonth BETWEEN " +
					CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)) TF INNER JOIN (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode,FCC.EntitlementCategoryCode, " +
					" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd	from TCOMMODITY TC inner join  " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
					"	CC.CYMonthStart,CC.CYMonthEnd,CC.EntitlementCategoryCode "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	INNER JOIN TCommodityCategory CC "+
					"	ON FGF.CommodityId = CC.CommodityId " +
					"	AND CC.ProgramId = 'CSFP' " +
					" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
					"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
					" ON TC.CommodityId = FCC.CommodityId " +
					" AND FCC.CYMonthStart <= " + CYMonthEnd + " AND FCC.CYMonthEnd >= " +CYMonthStart + 
					" AND FCC.PROGRAMID='CSFP') cc ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B') AND cc.ProgramId = 'CSFP' " +
					" AND cc.CYMonthStart <=" + CYMonthEnd + " AND cc.CYMonthEnd >= " + CYMonthStart + " GROUP BY CYMonth,ElementId,cc.EntitlementCategoryCode " +
					" ORDER BY CYMonth,cc.EntitlementCategoryCode"; */
				//New query added on 23 june to FIX CER 1370 BY STEVE
				string RTotalEBF_ValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode, " +
					" TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue " +
					" FROM " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId =(Select RegionId from TState where StateId = '"+ locationStr +"')" +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = (Select RegionId from TState where StateId = '"+ locationStr +"')" +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			inner join TCommodityCategory CC  " +  
					"	on CG.CommodityId = CC.CommodityId and TF.CYMonth BETWEEN CC.CYMonthStart and CC.CYMonthend  " +
					"	AND CC.EntitlementCategoryCode IN ('E','F','B') AND CC.ProgramId = 'CSFP'  " +
					"	GROUP BY TF.CYMonth,TF.ElementId,cc.EntitlementCategoryCode " +
					" ORDER BY TF.CYMonth,cc.EntitlementCategoryCode"; 

				DataSet dsRTotalEBF_ValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RTotalEBF_ValueOf);
				DataView dvRTotalEBF_ValueOf = dsRTotalEBF_ValueOf.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- EBF VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRTotalEBF_ValueOf,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"EBFValueof");
			}
			else
			{
				string RId = "Select TR.Name,TR.Shortname from TRegion TR where RegionId='"+locationStr+"'";
				DataSet dsRId = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RId);
				string RegionNumberOfUnits = "Select FORCYMONTH,FORCYMONTH,FORCYMONTH,FORMCELLID,sum(cellvalue),FOODGROUPCODE,FOODGROUPCODE,FOODGROUPCODE  " +
					" from ( Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue) cellvalue,T3.FOODGROUPCODE ,  " +
					" agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename,STATEID  "+
                        "  FROM (SELECT TS.*, TSD.ROWIDENTIFIER, TSD.LOOKUPID,TSD.FORMCELLID, TSD.CELLVALUE, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID " +
                "        FROM ( (select RI.SUBMISSIONID,RI.FORCYMONTH,  RI.OnCYMonth, RI.AGENCYID,  RI.WEIGHT,   RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION " +
                "                 FROM  (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  " +
                "                         (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION)  " +
                "                else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION," +
               "                 TS.FORCYMONTH,TS.ONCYMonth,  TS.Version  " +
               "        FROM (select SubmissionTypeID, AgencyID, ProgramID, formID, StatusID,ForCYmonth, OnCymonth, SubmissionID, Version, Revision  " +
               "         from TSUBMISSION153 " +
               "           where ForCYMonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and StatusID='P' and programID='CSFP' and formID='153'  " +
               "           )TS,  " +
              "           (SELECT APFW.AgencyId " +
              "			   FROM " +
              "            (Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CSFP'  AND " + CYMonthEnd + "  between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
              "                 INNER JOIN  TAgency  A  " +
             "                  ON APFW.AgencyId = A.AgencyId " +
              "            ) AG WHERE  TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CSFP' and TS.formID='153' And (TS.StatusId = 'P' ) AND TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +
             "         )RI,  " +
             "   (    " +
            " select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM " +
            "  (SELECT   TS.AGENCYID, TS.ForCYMonth, " +
            " 		 (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) " +
            "               else (ONCYMONTH*10 + REVISION) end) weight " +
            " 			FROM TSUBMISSION153 TS,   " +
            "			(SELECT APFW.AgencyId FROM " +
            "			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CSFP' AND " + CYMonthEnd + " between CYMonthStart AND CYMonthEnd and formID='153') APFW " +
            "			INNER JOIN  TAgency  A		" +
            "            ON APFW.AgencyId = A.AgencyId  " +
            "			) AG  " +
            "  WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CSFP'  And TS.StatusId = 'P' and TS.FormID='153' and TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd +

            " ) MX GROUP BY ForCYMonth, AGENCYID " +
            " ) MA  " +
            " WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth " +
            " ) TS	" +
            " INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID " +
            " INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID " +
            " INNER JOIN TSubmissionDataRow153 TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID )) temp " + 
                    "	WHERE RegionID='"+locationStr + "') T1  " +
					" join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode " +
					" from TCOMMODITY TC inner join " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	) FCC " +
					" ON TC.CommodityId = FCC.CommodityId " +
					" AND FCC.PROGRAMID='CSFP' ) T3 on T2.LookupId = T3.CommodityCode AND RIGHT(T2.FORMCELLID,2) IN ('15','13') " +
					" GROUP BY  FORCYMONTH,FORMCELLID,T3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID ) tf group by FORCYMONTH,FORMCELLID,tf.FOODGROUPCODE  " +
					" ORDER BY tf.FOODGROUPCODE,tf.FORCYMONTH,FORMCELLID";

				DataSet dsRegionNumberOfUnits = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionNumberOfUnits);
				DataView dvRegionNumberOfUnits = dsRegionNumberOfUnits.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRegionNumberOfUnits,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"Units");
				
				//Commented on 22nd June 2006
				/*
				//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				string RegionValueOf = "DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),  CYMonthStart INT, " +
					" CYMonthEnd INT ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
					" CP.CYMonthStart, CP.CYMonthEnd FROM " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	) FCC " +
					" INNER JOIN TCommodity C " +
					" ON FCC.CommodityId = C.CommodityId  " +
					//" AND FCC.CYMonthStart <= " + CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart +
					" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId AND CP.CYMonthStart <= " +CYMonthEnd +
					" AND CP.CYMonthEnd >= " +CYMonthStart +" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
					" TF.ElementId, sum(Value),CG.FOODGroupcode FROM ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId,  " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode " +
					" AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId " +
					" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
					" AND S.RegionId ='" +locationStr +"') AND M.CYMonth BETWEEN " + CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029) " +
					" )TF inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC	inner join " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	) FCC " +
					" ON TC.CommodityId = FCC.CommodityId " +
					//" AND FCC.CYMonthStart <= " +CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart +
					" AND FCC.PROGRAMID='CSFP') CG " +	
					" ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId " + 
					" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
					" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
					" INNER JOIN TState S ON A.StateId = S.StateId	AND S.RegionId = '" +locationStr +"' " +
					" ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY ON " +
					" TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId " +
					" GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE ORDER BY FORCYMONTH";
					//GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE
					*/

				//New query added on 23 june to FIX CER 1370 BY STEVE
				//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				string RegionValueOf=" DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
					" TF.ElementId, sum(Value),CG.FOODGroupcode " +
					" FROM  " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId ='" +locationStr + "'  " +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = '" +locationStr + "'  " +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE " +
					"			ORDER BY TCY.CYMONTH";   





				DataSet dsRegionValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionValueOf);
				DataView dvRegionValueOf = dsRegionValueOf.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRegionValueOf,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"Valueof");


				//Commented on 22 June 2006
				/*
				string RTotalEBF_ValueOf=" DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
					" CYMonthEnd int ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
					" CP.CYMonthStart, CP.CYMonthEnd FROM  " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
					"	CC.CYMonthStart,CC.CYMonthEnd "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	INNER JOIN TCommodityCategory CC "+
					"	ON FGF.CommodityId = CC.CommodityId " +
					"	AND CC.ProgramId = 'CSFP' " +
					" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
					"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " + 
					" INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
					" AND FCC.CYMonthStart <= " +CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart + " AND FCC.ProgramId = 'CSFP' " +
					" INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId " +
					" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= "+ CYMonthStart +
					" ORDER BY C.CommodityId, CP.CYMonthStart, CP.CYMonthEnd" + 
					" Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode,TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue" +
					" FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
					" PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
					" AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
					" INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd +
					" AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId AND S.RegionId = '"+ locationStr +"' ) AND M.CYMonth BETWEEN " +
					CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)) TF INNER JOIN (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode,FCC.EntitlementCategoryCode, " +
					" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd	from TCOMMODITY TC inner join " +
					"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
					"	CC.CYMonthStart,CC.CYMonthEnd,CC.EntitlementCategoryCode "+
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
					"	INNER JOIN TCommodityCategory CC "+
					"	ON FGF.CommodityId = CC.CommodityId " +
					"	AND CC.ProgramId = 'CSFP' " +
					" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
					"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " + 
					" ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd +
					" AND FCC.CYMonthEnd >= " +CYMonthStart + "	AND FCC.PROGRAMID='CSFP') cc ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B') AND cc.ProgramId = 'CSFP' " +
					" AND cc.CYMonthStart <=" + CYMonthEnd + " AND cc.CYMonthEnd >= " + CYMonthStart + " GROUP BY CYMonth,ElementId,cc.EntitlementCategoryCode " +
					" ORDER BY CYMonth,cc.EntitlementCategoryCode";
					*/
				//New query added on 23 june to FIX CER 1370 BY STEVE
				string RTotalEBF_ValueOf = " DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),   " +
					" CYMonthStart INT, CYMonthEnd INT,CommodityId int )  " +
					" INSERT INTO @TPerUnitCost  " +
					" SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),  " +
					" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
					" FROM   " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,fgf.commodityid, fgf.cymonthstart, " +
					" fgf.cymonthend    from tfoodgroup fg   " +
					" inner join tfoodgroupfactor fgf   " +
					" on fg.foodgroupid = fgf.foodgroupid and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
					" and programid = 'CSFP' " +
					" ) A   " +
					"	inner join TCommodity C " +   
					"	on C.CommodityId = A.CommodityId   " +
					"	inner join TCommodityPrice CP     " +
					"	on C.CommodityId = CP.CommodityId  " +
					"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >=  " + CYMonthStart +
					" Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode, " +
					" TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue " +
					" FROM " +
					" ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId, " +
					" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost,PUC.CommodityId " +
					" FROM S1..TMeasure008 M  " +
					"	INNER JOIN @TPerUnitCost PUC " +
					"	ON M.LookupId = PUC.CommodityCode  " +
					"	AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0  " +
					" INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
					" WHERE M.AgencyId " +
					" IN  " +
					" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
					"	INNER JOIN TAgency A  " +
					"	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP'  " +
					"	AND APFW.CYMonthStart <=" + CYMonthEnd + " AND APFW.CYMonthEnd >= " +CYMonthStart +
					"	INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId ='" +locationStr + "'  " +
					" ) " +
					" AND M.CYMonth BETWEEN " + CYMonthStart + " and " +CYMonthEnd + "  AND M.ElementId IN (8021, 8029) " +
					" )TF " +
					" inner join " +
					" (SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode  " +
					" FROM    " +
					" (select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
					" fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
					" from tfoodgroup fg     " +
					" inner join tfoodgroupfactor fgf     " +
					" on fg.foodgroupid = fgf.foodgroupid " +
					" and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " +CYMonthStart + "   and programid = 'CSFP' " +
					" ) A " +
					" inner join TCommodity C   " +
					" on C.CommodityId = A.CommodityId  " +
					" ) CG  ON TF.LookUpId = CG.CommodityCode " +
					" RIGHT JOIN  " +
					"	(SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  " +
					"	IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   " +
					"			INNER JOIN TAgency A   " +
					"			ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
					"			AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >=  " + CYMonthStart +
					"			INNER JOIN TState S ON A.StateId = S.StateId   AND S.RegionId = '" +locationStr + "'  " +
					" ) " +
					"	AND CYMONTH BETWEEN " + CYMonthStart + " AND  " + CYMonthEnd +
					"	) TCY " +
					"			ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " +
					"			inner join TCommodityCategory CC  " +  
					"	on CG.CommodityId = CC.CommodityId and TF.CYMonth BETWEEN CC.CYMonthStart and CC.CYMonthend  " +
					"	AND CC.EntitlementCategoryCode IN ('E','F','B') AND CC.ProgramId = 'CSFP'  " +
					"	GROUP BY TF.CYMonth,TF.ElementId,cc.EntitlementCategoryCode " +
					" ORDER BY TF.CYMonth,cc.EntitlementCategoryCode"; 



				DataSet dsRTotalEBF_ValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RTotalEBF_ValueOf);
				DataView dvRTotalEBF_ValueOf = dsRTotalEBF_ValueOf.Tables[0].DefaultView;
				//FUNCTION TO Populate Region Total-- EBF VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
				BindRegionData(dvRTotalEBF_ValueOf,dsRId.Tables[0].Rows[0][0].ToString(),dsRId.Tables[0].Rows[0][1].ToString(),"EBFValueof");
			}
			
			
		}

		private void USTotal()
		{
			
			string USNumberOfUnits = "Select FORCYMONTH,FORCYMONTH,FORCYMONTH,FORMCELLID,sum(cellvalue),FOODGROUPCODE,FOODGROUPCODE,FOODGROUPCODE  " +
				" from ( Select FORCYMONTH,STATEID,agencyid,FORMCELLID,SUM(CellValue) cellvalue,T3.FOODGROUPCODE ,  " +
				" agencyname,statename from (SELECT DISTINCT SUBMISSIONID,FORCYMONTH,ONCYMONTH,agencyid,agencyname,statename,STATEID  "+
				"  FROM (SELECT TS.*, TSD.ROWIDENTIFIER, TSD.LOOKUPID,TSD.FORMCELLID, TSD.CELLVALUE, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID " +
                "        FROM ( (select RI.SUBMISSIONID,RI.FORCYMONTH,  RI.OnCYMonth, RI.AGENCYID,  RI.WEIGHT,   RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION " + 
	            "                 FROM  (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  " + 
			    "                         (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION)  " +                    
                "                else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION," +
			   "                 TS.FORCYMONTH,TS.ONCYMonth,  TS.Version  " + 
               "        FROM (select SubmissionTypeID, AgencyID, ProgramID, formID, StatusID,ForCYmonth, OnCymonth, SubmissionID, Version, Revision  " + 
               "         from TSUBMISSION153 " + 
               "           where ForCYMonth BETWEEN " + CYMonthStart+ " AND " + CYMonthEnd + " and StatusID='P' and programID='CSFP' and formID='153'  " +            
               "           )TS,  " + 
			  "           (SELECT APFW.AgencyId " + 
              "			   FROM " + 
			  "            (Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CSFP'  AND " + CYMonthEnd + "  between CYMonthStart AND CYMonthEnd and formID='153') APFW " + 
			  "                 INNER JOIN  TAgency  A  " + 
			 "                  ON APFW.AgencyId = A.AgencyId " + 
			  "            ) AG WHERE  TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CSFP' and TS.formID='153' And (TS.StatusId = 'P' ) AND TS.FORCYMONTH BETWEEN " +CYMonthStart + " AND " + CYMonthEnd +" and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " +CYMonthEnd +  
		     "         )RI,  "  + 
		     "   (    " +
			" select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM " + 
			"  (SELECT   TS.AGENCYID, TS.ForCYMonth, " + 
			" 		 (CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) " +                            
            "               else (ONCYMONTH*10 + REVISION) end) weight " + 
			" 			FROM TSUBMISSION153 TS,   " + 
			"			(SELECT APFW.AgencyId FROM " + 
			"			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CSFP' AND " + CYMonthEnd+ " between CYMonthStart AND CYMonthEnd and formID='153') APFW " + 
			"			INNER JOIN  TAgency  A		" +       
			"            ON APFW.AgencyId = A.AgencyId  " + 					
			"			) AG  " + 
			"  WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CSFP'  And TS.StatusId = 'P' and TS.FormID='153' and TS.FORCYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd  + " and TS.OnCYmonth BETWEEN " + CYMonthStart + " AND " +CYMonthEnd + 			
						
			" ) MX GROUP BY ForCYMonth, AGENCYID " + 
			" ) MA  " + 
			" WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth " + 
            " ) TS	" +
            " INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID " + 
            " INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID " + 
            " INNER JOIN TSubmissionDataRow153 TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID ) ) temp ) T1    " +
				" join TSubmissiondatarow153 T2 On T1.SubmissionId =T2.SubmissionId join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode " +
				" from TCOMMODITY TC " +
				" inner join " +
				" ( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
					" from TFoodGroupFactor FGF " +
					"	INNER JOIN TFoodGroup FG "+
					"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' " +
				" ) FCC " +
				" ON TC.CommodityId = FCC.CommodityId  " +
				//" AND FCC.CYMonthStart <= " + CYMonthEnd  AND FCC.CYMonthEnd >= " +CYMonthStart + 
				" AND FCC.PROGRAMID='CSFP' ) T3 on T2.LookupId = T3.CommodityCode AND RIGHT(T2.FORMCELLID,2) IN ('15','13') " +
				" GROUP BY  FORCYMONTH,FORMCELLID,T3.FOODGROUPCODE,agencyid,agencyname,statename,STATEID ) tf group by FORCYMONTH,FORMCELLID,tf.FOODGROUPCODE  " + 
				" ORDER BY tf.FOODGROUPCODE,tf.FORCYMONTH,FORMCELLID";

			DataSet dsUSNumberOfUnits = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USNumberOfUnits);
			DataView dvUSNumberOfUnits = dsUSNumberOfUnits.Tables[0].DefaultView;
			//FUNCTION TO Populate Region Total-- NUMBER OF UNITS ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
			BindUSData(dvUSNumberOfUnits,"National","Units");
			
			//Commented to FIX Steve's CER 1317 ON JUNE092006
			/*
			string USTotalEBF_ValueOf=" DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
				" CYMonthEnd int ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
				" CP.CYMonthStart, CP.CYMonthEnd FROM  " +
				"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
				"	CC.CYMonthStart,CC.CYMonthEnd "+
				" from TFoodGroupFactor FGF " +
				"	INNER JOIN TFoodGroup FG "+
				"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
				"	INNER JOIN TCommodityCategory CC "+
				"	ON FGF.CommodityId = CC.CommodityId " +
				"	AND CC.ProgramId = 'CSFP' " +
				" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
				"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
				" INNER JOIN TCommodity C ON FCC.CommodityId = C.CommodityId " +
				" AND FCC.CYMonthStart <= " +CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart + " AND FCC.ProgramId = 'CSFP' " +
				" INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId " +
				" AND CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= "+ CYMonthStart +
				" ORDER BY C.CommodityId, CP.CYMonthStart, CP.CYMonthEnd" + 
				" Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode,TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue" +
				" FROM ( SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
				" PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
				" AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId IN (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
				" INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd +
				" AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId ) AND M.CYMonth BETWEEN " +
				CYMonthStart + " and " + CYMonthEnd + " AND M.ElementId IN (8021, 8029)) TF INNER JOIN (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode,FCC.EntitlementCategoryCode, " +
				" FCC.PROGRAMID,FCC.CYMonthStart,FCC.CYMonthEnd	from TCOMMODITY TC inner join  " +
				"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode, " +
				"	CC.CYMonthStart,CC.CYMonthEnd,CC.EntitlementCategoryCode "+
				" from TFoodGroupFactor FGF " +
				"	INNER JOIN TFoodGroup FG "+
				"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
				"	INNER JOIN TCommodityCategory CC "+
				"	ON FGF.CommodityId = CC.CommodityId " +
				"	AND CC.ProgramId = 'CSFP' " +
				" AND CC.CYMonthStart <= " + CYMonthEnd + " AND CC.CYMonthEnd >=  " + CYMonthStart +
				"	AND CC.EntitlementCategoryCode IN ('E','B','F') ) FCC " +
				" ON TC.CommodityId = FCC.CommodityId AND FCC.CYMonthStart <= " + CYMonthEnd +
				" AND FCC.CYMonthEnd >= " +CYMonthStart + "	AND FCC.PROGRAMID='CSFP') cc ON TF.LookupId = cc.CommodityCode WHERE cc.EntitlementCategoryCode IN ('E','F','B') AND cc.ProgramId = 'CSFP' " +
				" AND cc.CYMonthStart <=" + CYMonthEnd + " AND cc.CYMonthEnd >= " + CYMonthStart + " GROUP BY CYMonth,ElementId,cc.EntitlementCategoryCode " +
				" ORDER BY CYMonth,cc.EntitlementCategoryCode";
				*/

			string USTotalEBF_ValueOf="DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
									" CYMonthEnd int, CommodityId int )  " +

									" INSERT INTO @TPerUnitCost  " +
									" SELECT C.CommodityCode,(C.PackageWeight*CP.Price/C.PackageSize), " +
									" CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
									" FROM " +
									"	( " +
									"	select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
									"	fgf.commodityid, fgf.cymonthstart, fgf.cymonthend " +
									"	from tfoodgroup fg  " +
										"	inner join tfoodgroupfactor fgf  " +
													"	on fg.foodgroupid = fgf.foodgroupid " +
											"	and fgf.CYMonthStart <=  " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart + 
									"	and programid = 'CSFP' " +
									"	) A " +
										"	inner join TCommodity C " +
											"	on C.CommodityId = A.CommodityId  " +
										"	inner join TCommodityPrice CP  " +
											"	on C.CommodityId = CP.CommodityId  " +
											"	and CP.CYMonthStart <=  " + CYMonthEnd + " AND CP.CYMonthEnd >= " + CYMonthStart +

								    " Select cc.EntitlementCategoryCode , cc.EntitlementCategoryCode, cc.EntitlementCategoryCode, " +
									" TF.CYMonth FORCYMONTH,TF.ElementId, sum(Value) cellvalue " +
									" FROM  " +
									" (  " +
									"	SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value,  " +
									"	PUC.PerUnitCost,PUC.CommodityId  " +
									"	FROM S1..TMeasure008 M  " +
										"	INNER JOIN @TPerUnitCost PUC  " +
										"		ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
										"		AND M.IsSystemEstimate = 0  " +
										"	INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId " +
										"	WHERE M.AgencyId IN  " +
										" (  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
										"	INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
										"		AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd + " AND APFW.CYMonthEnd >= " + CYMonthStart + 
										"	INNER JOIN TState S ON A.StateId = S.StateId ) AND M.CYMonth BETWEEN " + CYMonthStart + " and " + CYMonthEnd + 
										"		AND M.ElementId IN (8021, 8029) " +

								"	)TF " +
								"	inner join TCommodityCategory CC " +
									"	on TF.CommodityId = CC.CommodityId and TF.CYMonth BETWEEN CC.CYMonthStart and CC.CYMonthend " + 
									"	AND CC.EntitlementCategoryCode IN ('E','F','B') AND CC.ProgramId = 'CSFP'  " +
									" GROUP BY CYMonth,ElementId,cc.EntitlementCategoryCode " +
									" ORDER BY CYMonth,cc.EntitlementCategoryCode";
			DataSet dsUSTotalEBF_ValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USTotalEBF_ValueOf);
			DataView dvUSTotalEBF_ValueOf = dsUSTotalEBF_ValueOf.Tables[0].DefaultView;
			//FUNCTION TO Populate Region Total-- EBF VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
			BindUSData(dvUSTotalEBF_ValueOf,"National","EBFValueof");

			//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")

			//Commented to FIX Steve's CER 1317 ON JUNE092006
			/*
			 string USValueOf = "DECLARE @TPerUnitCost TABLE (CommodityCode VARCHAR(10),  PerUnitCost DECIMAL(9,5),  CYMonthStart INT, " +
				" CYMonthEnd INT ) INSERT INTO @TPerUnitCost SELECT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize), " +
				" CP.CYMonthStart, CP.CYMonthEnd FROM  ( " +
				" Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
				" from TFoodGroupFactor FGF " +
				" INNER JOIN TFoodGroup FG "+
				" ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP'  " +
				" ) FCC " +
				" INNER JOIN TCommodity C " +
				" ON FCC.CommodityId = C.CommodityId  " +
				//" AND FCC.CYMonthStart <= " + CYMonthEnd + "AND FCC.CYMonthEnd >= " + CYMonthStart +
				" AND FCC.ProgramId = 'CSFP' INNER JOIN TCommodityPrice CP ON C.CommodityId = CP.CommodityId AND CP.CYMonthStart <= " +CYMonthEnd +
				" AND CP.CYMonthEnd >= " +CYMonthStart +" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
				" TF.ElementId, sum(Value),CG.FOODGroupCode FROM ( SELECT M.AgencyId,M.StateId, A.Name, M.CYMonth, M.ElementId, M.LookupId,  " +
				" (M.CellValue*PUC.PerUnitCost) AS Value, PUC.PerUnitCost FROM S1..TMeasure08 M INNER JOIN @TPerUnitCost PUC ON M.LookupId = PUC.CommodityCode " +
				" AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd AND M.IsSystemEstimate = 0 INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId WHERE M.AgencyId " +
				" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " +
				" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
				" ) AND M.CYMonth BETWEEN " + CYMonthStart + "  and " +  CYMonthEnd + " AND M.ElementId IN (8021, 8029) " +
				" )TF inner join (Select TC.CommodityId,TC.CommodityCode,FCC.foodgroupcode from TCOMMODITY TC	inner join " +
				"	( Select FGF.CommodityId,FG.ProgramId,FG.FoodGroupCode " +
				" from TFoodGroupFactor FGF " +
				"	INNER JOIN TFoodGroup FG "+
				"	ON FGF.FoodGroupId = FG.FoodGroupId and FG.PROGRAMID='CSFP' "+
				"	) FCC " +
				" ON TC.CommodityId = FCC.CommodityId "  + 
				//"AND FCC.CYMonthStart <= " +CYMonthEnd + " AND FCC.CYMonthEnd >= " + CYMonthStart + 
				" AND FCC.PROGRAMID='CSFP') CG " +	
				" ON TF.LookUpId = CG.CommodityCode " + 
				" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId " + 
				" IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW  " +
				" INNER JOIN TAgency A 	ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'  " +
				" AND APFW.ProgramId = 'CSFP'  AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " +CYMonthStart +
				" INNER JOIN TState S ON A.StateId = S.StateId "	 +
				" ) AND CYMONTH BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY ON " +
				" TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId " +
				" GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE ORDER BY FORCYMONTH";
				*/
			//GROUP BY TCY.CYMonth,TCY.AgencyId,StateId,Name,ElementId,CG.FOODGROUPCODE

			string USValueOf= " DECLARE @TPerUnitCost TABLE ( CommodityCode VARCHAR(10), PerUnitCost decimal(9,4),CYMonthStart int, " +
							  "	CYMonthEnd int, CommodityId int )  " +

							  "	INSERT INTO @TPerUnitCost  " +
							  " SELECT C.CommodityCode,(C.PackageWeight*CP.Price/C.PackageSize), " +
								"	CP.CYMonthStart, CP.CYMonthEnd,A.commodityid " +
								" FROM " +
								"	( " +
								"	select fg.programid, fg.foodgroupid, fg.foodgroupname, " + 
								"		fgf.commodityid, fgf.cymonthstart, fgf.cymonthend " +
								"	from tfoodgroup fg  " +
								"		inner join tfoodgroupfactor fgf  " +
												"	on fg.foodgroupid = fgf.foodgroupid " +
										"	and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >= " + CYMonthStart +
								"	and programid = 'CSFP' " +
								"	) A " +
								"		inner join TCommodity C " +
								"			on C.CommodityId = A.CommodityId  " +
								"		inner join TCommodityPrice CP  " +
								"			on C.CommodityId = CP.CommodityId  " +
								"			and CP.CYMonthStart <= " + CYMonthEnd + " AND CP.CYMonthEnd >= " + CYMonthStart +
								" Select TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH,TCY.CYMonth FORCYMONTH, TCY.CYMonth FORCYMONTH, " +
								" TF.ElementId, sum(Value),CG.FOODGroupCode  " +
								" FROM " +
								" (  " +
								"	SELECT M.AgencyId, A.Name, M.CYMonth, M.ElementId, M.LookupId, (M.CellValue*PUC.PerUnitCost) AS Value, " + 
								"	PUC.PerUnitCost,PUC.CommodityId  " +
								"	FROM S1..TMeasure008 M  " +
								"		INNER JOIN @TPerUnitCost PUC  " +
								"			ON M.LookupId = PUC.CommodityCode AND M.CYMonth BETWEEN PUC.CYMonthStart AND PUC.CYMonthEnd " +
								"			AND M.IsSystemEstimate = 0  " +
								"		INNER JOIN TAgency A  ON M.AgencyId = A.AgencyId " +
								"		WHERE M.AgencyId IN  " +
								"	(  SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW " +
								"		INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153' " + 
								"			AND APFW.ProgramId = 'CSFP' AND APFW.CYMonthStart <= " + CYMonthEnd + " AND APFW.CYMonthEnd >= "+ CYMonthStart +  
								"		INNER JOIN TState S ON A.StateId = S.StateId ) AND M.CYMonth BETWEEN " + CYMonthStart + " and " + CYMonthEnd +
								"			AND M.ElementId IN (8021, 8029) " +
								" )TF " +
								" inner join " +
								" ( " +
								" SELECT C.CommodityId,C.CommodityCode,A.foodgroupcode " +
								" FROM " +
								"	( " +
								"	select fg.programid, fg.foodgroupid, fg.foodgroupname,  " +
								"		fgf.commodityid, fgf.cymonthstart, fgf.cymonthend,fg.foodgroupcode " +
								"	from tfoodgroup fg  " +
								"		inner join tfoodgroupfactor fgf  " +
								"					on fg.foodgroupid = fgf.foodgroupid " +
								"			and fgf.CYMonthStart <= " + CYMonthEnd + " AND fgf.CYMonthEnd >=  " + CYMonthStart +
								"	and programid = 'CSFP' " +
								"	) A " +
								"		inner join TCommodity C " +
								"			on C.CommodityId = A.CommodityId  " +
								" ) CG " +
								" ON TF.LookUpId = CG.CommodityCode  " +
								" RIGHT JOIN (SELECT AgencyId, CYMONTH FROM TCYMonth CROSS JOIN TAgency WHERE AgencyId  IN " +
								" (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW   INNER JOIN TAgency A  " + 
								" ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '153'   AND APFW.ProgramId = 'CSFP' " +
								" AND APFW.CYMonthStart <=  " + CYMonthEnd + "  AND APFW.CYMonthEnd >= " + CYMonthStart + " INNER JOIN TState S " +
								" ON A.StateId = S.StateId  ) AND CYMONTH BETWEEN  " + CYMonthStart + " AND " + CYMonthEnd + " ) TCY  " +
								" ON  TF.CYMONTH = TCY.CYMONTH AND TF.AgencyId = TCY.AgencyId  " + 
								" GROUP BY TCY.CYMonth,ElementId,CG.FOODGROUPCODE  " +
                                " ORDER BY TCY.CYMonth ";
			DataSet dsUSValueOf = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USValueOf);
			DataView dvUSValueOf = dsUSValueOf.Tables[0].DefaultView;
			//FUNCTION TO Populate Region Total-- VALUE OF ("ENDING INVENTORY" AND "TOTAL COMMODITY ACTIVITY")
			BindUSData(dvUSValueOf,"National","Valueof");
			
			


		}

		private void popluate (SAWorksheet sheet,DataRowView row,string columnId)
		{
			// MILK EVAP (Number Of Units) //"FOODGROUPCODE WAS INTIANLLY FOODGROUPID"
			if(row["FOODGROUPCODE"].ToString().Trim() == "01" && columnId == "Units" )
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[14,3].Value = row[4];
						break;
					case "15":sheet.Cells[14,2].Value = row[4];
						break;
				}
			}
			//  MILK EVAP(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "01" && columnId == "Valueof" )
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[14,6].Value = row[5];
						break;
					case "8029":sheet.Cells[14,5].Value = row[5];
						break;
				}
			}
			// MILK,NFD(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "19" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[15,3].Value = row[4];
						break;
					case "15":sheet.Cells[15,2].Value = row[4];
						break;
				}
			}
			// MILK,NFD(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "19" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[15,6].Value = row[5];
						break;
					case "8029":sheet.Cells[15,5].Value = row[5];
						break;
				}
			}
			// INF FRMLA LQ(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "11" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[16,3].Value = row[4];
						break;
					case "15":sheet.Cells[16,2].Value = row[4];
						break;
				}
			}
			// INF FRMLA LQ(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "11" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[16,6].Value = row[5];
						break;
					case "8029":sheet.Cells[16,5].Value = row[5];
						break;
				}
			}
			// INF FRMLA PD(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "02" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[17,3].Value = row[4];
						break;
					case "15":sheet.Cells[17,2].Value = row[4];
						break;
				}
			}
			// INF FRMLA PD(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "02" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[17,6].Value = row[5];
						break;
					case "8029":sheet.Cells[17,5].Value = row[5];
						break;
				}
			}
			// SOY - INF LIQ(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "04" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[18,3].Value = row[4];
						break;
					case "15":sheet.Cells[18,2].Value = row[4];
						break;
				}
			}
			// SOY - INF LIQ(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "04" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[18,6].Value = row[5];
						break;
					case "8029":sheet.Cells[18,5].Value = row[5];
						break;
				}
			}
			// SOY - INF POWD(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "13" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[19,3].Value = row[4];
						break;
					case "15":sheet.Cells[19,2].Value = row[4];
						break;
				}
			}
			// SOY - INF POWD(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "13" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[19,6].Value = row[5];
						break;
					case "8029":sheet.Cells[19,5].Value = row[5];
						break;
				}
			}
			// POT.,MAC.,SPAG.,RICE(Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "03" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[20,3].Value = row[4];
						break;
					case "15":sheet.Cells[20,2].Value = row[4];
						break;
				}
			}
			// POT.,MAC.,SPAG.,RICE(Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "03" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[20,6].Value = row[5];
						break;
					case "8029":sheet.Cells[20,5].Value = row[5];
						break;
				}
			}
			// EGG MIX (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "05" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[21,3].Value = row[4];
						break;
					case "15":sheet.Cells[21,2].Value = row[4];
						break;
				}
			}
			// EGG MIX (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "05" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[21,6].Value = row[5];
						break;
					case "8029":sheet.Cells[21,5].Value = row[5];
						break;
				}
			}
			// PEANUT BUTTER & DRY BEANS (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "06" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[22,3].Value = row[4];
						break;
					case "15":sheet.Cells[22,2].Value = row[4];
						break;
				}
			}
			//  PEANUT BUTTER & DRY BEANS (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "06" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[22,6].Value = row[5];
						break;
					case "8029":sheet.Cells[22,5].Value = row[5];
						break;
				}
			}
			// CANNED MEAT (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "07" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[23,3].Value = row[4];
						break;
					case "15":sheet.Cells[23,2].Value = row[4];
						break;
				}
			}
			//  CANNED MEAT (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "07" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[23,6].Value = row[5];
						break;
					case "8029":sheet.Cells[23,5].Value = row[5];
						break;
				}
			}
			// CANNED VEGETABLES (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "08" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[24,3].Value = row[4];
						break;
					case "15":sheet.Cells[24,2].Value = row[4];
						break;
				}
			}
			//  CANNED VEGETABLES (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "08" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[24,6].Value = row[5];
						break;
					case "8029":sheet.Cells[24,5].Value = row[5];
						break;
				}
			}
			// CANNED JUICE (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "09" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[25,3].Value = row[4];
						break;
					case "15":sheet.Cells[25,2].Value = row[4];
						break;
				}
			}
			//  CANNED JUICE (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "09" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[25,6].Value = row[5];
						break;
					case "8029":sheet.Cells[25,5].Value = row[5];
						break;
				}
			}
			// CHEESE, CHEDDAR (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "16" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[26,3].Value = row[4];
						break;
					case "15":sheet.Cells[26,2].Value = row[4];
						break;
				}
			}
			//  CHEESE, CHEDDAR (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "16" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[26,6].Value = row[5];
						break;
					case "8029":sheet.Cells[26,5].Value = row[5];
						break;
				}
			}
			// CHEESE, PROCESS (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "10" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[27,3].Value = row[4];
						break;
					case "15":sheet.Cells[27,2].Value = row[4];
						break;
				}
			}
			//  CHEESE, PROCESS (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "10" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[27,6].Value = row[5];
						break;
					case "8029":sheet.Cells[27,5].Value = row[5];
						break;
				}
			}
			// FARINA & CEREAL (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "12" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[28,3].Value = row[4];
						break;
					case "15":sheet.Cells[28,2].Value = row[4];
						break;
				}
			}
			//  FARINA & CEREAL (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "12" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[28,6].Value = row[5];
						break;
					case "8029":sheet.Cells[28,5].Value = row[5];
						break;
				}
			}
			// HONEY (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "14" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[29,3].Value = row[4];
						break;
					case "15":sheet.Cells[29,2].Value = row[4];
						break;
				}
			}
			//  HONEY (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "14" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[29,6].Value = row[5];
						break;
					case "8029":sheet.Cells[29,5].Value = row[5];
						break;
				}
			}
			// INF CEREAL (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "15" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[30,3].Value = row[4];
						break;
					case "15":sheet.Cells[30,2].Value = row[4];
						break;
				}
			}
			//  INF CEREAL (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "15" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[30,6].Value = row[5];
						break;
					case "8029":sheet.Cells[30,5].Value = row[5];
						break;
				}
			}
			// BUTTER (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "17" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[31,3].Value = row[4];
						break;
					case "15":sheet.Cells[31,2].Value = row[4];
						break;
				}
			}
			//  BUTTER (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "17" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[31,6].Value = row[5];
						break;
					case "8029":sheet.Cells[31,5].Value = row[5];
						break;
				}
			}
			// CORNMEAL (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "18" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[32,3].Value = row[4];
						break;
					case "15":sheet.Cells[32,2].Value = row[4];
						break;
				}
			}
			// CORNMEAL (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "18" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[32,6].Value = row[5];
						break;
					case "8029":sheet.Cells[32,5].Value = row[5];
						break;
				}
			}
			// DRIEDFRUIT (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "20" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[33,3].Value = row[4];
						break;
					case "15":sheet.Cells[33,2].Value = row[4];
						break;
				}
			}
			//  DRIEDFRUIT (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "20" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[33,6].Value = row[5];
						break;
					case "8029":sheet.Cells[33,5].Value = row[5];
						break;
				}
			}
			// MISCELLANEOUS (Number Of Units)
			if(row["FOODGROUPCODE"].ToString().Trim() == "81" && columnId == "Units")
			{
				switch(formcell_Id.Substring(13).Trim())
				{
					case "13":sheet.Cells[34,3].Value = row[4];
						break;
					case "15":sheet.Cells[34,2].Value = row[4];
						break;
				}
			}//  MISCELLANEOUS (Value Of)
			if(row["FOODGROUPCODE"].ToString().Trim() == "81" && columnId == "Valueof")
			{
				switch(Element_Id.Trim())
				{
					case "8021":sheet.Cells[34,6].Value = row[5];
						break;
					case "8029":sheet.Cells[34,5].Value = row[5];
						break;
				}
			}
            sheet.Cells[1, 7].Value = "DATE:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            sheet.Cells[2,7].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

		}

		//Binding US Total Data
		private void BindUSData (DataView dvStateSql,string Region_passed,string columnId)
		{
            foreach (DataRowView row in dvStateSql)
			{
				formcell_Id = row[3].ToString();
				Element_Id = row[4].ToString();
				//Oct
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "10" )					
				{
					USOctSheet++;
					if (USOctSheet ==1 )
					{
						worksheetCount++;OctUS = createOneSheet();
						OctUS.Name = "US (Oct)";
						OctUS.Cells[4,1].Value = "NATIONAL";
						OctUS.Cells[35,1].Value = "NATION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{OctUS.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
						else{OctUS.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
					}
					ebf_populate(OctUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (OctUS,row,columnId);
					}
				}//Nov
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "11" )					
				{
					USNovSheet++;
					if (USNovSheet ==1 )
					{
						worksheetCount++;NovUS = createOneSheet();
						NovUS.Name = "US (Nov)";
						NovUS.Cells[4,1].Value = "NATIONAL";
						NovUS.Cells[35,1].Value = "NATION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{NovUS.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);	}
						else{NovUS.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
					
					}
					ebf_populate(NovUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (NovUS,row,columnId);
					}
				}//Dec
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "12" )					
				{
					USDecSheet++;
					if (USDecSheet ==1 )
					{
						worksheetCount++;DecUS = createOneSheet();
						DecUS.Name = "US (Dec)";
						DecUS.Cells[4,1].Value = "NATIONAL";
						DecUS.Cells[35,1].Value = "NATION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{DecUS.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
						else{DecUS.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
					}
					ebf_populate(DecUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (DecUS,row,columnId);
					}
				}//Jan
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "01" )					
				{
					USJanSheet++;
					if (USJanSheet ==1 )
					{
						worksheetCount++;JanUS = createOneSheet();
						JanUS.Name = "US (Jan)";
						JanUS.Cells[4,1].Value = "NATIONAL";
						JanUS.Cells[35,1].Value = "NATION TOTAL ";
						JanUS.Cells[4,2].Value = "JANUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JanUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JanUS,row,columnId);
					}
				}//Feb
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "02" )					
				{
					USFebSheet++;
					if (USFebSheet ==1 )
					{
						worksheetCount++;FebUS = createOneSheet();
						FebUS.Name = "US (Feb)";
						FebUS.Cells[4,1].Value = "NATIONAL";
						FebUS.Cells[35,1].Value = "NATION TOTAL ";
						FebUS.Cells[4,2].Value = "FEBRUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(FebUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (FebUS,row,columnId);
					}
				}//Mar
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "03" )					
				{
					USMarSheet++;
					if (USMarSheet ==1 )
					{
						worksheetCount++;MarUS = createOneSheet();
						MarUS.Name = "US (Mar)";
						MarUS.Cells[4,1].Value = "NATIONAL";
						MarUS.Cells[35,1].Value = "NATION TOTAL ";
						MarUS.Cells[4,2].Value = "MARCH  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(MarUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (MarUS,row,columnId);
					}
				}//Apr
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "04" )					
				{
					USAprSheet++;
					if (USAprSheet ==1 )
					{
						worksheetCount++;AprUS = createOneSheet();
						AprUS.Name = "US (Apr)";
						AprUS.Cells[4,1].Value = "NATIONAL";
						AprUS.Cells[35,1].Value = "NATION TOTAL ";
						AprUS.Cells[4,2].Value = "APRIL  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(AprUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (AprUS,row,columnId);
					}
				}//May
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "05" )					
				{
					USMaySheet++;
					if (USMaySheet ==1 )
					{
						worksheetCount++;MayUS = createOneSheet();
						MayUS.Name = "US (May)";
						MayUS.Cells[4,1].Value = "NATIONAL";
						MayUS.Cells[35,1].Value = "NATION TOTAL ";
						MayUS.Cells[4,2].Value = "MAY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(MayUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (MayUS,row,columnId);
					}
				}//June
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "06" )					
				{
					USJunSheet++;
					if (USJunSheet ==1 )
					{
						worksheetCount++;JunUS = createOneSheet();
						JunUS.Name = "US (Jun)";
						JunUS.Cells[4,1].Value = "NATIONAL";
						JunUS.Cells[35,1].Value = "NATION TOTAL ";
						JunUS.Cells[4,2].Value = "JUNE  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JunUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JunUS,row,columnId);
					}
				}//July
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "07" )					
				{
					USJulSheet++;
					if (USJulSheet ==1 )
					{
						worksheetCount++;JulUS = createOneSheet();
						JulUS.Name = "US (Jul)";
						JulUS.Cells[4,1].Value = "NATIONAL";
						JulUS.Cells[35,1].Value = "NATION TOTAL ";
						JulUS.Cells[4,2].Value = "JULY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JulUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JulUS,row,columnId);
					}
				}//Aug
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "08" )					
				{
					USAugSheet++;
					if (USAugSheet ==1 )
					{
						worksheetCount++;AugUS = createOneSheet();
						AugUS.Name = "US (Aug)";
						AugUS.Cells[4,1].Value = "NATIONAL";
						AugUS.Cells[35,1].Value = "NATION TOTAL ";
						AugUS.Cells[4,2].Value = "AUGUST  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(AugUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (AugUS,row,columnId);
					}
				}//Sep
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "09" )					
				{
					USSepSheet++;
					if (USSepSheet ==1 )
					{
						worksheetCount++;SepUS = createOneSheet();
						SepUS.Name = "US (Sep)";
						SepUS.Cells[4,1].Value = "NATIONAL";
						SepUS.Cells[35,1].Value = "NATION TOTAL ";
						SepUS.Cells[4,2].Value = "SEPTEMBER  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(SepUS,row);
					if(columnId != "EBFValueof")
					{	
						popluate (SepUS,row,columnId);
					}
				}






			}

		}

		//For Region Total Sheet
		private void BindRegionData(DataView dvStateSql,string Region_passed,string Region_Shortname,string columnId)
		{
			
			foreach (DataRowView row in dvStateSql)
			{
				formcell_Id = row[3].ToString();
				Element_Id = row[4].ToString();
				//Oct
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "10" )					
				{
					RegionOctSheet++;
					if (RegionOctSheet ==1 )
					{
						worksheetCount++;OctRegion = createOneSheet();
						OctRegion.Name = Region_Shortname + " (Oct)";
						OctRegion.Cells[3,1].Value = "Region: " + Region_passed;
						OctRegion.Cells[35,1].Value = "REGION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{OctRegion.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
						else{OctRegion.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
						
					}
					ebf_populate(OctRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (OctRegion,row,columnId);
					}
				}
				//Nov
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "11" )					
				{
					RegionNovSheet++;
					if (RegionNovSheet ==1 )
					{
						worksheetCount++;NovRegion = createOneSheet();
						NovRegion.Name = Region_Shortname + " (Nov)";
						NovRegion.Cells[3,1].Value = "Region: " + Region_passed;
						NovRegion.Cells[35,1].Value = "REGION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{NovRegion.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);	}
						else{NovRegion.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
					}
					ebf_populate(NovRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (NovRegion,row,columnId);
					}
				}
				//Dec
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "12" )					
				{
					RegionDecSheet++;
					if (RegionDecSheet ==1 )
					{
						worksheetCount++;DecRegion = createOneSheet();
						DecRegion.Name = Region_Shortname + " (Dec)";
						DecRegion.Cells[3,1].Value = "Region: " + Region_passed;
						DecRegion.Cells[35,1].Value = "REGION TOTAL ";
						if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
						{DecRegion.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
						else{DecRegion.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
					}
					ebf_populate(DecRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (DecRegion,row,columnId);
					}
				}
				//Jan
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "01" )					
				{
					RegionJanSheet++;
					if (RegionJanSheet ==1 )
					{
						worksheetCount++;JanRegion = createOneSheet();
						JanRegion.Name = Region_Shortname + " (Jan)";
						JanRegion.Cells[3,1].Value = "Region: " + Region_passed;
						JanRegion.Cells[35,1].Value = "REGION TOTAL ";
						JanRegion.Cells[4,2].Value = "JANUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JanRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JanRegion,row,columnId);
					}
				}//Feb
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "02" )					
				{
					RegionFebSheet++;
					if (RegionFebSheet ==1 )
					{
						worksheetCount++;FebRegion = createOneSheet();
						FebRegion.Name = Region_Shortname + " (Feb)";
						FebRegion.Cells[3,1].Value = "Region: " + Region_passed;
						FebRegion.Cells[35,1].Value = "REGION TOTAL ";
						FebRegion.Cells[4,2].Value = "FEBRUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(FebRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (FebRegion,row,columnId);
					}
				}//Mar
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "03" )					
				{
					RegionMarSheet++;
					if (RegionMarSheet ==1 )
					{
						worksheetCount++;MarRegion = createOneSheet();
						MarRegion.Name = Region_Shortname + " (Mar)";
						MarRegion.Cells[3,1].Value = "Region: " + Region_passed;
						MarRegion.Cells[35,1].Value = "REGION TOTAL ";
						MarRegion.Cells[4,2].Value = "MARCH  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(MarRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (MarRegion,row,columnId);
					}
				}//Apr
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "04" )					
				{
					RegionAprSheet++;
					if (RegionAprSheet ==1 )
					{
						worksheetCount++;AprRegion = createOneSheet();
						AprRegion.Name = Region_Shortname + " (Apr)";
						AprRegion.Cells[3,1].Value = "Region: " + Region_passed;
						AprRegion.Cells[35,1].Value = "REGION TOTAL ";
						AprRegion.Cells[4,2].Value = "APRIL  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(AprRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (AprRegion,row,columnId);
					}
				}//May
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "05" )					
				{
					RegionMaySheet++;
					if (RegionMaySheet ==1 )
					{
						worksheetCount++;MayRegion = createOneSheet();
						MayRegion.Name = Region_Shortname + " (May)";
						MayRegion.Cells[3,1].Value = "Region: " + Region_passed;
						MayRegion.Cells[35,1].Value = "REGION TOTAL ";
						MayRegion.Cells[4,2].Value = "May  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(MayRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (MayRegion,row,columnId);
					}
				}//Jun
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "06" )					
				{
					RegionJunSheet++;
					if (RegionJunSheet ==1 )
					{
						worksheetCount++;JunRegion = createOneSheet();
						JunRegion.Name = Region_Shortname + " (Jun)";
						JunRegion.Cells[3,1].Value = "Region: " + Region_passed;
						JunRegion.Cells[35,1].Value = "REGION TOTAL ";
						JunRegion.Cells[4,2].Value = "JUNE  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JunRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JunRegion,row,columnId);
					}
				}//Jul
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "07" )					
				{
					RegionJulSheet++;
					if (RegionJulSheet ==1 )
					{
						worksheetCount++;JulRegion = createOneSheet();
						JulRegion.Name = Region_Shortname + " (Jul)";
						JulRegion.Cells[3,1].Value = "Region: " + Region_passed;
						JulRegion.Cells[35,1].Value = "REGION TOTAL ";
						JulRegion.Cells[4,2].Value = "JULY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(JulRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (JulRegion,row,columnId);
					}
				}//Aug
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "08" )					
				{
					RegionAugSheet++;
					if (RegionAugSheet ==1 )
					{
						worksheetCount++;AugRegion = createOneSheet();
						AugRegion.Name = Region_Shortname + " (Aug)";
						AugRegion.Cells[3,1].Value = "Region: " + Region_passed;
						AugRegion.Cells[35,1].Value = "REGION TOTAL ";
						AugRegion.Cells[4,2].Value = "AUGUST  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(AugRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (AugRegion,row,columnId);
					}
				}
				//Sep
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "09" )					
				{
					RegionSepSheet++;
					if (RegionSepSheet ==1 )
					{
						worksheetCount++;SepRegion = createOneSheet();
						SepRegion.Name = Region_Shortname + " (Sep)";
						SepRegion.Cells[3,1].Value = "Region: " + Region_passed;
						SepRegion.Cells[35,1].Value = "REGION TOTAL ";
						SepRegion.Cells[4,2].Value = "SEPTEMBER  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
					}
					ebf_populate(SepRegion,row);
					if(columnId != "EBFValueof")
					{	
						popluate (SepRegion,row,columnId);
					}
				}

			}

		}//Closing BindRegionData Func

		private void ebf_populate(SAWorksheet sheet,DataRowView row)
		{
			if (row[4].ToString().Trim() =="8021" && row[0].ToString().Trim()=="E" )
			{
				sheet.Cells[36,6].Value = row[5];
			}
						
			if (row[4].ToString().Trim() =="8029" && row[0].ToString().Trim()=="E" )
			{
				sheet.Cells[36,5].Value = row[5];
			}
						
			if (row[4].ToString().Trim() =="8021" && row[0].ToString().Trim()=="B" )
			{
				sheet.Cells[37,6].Value = row[5];
			}
						
			if (row[4].ToString().Trim() =="8029" && row[0].ToString().Trim()=="B" )
			{
				sheet.Cells[37,5].Value = row[5];
			}
						
			if (row[4].ToString().Trim() =="8021" && row[0].ToString().Trim()=="F" )
			{
				sheet.Cells[38,6].Value = row[5];
			}
						
			if (row[4].ToString().Trim() =="8029" && row[0].ToString().Trim()=="F" )
			{
				sheet.Cells[38,5].Value = row[5];
			}						
		}



		private void BindStateData(DataView dvStateSql,string Agency_passed ,string state_passed,string columnId)
		{
			string shortname = "Select ta.state,ta.name ,tr.name from TAgency ta inner join TState ts inner join TRegion tr " +
								" on ts.RegionId = tr.RegionId on ta.StateId = ts.StateId where AgencyId='" + Agency_passed +"'";
			DataSet dsshortname = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, shortname);
			//stateName = dsshortname.Tables[0].Rows[0][0].ToString();
			

				foreach (DataRowView row in dvStateSql)
				{
					formcell_Id = row[3].ToString();
					Element_Id = row[4].ToString();
					string ecode = row[0].ToString();

					//Oct
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "10" && Agency_passed == row[2].ToString() )					
					{
						OctSheet++;
						if (OctSheet ==1 )
						{
							worksheetCount++;Oct = createOneSheet();
                            Oct.Name = state_passed + " (Oct)";	
							Oct.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Oct.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Oct.Cells[35,1].Value = "STATE TOTAL ";
							if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
							{Oct.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
							else{Oct.Cells[4,2].Value = "OCTOBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
						}	
						ebf_populate (Oct,row);
						if(columnId != "EBFValueof")
						{					
							popluate (Oct,row,columnId); 
						}
						
					}//End Oct			
					
					
					
					//Nov
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "11" && Agency_passed == row[2].ToString())					
					{
						NovSheet++;
						if (NovSheet ==1 )
						{
							worksheetCount++;Nov = createOneSheet();
							Nov.Name = state_passed + " (Nov)";	
							Nov.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Nov.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Nov.Cells[35,1].Value = "STATE TOTAL ";
							if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
							{Nov.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);	}
							else{Nov.Cells[4,2].Value = "NOVEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
						}
						ebf_populate (Nov,row);
						if(columnId != "EBFValueof")
						{	
							popluate (Nov,row,columnId);
						}
					}
					//Dec
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "12" && Agency_passed == row[2].ToString())					
					{
						DecSheet++;
						if (DecSheet ==1 )
						{
							worksheetCount++;Dec = createOneSheet();
							Dec.Name = state_passed + " (Dec)";
							Dec.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Dec.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Dec.Cells[35,1].Value = "STATE TOTAL ";
							if ( CYMonthStart.Substring(0,4) == CYMonthEnd.Substring(0,4))
							{Dec.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + Convert.ToInt32(Convert.ToInt32(CYMonthEnd.Substring(0,4))+1);}
							else{Dec.Cells[4,2].Value = "DECEMBER  " + CYMonthStart.Substring(0,4) + "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);}
						} 
						ebf_populate (Dec,row);
						if(columnId != "EBFValueof")
						{
							popluate (Dec,row,columnId);
						}
					}
					//Jan
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "01" && Agency_passed == row[2].ToString())					
					{
						JanSheet++;
						if (JanSheet ==1 )
						{
							worksheetCount++;Jan = createOneSheet();
							Jan.Name = state_passed + " (Jan)";
							Jan.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Jan.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Jan.Cells[4,2].Value = "JANUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Jan.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Jan,row);
						if(columnId != "EBFValueof")
						{
							popluate (Jan,row,columnId);
						}
					}
					//Feb
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "02" && Agency_passed == row[2].ToString())					
					{
						FebSheet++;
						if (FebSheet ==1 )
						{
							worksheetCount++;Feb = createOneSheet();
							Feb.Name = state_passed + " (Feb)";
							Feb.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Feb.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Feb.Cells[4,2].Value = "FEBRUARY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Feb.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Feb,row);
						if(columnId != "EBFValueof")
						{
							popluate (Feb,row,columnId);
						}
					}
					//Mar
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "03" && Agency_passed == row[2].ToString())					
					{
						MarSheet++;
						if (MarSheet ==1 )
						{
							worksheetCount++;Mar = createOneSheet();
							Mar.Name = state_passed + " (Mar)";
							Mar.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Mar.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Mar.Cells[4,2].Value = "MARCH  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Mar.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Mar,row);
						if(columnId != "EBFValueof")
						{
							popluate (Mar,row,columnId);
						}
					}
					//Apr
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "04" && Agency_passed == row[2].ToString())					
					{
						AprSheet++;
						if (AprSheet ==1 )
						{
							worksheetCount++;Apr = createOneSheet();
							Apr.Name = state_passed + " (Apr)";
							Apr.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Apr.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Apr.Cells[4,2].Value = "APRIL  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Apr.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Apr,row);
						if(columnId != "EBFValueof")
						{
							popluate (Apr,row,columnId);
						}
					}
					//May
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "05" && Agency_passed == row[2].ToString())					
					{
						MaySheet++;
						if (MaySheet ==1 )
						{
							worksheetCount++;May = createOneSheet();
							May.Name = state_passed + " (May)";
							May.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							May.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							May.Cells[4,2].Value = "MAY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							May.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (May,row);
						if(columnId != "EBFValueof")
						{
							popluate (May,row,columnId);
						}
					}
					//Jun
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "06" && Agency_passed == row[2].ToString())					
					{
						JunSheet++;
						if (JunSheet ==1 )
						{
							worksheetCount++;Jun = createOneSheet();
							Jun.Name = state_passed + " (Jun)";
							Jun.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Jun.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Jun.Cells[4,2].Value = "JUNE  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Jun.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Jun,row);
						if(columnId != "EBFValueof")
						{
							popluate (Jun,row,columnId);
						}
					}
					//July
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "07" && Agency_passed == row[2].ToString())					
					{
						JulSheet++;
						if (JulSheet ==1 )
						{
							worksheetCount++;Jul = createOneSheet();
							Jul.Name = state_passed + " (Jul)";
							Jul.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Jul.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Jul.Cells[4,2].Value = "JULY  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Jul.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Jul,row);
						if(columnId != "EBFValueof")
						{
							popluate (Jul,row,columnId);
						}
					}
					//Aug
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "08" && Agency_passed == row[2].ToString())					
					{
						AugSheet++;
						if (AugSheet ==1 )
						{
							worksheetCount++;Aug = createOneSheet();
							Aug.Name = state_passed + " (Aug)";
							Aug.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Aug.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Aug.Cells[4,2].Value = "AUGUST  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Aug.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Aug,row);
						if(columnId != "EBFValueof")
						{
							popluate (Aug,row,columnId);
						}
					}//Sep
					if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "09" && Agency_passed == row[2].ToString())					
					{
						SepSheet++;
						if (SepSheet ==1 )
						{
							worksheetCount++;Sep = createOneSheet();
							Sep.Name = state_passed + " (Sep)";
							Sep.Cells[3,1].Value = "Region: " + dsshortname.Tables[0].Rows[0][2];
							Sep.Cells[4,1].Value = "State :" + dsshortname.Tables[0].Rows[0][0] + " - " + dsshortname.Tables[0].Rows[0][1];
							Sep.Cells[4,2].Value = "SEPTEMBER  " +CYMonthEnd.Substring(0,4)+ "  FISCAL YEAR  " + CYMonthEnd.Substring(0,4);
							Sep.Cells[35,1].Value = "STATE TOTAL ";
						}
						ebf_populate (Sep,row);
						if(columnId != "EBFValueof")
						{
							popluate (Sep,row,columnId);
						}
					}
					
					

				}//End foreach
			
			
		}

		

		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;

			AgencyArray.Clear();

			for ( int i=0;i<dt.Rows.Count;i++)
			{
				agencyId = dt.Rows[i][2].ToString().Trim();
				if (!AgencyArray.Contains(agencyId))
					AgencyArray.Add(agencyId);
			}


		}
		private void populate_Sheet(string Agency,DataView dv ,SAWorksheet sheet)
		{
			foreach (DataRowView row in dv)
			{
				int rowcount = dv.Count;
				//	month = Convert.ToInt32(row[FORCYMONTH].ToString().Trim);
				form_CellId = row[9].ToString();
				//form_CellId= form_CellId.Substring(10).Trim();
				string test = row["FORCYMONTH"].ToString().Substring(4).Trim();
				
				if (row["FORCYMONTH"].ToString().Substring(4).Trim() == "12")
				{
					switch(form_CellId.Substring(10).Trim())
					{
						case "10.A":sheet.Cells[9,2].Value = row[10].ToString();
							break;
					}
			}
			}
		}


	


		
		
		








		

		
		

		
		
















		
	

	

	


	
	






	

	

	

	

		
		
	
		private int getcolno(int month_passed)
		{
			int monthcheck = month_passed;
			if ( monthcheck ==12) return 2;
			if ( monthcheck ==11) return 1;
			if ( monthcheck ==10) return 1;
			if ( monthcheck ==9) return 11;
			if ( monthcheck ==8) return 10;
			if ( monthcheck ==7) return 9;
			if ( monthcheck ==6) return 8;
			if ( monthcheck ==5) return 7;
			if ( monthcheck ==4) return 6;
			if ( monthcheck ==3) return 5;
			if ( monthcheck ==2) return 4;
			if ( monthcheck ==1) return 3;
			else return 0;
		}
		

		protected void GetMonthList(String onMonth) 
		{
			tmpStr = new string[12];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				month_Count = cyMonth-9;
			else 
				month_Count = cyMonth+3;
			this.TimeList = onMonth + "," ;
			for(int i=1; i<month_Count; i++)
			{
				int pm = lookup.GetCYMonth(cm, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			tmpStr = this.TimeList.Split(new Char[] {','});
			return;
		}


		



							

							
		private void checkAgenciesforsubmission (string AgencyPassed, DataSet DatasetPassed)
		{
			string AgenciesSubmittedData= " Select sd.CellValue,ts.forcymonth, ts.oncymonth, sd.formcellId  " +
				"from dbo.TSubmission798 ts inner join " +
				"dbo.TSubmissionData798 sd on ts.SubmissionId = sd.SubmissionId " +
				"where ts.agencyid='" + AgencyPassed +"' and " +
				"ts.forcymonth =" + CYMonthEnd + 
				" and " +
				"ts.oncymonth = (select max(oncymonth) maxmonth from TSubmission798 "+
				"where agencyid =" + AgencyPassed + " and forcymonth=" + CYMonthEnd  +")"; 

			DataSet dsAgenciesSubmittedData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AgenciesSubmittedData);

			if (dsAgenciesSubmittedData.Tables[0].Rows.Count != 0)
			{
				//Calling function to query agency in that particular state
				//State_Agency_Data(AgencyPassed);
			}
			
		}
		
	

		







		



		



		
		
		

		





		private DataSet GetAgencyIdforStateOnly ( string State_ID_Passed)
		{			
			string sql_AgenicesforStateOnly = "select distinct APFW.ProgramId,APFW.AgencyId,P.Description,A.Name,A.State FROM " +
				"TAgency_Program_FormWhen APFW,TAgency A, TProgram P,TState S, TCYMonth CYM "+
				"WHERE APFW.AgencyId=A.AgencyId AND APFW.ProgramId=P.ProgramId "+
				"AND A.StateId=" + State_ID_Passed + " AND APFW.FormId in( '153') AND " +
				"APFW.ProgramId = 'CSFP' AND (APFW.cymonthstart <='" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "')" ;
			
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_AgenicesforStateOnly);

		}
		


		

		

		


		// To clear the rows Outline which is not used
		private void clearUsedRows ( int colCount,  SAWorksheet ActionSheet)
		{
			SAWorksheet CleanSheet;

			CleanSheet = ActionSheet;
			clearRow = colCount;
		
			for ( colCount=clearRow; colCount<14; colCount++)
			{
				CleanSheet.Cells[7,colCount+1].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
			}
		}

		private void secondSheetfooter()
		{
			xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
			xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
			xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
		}

		private string GetMonthAbbreviation (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return "JANUARY"; 
				case 2: return "FEBRUARY"; 
				case 3: return "MARCH"; 
				case 4: return "APRIL"; 
				case 5: return "MAY"; 
				case 6: return "JUNE"; 
				case 7: return "JULY"; 
				case 8: return "AUGUST"; 
				case 9: return "SEPTEMBER"; 
				case 10: return "OCTOBER"; 
				case 11: return "NOVEMBER"; 
				case 12: return "DECEMBER"; 
				default: return ""; 
			}
		}

		private SAWorksheet createOneSheet()
		{
			if ( worksheetCount > 1)
				//xlApp.Worksheets[worksheetCount-1].Copy();
				xlApp.Worksheets[1].Copy();

			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
			sheet.ShowGridlines = 0;
            //for ( int row = 14; row<39;row++)
            //{
            //    for (int col=2;col<7;col++)
            //    {
            //        sheet.Cells[row,col].Value = 0;
            //    }
            //}
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,2].Value = "";
			sheet.Cells[35,1].Value = "";
			
			

			

			
			//			// TIME AND DATE IN SHEET GENERATED
                    //sheet.Cells[1,7].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    //sheet.Cells[2,7].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

			//sheet.Name = SheetName;
			//			if (worksheetCount > 1)
			//				sheet.PageSetup.SetPrintTitleRows(1,7);

			return sheet;
		
		}



		protected override void GetTimeList() 
		{
			
			//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//			string reportHeader = timeStr;
			//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
			//
			//			timeArray = new string[DataColumnNumber];
			//			timeList = "";
			//			for(int i=0;i<DataColumnNumber;i++){
			//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
			//				timeList += timeArray[i] + "," ;
			//			}
			//
			//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}