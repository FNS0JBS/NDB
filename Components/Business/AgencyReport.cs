/*
 * AgencyReport
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/AgencyReport.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using Ndb8.DataAccess;
using Ndb8.Common;


namespace Ndb8.Business
{
	/// <summary>
	/// Summary description for AgencyReport.
	/// </summary>
	public class AgencyReport : DAO 
	{
		public const int SNP = 1;
		public const int CSFP = 2;
		public const int FSP_PROJ= 3;
		public const int FSP_INVENTORY = 4;
		public const int FSP_MAIL = 5;
		public const int FSP_RECON= 6;
		public const int FSP_SA = 7;
		public const int FSP_IMPLAGENCY = 8;

		public AgencyReport()
		{
		}

		public DataTable GetStates(int regionId, int stateId)
		{
			DataSet dsState;
			string sql = @"SELECT S.StateId, S.Name StateName, S.ShortName, R.Name RegionName FROM TState S
								INNER JOIN TRegion R ON S.RegionId = R.RegionId
								WHERE R.RegionId != -1";
			
			if(stateId != 0)
			{
				sql += @" AND S.StateId = @StateId" + " ORDER BY R.RegionId, StateId"; 
				SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@StateId", SqlDbType.Int)};
				parms[0].Value = stateId;
				dsState = Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
			}
			else 
			{
				if(regionId != 0 )
				{
					sql += @" AND R.RegionId = @RegionId" + " ORDER BY R.RegionId, StateId"; 
					SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@RegionId", SqlDbType.Int)};
					parms[0].Value = regionId;
					dsState = Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
				}
				else
				{
					sql += @" ORDER BY R.RegionId, StateId";
					dsState = Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				}
			}
			return dsState.Tables[0];
		}

		// Added by Francis on Dec.17,2007 for CER1454
		public DataTable GetPrograms()
		{
			DataSet dsProgram;
			string sql = @"SELECT DISTINCT P.ProgramId, P.Description FROM TProgram P
				INNER JOIN TProgram_Form PF ON PF.ProgramId = P.ProgramId
				WHERE FormId IS NOT NULL
				ORDER BY P.ProgramId";			
			
			dsProgram = Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			
			return dsProgram.Tables[0];
		}

		public DataSet GetAgency(int type, int stateId, string fiscalYear)
		{
			string sql = "";
			string fiscalStart;
			string fiscalEnd;

			if (fiscalYear.Equals("All"))
			{
				fiscalStart ="000000";
				fiscalEnd = "999999";
			}
			else
			{
				fiscalStart = Convert.ToString((Convert.ToInt32(fiscalYear) -1)) + "10";
				fiscalEnd = fiscalYear + "09";
			}
			switch(type)
			{
				case SNP:
                    //CR 2538
                    //              sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber,ISNULL(DA.DistributionAgencyId, '') DACode, A.Name, A.Address1, A.Address2, A.Address3, A.Address4,  
                    //A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
                    //P.Description, P.MainProgramId, RIGHT(APW.CYMonthStart,2)+'/'+LEFT(APW.CYMonthStart,4) StartDate,  RIGHT(APW.CYMonthEnd, 2)+'/'+LEFT(APW.CYMonthEnd,4) EndDate
                    //FROM TAgency A INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
                    //INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId AND AP.ProgramId = APW.ProgramId 
                    //INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
                    //INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId AND AP.ProgramId = L.ProgramId AND L.CYMonthStart <= @fiscalEnd AND L.CYMonthEnd >= @fiscalStart
                    //LEFT JOIN TDistributionAgency DA ON AP.AgencyId = DA.AgencyId AND AP.ProgramId = DA.ProgramId
                    //WHERE AP.ProgramId NOT like 'FSP.%' AND P.Description NOT like '***%' AND A.StateId = @StateId 
                    //ORDER BY P.MainProgramId, P.Description, A.AgencyId ASC, DACode DESC";
                    sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, A.UEI UEI,ISNULL(DA.DistributionAgencyId, '') DACode, A.Name, A.Address1, A.Address2, A.Address3, A.Address4,  
                    A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
                    P.Description, P.MainProgramId, RIGHT(APW.CYMonthStart,2)+'/'+LEFT(APW.CYMonthStart,4) StartDate,  RIGHT(APW.CYMonthEnd, 2)+'/'+LEFT(APW.CYMonthEnd,4) EndDate
                    FROM TAgency A INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
                    INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId AND AP.ProgramId = APW.ProgramId 
                    INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
                    INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId AND AP.ProgramId = L.ProgramId AND L.CYMonthStart <= @fiscalEnd AND L.CYMonthEnd >= @fiscalStart
                    LEFT JOIN TDistributionAgency DA ON AP.AgencyId = DA.AgencyId AND AP.ProgramId = DA.ProgramId
                    WHERE AP.ProgramId NOT like 'FSP.%' AND P.Description NOT like '***%' AND A.StateId = @StateId 
                    ORDER BY P.MainProgramId, P.Description, A.AgencyId ASC, DACode DESC";
                    break;

				case CSFP:
					//sql = @"SELECT A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City + ', ' + A.State + ' ' + 
					//	CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
					//	'PHONE ' + '('+LEFT(A.PhoneNumber,3)+') '+SUBSTRING(A.PhoneNumber,4,3)+'-'+RIGHT(A.PhoneNumber,4) Phone
					//	FROM TAgency A INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
					//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//	AND AAT.AgencyTypeId = 'LA' AND AAT.CYMonthStart <= @fiscalEnd AND AAT.CYMonthEnd >= @fiscalStart
					//	WHERE AP.ProgramId = 'CSFP' AND A.StateId = @StateId
					//	ORDER BY A.AgencyId";
                    sql = @"SELECT A.AgencyId AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City + ', ' + A.State + ' ' + 
						CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
						'PHONE ' + '('+LEFT(A.PhoneNumber,3)+') '+SUBSTRING(A.PhoneNumber,4,3)+'-'+RIGHT(A.PhoneNumber,4) Phone
						FROM TAgency A INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
						INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						AND AAT.AgencyTypeId = 'LA' AND AAT.CYMonthStart <= @fiscalEnd AND AAT.CYMonthEnd >= @fiscalStart
						WHERE AP.ProgramId = 'CSFP' AND A.StateId = @StateId
						ORDER BY A.AgencyId";
                    break;

				case FSP_PROJ:
				case FSP_MAIL:
				case FSP_RECON:
				case FSP_SA:
					//sql = @"SELECT A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4,
					//	A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
					//	RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
					//	FROM TAgency A 
					//	INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
					//	AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
					//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//	WHERE APFW.ProgramId LIKE 'FSP.%' AND A.StateId = @StateId AND ";
                    sql = @"SELECT A.AgencyId AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4,
						A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
						RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
						FROM TAgency A 
						INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
						AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
						INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						WHERE APFW.ProgramId LIKE 'FSP.%' AND A.StateId = @StateId AND ";
                    if (type == FSP_PROJ)
						sql += @"APFW.FormId IN('388A','101') AND AAT.AgencyTypeId = 'PROJ'";
					else if(type == FSP_MAIL)
						sql += @"APFW.FormId IN('259') AND AAT.AgencyTypeId = 'MAIL'";
					else if(type == FSP_RECON)
						sql += @"APFW.FormId IN('46') AND AAT.AgencyTypeId = 'RECON'";
					else if(type == FSP_SA)
						sql += @"AAT.AgencyTypeId = 'SA'";
					//sql += @" GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip ORDER BY A.AgencyId"; cr 2540
                    sql += @" GROUP BY A.AgencyId, A.UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip ORDER BY A.AgencyId";
                    break;

				case FSP_INVENTORY:
					//sql = @"SELECT A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, AAT.InventoryTypeId,
					//		A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
					//		RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
					//		FROM TAgency A 
					//		INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
					//		AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
					//		INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//		WHERE APFW.ProgramId LIKE 'FSP.%' AND APFW.FormId IN( '250') AND A.StateId = @StateId AND AAT.AgencyTypeId = 'INVPT' 
					//		GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip, AAT.InventoryTypeId
					//		ORDER BY A.AgencyId";
                    sql = @"SELECT A.AgencyId AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, AAT.InventoryTypeId,
							A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
							FROM TAgency A 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId LIKE 'FSP.%' AND APFW.FormId IN( '250') AND A.StateId = @StateId AND AAT.AgencyTypeId = 'INVPT' 
							GROUP BY A.AgencyId, A.UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip, AAT.InventoryTypeId
							ORDER BY A.AgencyId";
                    break;
				case FSP_IMPLAGENCY:
					if (fiscalYear.Equals("All"))
					{
						//sql = @"SELECT A.AgencyId  AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, 
						//	A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
						//	RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
						//	FROM TAgency A 
						//	INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							
						//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						//	WHERE APFW.ProgramId = 'SNAP-ED' AND APFW.FormId IN( '759') AND A.StateId = @StateId  
						//	GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip
						//	ORDER BY A.AgencyId";
                        sql = @"SELECT A.AgencyId  AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, 
							A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
							FROM TAgency A 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId = 'SNAP-ED' AND APFW.FormId IN( '759') AND A.StateId = @StateId  
							GROUP BY A.AgencyId, A.UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip
							ORDER BY A.AgencyId";

                    }
					else
					{
						//sql = @"SELECT A.AgencyId  AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, 
						//	A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
						//	RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
						//	FROM TAgency A 
						//	INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
						//	AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
						//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						//	WHERE APFW.ProgramId = 'SNAP-ED' AND APFW.FormId IN( '759') AND A.StateId = @StateId  
						//	GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip
						//	ORDER BY A.AgencyId";
                        sql = @"SELECT A.AgencyId  AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, 
							A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
							FROM TAgency A 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId = 'SNAP-ED' AND APFW.FormId IN( '759') AND A.StateId = @StateId  
							GROUP BY A.AgencyId, A.UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip
							ORDER BY A.AgencyId";

                    }
					break;
			}

			SqlParameter[] parms = new SqlParameter[] {	new SqlParameter("@StateId", SqlDbType.Int),
														new SqlParameter("@fiscalStart", SqlDbType.Int),
														new SqlParameter("@fiscalEnd", SqlDbType.Int)};
			parms[0].Value = stateId;
			parms[1].Value = fiscalStart;
			parms[2].Value = fiscalEnd;

			return Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString(), parms);
		}


		public DataSet GetAgencyByProgram(int type, string programId, int stateId, int regionId, string fiscalYear)
		{
			string sql = "";
			string fiscalStart = Convert.ToString((Convert.ToInt32(fiscalYear) -1)) + "10";
			string fiscalEnd = fiscalYear + "09";

			switch(type)
			{
				case SNP:
					//sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, 
					//	A.Name, 
					//	A.State, 
					//	R.Name RegionName, 
					//	P.Description, P.MainProgramId, RIGHT(APW.CYMonthStart,2)+'/'+LEFT(APW.CYMonthStart,4) StartDate,  RIGHT(APW.CYMonthEnd, 2)+'/'+LEFT(APW.CYMonthEnd,4) EndDate
					//	FROM TAgency A 
					//	INNER JOIN TState S ON A.StateId = S.StateId 
					//	INNER JOIN TRegion R on R.RegionId = S.RegionId 
					//	INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
					//	INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId AND AP.ProgramId = APW.ProgramId 
					//	INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
					//	INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId AND AP.ProgramId = L.ProgramId AND L.CYMonthStart <= @fiscalEnd AND L.CYMonthEnd >= @fiscalStart
					//	LEFT JOIN TDistributionAgency DA ON AP.AgencyId = DA.AgencyId AND AP.ProgramId = DA.ProgramId
					//	WHERE AP.ProgramId NOT like 'FSP.%' AND P.Description NOT like '***%' 
					//	AND AP.ProgramId = @ProgramId 
					//	AND (nullif(@StateId,0) is null or A.StateId = @StateId) 
					//	AND (nullif(@RegionId,0) is null or S.RegionId = @RegionId) 
					//	AND S.RegionId <> -1 
					//	ORDER BY P.MainProgramId, P.Description, A.AgencyId ASC";
                    sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, A.UEI UEI, 
						A.Name, 
						A.State, 
						R.Name RegionName, 
						P.Description, P.MainProgramId, RIGHT(APW.CYMonthStart,2)+'/'+LEFT(APW.CYMonthStart,4) StartDate,  RIGHT(APW.CYMonthEnd, 2)+'/'+LEFT(APW.CYMonthEnd,4) EndDate
						FROM TAgency A 
						INNER JOIN TState S ON A.StateId = S.StateId 
						INNER JOIN TRegion R on R.RegionId = S.RegionId 
						INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
						INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId AND AP.ProgramId = APW.ProgramId 
						INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
						INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId AND AP.ProgramId = L.ProgramId AND L.CYMonthStart <= @fiscalEnd AND L.CYMonthEnd >= @fiscalStart
						LEFT JOIN TDistributionAgency DA ON AP.AgencyId = DA.AgencyId AND AP.ProgramId = DA.ProgramId
						WHERE AP.ProgramId NOT like 'FSP.%' AND P.Description NOT like '***%' 
						AND AP.ProgramId = @ProgramId 
						AND (nullif(@StateId,0) is null or A.StateId = @StateId) 
						AND (nullif(@RegionId,0) is null or S.RegionId = @RegionId) 
						AND S.RegionId <> -1 
						ORDER BY P.MainProgramId, P.Description, A.AgencyId ASC";


                    break;

				case CSFP:
					//sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, 
					//	A.Name, 
					//	A.State, 
					//	R.Name RegionName, 
					//	P.Description, P.MainProgramId 						
					//	FROM TAgency A 
					//	INNER JOIN TState S ON A.StateId = S.StateId 
					//	INNER JOIN TRegion R on R.RegionId = S.RegionId 
					//	INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
					//	INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
					//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//	AND AAT.AgencyTypeId = 'LA' AND AAT.CYMonthStart <= @fiscalEnd AND AAT.CYMonthEnd >= @fiscalStart
					//	AND (nullif(@ProgramId,'') is null or AP.ProgramId = @ProgramId) 
					//	AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
					//	AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) 
					//	AND S.RegionId <> -1 
					//	ORDER BY P.MainProgramId, 
					//	P.Description, A.AgencyId ASC";
                    sql = @"SELECT A.AgencyId, A.AgencyId AgencyCode, A.UEI UEI, 
						A.Name, 
						A.State, 
						R.Name RegionName, 
						P.Description, P.MainProgramId 						
						FROM TAgency A 
						INNER JOIN TState S ON A.StateId = S.StateId 
						INNER JOIN TRegion R on R.RegionId = S.RegionId 
						INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId 
						INNER JOIN TProgram P ON AP.ProgramId = P.ProgramId 
						INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						AND AAT.AgencyTypeId = 'LA' AND AAT.CYMonthStart <= @fiscalEnd AND AAT.CYMonthEnd >= @fiscalStart
						AND (nullif(@ProgramId,'') is null or AP.ProgramId = @ProgramId) 
						AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
						AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) 
						AND S.RegionId <> -1 
						ORDER BY P.MainProgramId, 
						P.Description, A.AgencyId ASC";
                    break;

				//case FSP_PROJ:
				//case FSP_MAIL:
				//case FSP_RECON:
				case FSP_SA:
				if(programId.Equals("SNAP-ED"))
						//sql = @"SELECT APFW.ProgramId, 
						//	A.AgencyId,
						//	A.State, 
						//	R.Name RegionName,
						//	A.AgencyId AgencyCode, 
						//	(CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, 
						//	A.Name, 							
						//	RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop 
						//	FROM TAgency A 
						//	INNER JOIN TState S ON A.StateId = S.StateId 
						//	INNER JOIN TRegion R on R.RegionId = S.RegionId 
						//	INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
						//	AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
						//	INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
						//	WHERE APFW.ProgramId = 'SNAP-ED' 
						//	AND (nullif(@ProgramId,'') is null or APFW.ProgramId = @ProgramId) 
						//	AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
						//	AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) AND AAT.AgencyTypeId = 'IMPA'
						//	GROUP BY APFW.ProgramId, A.AgencyId, A.DunsNumber, A.Name, A.State, R.Name ORDER BY APFW.ProgramId, A.AgencyId";
                    sql = @"SELECT APFW.ProgramId, 
							A.AgencyId,
							A.State, 
							R.Name RegionName,
							A.AgencyId AgencyCode, 
							A.UEI UEI, 
							A.Name, 							
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop 
							FROM TAgency A 
							INNER JOIN TState S ON A.StateId = S.StateId 
							INNER JOIN TRegion R on R.RegionId = S.RegionId 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId = 'SNAP-ED' 
							AND (nullif(@ProgramId,'') is null or APFW.ProgramId = @ProgramId) 
							AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
							AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) AND AAT.AgencyTypeId = 'IMPA'
							GROUP BY APFW.ProgramId, A.AgencyId, A.UEI, A.Name, A.State, R.Name ORDER BY APFW.ProgramId, A.AgencyId";
																																		
				else
				{
					//sql = @"SELECT APFW.ProgramId, 
					//		A.AgencyId,
					//		A.State, 
					//		R.Name RegionName,
					//		A.AgencyId AgencyCode, 
					//		(CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, 
					//		A.Name, 							
					//		RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop 
					//		FROM TAgency A 
					//		INNER JOIN TState S ON A.StateId = S.StateId 
					//		INNER JOIN TRegion R on R.RegionId = S.RegionId 
					//		INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
					//		AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
					//		INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//		WHERE APFW.ProgramId LIKE 'FSP.%' 
					//		AND (nullif(@ProgramId,'') is null or APFW.ProgramId = @ProgramId) 
					//		AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
					//		AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) AND ";

                        sql = @"SELECT APFW.ProgramId, 
							A.AgencyId,
							A.State, 
							R.Name RegionName,
							A.AgencyId AgencyCode, 
							A.UEI UEI, 
							A.Name, 							
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop 
							FROM TAgency A 
							INNER JOIN TState S ON A.StateId = S.StateId 
							INNER JOIN TRegion R on R.RegionId = S.RegionId 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd 
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId LIKE 'FSP.%' 
							AND (nullif(@ProgramId,'') is null or APFW.ProgramId = @ProgramId) 
							AND (nullif(@StateID,0) is null or A.StateId = @StateID) 
							AND (nullif(@RegionID,0) is null or S.RegionId = @RegionID) AND ";
                        if (type == FSP_PROJ)
						sql += @"APFW.FormId IN('388A','101') AND AAT.AgencyTypeId = 'PROJ'";
					else if(type == FSP_MAIL)
						sql += @"APFW.FormId IN('259') AND AAT.AgencyTypeId = 'MAIL'";
					else if(type == FSP_RECON)
						sql += @"APFW.FormId IN('46') AND AAT.AgencyTypeId = 'RECON'";
					else if(type == FSP_SA)
						sql += @"AAT.AgencyTypeId = 'SA'"; 
					sql += @" GROUP BY APFW.ProgramId, A.AgencyId, A.UEI, A.Name, A.State, R.Name ORDER BY APFW.ProgramId, A.AgencyId";
				}
					break;

				case FSP_INVENTORY:
					//sql = @"SELECT A.AgencyId AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, AAT.InventoryTypeId,
					//		A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
					//		RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
					//		FROM TAgency A 
					//		INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
					//		AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
					//		INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
					//		WHERE APFW.ProgramId LIKE 'FSP.%' AND APFW.FormId IN( '250') AND A.StateId = @StateId AND AAT.AgencyTypeId = 'INVPT' 
					//		GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip, AAT.InventoryTypeId
					//		ORDER BY A.AgencyId";

                    sql = @"SELECT A.AgencyId AgencyCode, A.UEI UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, AAT.InventoryTypeId,
							A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
							FROM TAgency A 
							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
							WHERE APFW.ProgramId LIKE 'FSP.%' AND APFW.FormId IN( '250') AND A.StateId = @StateId AND AAT.AgencyTypeId = 'INVPT' 
							GROUP BY A.AgencyId, A.UEI, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip, AAT.InventoryTypeId
							ORDER BY A.AgencyId";
                    break;
//				case FSP_IMPLAGENCY:
//					sql = @"SELECT LEFT(A.AgencyId, 2)+'-'+SUBSTRING(A.AgencyId, 3, 3)+'-'+RIGHT(A.AgencyId, 2) AgencyCode, (CASE DUNSNumber WHEN '' THEN '' ELSE LEFT(A.DUNSNumber, 2)+'-'+SUBSTRING(A.DUNSNumber, 3, 3)+'-'+RIGHT(A.DUNSNumber, 4) END) DUNSNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4,
//							A.City + ', ' + A.State + ' ' + CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END CityStateZip, 
//							RIGHT(MIN(APFW.CYMonthStart),2)+'/'+LEFT(MIN(APFW.CYMonthStart),4) Start, RIGHT(MIN(APFW.CYMonthEnd),2)+'/'+LEFT(MIN(APFW.CYMonthEnd),4) Stop
//							FROM TAgency A 
//							INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId 
//							AND @fiscalStart BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd
//							INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
//							WHERE APFW.ProgramId = 'SNAP-ED' AND APFW.FormId IN( '759') AND A.StateId = @StateId  
//							GROUP BY A.AgencyId, A.DunsNumber, A.Name, A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, A.Zip
//							ORDER BY A.AgencyId";
//					break;
			}

			SqlParameter[] parms = new SqlParameter[] {	new SqlParameter("@StateId", SqlDbType.Int),
														  new SqlParameter("@fiscalStart", SqlDbType.Int),
														  new SqlParameter("@fiscalEnd", SqlDbType.Int),
														new SqlParameter("@RegionId", SqlDbType.Int),
														new SqlParameter("@ProgramId", SqlDbType.VarChar)};
			parms[0].Value = stateId;
			parms[1].Value = fiscalStart;
			parms[2].Value = fiscalEnd;
			parms[3].Value = regionId;
			parms[4].Value = programId;

			return Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString(), parms);
		}

		//public DataSet GetAgencyCount(int type, int locationId, string fiscalYear)
		public DataSet GetAgencyCount(int type, string fiscalYear)
		{
			StringBuilder sql = new StringBuilder(@"");
			string fiscalStart;
			string fiscalEnd;

			if (fiscalYear.Equals("All"))
			{
				fiscalStart ="000000";
				fiscalEnd = "999999";
			}
			else
			{
				fiscalStart = Convert.ToString((Convert.ToInt32(fiscalYear) -1)) + "10";
				fiscalEnd = fiscalYear + "09";
			}
			//string fiscalStart = Convert.ToString((Convert.ToInt32(fiscalYear) -1)) + "10";
			//string fiscalEnd = fiscalYear + "09";

			switch(type)
			{
				case FSP_INVENTORY:
				case FSP_MAIL:
				case FSP_PROJ:
				case FSP_RECON:
				case FSP_SA:
					sql = new StringBuilder(@"
							SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Name, COUNT(DISTINCT A.AgencyId)
							FROM TAgency A 
								 INNER JOIN TAgency_Program_FormWhen APFW
									        ON A.AgencyId = APFW.AgencyId 
											AND $fiscalStart$ BETWEEN APFW.CYMonthStart and APFW.CYMonthEnd
								 INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
								 INNER JOIN (SELECT RegionId, StateId, Name
											 FROM TState $locationSQL$) S ON A.StateId = S.StateId
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId
							WHERE APFW.ProgramId LIKE 'FSP.%' 
							$formIdSQL$
							AND AAT.AgencyTypeId = $agencyTypeIdSQL$
							GROUP BY R.RegionId, R.Name, R.Shortname, S.StateId, S.Name
							ORDER BY R.RegionId, S.StateId
						  ");
					break;
				case FSP_IMPLAGENCY:
					sql = new StringBuilder(@"
							SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Name, COUNT(DISTINCT A.AgencyId)
							FROM TAgency A 
								 INNER JOIN TAgency_Program_FormWhen APFW
									        ON A.AgencyId = APFW.AgencyId 
											AND $fiscalStart$ BETWEEN APFW.CYMonthStart and APFW.CYMonthEnd
								 INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
								 INNER JOIN (SELECT RegionId, StateId, Name
											 FROM TState $locationSQL$) S ON A.StateId = S.StateId
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId
							WHERE APFW.ProgramId = 'SNAP-ED'
							$formIdSQL$
							AND AAT.AgencyTypeId = $agencyTypeIdSQL$
							GROUP BY R.RegionId, R.Name, R.Shortname, S.StateId, S.Name
							ORDER BY R.RegionId, S.StateId
						  ");
					break;


				case SNP:
					sql = new StringBuilder(@"
							SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Name, COUNT(A.AgencyId)
							FROM TAgency A
								 INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId
								 INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId
																	AND AP.ProgramId = APW.ProgramId
								 INNER JOIN TProgram P ON P.ProgramId = AP.ProgramId
								 INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId
															  AND AP.ProgramId = L.ProgramId
								 INNER JOIN (SELECT RegionId, StateId, Name
											 FROM TState $locationSQL$) S ON A.StateId = S.StateId
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId
							WHERE AP.ProgramId NOT LIKE 'FSP.%'
							AND L.CYMonthStart <= $fiscalEnd$
							AND L.CYMonthEnd >= $fiscalStart$
							AND R.RegionId <> -1
							GROUP BY R.RegionId, R.Name, R.Shortname, S.StateId, S.Name
							ORDER BY R.RegionId, S.StateId
						  ");
					break;

				case CSFP:	
					sql = new StringBuilder(@"
							SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Name, COUNT(A.AgencyId)
							FROM TAgency A
								 INNER JOIN TAgency_Program AP ON A.AGencyId = AP.AgencyId
								 INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
								 INNER JOIN (SELECT RegionId, StateId, Name
											 FROM TState $locationSQL$) S ON A.StateId = S.StateId
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId
							WHERE AP.ProgramId = 'CSFP'
							AND AAT.AgencyTypeId = 'LA'
							AND AAT.CYMonthStart <= 200509
							AND AAT.CYMonthEnd >= 200410
							GROUP BY R.RegionId, R.Name, R.Shortname, S.StateId, S.Name
							ORDER BY R.RegionId, S.StateId
						  ");
					break;
			}

			
			sql.Replace("$fiscalStart$", fiscalStart);
			sql.Replace("$fiscalEnd$", fiscalEnd);
//			if (locationId < 0)
//				sql.Replace("$locationSQL$", "WHERE RegionId = " + locationId.ToString());
//			else
//				sql.Replace("$locationSQL$", "WHERE RegionId = (SELECT RegionId FROM TState WHERE StateId = " + locationId.ToString());
			sql.Replace("$locationSQL$", "");


			switch(type)
			{
				case FSP_INVENTORY:	sql.Replace("$formIdSQL$", "AND APFW.FormId IN ('250')");
									sql.Replace("$agencyTypeIdSQL$", "'INVPT'");
									break;
				case FSP_MAIL:		sql.Replace("$formIdSQL$", "AND APFW.FormId IN ('259')");
									sql.Replace("$agencyTypeIdSQL$", "'MAIL'");
									break;
				case FSP_PROJ:		sql.Replace("$formIdSQL$", "AND APFW.FormId IN ('388A','101')");
									sql.Replace("$agencyTypeIdSQL$", "'PROJ'");
									break;
				case FSP_RECON:		sql.Replace("$formIdSQL$", "AND APFW.FormId IN ('46')");
									sql.Replace("$agencyTypeIdSQL$", "'RECON'");
									break;
				case FSP_SA:		sql.Replace("$formIdSQL$", "");
									sql.Replace("$agencyTypeIdSQL$", "'SA'");
									break;
				case FSP_IMPLAGENCY:		sql.Replace("$formIdSQL$", "");
											sql.Replace("$agencyTypeIdSQL$", "'IMPA'");
											break;
//				case SNP:
//					break;
//
//				case CSFP:
//					break;
			}


			return Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

		//public DataSet GetAgencyCount(int type, int locationId, string fiscalYear)
		public DataSet GetProgramCount(int type, string fiscalYear)
		{
			StringBuilder sql = new StringBuilder(@"");
			string fiscalStart = Convert.ToString((Convert.ToInt32(fiscalYear) -1)) + "10";
			string fiscalEnd = fiscalYear + "09";

			switch(type)
			{
				case FSP_SA:

					sql = new StringBuilder(@"
							SELECT APFW.ProgramId, 
							S.Name, COUNT(DISTINCT A.AgencyId)
							FROM TAgency A 
								INNER JOIN TAgency_Program_FormWhen APFW
								ON A.AgencyId = APFW.AgencyId 
								AND $fiscalStart$ BETWEEN APFW.CYMonthStart and APFW.CYMonthEnd
								INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
								INNER JOIN (SELECT RegionId, StateId, Name
								FROM TState) S ON A.StateId = S.StateId
								INNER JOIN TRegion R ON R.RegionId = S.RegionId
								WHERE (APFW.ProgramId LIKE 'FSP.%' AND AAT.AgencyTypeId ='SA') 
								or (APFW.ProgramId = 'SNAP-ED' and AAT.AgencyTypeId ='IMPA')
								GROUP BY APFW.ProgramId, 
								S.Name
								ORDER BY 
								APFW.ProgramId, 
								S.Name
						  ");
					break;
				
				case SNP:
					sql = new StringBuilder(@"
							SELECT AP.ProgramId, S.Name, COUNT(A.AgencyId)
							FROM TAgency A
								 INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId
								 INNER JOIN TAgency_ProgramWhen APW ON AP.AgencyId = APW.AgencyId
																	AND AP.ProgramId = APW.ProgramId
								 INNER JOIN TProgram P ON P.ProgramId = AP.ProgramId
								 INNER JOIN TLetterOfCredit L ON AP.AgencyId = L.AgencyId
															  AND AP.ProgramId = L.ProgramId
								 INNER JOIN (SELECT RegionId, StateId, Name
											 FROM TState) S ON A.StateId = S.StateId
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId 
							LEFT JOIN TDistributionAgency DA ON AP.AgencyId = DA.AgencyId AND AP.ProgramId = DA.ProgramId 
							WHERE AP.ProgramId NOT LIKE 'FSP.%'
							AND L.CYMonthStart <= $fiscalEnd$
							AND L.CYMonthEnd >= $fiscalStart$
							AND R.RegionId <> -1
							GROUP BY AP.ProgramId, S.Name
							ORDER BY AP.ProgramId, S.Name
						  ");
					break;

				case CSFP:	
					sql = new StringBuilder(@"
							SELECT AP.ProgramId, S.Name, COUNT(A.AgencyId)
							FROM TAgency A
								 INNER JOIN TAgency_Program AP ON A.AGencyId = AP.AgencyId 
								 INNER JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId 
								 INNER JOIN (SELECT RegionId, StateId, Name 
											 FROM TState) S ON A.StateId = S.StateId 
								 INNER JOIN TRegion R ON R.RegionId = S.RegionId 
							WHERE AAT.AgencyTypeId = 'LA' 
							AND AAT.CYMonthStart <= $fiscalEnd$ 
							AND AAT.CYMonthEnd >= $fiscalStart$ 
							AND R.RegionId <> -1 
							GROUP BY AP.ProgramId, S.Name 
							ORDER BY AP.ProgramId, S.Name
						  ");
					break;
			}

			
			sql.Replace("$fiscalStart$", fiscalStart);
			sql.Replace("$fiscalEnd$", fiscalEnd);
			//			if (locationId < 0)
			//				sql.Replace("$locationSQL$", "WHERE RegionId = " + locationId.ToString());
			//			else
			//				sql.Replace("$locationSQL$", "WHERE RegionId = (SELECT RegionId FROM TState WHERE StateId = " + locationId.ToString());
			//sql.Replace("$locationSQL$", "");


			


			return Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}
	}
}
