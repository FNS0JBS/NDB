/*
 * NdbReportManager
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/NdbReportManager.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;
using Ndb8.DataAccess;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbReportManager.
	/// </summary>
	public class NdbReportManager : DAO {

		public NdbReportManager() {
		} 
 
		public DataSet GetReportList() {
			string sql = @"
SELECT 'ALL' ReportId, 'All Reports' Display
UNION ALL
SELECT DISTINCT R.ReportId ReportId, ISNULL(R.Name, '') Display FROM TReport R INNER JOIN TUserReport U ON R.ReportId = U.ReportId ORDER BY ReportId
			";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		/*
				public DataSet GetDatabaseList(string userId) 
				{
					string sql = @"
		SELECT DB.NdbDatabaseId Display, DB.NdbDatabaseId 
		FROM TNdbDatabase DB
		INNER JOIN TUserGroup_NdbDatabase UGDB ON UGDB.NdbDatabaseId = DB.NdbDatabaseId
		INNER JOIN TUser_UserGroup UUG ON UGDB.UserGroupId = UUG.UserGroupId
		WHERE UserId = @userId
					";
					SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
					parms[0].Value = userId;
					return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
				}
		*/

		public DataSet GetShareReportSpecification() {
			string sql = @"
SELECT UserReportId, ReportId, UserReportName,  CASE IsSharable WHEN 1 THEN 'Yes' ELSE 'No' END IsSharable, UserId, CASE WHEN LEN(Description)<50 THEN Description ELSE LEFT(Description,50) END Description, UpdateDateTime
FROM TUserReport
WHERE IsSharable = 1
ORDER BY ReportId
			";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetShareReportSpecification(string reportId) {
			string sql = @"
SELECT UserReportId, ReportId, UserReportName, CASE WHEN LEN(Description)<50 THEN Description ELSE LEFT(Description,50) END Description,CASE IsSharable WHEN 1 THEN 'Yes' ELSE 'No' END IsSharable, UserId,  UpdateDateTime
FROM TUserReport
WHERE IsSharable = 1 AND ReportId = @reportId
ORDER BY ReportId
			";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@reportId", SqlDbType.VarChar, 10)};
			parms[0].Value = reportId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}


		public DataSet GetShareReportSpecification(string reportId, string userId, string dateTime, DateTime dt, DateTime dt1,DateTime dt2) 
		{
			StringBuilder sql= new StringBuilder( @"
	SELECT UserReportId, ReportId, UserReportName, CASE WHEN LEN(Description)<50 THEN Description ELSE LEFT(Description,50) END Description,CASE IsSharable WHEN 1 THEN 'Yes' ELSE 'No' END IsSharable, UserId,  UpdateDateTime
	FROM TUserReport
	WHERE IsSharable = 1 

	$REPORT$
	$USER$
	$DATE$

	ORDER BY ReportId,UpdateDateTime
			");
			/*SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@reportId", SqlDbType.VarChar, 10)};
			parms[0].Value = reportId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);*/
	
	string[] btw = new string[2];
	if (reportId == "ALL")
		sql.Replace("$REPORT$", "");
	else sql.Replace("$REPORT$", " AND ReportId = '" + reportId+"'");
	if (userId=="")
		sql.Replace("$USER$", "");
	else sql.Replace("$USER$", " AND UserId LIKE '" +userId+"'");
	if (dt.Year==1800 && dt1.Year==1800)
		sql.Replace("$DATE$", "");
	else
		if(dateTime.Length==4)
		{sql.Replace("$DATE$", " AND YEAR(UpdateDateTime) = '" +dt.Year+"'");}
	else
	if(dateTime.Length==6)
		{sql.Replace("$DATE$", " AND YEAR(UpdateDateTime) = '" +dt.Year+"' AND MONTH(UpdateDateTime)= '"+dt.Month+"'");}
		
	else
		if(dateTime.Length>6)
	{
	sql.Replace("$DATE$", " AND UpdateDateTime >='"+dt1+"' AND UpdateDateTime <='"+ dt2+"'");}
	
	 
		
	
	return SqlAccess.ExecuteDataset(con,CommandType.Text,sql.ToString());			}
	
 

		public DataSet GetMyReportSpecification(string userId) {
			string sql = @"
SELECT UserReportId, ReportId, UserReportName, CASE WHEN LEN(Description)<50 THEN Description ELSE LEFT(Description,50) END Description,CASE IsSharable WHEN 1 THEN 'Yes' ELSE 'No' END IsSharable, UserId, UpdateDateTime
FROM TUserReport
WHERE UserId = @userId
ORDER BY ReportId
			";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parms[0].Value = userId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetMyReportSpecification(string userId, string reportId) {
			string sql = @"
		SELECT UserReportId, ReportId, UserReportName,CASE WHEN LEN(Description)<50 THEN Description ELSE LEFT(Description,50) END Description, CASE IsSharable WHEN 1 THEN 'Yes' ELSE 'No' END IsSharable, UserId, UpdateDateTime
		FROM TUserReport
		WHERE UserId = @userId 
		ORDER BY ReportId
			";
			SqlParameter[] parms = new SqlParameter[] {
			new SqlParameter("@userId", SqlDbType.VarChar, 10), 
			//new SqlParameter("@reportId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = userId;
			//parms[1].Value = reportId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetReportSpecs(string userId, string reportId, string userReportName){
			string sql = "SELECT UserReportId, UserId, IsSharable FROM TUserReport " +
				         "WHERE (UserId = @UserId OR IsSharable = 1 ) " +
						 "AND ReportId = @ReportId " + 
				         "AND UserReportName = @UserReportName " +
				         "ORDER BY IsSharable DESC";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@UserId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@ReportId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@UserReportName", SqlDbType.VarChar, 50)
													  };
			parms[0].Value = userId;  
			parms[1].Value = reportId;
			parms[2].Value = userReportName;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public void insertUserReport(string userId, string reportId, string userReportName, int isSharable, string timeList, string locationList,
			string elementList, string ratio, string description) {
			string sql = @"
				INSERT TUserReport (UserId, ReportId, UserReportName, IsSharable, TimeList, LocationList, ElementList, Ratio, Description)
				       VALUES(@userId, @reportId, @userReportName, @isSharable, @timeList, @locationList, @elementList, @ratio, @description)
				";

			SqlParameter[] parms = new SqlParameter[] { 
														  new SqlParameter("@userId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@reportId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@userReportName", SqlDbType.VarChar, 50),
														  new SqlParameter("@isSharable", SqlDbType.Bit , 1),
														  new SqlParameter("@timeList", SqlDbType.VarChar, 100),
														  new SqlParameter("@locationList", SqlDbType.VarChar, 100),
														  new SqlParameter("@elementList", SqlDbType.VarChar, 800),
														  new SqlParameter("@ratio", SqlDbType.Int, 4),
														  new SqlParameter("@description", SqlDbType.VarChar, 500)
													  };
			parms[0].Value = userId;
			parms[1].Value = reportId;
			parms[2].Value = userReportName;
			parms[3].Value = isSharable;
			parms[4].Value = timeList;
			parms[5].Value = locationList;
			parms[6].Value = elementList;
			if (ratio.Length > 0)
				parms[7].Value = Convert.ToInt32(ratio);
			else
				parms[7].Value  = DBNull.Value ;
			parms[8].Value = description;
			SqlAccess.ExecuteNonQuery (con, CommandType.Text, sql, parms);
		}


		public void updateUserReport(string userReportId, string userId, string reportId, int isSharable, 
			string timeList, string locationList, string elementList, string ratio, string description) 
		{
			string sql = @"
				UPDATE TUserReport SET
                UserId = @userId, ReportId = @reportId, IsSharable = @isSharable, 
				TimeList = @timeList, LocationList = @locationList,
                ElementList = @elementList, Ratio = @ratio, Description = @description
                WHERE UserReportId = @userReportId
				";

			SqlParameter[] parms = new SqlParameter[] { 
														  new SqlParameter("@userId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@reportId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@isSharable", SqlDbType.Bit , 1),
														  new SqlParameter("@timeList", SqlDbType.VarChar, 100),
														  new SqlParameter("@locationList", SqlDbType.VarChar, 100),
														  new SqlParameter("@elementList", SqlDbType.VarChar, 800),
														  new SqlParameter("@ratio", SqlDbType.Int, 4),
														  new SqlParameter("@description", SqlDbType.VarChar, 500),
				                                          new SqlParameter("@userReportId", SqlDbType.Int, 4)
													  };
			parms[0].Value = userId;
			parms[1].Value = reportId;
			parms[2].Value = isSharable;
			parms[3].Value = timeList;
			parms[4].Value = locationList;
			parms[5].Value = elementList;
			if (ratio.Length > 0)
				parms[6].Value = Convert.ToInt32(ratio);
			else
				parms[6].Value  = DBNull.Value ;
			parms[7].Value = description;
			parms[8].Value = userReportId;
			SqlAccess.ExecuteNonQuery (con, CommandType.Text, sql, parms);
		}


		public DataSet GetUserReportTimeList(string userReportId) {
			string sql = @"
				DECLARE @str AS VARCHAR(4000)
				SELECT @str=TimeList FROM TUserReport WHERE UserReportId = @userReportId AND TimeList <> ''

				SELECT T1.TimeString Id, 
					CASE (T1.TimeLevel) WHEN 'M' THEN CAST(T2.Description AS VARCHAR(30))
							WHEN 'Q' THEN CAST(T1.FiscalYear AS VARCHAR(10)) + ' Q' +  CAST(T1.FiscalQuarter AS VARCHAR(10))
	    						WHEN 'Y' THEN CAST(T1.FiscalYear AS VARCHAR(10))
					END Description
				FROM dbo.FSplitTime(@str) T1 LEFT OUTER JOIN TCYMonth T2 ON T1.TimeString = CAST( T2.CYMonth AS VARCHAR(20))
				ORDER BY T1.Id
			";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userReportId", SqlDbType.Int , 4)};
			parms[0].Value = Convert.ToInt32(userReportId);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}


		public DataSet GetUserReportLocationList(string userReportId) {
			string sql = @"
				DECLARE @str AS VARCHAR(4000)
				SELECT @str=LocationList FROM TUserReport WHERE UserReportId = @userReportId  AND LocationList <> ''

				SELECT L.LocationId Id, 
					CASE(L.LocationLevel)  WHEN 'U' THEN 'US'   
								WHEN 'R' THEN R.ShortName + ' ' + R.Name
								WHEN 'S' THEN S.ShortName + ' ' + S.Name
								WHEN 'A' THEN A.State + ' ' + A.Name
					END Description
				FROM dbo.FSplitLocationString(@str) L
					LEFT OUTER JOIN TRegion R ON L.LocationId = CAST(R.RegionId AS VARCHAR(15))
					LEFT OUTER JOIN TState S ON L.LocationId = CAST(S.StateId AS VARCHAR(15))
					LEFT OUTER JOIN TAgency A ON L.LocationId =CAST(A.AgencyId AS VARCHAR(15))
				ORDER BY L.Id
			";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userReportId", SqlDbType.Int , 4)};
			parms[0].Value = Convert.ToInt32(userReportId);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}



        //CR 2469 Element which has the drilling down to Disaster Type to be saved as Saved Specs
        //Yue: Updated this function to stop returning multiple records for one element with different descriptions. It will cause warning pop-up for report like SS1.
        public DataSet GetUserReportElementList(string userReportId) {
			string sql = @"
				DECLARE @str AS VARCHAR(4000)
				SELECT @str=ElementList FROM TUserReport WHERE UserReportId = @userReportId	AND ElementList <> ''

				SELECT CAST(E.ElementId AS VARCHAR(10)) + ISNULL(':'+E.ProgramGroupType, '') + ISNULL(':'+E.ProgramGroup, '') Id,
					min(CASE(E.ProgramGroupType)  
						WHEN '' THEN  EEC.Description   
						WHEN 'B' THEN EEC.Description + ':' + B.Description
                        WHEN 'C' THEN EEC.Description + ':' + LU.Description
						WHEN 'S' THEN EEC.Description + ':' + B2.Description + ':' +  SUBSTRING(P.ProgramId, CHARINDEX('.', P.ProgramId)+1, CHARINDEX('.', P.ProgramId,CHARINDEX('.', P.ProgramId)+1)-CHARINDEX('.', P.ProgramId)-1)
					END) Description,
                    E.Id AS SortOrder
				FROM dbo.FSplitElement(@str) E
					LEFT OUTER JOIN TElement_ElementCategory EEC  ON E.ElementId = EEC.ElementId
					LEFT OUTER JOIN TBenefit B ON E.ProgramGroup = B.BenefitId
					LEFT OUTER JOIN TProgram P ON E.ProgramGroup =P.ProgramId 
					LEFT OUTER JOIN TBenefit B2 ON P.BenefitId = B2.BenefitId 
                    LEFT OUTER JOIN TLookup LU ON LU.lookupId = E.ProgramGroup and LU.LookUpTypeId like 'DisasterType%'
				GROUP BY E.ElementId, E.ProgramGroupType, E.ProgramGroup,  E.Id 
                ORDER BY E.Id
			";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userReportId", SqlDbType.Int , 4)};
			parms[0].Value = Convert.ToInt32(userReportId);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}


		public DataSet GetUserReportRatioList(string userReportId) {
			string sql = @"
				SELECT ratio FROM TUserReport WHERE UserReportId = @userReportId
			";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userReportId", SqlDbType.Int , 4)};
			parms[0].Value = Convert.ToInt32(userReportId);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}


		public void DeleteReportSpecification(int UserReportId) {
			string sql = @"
DELETE TUserReport WHERE UserReportId = @UserReportId
			";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@UserReportId", SqlDbType.Int, 4)}; 
			parms[0].Value = UserReportId;
			SqlAccess.ExecuteNonQuery(con, CommandType.Text, sql, parms);
			
		}
	
		public DataSet GetSelectedReportSpecification(int UserReportId) {
			string sql = @"
SELECT ISNULL(TimeList, '') TimeList, ISNULL(LocationList, '') LocationList, ISNULL(ElementList, '') ElementList
FROM TUserReport
WHERE UserReportId = @UserReportId
						";
			//SELECT UserReportId, UserId, ReportId, UserReportName, IsSharable, ISNULL(TimeList, '') TimeList, ISNULL(LocationList, '') LocationList, ISNULL(ElementList, '') ElementList , Ratio, Description, UpdateDateTime

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@UserReportId", SqlDbType.Int, 4)}; 
			parms[0].Value = UserReportId;
			
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}


	}
}
