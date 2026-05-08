/*
 * Lookup
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/Lookup.cs 2     9/17/13 12:19p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Text;
//using System.Web.Mail;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Net.Mail;


namespace Ndb8.Business 
{
	/// <summary>
	/// Summary description for Lookup.
	/// </summary>
	public class Lookup : DAO 
	{

		//string con = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.SqlAccess.ConnectionString"].ToString();

		public Lookup() {}

		public DataSet GetFormList() 
		{			//JB updated 20060315 for FormName
			string sql = @"SELECT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display FROM TForm F WHERE ISACTIVE =1 ";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetFormListWOFBCI() 
		{			
			string sql = @"SELECT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display FROM TForm F WHERE ISACTIVE =1 AND FormId <> 'FBCI' and FormID <>'BFDLA'";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public string GetQuarter269SMultiGrantYear() //Laura 20071226
		{	
		    //CR 2200 updated following query with new one
            //string sql = @" select distinct t1.programid from tagency_program_formwhen t1 "
            //    +" inner join tprogram_form t2 on t1.programid = t2.programid and t1.formid = t2.formid "
            //    +" where t1.formid = '269s' and frequencyid = 'Q' and grantyearspan >1 and usegrantyear=1 ";

            string sql = @"Select Distinct t1.ProgramId From TProgram_Form_Frequency t1 "
                        + "inner join TProgram_Form t2 on t1.ProgramId = t2.ProgramId And t1.FormId = t2.FormId "
                        + "Where t1.FormId = '269s' And FrequencyId = 'Q' And GrantYearSpan > 1 and UseGrantYear = 1";
            
            //CR 2202
            //string sql = @" select distinct t1.programid from tagency_program_formwhen t1 "
            //    + " inner join tprogram_form t2 on t1.programid = t2.programid and t1.formid = t2.formid "
            //    + " where t1.formid = '269s' and frequencyid = 'Q' and grantyearspan >1 and usegrantyear=1 ";
            
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
			string programList = "";
			for (int i=0;i<ds.Tables[0].Rows.Count;i++)
			{
				programList = programList+ds.Tables[0].Rows[i][0].ToString()+",";
			}
			return programList;
		}

        public int GetReportYearGrant(string programId, string formId) 
        {
            string sql = @" select GrantYearSpan, UseGrantYear from TProgram_Form where ProgramId = @programId and Formid = @formId";
            SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
													  };
            parms[0].Value = programId;
            parms[1].Value = formId;
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
            int reportYearGrant;
            if (ds.Tables[0].Rows.Count > 0)
            {
                if (ds.Tables[0].Rows[0][1].ToString().Equals("True"))
                    if (ds.Tables[0].Rows[0][0].ToString().Equals(""))
                        reportYearGrant = 2;
                    else
                        reportYearGrant = Convert.ToInt32(ds.Tables[0].Rows[0][0].ToString());
                else
                    reportYearGrant = 1;
            }
            else
                reportYearGrant = 1;
            return reportYearGrant;
        }

		public DataSet GetFormList(string programId) 
		{ //JB updated 20060315 for FormName
			//string sql = @"SELECT F.FormId, F.Description, F.FormId + ' - ' + ISNULL(F.Description, '') Display FROM TProgram_Form PF INNER JOIN TForm F ON PF.FormId = F.FormId WHERE ProgramId = @programId";
			string sql = @"SELECT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display FROM TProgram_Form PF INNER JOIN TForm F ON PF.FormId = F.FormId WHERE ProgramId = @programId AND ISACTIVE =1 AND PF.CYMonthStart <= @yearMonth";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@yearMonth", SqlDbType.Int, 6)};
			parms[0].Value = programId;
			parms[1].Value = GetCurrentYearMonth();

			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetFormListWOFBCI(string programId) 
		{ 
			//string sql = @"SELECT F.FormId, F.Description, F.FormId + ' - ' + ISNULL(F.Description, '') Display FROM TProgram_Form PF INNER JOIN TForm F ON PF.FormId = F.FormId WHERE ProgramId = @programId";
			string sql = @"SELECT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display FROM TProgram_Form PF INNER JOIN TForm F ON PF.FormId = F.FormId WHERE ProgramId = @programId AND ISACTIVE =1 AND F.FormId <> 'FBCI' and F.FormId<>'BFDLA' AND PF.CYMonthStart <= @yearMonth";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@yearMonth", SqlDbType.Int, 6)};
			parms[0].Value = programId;
			parms[1].Value = GetCurrentYearMonth();
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetProgramList() 
		{
			string sql = @"
				SELECT DISTINCT P.ProgramId, P.Description, P.ProgramId + ' - ' + ISNULL(P.Description, '') Display FROM TProgram P
				INNER JOIN TProgram_Form PF ON PF.ProgramId = P.ProgramId
				WHERE FormId IS NOT NULL
				ORDER BY P.ProgramId
			";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetProgramListWOFBCI() 
		{
			string sql = @"
				SELECT DISTINCT P.ProgramId, P.Description, P.ProgramId + ' - ' + ISNULL(P.Description, '') Display FROM TProgram P
				INNER JOIN TProgram_Form PF ON PF.ProgramId = P.ProgramId
				WHERE FormId IS NOT NULL AND PF.FormId <> 'FBCI'
				ORDER BY P.ProgramId
			";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetProgramList(string formId) 
		{
			//	string sql = @"SELECT P.ProgramId, P.Description, P.ProgramId + ' - ' + ISNULL(P.Description, '') Display FROM TProgram_Form PF INNER JOIN TForm F ON PF.FormId = F.FormId WHERE FormId = @formId";
			
			string sql = @"SELECT p.ProgramId, p.Description, p.ProgramId + ' - ' + ISNULL(p.Description, '') AS Display
						 FROM TProgram_Form PF INNER JOIN TProgram p ON PF.ProgramId = p.ProgramId
						 WHERE(PF.FormId = @formId)";
			
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parms[0].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyList(string programId, string formId) 
		{
			string sql = @"
				SELECT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
				FROM TAgency_Program_FormWhen APF
				INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
				WHERE ProgramId = @programId AND FormId = @formId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyParentList(string programId, string formId) 
		{
			string sql = @"
				SELECT DISTINCT PARENT.AgencyId, PARENT.Name, PARENT.AgencyId + ' - ' + ISNULL(PARENT.Name, '') Display
				FROM TAgency_Program_Form APF
				INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
				INNER JOIN TAgency PARENT ON A.AgencyParent = PARENT.AgencyId
				WHERE ProgramId = @programId AND FormId = @formId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public void GetAgencyProgramFormPeriod(string agencyId, string programId, string formId, out int yearStart, out int yearEnd) 
		{
			string sql = @"
				SELECT MIN(ISNULL(TB.FiscalYear, 0)) FiscalYearStart, MAX(ISNULL(TE.FiscalYear, 9999)) FiscalYearEnd 
				FROM TAgency_Program_FormWhen APF WITH (NOLOCK)
				LEFT JOIN TCYMonth TB ON TB.CYMonth = APF.CYMonthStart
				LEFT JOIN TCYMonth TE ON TE.CYMonth = APF.CYMonthEnd
				WHERE AgencyId = @agencyId AND ProgramId = @programId AND FormId = @formId 
				GROUP BY AgencyId, FormId, ProgramId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
														  
													  };
			parms[0].Value = agencyId;
			parms[1].Value = programId;
			parms[2].Value = formId;
			
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					yearStart = GetYearStart(Convert.ToInt32(reader["FiscalYearStart"]));
					yearEnd = GetYearEnd(Convert.ToInt32(reader["FiscalYearEnd"]));
				} 
				else 
				{
					yearStart = GetYearStart(0);
					yearEnd = GetCurrentFiscalYear();
				}
                if (yearEnd < yearStart)
                    yearEnd = yearStart;
				reader.Close();
			}
		}

		public string GetSubmissionFrequency(string agencyId, string programId, string formId, int submissionYear) 
		{
            //CR 2200 comments out the following query and updated with new one
//            string sql = @"
//				SELECT FrequencyId FROM (
//				SELECT APF.*, ISNULL(TB.FiscalYear, 0) FiscalYearStart, ISNULL(TE.FiscalYear, 9999) FiscalYearEnd
//				FROM TAgency_Program_FormWhen APF WITH (NOLOCK)
//				LEFT JOIN TCYMonth TB ON TB.CYMonth = APF.CYMonthStart
//				LEFT JOIN TCYMonth TE ON TE.CYMonth = APF.CYMonthEnd
//				WHERE AgencyId = @agencyId AND ProgramId = @programId AND FormId = @formId 
//				) APF INNER JOIN (
//				SELECT DISTINCT FiscalYear FROM TCYMonth
//				) T ON T.FiscalYear BETWEEN APF.FiscalYearStart AND APF.FiscalYearEnd
//				WHERE FiscalYear = @fiscalYear
//			";

            string sql = @"
				SELECT FrequencyId FROM (
				SELECT PFF.*, ISNULL(TB.FiscalYear, 0) FiscalYearStart, ISNULL(TE.FiscalYear, 9999) FiscalYearEnd
				FROM TAgency_Program_FormWhen APF WITH (NOLOCK)
				LEFT JOIN TCYMonth TB ON TB.CYMonth = APF.CYMonthStart
				LEFT JOIN TCYMonth TE ON TE.CYMonth = APF.CYMonthEnd
                LEFT Join TProgram_Form_Frequency PFF on PFF.FormId = APF.FormId And PFF.ProgramId = APF.ProgramId
				WHERE AgencyId = @agencyId AND APF.ProgramId = @programId AND APF.FormId = @formId 
				) APF INNER JOIN (
				SELECT DISTINCT FiscalYear FROM TCYMonth
				) T ON T.FiscalYear BETWEEN APF.FiscalYearStart AND APF.FiscalYearEnd
				WHERE FiscalYear = @fiscalYear
			";



			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@fiscalYear", SqlDbType.Int)
													  };
			parms[0].Value = agencyId;
			parms[1].Value = programId;
			parms[2].Value = formId;
			parms[3].Value = submissionYear;
			return Convert.ToString(SqlAccess.ExecuteScalar(con, CommandType.Text, sql, parms));
		}


		private int GetYearStart(int year) 
		{
			return (year < 1985) ? 1985 : year;
		}

		private int GetYearEnd(int year) 
		{
			int currentYear = GetCurrentFiscalYear();
			return (year > currentYear) ? currentYear : year;
		}

		private int GetCurrentFiscalYear() 
		{
			System.DateTime dt = DateTimeConversion.UTCConversion.ConvertUTCToEST();
			return dt.Year + ((dt.Month > 9) ? 1 : 0);
		}


		private int GetCurrentYearMonth() 
		{
			System.DateTime dt = DateTimeConversion.UTCConversion.ConvertUTCToEST();
			return dt.Year * 100 + dt.Month;
		}

		public string GetMonth(int year) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT CYMonth FROM TCYMonth WHERE FiscalYear = @fiscalYear";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@fiscalYear", SqlDbType.Int)};
			parms[0].Value = year;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetInt32(0).ToString() + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetMonth(int year, int quarter) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT CYMonth FROM TCYMonth WHERE FiscalYear = @fiscalYear AND FiscalQuarter = @fiscalQuarter";

			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@fiscalYear", SqlDbType.Int), 
														  new SqlParameter("@fiscalQuarter", SqlDbType.Int)
													  };
			parms[0].Value = year;
			parms[1].Value = quarter;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetInt32(0).ToString() + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetQuarter(int year) 
		{
			StringBuilder str = new StringBuilder();
			for (int i = 1; i <= 4; i++) 
			{
				str.Append(year.ToString() + "Q" + i.ToString() + ",");
			}
			return str.ToString();
		}

		public string GetRegionAll() 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT RegionId FROM TRegion";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetInt32(0).ToString() + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetStateAll() 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT StateId FROM TState";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetByte(0).ToString() + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetStateShortName(string stateName) 
		{
			string str = "";

			string sql = "SELECT ShortName FROM TState WHERE [Name] = '" + stateName+"'";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql) ) 
			{
				while (reader.Read()) 
				{
					str = reader.GetString(0); break;
				}
				reader.Close();
			}

			return str;
		}


		public string GetStateByRegion(int regionId) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT StateId FROM TState WHERE RegionId = @regionId";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@regionId", SqlDbType.Int)};
			parms[0].Value = regionId;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetByte(0).ToString() + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetAgencyByRegion(int regionId) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT AgencyId FROM TAgency INNER JOIN TState ON TAgency.StateId = TState.StateId WHERE TState.RegionId = @regionId";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@regionId", SqlDbType.Int)};
			parms[0].Value = regionId;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetString(0) + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetAgencyByState(int stateId) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT AgencyId FROM TAgency WHERE StateId = @stateId";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@stateId", SqlDbType.Int)};
			parms[0].Value = stateId;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetString(0) + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public string GetAgencyByParent(string agencyId) 
		{
			StringBuilder str = new StringBuilder();

			string sql = "SELECT AgencyId FROM TAgency WHERE AgencyParent = @agencyId";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@agencyId", SqlDbType.Int)};
			parms[0].Value = agencyId;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) ) 
			{
				while (reader.Read()) 
				{
					str.Append(reader.GetString(0) + ",");
				}
				reader.Close();
			}

			return str.ToString();
		}

		public int GetCYMonth(int cyMonth, int forward) 
		{
			int cy = cyMonth;
			if (forward > 0) 
			{
				for (int i = 1; i <= forward; i++) 
				{
					cy++;
					if (cy % 100 > 12)
						cy = ((cy / 100) + 1) * 100 + 1;
				}
			} 
			else 
			{
				for (int i = -1; i >= forward; i--) 
				{
					cy--;
					if (cy % 100 == 0)
						cy = ((cy / 100) - 1) * 100 + 12;
				}
			}
			return cy;
		}

		public string GetCYMonthList(int cyMonth, int forward) 
		{
			StringBuilder str = new StringBuilder();
			int cy = cyMonth;
			str.Append(cy.ToString() + ",");
			if (forward > 0) 
			{
				for (int i = 1; i <= forward; i++) 
				{
					cy++;
					if (cy % 100 > 12)
						cy = ((cy / 100) + 1) * 100 + 1;
					str.Append(cy.ToString() + ",");
				}
			} 
			else 
			{
				for (int i = -1; i >= forward; i--) 
				{
					cy--;
					if (cy % 100 == 0)
						cy = ((cy / 100) - 1) * 100 + 12;
					str.Append(cy.ToString() + ",");
				}
			}
			return str.ToString();
		}

		public int GetFiscalYear(int cyMonth) 
		{
			return (cyMonth / 100) + (((cyMonth % 100) > 9) ? 1 : 0);
		}

		public DataSet GetFSPProject(bool IsSNAPOP) 
		{
			//			string sql = @"
			//				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
			//				UNION ALL
			//				SELECT 'B' ProjectType, CAST(BenefitId AS varchar(12)) Id, 'A' ParentType, '0' ParentId, Description, 1 HasChildren FROM TBenefit
			//				UNION ALL
			//				SELECT 'P' ProjectType, CAST(ProgramId AS varchar(12)) Id, 'B' ParentType, CAST(BenefitId AS varchar(12)) ParentId, ProgramId+'&nbsp;&nbsp;('+Description+')', 0 HasChildren FROM TProgram WHERE MainProgramId = 'FSP' AND BenefitId IS NOT NULL
			//			";
			string sql;
			if (!IsSNAPOP)
			{
				sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 
				1 HasChildren
				UNION ALL 
				SELECT 'M' ProjectType, 'FSP' Id, 'A' ParentType, '0' ParentId, 
				'Supplemental Nutrition Assistance Program' Description, 1 HasChildren
				UNION ALL
				SELECT 'B' ProjectType, 'FSP'+CAST(BenefitId AS varchar(12)) Id, 
				'MainProgram' ParentType, 'FSP' ParentId, Description, 1 HasChildren FROM TBenefit 
				Where BenefitId <> 'OP'
				UNION ALL
				SELECT 'P' ProjectType, CAST(ProgramId AS varchar(12)) Id, 'B' ParentType, 
				'FSP'+CAST(BenefitId AS varchar(12)) ParentId, ProgramId + 
				'&nbsp;('+REPLACE(Description,'""','')+')', 0 HasChildren FROM TProgram 
				WHERE MainProgramId = 'SNAP' AND BenefitId IS NOT NULL And BenefitId <> 'OP'
				";
			}
			else
			{
				sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
				UNION ALL 
				SELECT 'M' ProjectType, 'FSP' Id, 'A' ParentType, '0' ParentId, 
				'Supplemental Nutrition Assistance Program' Description, 1 HasChildren
				UNION ALL
				SELECT 'B' ProjectType, 'FSP'+CAST(BenefitId AS varchar(12)) Id, 
				'MainProgram' ParentType, 'FSP' ParentId, Description, 1 HasChildren FROM TBenefit 
				Where BenefitId <> 'FS'
				UNION ALL
				SELECT 'P' ProjectType, CAST(ProgramId AS varchar(12)) Id, 'B' ParentType, 
				Case When CAST(BenefitId AS varchar(12)) <> 'FS' then 'FSP' + CAST(BenefitId AS varchar(12))
				Else 'FSPOP' End ParentId, 
				ProgramId+'&nbsp;('+REPLACE(Description,'""','')+')', 0 HasChildren 
				FROM TProgram WHERE MainProgramId In('SNAP')
				AND (BenefitId IS NOT NULL or ProgramId = 'SNAP-OP') And ProgramId <> 'FSP.FSPO1.FS'
				";
			}
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetSNPProject() 
		{
			//			string sql = @"
			//				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
			//				UNION ALL 
			//				SELECT 'M' ProjectType, 'SNP' Id, 'A' ParentType, '0' ParentId, 'Special Nutrition Programs' Description, 1 HasChildren
			//				UNION ALL
			//				SELECT 'B' ProjectType, 'SNPWIC' Id, 'M' ParentType, 'SNP' ParentId, 'WIC' Description, 1 HasChildren 
			//				UNION ALL
			//				SELECT 'P' ProjectType, CAST(REPLACE(ProgramId,'-','') AS varchar(12)) Id, 'B' ParentType, 'SNPWIC' ParentId, ProgramId+'&nbsp;&nbsp;('+REPLACE(Description,'""','')+')', 0 HasChildren FROM TProgram WHERE ProgramId IN ('WIC-EBT','WIC-INF')
			//			";
			string sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
				UNION ALL 
				SELECT 'M' ProjectType, 'SNP' Id, 'A' ParentType, '0' ParentId, 'Special Nutrition Programs' Description, 1 HasChildren
				UNION ALL
				SELECT 'B' ProjectType, 'SNPWIC' Id, 'M' ParentType, 'SNP' ParentId, 'WIC' Description, 1 HasChildren 
				UNION ALL
				SELECT 'P' ProjectType, CAST(REPLACE(ProgramId,'-','') AS varchar(12)) Id, 'B' ParentType, 'SNPWIC' ParentId, ProgramId, 0 HasChildren FROM TProgram WHERE ProgramId = 'WIC-EBT'
				UNION ALL
				SELECT 'P' ProjectType, CAST(REPLACE(ProgramId,'-','') AS varchar(12)) Id, 'B' ParentType, 'SNPWIC' ParentId, ProgramId+'&nbsp;&nbsp;(General)', 0 HasChildren FROM TProgram WHERE ProgramId = 'WIC-INF'
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetWICINFSAMProject() 
		{
			string sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
				UNION ALL 
				SELECT 'M' ProjectType, 'SNP' Id, 'A' ParentType, '0' ParentId, 'Special Nutrition Programs' Description, 1 HasChildren
				UNION ALL
				SELECT 'B' ProjectType, 'SNPWIC' Id, 'M' ParentType, 'SNP' ParentId, 'WIC' Description, 1 HasChildren 
				UNION ALL
				SELECT 'P' ProjectType, CAST(REPLACE(ProgramId,'-','') AS varchar(12)) Id, 'B' ParentType, 'SNPWIC' ParentId, 'WIC&nbsp;INF-SAM', 0 HasChildren FROM TProgram WHERE ProgramId = 'WIC-INF.SAM'
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}


		public DataSet GetSNPA101R1Project()
		{
			string sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 1 HasChildren
				UNION ALL 
				SELECT 'P' ProjectType, 'CSFP' Id, 'A' ParentType, '0' ParentId, 'CSFP' Description, 0 HasChildren
				UNION ALL
				SELECT 'P' ProjectType, 'FD' Id, 'A' ParentType, '0' ParentId, 'FD' Description, 0 HasChildren 
				UNION ALL
				SELECT 'P' ProjectType, 'FDPIR' Id, 'A' ParentType, '0' ParentId, 'FDPIR' Description, 0 HasChildren
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

        public DataSet GetSNAPR1AProject()
        {
            //         string sql = @"
            //	SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 
            //	1 HasChildren
            //	UNION ALL 
            //	SELECT 'M' ProjectType, 'FSP' Id, 'A' ParentType, '0' ParentId, 
            //	'Supplemental Nutrition Assistance Program' Description, 1 HasChildren
            //	UNION ALL
            //	SELECT 'B' ProjectType, 'FSP'+CAST(BenefitId AS varchar(12)) Id, 
            //	'MainProgram' ParentType, 'FSP' ParentId, Description, 1 HasChildren FROM TBenefit 
            //	Where BenefitId IN ('OP', 'CA', 'GH')
            //	UNION ALL
            //	SELECT 'P' ProjectType, CAST(P.ProgramId AS varchar(12)) Id, 'B' ParentType, 
            //	Case When CAST(P.BenefitId AS varchar(12)) <> 'FS' then 'FSP' + CAST(P.BenefitId AS varchar(12))
            //	Else 'FSPOP' End ParentId, 
            //	P.ProgramId+' ('+REPLACE(P.Description,'""','')+')', 0 HasChildren 
            //	FROM TProgram P INNER JOIN dbo.TProgram_Form PF ON P.ProgramId = PF.ProgramId
            //	WHERE PF.FormId='778'
            //";

            //Bug 71426 & CR 2635
            string sql = @"
				SELECT 'A' ProjectType, '0' Id, NULL ParentType, NULL ParentId, 'ALL' Description, 
				1 HasChildren
				UNION ALL 
				SELECT 'M' ProjectType, 'FSP' Id, 'A' ParentType, '0' ParentId, 
				'Supplemental Nutrition Assistance Program' Description, 1 HasChildren
				UNION ALL
				SELECT 'B' ProjectType, 'FSP'+CAST(BenefitId AS varchar(12)) Id, 
				'MainProgram' ParentType, 'FSP' ParentId, Description, 1 HasChildren FROM TBenefit 
				Where BenefitId IN ('OP', 'CA', 'GH')
				UNION ALL
				SELECT 'P' ProjectType, CAST(replace(P.ProgramId,'-','') AS varchar(12)) Id, 'B' ParentType, 
				Case When CAST(P.BenefitId AS varchar(12)) <> 'FS' then 'FSP' + CAST(P.BenefitId AS varchar(12))
				Else 'FSPOP' End ParentId, 
				P.ProgramId+' ('+REPLACE(P.Description,'""','')+')', 0 HasChildren 
				FROM TProgram P INNER JOIN dbo.TProgram_Form PF ON P.ProgramId = PF.ProgramId
				WHERE PF.FormId='778' and PF.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
			";
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
        }

        //CR 2489
        public DataSet Get52StatesLocation() 
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TRegion
				WHERE RegionId < -1
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TState WHERE stateid < 57 and stateid not in (3)
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

        public DataSet Get53StatesLocation()
        {
            string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TRegion
				WHERE RegionId < -1
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TState WHERE stateid < 57 and stateid not in (14,3)
			";
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
        }

        public DataSet GetNDBKD2aStatesLocation()
        {
            string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TRegion
				WHERE RegionId < -1
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TState WHERE stateid < 57 and stateid not in (43,3)
			";
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
        }

		public DataSet Get53StateList() 
		{
			StringBuilder str = new StringBuilder();
			string sql = "SELECT StateId, Name, ShortName, ShortName + ' ' + Name Display FROM TState WHERE StateId < 57 AND StateId NOT IN (3, 14) ORDER BY StateId";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetStateInfo(string stateId)
		{
			StringBuilder str = new StringBuilder();
			string sql = @"SELECT ST.StateId, ST.Name StateName, ST.ShortName StateShortName, R.RegionId, R.Name RegionName, R.ShortName RegionShortName
							FROM TState ST INNER JOIN TRegion R ON ST.RegionId = R.RegionId
						   WHERE ST.StateId = '"+stateId+ "'";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetEARSAgency(string id) 
		{
			string sql = @"
				SELECT A.AgencyId, CAST(A.StateId AS varchar(10)), A.AgencyId + ' ' + A.Shortname Description, 0 HasChildren
				FROM TAgency A INNER JOIN TAgency_Program_Form APF ON APF.AgencyId = A.AgencyId
				WHERE APF.FormId = '759'
				AND A.StateId = @id
				ORDER BY A.AgencyId
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@id", SqlDbType.VarChar, 10) };
			parms[0].Value = id;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}



		public DataSet GetLocation() 
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren FROM TRegion
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren FROM TState
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetLocation(string id) 
		{
			string sql = @"
				SELECT A.AgencyId, A.ParentId, A.AgencyId + ' ' + A.Shortname Description, CASE WHEN COUNT(1) > 1 THEN 1 ELSE 0 END HasChildren
				FROM (
				SELECT A1.AgencyId, CASE WHEN (A1.AgencyParent IS NULL OR A1.AgencyId = A1.AgencyParent) THEN CAST(A1.StateId AS varchar(10)) ELSE A1.AgencyParent END ParentId, A1.Shortname
				FROM TAgency A1 LEFT JOIN TAgency A2 ON A1.AgencyParent = A2.AgencyId
				UNION ALL
				SELECT DISTINCT A2.AgencyId, CASE WHEN (A2.AgencyParent IS NULL OR A2.AgencyId = A2.AgencyParent) THEN CAST(A2.StateId AS varchar(10)) ELSE A2.AgencyParent END ParentId, A2.Shortname
				FROM TAgency A1 LEFT JOIN TAgency A2 ON A1.AgencyParent = A2.AgencyId WHERE A2.AgencyId IS NOT NULL
				) A GROUP BY A.AgencyId, A.ParentId, A.Shortname
				HAVING ParentId = @id
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@id", SqlDbType.VarChar, 10) };
			parms[0].Value = id;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public DataSet GetLocation(string id, string programId) 
		{
			string sql = @"
				SELECT Level, LocationType, Id, ParentType, Parent, Description, StateId
				FROM VLocation A
				LEFT JOIN TAgency_Program AP ON A.Id = AP.AgencyId
				WHERE AP.ProgramId IS NULL OR AP.ProgramId = @programId
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@programId", SqlDbType.VarChar, 10) };
			parms[0].Value = programId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public DataSet GetLocationNoDOD() 
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren FROM TRegion WHERE RegionId <> -1
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren FROM TState WHERE RegionId <> -1
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetLocationCSFPSUP()
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
                FROM TRegion 
                WHERE RegionId IN (SELECT RegionId FROM TState 
                                   WHERE StateId IN (SELECT StateId FROM TAgency
                                                     WHERE AgencyId IN (SELECT AgencyId FROM TCaseloadAgency
                                                                        WHERE ProgramId = 'CSFP-SUP'
				                                                       )
                                                    )
                                  )
				UNION ALL
				SELECT 'S' LocationType, CAST(StateId AS varchar(10)) Id, 'R' ParentType, CAST(RegionId AS varchar(10)) ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
                FROM TState WHERE StateId IN (SELECT StateId FROM TAgency
                                              WHERE AgencyId IN (SELECT AgencyId FROM TCaseloadAgency
                                                                 WHERE ProgramId = 'CSFP-SUP'
                                                                )
                                             )
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetCSFPCaseloadLocation() 
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren FROM TRegion WHERE RegionId <> -1
				UNION ALL
				SELECT DISTINCT 'S' LocationType, CAST(S.StateId AS varchar(10))+'CSFP' Id, 'R' ParentType, CAST(S.RegionId AS varchar(10)) ParentId, S.ShortName + ' ' + S.Name Description, 1 HasChildren 
				FROM TState S INNER JOIN TAgency A ON S.StateId = A.StateId
							  INNER JOIN TCaseloadAgency CLA ON CLA.AgencyId = A.AgencyId AND CLA.ProgramId = 'CSFP'
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetCSFPCaseloadLocation(string id) 
		{
			string sql = @"
				SELECT A.AgencyId, CAST(A.StateId AS varchar(10))+'CSFP', A.AgencyId + ' ' + A.Shortname Description, 0 HasChildren
				FROM TCaseloadAgency CLA INNER JOIN TAgency A ON CLA.AgencyId = A.AgencyId
				WHERE CLA.ProgramId = 'CSFP'
				AND A.StateId = @id
				ORDER BY CLA.SortOrder
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@id", SqlDbType.VarChar, 10) };
			parms[0].Value = id;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		//CER 1487 added 
		public DataSet GetCSFPCaseloadLocationNew(string id, string year, string programId) 
		{
			int yearInt = 0;
			string sql = "";

			try
			{
				yearInt = int.Parse(year.Substring(0, 4));
			}
			catch
			{
				yearInt = 0;
			}

			if (yearInt > 0)
			{
				sql = @"
						SELECT A.AgencyId, CAST(A.StateId AS varchar(10))+'" + 
					programId + @"', A.AgencyId + ' ' + A.Shortname Description, 0 HasChildren
						FROM TAgency_ProgramWhen CLA INNER JOIN TAgency A ON CLA.AgencyId = A.AgencyId
						WHERE CLA.ProgramId = '" + programId + @"' AND A.StateId = @id And Len(A.AgencyID) = 7
						And left(CLA.CYMonthStart,4) <= " + yearInt + " And left(CLA.CYMonthEnd,4) >= " +
					yearInt + " ORDER BY A.AgencyID "
					;
			}
			else
			{
				sql = @"
						SELECT A.AgencyId, CAST(A.StateId AS varchar(10))+'" + programId + @"', A.AgencyId + ' ' + 
						A.Shortname Description, 0 HasChildren FROM TAgency_ProgramWhen CLA 
						INNER JOIN TAgency A ON CLA.AgencyId = A.AgencyId
						WHERE CLA.ProgramId = '" + programId + @"' AND A.StateId = @id And Len(A.AgencyID) = 7
						ORDER BY A.AgencyID
						";
			}

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@id", SqlDbType.VarChar, 10) };
			parms[0].Value = id;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}


		public DataSet GetCSFPSUPCaseloadLocation() 
		{
			string sql = @"
				SELECT 'U' LocationType, '0' Id, NULL ParentType, NULL ParentId, 'US' Description, 1 HasChildren
				UNION ALL
				SELECT 'R' LocationType, CAST(RegionId AS varchar(10)) Id, 'U' ParentType, '0' ParentId, ShortName + ' ' + Name Description, 1 HasChildren 
				FROM TRegion 
				WHERE RegionId IN (SELECT S.RegionId 
								   FROM TCaseloadAgency CLA
										INNER JOIN TAgency A ON A.AgencyId = CLA.AgencyId
										INNER JOIN TState S ON S.StateId = A.StateId
								   WHERE CLA.ProgramId = 'CSFP-SUP')
				UNION ALL
				SELECT DISTINCT 'S' LocationType, CAST(S.StateId AS varchar(10))+'CSFP' Id, 'R' ParentType, CAST(S.RegionId AS varchar(10)) ParentId, S.ShortName + ' ' + S.Name Description, 1 HasChildren 
				FROM TState S INNER JOIN TAgency A ON S.StateId = A.StateId
							  INNER JOIN TCaseloadAgency CLA ON CLA.AgencyId = A.AgencyId AND CLA.ProgramId = 'CSFP-SUP'
			";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetCSFPSUPCaseloadLocation(string id) 
		{
			string sql = @"
				SELECT A.AgencyId, CAST(A.StateId AS varchar(10))+'CSFP', A.AgencyId + ' ' + A.Shortname Description, 0 HasChildren
				FROM TCaseloadAgency CLA INNER JOIN TAgency A ON CLA.AgencyId = A.AgencyId
				WHERE CLA.ProgramId = 'CSFP-SUP'
				AND A.StateId = @id
				ORDER BY CLA.SortOrder
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@id", SqlDbType.VarChar, 10) };
			parms[0].Value = id;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}	
	
		public DataSet GetElement(string databaseName) 
		{ 
			string sql;
			if(databaseName == NdbConstant.DB_ANALYSIS) 
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS1Selectable = 1  
					ORDER BY EC.ElementCategoryId
				";
			}
			else if (databaseName.ToUpper() == "PIDB") 
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS2Selectable = 1 
					ORDER BY EC.ElementCategoryId
				";
			}
			else
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS2Selectable = 1  
					ORDER BY EC.ElementCategoryId
				";
			}
			
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetElement(string databaseName, bool pidb) 
		{ 

			string sql;
            
			if(databaseName == NdbConstant.DB_ANALYSIS) 
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS1Selectable = 1  AND EC.CYMonthStart > @time
					ORDER BY EC.ElementCategoryId
				";
			}
			else if (databaseName.ToUpper() == "PIDB") 
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS2Selectable = 1 
					ORDER BY EC.ElementCategoryId
				";
			}
			else
			{
				sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS2Selectable = 1  AND EC.CYMonthStart > @time
					ORDER BY EC.ElementCategoryId
				";
			}
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@time", SqlDbType.Int, 10) };
			if(pidb)
				parms[0].Value = 1979;
			else
				parms[0].Value = 1988;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

        public DataSet GetElementRptId(string databaseName, bool pidb)
        {

            string sql;

            if (databaseName == NdbConstant.DB_ANALYSIS)
            {
                sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = 'MultiYearGrant' AND EC.IsS1Selectable = 1  AND EC.CYMonthStart > @time
					ORDER BY EC.ElementCategoryId
				";
            }
            else if (databaseName.ToUpper() == "PIDB")
            {
                sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0' AND EC.IsS2Selectable = 1 
					ORDER BY EC.ElementCategoryId
				";
            }
            else
            {
                sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = 'MultiYearGrant' AND EC.IsS2Selectable = 1  AND EC.CYMonthStart > @time
					ORDER BY EC.ElementCategoryId
				";
            }
            SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@time", SqlDbType.Int, 10) };
            if (pidb)
                parms[0].Value = 1979;
            else
                parms[0].Value = 1988;
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
        }

        //CER 1532, TElement_Child was added to pick up child elements. A UNION ALL added.
        public DataSet GetElement(string elementId, string databaseName,string time) 
		{
			
//            StringBuilder selectSql = new StringBuilder(@"
//				SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
//				FROM (
//				SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
//				FROM TElementCategory EC 
//				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
//				WHERE ECR.ElementCategoryParent = @elementId AND EC.$DBFlag$ = 1 $TTT$
//
//				UNION ALL
//
//				SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description,'' Definition, '' Note, 
//					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
//						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 1 
//							WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 
//							WHEN COUNT( HC.ChildId) > 1 THEN 1 ELSE 0
//
//						END) hasChildren,
//						1 IsSelectable, EEC.SortOrder
//				FROM TElement_ElementCategory EEC LEFT OUTER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
//				LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
//				LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
//				LEFT OUTER JOIN TElement_Child HC ON HC.ElementId = EEC.ElementId
//				INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
//				WHERE EEC.ElementCategoryId = @elementId AND TE.$DBFlag$ = 1 $ETT$
//				GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description, EEC.SortOrder
//
//				UNION ALL
//
//				SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
//				EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
//				(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 
//				 ELSE 0 END ) HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC INNER JOIN 
//					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
//					WHERE CAST(elementId AS VARCHAR(15)) = @elementId AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
//					UNION
//					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId ) TF ON EEC.ElementId = TF.ElementId
//				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
//				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
//				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
//				GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description
//
//				UNION ALL
//
//				SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
//				EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
//				'' Definition, '' Note, 0 HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC 
//				INNER JOIN       
//				(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
//						WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
//					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
//					UNION
//					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
//					TF ON EEC.ElementId = TF.ElementId
//				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
//				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
//				WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
//				AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END) $ETT$
//				
//				Union All
//					
//				SELECT  DISTINCT CAST(HC.ElementId AS varchar(15)) +':C:'+ HC.ChildId   AS ElementId  , CAST(HC.ElementId AS varchar(15)) ElementParent,
//				EEC.Description + ':'+ C.Description  Description,'' Definition, '' Note, 
//				(CASE WHEN COUNT(HC.ChildId)>1 THEN 1 ELSE 0 END) HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC
//					INNER JOIN
//					TElement_Child HC ON EEC.ElementId = HC.ElementId
//					INNER JOIN
//					TChild C ON HC.ChildId = C.ChildId
//				
//				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
//				GROUP BY HC.ElementId,HC.ChildId, EEC.ElementCategoryId, EEC.Description , C.Description
//	
//
//				) u
//				ORDER BY u.SortOrder, u.Description
//				");

            //CR 2202
            StringBuilder selectSql = new StringBuilder(@"
				SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
				FROM (
				SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
				FROM TElementCategory EC 
				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
				WHERE ECR.ElementCategoryParent = @elementId AND EC.$DBFlag$ = 1 $TTT$

				UNION ALL

				SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description,'' Definition, '' Note, 
					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 1 
							WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 
							WHEN COUNT( HC.LookupId) > 1 THEN 1 ELSE 0

						END) hasChildren,
						1 IsSelectable, EEC.SortOrder
				FROM TElement_ElementCategory EEC LEFT OUTER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
				LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
				LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
				LEFT OUTER JOIN (SELECT pffc.ElementId, L.LookUpId FROM TProgram_Form_FormCell PFFC  
					INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId
					INNER JOIN TLookUp L on L.LookUpTypeId= FC.LookUpTypeId and FC.FormId IN ('292', '292a', '292b')) as HC ON HC.ElementId = EEC.ElementId
				INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
				WHERE EEC.ElementCategoryId = @elementId AND TE.$DBFlag$ = 1 $ETT$
				GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description, EEC.SortOrder

				UNION ALL

				SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
				EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
				(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 
				 ELSE 0 END ) HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC INNER JOIN 
					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
					WHERE CAST(elementId AS VARCHAR(15)) = @elementId AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId ) TF ON EEC.ElementId = TF.ElementId
				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
				GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description

				UNION ALL

				SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
				EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
				'' Definition, '' Note, 0 HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC 
				INNER JOIN       
				(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
						WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					TF ON EEC.ElementId = TF.ElementId
				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
				WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
				AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END) $ETT$
				
				Union All
					
				SELECT  DISTINCT CAST(EEC.ElementId AS varchar(15)) +':C:'+ L.LookUpId   AS ElementId  , CAST(EEC.ElementId AS varchar(15)) ElementParent,
				EEC.Description + ':'+ L.Description  Description,'' Definition, '' Note, 
				0 HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC
					INNER JOIN
					TProgram_Form_FormCell PFFC ON EEC.ElementId=PFFC.ElementId 
					INNER JOIN TFormCell FC ON PFFC.FormCellId=FC.FormCellId
					INNER JOIN TLookUp L ON L.LookUpTypeId= FC.LookUpTypeId 
					AND FC.FormId in ('292', '292a', '292b')
				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
				GROUP BY EEC.ElementId,L.LookUpId, EEC.ElementCategoryId, EEC.Description , L.Description
	

				) u
				ORDER BY u.SortOrder, u.Description
				");
	
			if(databaseName == NdbConstant.DB_ANALYSIS) 
				selectSql = selectSql.Replace("$DBFlag$", "IsS1Selectable");
			else
				selectSql = selectSql.Replace("$DBFlag$", "IsS2Selectable");
			if (time != "")
			{
				selectSql = selectSql.Replace("$TTT$", "AND @time >= EC.CYMonthStart AND @time <= EC.CYMonthEnd");
				selectSql = selectSql.Replace("$ETT$", "AND @time >= EEC.CYMonthStart AND @time <= EEC.CYMonthEnd");
			}
			else
			{
				selectSql = selectSql.Replace("$TTT$", null);
				selectSql = selectSql.Replace("$ETT$", null);
			}

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10), new SqlParameter("@time", SqlDbType.VarChar, 10) };
			parms[0].Value = elementId;
			parms[1].Value = time;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, selectSql.ToString(), parms);
		}
		
		public DataSet GetElement(string elementId, string databaseName,string time, string parent) {
			
//            StringBuilder selectSql = new StringBuilder(@"
//				SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
//				FROM (
//				SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
//				FROM TElementCategory EC 
//				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
//				WHERE ECR.ElementCategoryParent = @elementId AND EC.$DBFlag$ = 1 $TTT$
//
//				UNION ALL
//
//				SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description,'' Definition, '' Note, 
//					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
//						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 0 
//							WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 
//							WHEN COUNT( HC.ChildId) > 1 THEN 1 ELSE 0
//
//						END) hasChildren,
//						1 IsSelectable, EEC.SortOrder
//				FROM TElement_ElementCategory EEC LEFT OUTER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
//				LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
//				LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
//				LEFT OUTER JOIN TElement_Child HC ON HC.ElementId = EEC.ElementId
//				INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
//				WHERE EEC.ElementCategoryId = @elementId AND TE.$DBFlag$ = 1 $ETT$
//				GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description, EEC.SortOrder
//
//				UNION ALL
//
//				SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
//				EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
//				(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 
//				ELSE 0 END ) HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC INNER JOIN 
//					(SELECT DISTINCT PFFC.elementId, PFFC.ProgramId FROM TProgram_Form_FormCell PFFC
//					$Form$
//					WHERE CAST(PFFC.elementId AS VARCHAR(15)) = @elementId 
//							AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
//							$Parent$
//					UNION
//					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId 
//					) TF ON EEC.ElementId = TF.ElementId
//				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
//				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
//				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $Parent2$
//				GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description
//
//				UNION ALL
//
//				SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
//				EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
//				'' Definition, '' Note, 0 HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC 
//				INNER JOIN       
//				(SELECT DISTINCT PFFC.elementId, PFFC.ProgramId FROM TProgram_Form_FormCell PFFC
//						$Form$
//						WHERE CAST(PFFC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
//					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
//					$Parent$
//					UNION
//					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
//					TF ON EEC.ElementId = TF.ElementId
//				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
//				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
//				WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
//				AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END)
//				$Parent2$
//				
//				Union All
//					
//				SELECT  DISTINCT CAST(HC.ElementId AS varchar(15)) +':C:'+ HC.ChildId   AS ElementId  , CAST(HC.ElementId AS varchar(15)) ElementParent,
//				EEC.Description + ':'+ C.Description  Description,'' Definition, '' Note, 
//				(CASE WHEN COUNT(HC.ChildId)>1 THEN 1 ELSE 0 END) HasChildren, 
//				1 IsSelectable, 1 SortOrder
//				FROM TElement_ElementCategory EEC
//					INNER JOIN
//					TElement_Child HC ON EEC.ElementId = HC.ElementId
//					INNER JOIN
//					TChild C ON HC.ChildId = C.ChildId
//				
//				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
//				GROUP BY HC.ElementId,HC.ChildId, EEC.ElementCategoryId, EEC.Description , C.Description
//	
//
//				) u
//				ORDER BY u.SortOrder, u.Description
//				");

            //CR 2202
            StringBuilder selectSql = new StringBuilder(@"
				SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
				FROM (
				SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
				FROM TElementCategory EC 
				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
				WHERE ECR.ElementCategoryParent = @elementId AND EC.$DBFlag$ = 1 $TTT$

				UNION ALL

				SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description,'' Definition, '' Note, 
					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 0 
							WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 
							WHEN COUNT( HC.LookupId) > 1 THEN 1 ELSE 0

						END) hasChildren,
						1 IsSelectable, EEC.SortOrder
				FROM TElement_ElementCategory EEC LEFT OUTER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
				LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
				LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
				LEFT OUTER JOIN 
                (SELECT pffc.ElementId, L.LookUpId FROM TProgram_Form_FormCell PFFC  
					INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId
					INNER JOIN TLookUp L on L.LookUpTypeId= FC.LookUpTypeId and FC.FormId IN ('292', '292a', '292b')) as HC  ON HC.ElementId = EEC.ElementId
				INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
				WHERE EEC.ElementCategoryId = @elementId AND TE.$DBFlag$ = 1 $ETT$
				GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description, EEC.SortOrder

				UNION ALL

				SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
				EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
				(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 
				ELSE 0 END ) HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC INNER JOIN 
					(SELECT DISTINCT PFFC.elementId, PFFC.ProgramId FROM TProgram_Form_FormCell PFFC
					$Form$
					WHERE CAST(PFFC.elementId AS VARCHAR(15)) = @elementId 
							AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
							$Parent$
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId 
					) TF ON EEC.ElementId = TF.ElementId
				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $Parent2$
				GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description

				UNION ALL

				SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
				EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
				'' Definition, '' Note, 0 HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC 
				INNER JOIN       
				(SELECT DISTINCT PFFC.elementId, PFFC.ProgramId FROM TProgram_Form_FormCell PFFC
						$Form$
						WHERE CAST(PFFC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					$Parent$
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					TF ON EEC.ElementId = TF.ElementId
				INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
				INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
				WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
				AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END)
				$Parent2$
				
				Union All
					
				SELECT  DISTINCT CAST(EEC.ElementId AS varchar(15)) +':C:'+ L.LookUpId   AS ElementId  , CAST(EEC.ElementId AS varchar(15)) ElementParent,
				EEC.Description + ':'+ L.Description  Description,'' Definition, '' Note, 
				0 HasChildren, 
				1 IsSelectable, 1 SortOrder
				FROM TElement_ElementCategory EEC
					INNER JOIN
					TProgram_Form_FormCell PFFC ON EEC.ElementId=PFFC.ElementId 
					INNER JOIN TFormCell FC ON PFFC.FormCellId=FC.FormCellId
					INNER JOIN TLookUp L ON L.LookUpTypeId= FC.LookUpTypeId 
					AND FC.FormId in ('292', '292a', '292b')
				
				WHERE CAST(EEC.ElementId as varchar(15))= @elementId $ETT$
				GROUP BY EEC.ElementId,L.LookUpId, EEC.ElementCategoryId, EEC.Description , L.Description
	

                


				) u
				ORDER BY u.SortOrder, u.Description
				");
	
			if(databaseName == NdbConstant.DB_ANALYSIS) 
				selectSql = selectSql.Replace("$DBFlag$", "IsS1Selectable");
			else
				selectSql = selectSql.Replace("$DBFlag$", "IsS2Selectable");
			if (time != "") {
				selectSql = selectSql.Replace("$TTT$", "AND @time >= EC.CYMonthStart AND @time <= EC.CYMonthEnd");
				selectSql = selectSql.Replace("$ETT$", "AND @time >= EEC.CYMonthStart AND @time <= EEC.CYMonthEnd");
			}
			else {
				selectSql = selectSql.Replace("$TTT$", null);
				selectSql = selectSql.Replace("$ETT$", null);
			}

			if (parent !="" ) {
                selectSql = selectSql.Replace("$Parent$", " AND EEC.ElementCategoryId=@ParentCategoryId AND TPF.CYMonthEnd> (EEC.CYMonthStart-1)*100+10");
                selectSql = selectSql.Replace("$Parent2$", " AND EEC.ElementCategoryId=@ParentCategoryId ");
                selectSql = selectSql.Replace("$Form$", " INNER JOIN  TProgram_Form TPF on TPF.FormId = PFFC.FormId and TPF.ProgramId= PFFC.ProgramId INNER JOIN M1.dbo.TElement_ElementCategory EEC ON PFFC.ElementId=EEC.ElementId AND PFFC.FormId=EEC.FormId ");
			}else {
				selectSql = selectSql.Replace("$Parent$", null);
                selectSql = selectSql.Replace("$Parent2$", null);
				selectSql = selectSql.Replace("$Form$", null);		
			}
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10), 
														new SqlParameter("@time", SqlDbType.VarChar, 10), 
														new SqlParameter("@ParentCategoryId", SqlDbType.VarChar, 10) 
													  };
			parms[0].Value = elementId;
			parms[1].Value = time;
			parms[2].Value = parent;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, selectSql.ToString(), parms);
		}
		

		
		/*
		 * Add New function in NDB, because this function will be called 
		 * in ReportTree.aspx.cs
		 * Commented by SZheng 
		 * 
		 */
		public DataSet GetElementLLUPIDBTree(string elementId, bool isPIDB)
		{
			StringBuilder sql;
			sql = new StringBuilder(@"
					SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
					FROM (
					SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
					FROM TElementCategory EC 
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = @elementId $FLAG$

					UNION ALL

					SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description, Definition,  Note, 
					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 0 
						WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 ELSE 0
						END) hasChildren,
						(CASE  WHEN COUNT(DISTINCT EB.ProgramId) >  1 THEN 0 
						       WHEN (COUNT(DISTINCT EB.ProgramId) = 0 AND COUNT(DISTINCT TF.ProgramId) >  1) THEN 0  ELSE 1
						END)   IsSelectable, EEC.SortOrder
					FROM TElement_ElementCategory EEC 
					INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
					LEFT OUTER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
					LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
					LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
					WHERE EEC.ElementCategoryId = @elementId AND TE.IsBudget = 1
					GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description,Definition,  Note, EEC.SortOrder

					UNION ALL

					SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
					EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
					(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 ELSE 0 END ) HasChildren, 
					(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 0 ELSE 1 END ) IsSelectalbe, 1 SortOrder
					FROM TElement_ElementCategory EEC INNER JOIN 
					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
					WHERE CAST(elementId AS VARCHAR(15)) = @elementId AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId ) TF ON EEC.ElementId = TF.ElementId
					INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
					INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
					WHERE CAST(EEC.ElementId as varchar(15))= @elementId
					GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description

					UNION ALL

					SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
					EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
					'' Definition, '' Note, 0 HasChildren, 1 IsSelectalbe, 1 SortOrder
					FROM TElement_ElementCategory EEC 
					INNER JOIN       
					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
						WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					TF ON EEC.ElementId = TF.ElementId
					INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
					INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
					WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END)
				) u
				ORDER BY u.SortOrder
				");

			sql.Replace("$FLAG$", ((isPIDB==false)?" AND EC.IsS2Selectable = 1":""));
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10)};
			parms[0].Value = elementId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString(), parms);
		}

		/*
		 * This function is no use any meore, because this function will be replaced with GetElementLLUPIDBTree  
		 * GetLowestLevelUpdateElement is originally called in ReportTree.aspx.cs
		 * Commented by SZheng 
		 * 
		 */
		public DataSet GetLowestLevelUpdateElement(string elementId) 
		{
			string sql;
			sql = @"
					SELECT u.ElementId ElementId, u.ElementParent ElementParent, u.Description Description, u.Definition Definition, u.Note Note, u.hasChildren hasChildren, u.IsSelectable IsSelectable, u.SortOrder SortOrder
					FROM (
					SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Definition, '' Note, 1 hasChildren, 0 IsSelectable, EC.SortOrder
					FROM TElementCategory EC 
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = @elementId AND EC.IsS2Selectable = 1

					UNION ALL

					SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description,'' Definition, '' Note, 
					(CASE  WHEN COUNT(DISTINCT EB.ProgramId) > 1 THEN 1 
						WHEN COUNT(DISTINCT EB.ProgramId) = 1 THEN 0 
						WHEN COUNT(DISTINCT TF.ProgramId) > 1 THEN 1 ELSE 0
						END) hasChildren,
						(CASE  WHEN COUNT(DISTINCT EB.ProgramId) >  1 THEN 0 
						       WHEN (COUNT(DISTINCT EB.ProgramId) = 0 AND COUNT(DISTINCT TF.ProgramId) >  1) THEN 0  ELSE 1
						END)   IsSelectable, EEC.SortOrder
					FROM TElement_ElementCategory EEC INNER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
					INNER JOIN TElement TE ON EEC.ElementId = TE.ElementId
					LEFT OUTER JOIN TProgram_Form_FormCell TF ON EEC.ElementId = TF.ElementId
					LEFT OUTER JOIn TElementException EB ON EEC.ElementId = EB.ElementId 
					WHERE EEC.ElementCategoryId = @elementId AND TE.IsBudget = 1
					GROUP BY EEC.ElementId, EEC.ElementCategoryId, EEC.Description, EEC.SortOrder

					UNION ALL

					SELECT  CAST(EEC.ElementId AS varchar(15)) + ':B:'+ TP.BenefitId  ElementId , CAST(EEC.ElementId AS varchar(15)) ElementParent,
					EEC.Description + ':'+ TB.Description  Description,'' Definition, '' Note, 
					(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 1 ELSE 0 END ) HasChildren, 
					(CASE WHEN COUNT(DISTINCT TP.ProgramId) > 1 THEN 0 ELSE 1 END ) IsSelectalbe, 1 SortOrder
					FROM TElement_ElementCategory EEC INNER JOIN 
					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
					WHERE CAST(elementId AS VARCHAR(15)) = @elementId AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(elementId AS VARCHAR(15)) = @elementId ) TF ON EEC.ElementId = TF.ElementId
					INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
					INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
					WHERE CAST(EEC.ElementId as varchar(15))= @elementId
					GROUP BY TP.BenefitId , EEC.ElementId, EEC.Description , TB.Description

					UNION ALL

					SELECT DISTINCT CAST(EEC.ElementId AS varchar(15))+ ':S:'+TP.ProgramId  AS ElementId ,  CAST(@elementId as varchar(15)) ElementParent,
					EEC.Description + ':' + TB.Description + ':' + SUBSTRING(TP.ProgramId, CHARINDEX('.', TP.ProgramId ) + 1, CHARINDEX('.', TP.ProgramId,5)- CHARINDEX('.',TP.ProgramId )-1) AS Description, 
					'' Definition, '' Note, 0 HasChildren, 1 IsSelectalbe, 1 SortOrder
					FROM TElement_ElementCategory EEC 
					INNER JOIN       
					(SELECT DISTINCT elementId, ProgramId FROM TProgram_Form_FormCell
						WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND NOT EXISTS ( SELECT * FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					UNION
					SELECT DISTINCT elementId, ProgramId FROM TElementException WHERE CAST(ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END) )
					TF ON EEC.ElementId = TF.ElementId
					INNER JOIN TProgram TP ON TF.ProgramId = TP.ProgramId
					INNER JOIN TBenefit TB ON TP.BenefitId = TB.BenefitId
					WHERE CAST(EEC.ElementId As varchar(15))= (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN LEFT(@elementId, CHARINDEX(':', @elementId) - 1) ELSE @elementId END)
					AND TP.BenefitId = (CASE WHEN CHARINDEX(':', @elementId) > 0 THEN RIGHT(@elementId, LEN(@elementId) - CHARINDEX(':', @elementId) - 2) ELSE @elementId END)
				) u
				ORDER BY u.SortOrder
				";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10)};
			parms[0].Value = elementId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}


		public NdbReportSpecification GetNdbReport(string reportId) 
		{
			NdbReportSpecification report = new NdbReportSpecification();
			if (report.Load(reportId) == true)
				return report;
			else
				return null;
		}

		public int GetNdbCutOffTime(string databaseName) 
		{
			int cutOffTime = 200309;
			string sql = @"
				SELECT CYMonthEnd FROM TNdbDatabase WHERE NdbDatabaseId = @DatabaseName
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@DatabaseName", SqlDbType.VarChar,100)		};
			parms[0].Value = databaseName;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					cutOffTime = Int32.Parse(reader["CYMonthEnd"].ToString());
				}
				reader.Close();
			}
			return cutOffTime;
		}

		public int GetReportCutOffTime(string reportId, string databaseName)
		{
			int rt = GetNdbCutOffTime(databaseName);
			
			if(databaseName.Equals("ANALYSIS"))
				rt = rt + 1;
			else
				rt = rt + 2;

			int backOff = 0;

			switch(reportId.ToUpper())
			{
				case "WIC131":		backOff = 1;
					break;
				case "RAWICCFOOD":		backOff = 1;
					break;
                //CR 2598
                //case "NDBFSPSBPA": backOff = 1;
                //    break;
                case "FSPKD2": backOff = 1;
                    break;
				case "RAWICCNSA":		backOff = 1;
					break;
				case "RAWICMISC":		backOff = 1;
					break;
				case "RAWICSAM":		backOff = 7;
					break;
				case "RAWICEBT":		backOff = 7;
					break;
				
				case "SNAR041R1":	//Child Nutrition
				case "SNAR042R1":
				case "SNAR045R1":
				case "SNAR046R1":
				case "SNAR065R1":
				case "SNAR081R1":
				case "SNFA001R1":
				case "SMI":
				case "SNCT002R1":	//Food Distribution
				case "SNCT013R1":
                case "SNCT013R2":  // CR 2546
                case "SNCT014R1":
				case "SNCT022R1":
				case "SNCT023R1":
				case "SNCT024R1":
				case "SNCT025R1":
				case "SNCT027R1":
				case "SNCT027R2":
				case "SNCT027R3":
				case "SNCT028R1":
				case "SNCT031R1":
				case "SNFA039R1":
				case "SNAR123R3":	//WIC
				case "SNAR122R3":
				case "SNAR121R3":
				case "SNAR124R3":
				case "WICPARTLAT":
					//New CN Canned Report 
				case "CN-ARTMII":
				case "CN-NSLPE":
				case "CN-DCV":	
				case "FSPSBPS":
                
                case "NDBFSPSBPP":
                case "NDBFSPSBPR":
                case "NDBFSPSBPRPEBTE":
                case "NDBFSPSBPRPEBTO":
                    backOff = 2;
                    break;
               
				case "WICPARTFY":	/*
									 * For this report show up to previous FY
									 * E.G. if 200305, return 200209.
									 *      if 200310, return 200309.
									 */
					if ((rt % 100) < 10)
						rt = rt - (rt % 100) - 100 + 9;
					else
						rt = rt - (rt % 100) + 9;
					break;
			}

			if (backOff > 0)
				rt = (rt % 100 > backOff) ? rt-backOff: ( (rt-100)+12-backOff);

			int year = Convert.ToInt32(rt.ToString().Substring(0,4));
			int month = Convert.ToInt32(rt.ToString().Substring(4));
			if (month > 12)
			{
				rt = (year+1) * 100 + (month - 12);
			}

			return rt;
		}

		public int GetNdb366ACutOffTime(string databaseName) 
		{
			int cutOffTime = 200309;
			string sql = @"
				SELECT CYMonthEnd366A FROM TNdbDatabase WHERE NdbDatabaseId = @DatabaseName
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@DatabaseName", SqlDbType.VarChar,100)		};
			parms[0].Value = databaseName;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					cutOffTime = Int32.Parse(reader["CYMonthEnd366A"].ToString());
				}
				reader.Close();
			}
			return cutOffTime;
		}
		
		public DataSet GetProgramFormVersionList(string formId, string programId) 
		{
			// get program form start and end yaer
//            string sql = @"SELECT ISNULL(MIN(CYMonthStart), '0') YStart, ISNULL(MAX(CYMonthEnd), '0') YEnd FROM Tgency_Program_FormWhen
//						 WHERE(FormId = @formId ) AND (ProgramId = @programId)";
            string sql = @"SELECT ISNULL(MIN(CYMonthStart), '0') YStart, ISNULL(MAX(CYMonthEnd), '0') YEnd FROM TProgram_Form
						 WHERE(FormId = @formId ) AND (ProgramId = @programId)";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@programId", SqlDbType.VarChar, 12)
													  };
			parms[0].Value = formId;
			parms[1].Value = programId;
			DataSet programFormVersion =  SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
			
			int nProgStart = 0; 
			int nProgEnd = 999999;
			DataTable dt = programFormVersion.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				nProgStart = Convert.ToInt32(dr["YStart"]);
				nProgEnd = Convert.ToInt32(dr["YEnd"]);
				break;
			}
			
			// get form versions
			DataSet VersionList = GetFormVersionList(formId);

			// filter out versions
			DataTable dtFormVersion = VersionList.Tables[0];
			int cyMonthStart, cyMonthEnd;
			foreach (DataRow dr in dtFormVersion.Rows) 
			{
				cyMonthStart = Convert.ToInt32(dr["CyMonthStart"]);
				cyMonthEnd = Convert.ToInt32(dr["CyMonthEnd"]);

				// modify cyMonthStart and cyMonthEnd
				if(cyMonthStart > nProgEnd || cyMonthEnd <= nProgStart) 
				{ 
					// remove this version row
					dr.Delete();
				}
				else if(cyMonthStart >= nProgStart && cyMonthEnd <= nProgEnd) 
				{ 
					// just use version data
					// do nothing
				}
				else if (cyMonthStart >= nProgStart && cyMonthEnd >= nProgEnd) 
				{ 
					// use nYearEnd as version End
					dr["CyMonthEnd"] = Convert.ToString(nProgEnd);
				}
				else if(cyMonthStart < nProgStart && cyMonthEnd > nProgStart && cyMonthEnd <= nProgEnd) 
				{ 
					// use nYearStart as version Start
					dr["CyMonthStart"] = Convert.ToString(nProgStart);
				}
			}
			return VersionList;
		}

		public DataSet GetFormVersionList(string formId) 
		{
			//string sql = @"SELECT Version, FormId, Title, CYMonthStart, CYMonthEnd FROM TFormVersion WHERE FormId = @formId ORDER BY Version DESC";
			string sql = @"SELECT Version, FormId, Title, CYMonthStart, CYMonthEnd FROM TFormVersion WHERE FormId = @formId 
            Union SELECT Version, FormId, Title, CYMonthStart, CYMonthEnd FROM TFormVersionExtra WHERE FormId = @formId ORDER BY Version DESC, Title DESC";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parms[0].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		/*
		 * We still use this function in NDB Original Source code 
		 * The difference between NDB and PIDB is that 
		 * In NDB we change FSP to SNAP- and add a condition 
		 * "Where BenefitId <> 'OP'
		 */ 


		public DataSet GetProgramAggregateList() 
		{
			string sql = @"
				SELECT 'SNAP' ProgramId, 'All Supplemental Nutrition Assistance Programs' Description, 'SNAP - All Supplemental Nutrition Assistance Programs' Display, 'M' ProgramGroupType
				UNION ALL
				SELECT B.BenefitId ProgramId, B.Description, 'SNAP-' + B.BenefitId + ' - ' + ISNULL(B.Description, '') Display, 'B' ProgramGroupType
				FROM TBenefit B  Where BenefitId <> 'OP'
				UNION ALL
				SELECT DISTINCT P.ProgramId, P.Description, P.ProgramId + ' - ' + ISNULL(P.Description, '') Display, 'P' ProgramGroupType
				FROM TProgram P
				INNER JOIN TProgram_Form PF ON PF.ProgramId = P.ProgramId
				WHERE FormId IS NOT NULL AND MainProgramId = 'SNAP' AND P.ProgramId <> 'FSP.46'
				UNION ALL
				SELECT DISTINCT P.ProgramId, P.Description, P.ProgramId + ' - ' + ISNULL(P.Description, '') Display, 'P' ProgramGroupType
				FROM TProgram P
				INNER JOIN TProgram_Form PF ON PF.ProgramId = P.ProgramId
				WHERE FormId IS NOT NULL AND MainProgramId <> 'SNAP'
			";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

        // CR2160 we don't show 640 form in the Summary tab in form view and Submission tabs.
		public DataSet GetFormAggregateList(string programId, string programGroupType) 
		{
			string sql;
			switch (programGroupType) 
			{
				case "M":
					/*sql = @"
						SELECT DISTINCT F.FormId, F.Description, F.FormId + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId 
						INNER JOIN TProgram P ON PF.ProgramId = P.ProgramId AND P.MainProgramId = @programId
					";*/
					sql = @"
						SELECT DISTINCT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId 
						INNER JOIN TProgram P ON PF.ProgramId = P.ProgramId AND P.MainProgramId = @programId
					";
					break;
				case "B":
					/*sql = @"
						SELECT DISTINCT F.FormId, F.Description, F.FormId + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId 
						INNER JOIN TProgram P ON PF.ProgramId = P.ProgramId AND P.BenefitId = @programId
					";*/
					sql = @"
						SELECT DISTINCT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId 
						INNER JOIN TProgram P ON PF.ProgramId = P.ProgramId AND P.BenefitId = @programId
					";
					break;
				default:
					/*sql = @"
						SELECT F.FormId, F.Description, F.FormId + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId WHERE ProgramId = @programId
					";*/
					sql = @"
						SELECT F.FormId, F.Description, F.FormName + ' - ' + ISNULL(F.Description, '') Display 
						FROM TProgram_Form PF 
						INNER JOIN TForm F ON PF.FormId = F.FormId and F.FormId<>'640' WHERE ProgramId = @programId AND ISACTIVE =1
					";
					break;
			}
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12)};
			parms[0].Value = programId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyAggregateList(string programId, string formId, int stateId, string programGroupType) 
		{
			string sql;
			switch (programGroupType) 
			{
				case "M":
					sql = @"
						SELECT DISTINCT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
						FROM TAgency_Program_Form APF
						INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
						INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
						WHERE P.MainProgramId = @programId AND FormId = @formId AND StateId = @stateId
					";
					break;
				case "B":
					sql = @"
						SELECT DISTINCT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
						FROM TAgency_Program_Form APF
						INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
						INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
						WHERE P.BenefitId = @programId AND FormId = @formId AND StateId = @stateId
					";
					break;
				default:
					sql = @"
						SELECT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
						FROM TAgency_Program_Form APF
						INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
						WHERE ProgramId = @programId AND FormId = @formId AND StateId = @stateId
					";
					break;
			}
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@stateId", SqlDbType.Int)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = stateId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetRegionList() 
		{
			StringBuilder str = new StringBuilder();
			string sql = "SELECT RegionId, Name, ShortName, ShortName + ' ' + Name Display FROM TRegion ORDER BY RegionId";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetStateList() 
		{
			StringBuilder str = new StringBuilder();
			string sql = "SELECT StateId, Name, ShortName, ShortName + ' ' + Name Display FROM TState ORDER BY StateId";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public string GetName(int LocationList) 
		{
			StringBuilder str = new StringBuilder();
			string sql;
			string name1;
									
			if (LocationList == 0)
			{
				return "US Summary";
			}
			if (LocationList < 0)
			{ 
				DataSet ds;
				sql = @"
                    SELECT NAME FROM TREGION WHERE REGIONID = @LocationList";
				SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@LocationList", SqlDbType.VarChar, 10) };
				parms[0].Value = LocationList;
				
				ds =  SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
				name1 = ds.Tables[0].Rows[0]["NAME"].ToString();
				parms[0].Value = name1;
				return name1;
			}
				
			if (LocationList > 0)
			{ 
				DataSet ds;
				sql = @"
                    SELECT NAME FROM TSTATE WHERE STATEID = @LocationList";
				SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@LocationList", SqlDbType.VarChar, 10) };
				parms[0].Value = LocationList;
				
				ds =  SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
				name1 = ds.Tables[0].Rows[0]["NAME"].ToString();
				parms[0].Value = name1;
				return name1;
			}

			else 
			{
				return "0";
			}
		}

		public string GetName(string LocationList) 
		{
			StringBuilder str = new StringBuilder();
			string sql;
			string name1;
									
			DataSet ds;
			sql = @"
				SELECT NAME FROM TAGENCY WHERE AGENCYID = @LocationList";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@LocationList", SqlDbType.VarChar, 10) };
			parms[0].Value = LocationList;
			
			ds =  SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
			name1 = ds.Tables[0].Rows[0]["NAME"].ToString();
			parms[0].Value = name1;
			return name1;
		}

		public DataSet GetStateList(int regionId) 
		{
			StringBuilder str = new StringBuilder();
			string sql = "SELECT StateId, Name, ShortName, ShortName + ' ' + Name Display FROM TState WHERE RegionId = @regionId";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@regionId", SqlDbType.Int)};
			parms[0].Value = regionId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		//The following 2 datasets are being created for the new requirement for Kd21 to get separeate ITO sheets.
		public DataSet GetITOList(string reportLocationId,string reportTime)
		{
			string sql = "Select distinct agencyid from $DB$.dbo.TMeasure where agencyid like '__990__' " + 
				"and $locationId$ and fiscalyear = $fiscalyear$ " + 
				" and (elementid = 48752 or elementid = 48753 or elementid = 48754 or " + 
				"elementid = 48755 or elementid = 48026 or elementid = 48549 or elementid = 60013 or elementid = 48707 or elementid = 48708)";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			if (Int32.Parse(reportLocationId) > 0) 
				sql = sql.Replace("$locationId$","stateid = " + reportLocationId);
			else sql = sql.Replace("$locationId$","RegionId = " + reportLocationId);
			
			sql = sql.Replace("$fiscalyear$", reportTime);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

		}

		//KD21x
		public DataSet GetITOListx(string reportLocationId,string reportTime)
		{
			string sql = "Select distinct agencyid from $DB$.dbo.TMeasure where agencyid like '__990__' " + 
				"and $locationId$  " + 
				" and (elementid = 48752 or elementid = 48753 or elementid = 48754 or " + 
				"elementid = 48755 or elementid = 48026 or elementid = 48549 or elementid = 60013 or elementid = 48707 or elementid = 48708)";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			if (Int32.Parse(reportLocationId) > 0) 
				sql = sql.Replace("$locationId$","stateid = " + reportLocationId);
			else sql = sql.Replace("$locationId$","RegionId = " + reportLocationId);
			
			//sql = sql.Replace("$fiscalyear$", reportTime);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

		}


		public DataSet GetAgencynonITOList(string locationId,string reportTime)
		{
			string sql = "Select distinct agencyid from $DB$.dbo.TMeasure where agencyid not like '__990__' " + 
				"and $locationId$ and fiscalyear = $fiscalyear$ " + 
				" and (elementid = 48752 or elementid = 48753 or elementid = 48754 or " + 
				"elementid = 48755 or elementid = 48026 or elementid = 48549 or elementid = 60013 or elementid = 48707 or elementid = 48708)";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			if (Int32.Parse(locationId) > 0) 
				sql = sql.Replace("$locationId$","stateid = " + locationId);
			else sql = sql.Replace("$locationId$","RegionId = " + locationId);
			
			sql = sql.Replace("$fiscalyear$", reportTime);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

		}


		public DataSet GetAgencynonITOListx(string locationId,string reportTime)
		{
			string sql = "Select distinct agencyid from $DB$.dbo.TMeasure where agencyid not like '__990__' " + 
				"and $locationId$ " + 
				" and (elementid = 48752 or elementid = 48753 or elementid = 48754 or " + 
				"elementid = 48755 or elementid = 48026 or elementid = 48549 or elementid = 60013 or elementid = 48707 or elementid = 48708)";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			if (Int32.Parse(locationId) > 0) 
				sql = sql.Replace("$locationId$","stateid = " + locationId);
			else sql = sql.Replace("$locationId$","RegionId = " + locationId);
			
			//sql = sql.Replace("$fiscalyear$", reportTime);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

		}

		public DataSet GetStateAggregateList(string programId, string formId, string programGroupType) 
		{
			string sql;
			switch (programGroupType) 
			{
				case "M":
					sql = @"
						SELECT DISTINCT ST.StateId, ST.Name, ST.ShortName + ' - ' + ISNULL(ST.Name, '') Display
						FROM TState ST
						INNER JOIN TAgency A ON A.StateId = ST.StateId
						INNER JOIN TAgency_Program_Form APF ON APF.AgencyId = A.AgencyId
						INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
						WHERE P.MainProgramId = @programId AND FormId = @formId
						ORDER BY ST.StateId					
					";
					break;
				case "B":
					sql = @"
						SELECT DISTINCT ST.StateId, ST.Name, ST.ShortName + ' - ' + ISNULL(ST.Name, '') Display
						FROM TState ST
						INNER JOIN TAgency A ON A.StateId = ST.StateId
						INNER JOIN TAgency_Program_Form APF ON APF.AgencyId = A.AgencyId
						INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
						WHERE P.BenefitId = @programId AND FormId = @formId					
						ORDER BY ST.StateId					
					";
					break;
				default:
					sql = @"
						SELECT DISTINCT ST.StateId, ST.Name, ST.ShortName + ' - ' + ISNULL(ST.Name, '') Display
						FROM TState ST
						INNER JOIN TAgency A ON A.StateId = ST.StateId
						INNER JOIN TAgency_Program_Form APF ON APF.AgencyId = A.AgencyId
						INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
						WHERE P.ProgramId = @programId AND FormId = @formId
						ORDER BY ST.StateId					
					";
					break;
			}
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
			};
			parms[0].Value = programId;
			parms[1].Value = formId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public void GetFormFiscalYear(string formId, out int yearStart, out int yearEnd) 
		{
			/*
			string sql = @"
				SELECT FV.FormId, MIN(TB.FiscalYear) FiscalYearStart, MAX(ISNULL(TE.FiscalYear, DATEPART(""yyyy"", GetDate()) + CASE WHEN DATEPART(""mm"", GetDate()) > 9 THEN 1 ELSE 0 END)) FiscalYearEnd 
				FROM TFormVersion FV
				LEFT JOIN TCYMonth TB ON TB.CYMonth = FV.CYMonthStart
				LEFT JOIN TCYMonth TE ON TE.CYMonth = FV.CYMonthEnd
				WHERE FV.FormId = @formId
				GROUP BY FV.FormId
			";
			*/
			string sql = @"
				SELECT FV.FormId, MIN(TB.FiscalYear) FiscalYearStart, MAX(TE.FiscalYear) FiscalYearEnd 
				FROM TFormVersion FV
				LEFT JOIN TCYMonth TB ON TB.CYMonth = FV.CYMonthStart
				LEFT JOIN TCYMonth TE ON TE.CYMonth = FV.CYMonthEnd
				WHERE FV.FormId = @formId
				GROUP BY FV.FormId
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@formId", SqlDbType.VarChar, 10) };
			parms[0].Value = formId;
			//return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					yearStart = GetYearStart(Convert.ToInt32(reader["FiscalYearStart"]));
					yearEnd = GetYearEnd(Convert.ToInt32(reader["FiscalYearEnd"]));
				} 
				else 
				{
					yearStart = GetYearStart(0);
					yearEnd = GetCurrentFiscalYear();
				}
				reader.Close();
			}
		}


		public DataSet GetFormFiscalYear(string formId) 
		{
			string sql = @"
				SELECT DISTINCT FV.FormId, FV.Version, T.FiscalYear, CAST(T.FiscalYear AS varchar(4)) + ',' + CAST(FV.Version AS varchar(6)) YearVersion
				FROM TFormVersion FV
				CROSS JOIN TCYMonth T 
				WHERE T.CYMonth BETWEEN FV.CYMonthStart AND FV.CYMonthEnd
				AND FormId = @formId
				AND T.FiscalYear <= DATEPART(""yyyy"", d2i.dbo.FGetEasternTime()) + CASE WHEN DATEPART(""mm"", d2i.dbo.FGetEasternTime()) > 9 THEN 1 ELSE 0 END
				ORDER BY YearVersion DESC
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@formId", SqlDbType.VarChar, 10) };
			parms[0].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetGateProgList() 
		{
			string sql = @"SELECT DISTINCT MainProgramId FROM TGate ORDER BY MainProgramId ASC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		//		public DataSet GetGateList() {
		//			string sql = @"SELECT * FROM TGate WHERE IsSelectable = '1' ORDER BY MainProgramId, FormId ASC";
		//			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		//
		//		}

		public DataSet GetGateList() 
		{
			string sql = @"SELECT distinct MainProgramId, FormId, GroupNumber, IsClosed, LoadNow 
						   FROM TGate WHERE IsSelectable = '1' ORDER BY GroupNumber, 
						   MainProgramId, FormId ASC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public int UpdateTable(DataSet ds, string selectQuery) 
		{
			int rowUpdated = 0;
			/*
			 * This procedure is invoked by UpdateDB.aspx and ConfirmJob.aspx 
			 * to update the TGate table.  Modify the connection string to point
			 * to the M1 database (where TGate resides) instead of the D2I database.
			 */
			string conM1 = con.Replace("database=D2I", "database=M1");
			SqlConnection Conn = new SqlConnection(conM1);
			Conn.Open();
			SqlDataAdapter dataAdapter = new SqlDataAdapter();
			dataAdapter.SelectCommand = new SqlCommand(selectQuery, Conn);
			SqlCommandBuilder bldr = new SqlCommandBuilder(dataAdapter);
			dataAdapter.UpdateCommand = bldr.GetUpdateCommand();
			SqlTransaction transaction;
			transaction = Conn.BeginTransaction();

			try 
			{
				dataAdapter.UpdateCommand.Transaction = transaction;
				rowUpdated = dataAdapter.Update(ds);
				transaction.Commit();
			}
			catch(Exception ex) 
			{
				try 
				{
					transaction.Rollback();
					Console.WriteLine("An exception of type " + ex.GetType() +
						" was encountered while attempting to roll back the transaction.");
					Conn.Close();
				}
				catch (SqlException ex2) 
				{
					if (transaction.Connection != null) 
					{
						Console.WriteLine("An exception of type " + ex2.GetType() +
							" was encountered while attempting to roll back the transaction.");
						Conn.Close();
					}
				}
			}
			Conn.Close();
			return (rowUpdated);
		}

		public DataSet GetJobStatus(string sortString) 
		{
			//		string sql = @"SELECT * FROM TJob ORDER BY UpdateDateTime, JobId DESC";
			string sql = @"SELECT JobId, ReferenceId, UpdateDateTime, Description, Status FROM $DB$..TJob ORDER BY " + sortString;
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetProcessStatus() 
		{
			string sql = @"SELECT * FROM $DB$..TProcess";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}


		/*
		 * Translate Element Selection Input ( i.e. 30001:B:CA) to descriptions needed to SC/SS report, (i.e. (
		 * "Electronic Benifit Transfer br/ 388 Total Insuance"
		 * */
		public string displayElement( string elementInput) 
		{
			string[] each = (elementInput.Replace(",","")).Split(new Char[] {':'});
            //string elementId, elementGroupType, elementGroup;
           //CR 2202
            string elementId, elementDescription, elementGroupType, elementGroup;
			// get elementdescription and default element group
			elementId = each[0];
			elementGroupType = "";
			//			string sql = @"	SELECT DISTINCT ISNULL(CASE WHEN TF.ProgramId like 'FSP%' THEN 'FSP All' ELSE TF.ProgramId END, ' ') Program, dbo.fTrimElementDescription(EEC.Description) AS Description 
			//							FROM  TElement_ElementCategory EEC LEFT OUTER JOIN TProgram_Form_FormCell TF ON TF.ElementId = EEC.ElementId
			//							WHERE eec.ElementId = @elementId ";
			string sql = @"	SELECT DISTINCT ISNULL(CASE WHEN TF.ProgramId like 'FSP%' THEN 'SNAP All' ELSE TF.ProgramId END, ' ') Program, dbo.fTrimElementDescription(EEC.Description) AS Description 
							FROM  TElement_ElementCategory EEC LEFT OUTER JOIN TProgram_Form_FormCell TF ON TF.ElementId = EEC.ElementId
							WHERE eec.ElementId = @elementId ";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10) };
			parms[0].Value = elementId;

			DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql,parms);
            //elementId = ds.Tables[0].Rows[0]["Description"].ToString();
            //CR 2202
            elementDescription = ds.Tables[0].Rows[0]["Description"].ToString();
			elementGroup= ds.Tables[0].Rows[0]["Program"].ToString();

			//retrieve subprogram level or benefit level descripition.
			if (each.Length > 1) 
			{
				elementGroupType = each[1];
				elementGroup=each[2];
			}
			sql= "";
			if (elementGroupType =="B")
				//				sql = @" SELECT 'FSP '+ BenefitId Description FROM TBenefit WHERE BenefitId = @elementGroupType";
				sql = @" SELECT 'SNAP-'+ BenefitId Description FROM TBenefit WHERE BenefitId = @elementGroupType";
			
            //if (elementGroupType =="S")
            //    sql = @" SELECT REPLACE(SUBSTRING(ProgramId, 1,  CHARINDEX('.', ProgramId,5)-1), '.', ' ') AS Description FROM TProgram WHERE ProgramId = @elementGroupType";
			
            //    // CER: 1532. Edited by: MAbuAmara. To include Child concept. 12/20/2008
            //else
            //    if(elementGroupType == "C")
            //    sql = @" SELECT Description FROM TChild WHERE ChildId=@elementGroupType";


            //if (sql != "") 
            //{
            //    SqlParameter[] parms2 = new SqlParameter[] { new SqlParameter("@elementGroupType", SqlDbType.VarChar, 20) };
            //    parms2[0].Value = elementGroup;

            //    ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql,parms2);
            //    elementGroup = ds.Tables[0].Rows[0]["Description"].ToString();
            //}

            //CR 2202
            if (elementGroupType == "S")
                sql = @" SELECT REPLACE(SUBSTRING(ProgramId, 1,  CHARINDEX('.', ProgramId,5)-1), '.', ' ') AS Description FROM TProgram WHERE ProgramId = @elementGroupType";

                // CER: 1532. Edited by: MAbuAmara. To include Child concept. 12/20/2008
            else
                if (elementGroupType == "C")
                    //sql = @" SELECT Description FROM TChild WHERE ChildId=@elementGroupType";
                    sql = @"SELECT distinct L.LookUpId as ProgramGroup, L.Description, Left(PFFC.ElementId, 2) ElementGroup FROM TProgram_Form_FormCell PFFC INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId and PFFC.ElementId IS NOT NULL
INNER JOIN TLookUp L on L.LookupTypeId=FC.LookupTypeId AND FC.FormId in ('292', '292a', '292b') WHERE L.LookUpId = @elementGroupType and PFFC.ElementId = @elementId group by Left(PFFC.ElementId, 2), L.LookUpId, L.Description";

            if (sql != "")
            {
                if (elementGroupType == "C")
                {
                    SqlParameter[] parms2 = new SqlParameter[] {
														  new SqlParameter("@elementGroupType", SqlDbType.VarChar, 20),
														  new SqlParameter("@elementId", SqlDbType.VarChar, 10)
													  };
                    parms2[0].Value = elementGroup;
                    parms2[1].Value = elementId;
                    ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms2);
                    elementGroup = ds.Tables[0].Rows[0]["Description"].ToString();
                }
                else
                {
                    SqlParameter[] parms2 = new SqlParameter[] { new SqlParameter("@elementGroupType", SqlDbType.VarChar, 20) };
                    parms2[0].Value = elementGroup;
                    ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms2);
                    elementGroup = ds.Tables[0].Rows[0]["Description"].ToString();
                }
            }

			/*
			 * If the elementGroup text already appears in the element description (as
			 * represented by the variable elementId here), then do not prefix the
			 * element description with the elementGroup text.
			 */
            //if (elementId.Trim().IndexOf(elementGroup) >= 0)
            //    return elementId;
            //else	
            //    return elementGroup + " " + elementId;

            //CR 2202
            if (elementDescription.Trim().IndexOf(elementGroup) >= 0)
                return elementDescription;
            else
                return elementGroup + " " + elementDescription;
		}

		public DataSet GetLogInfo(int jobId) 
		{
			string sql = @"SELECT * FROM TLog WHERE JobId = @jobId";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@jobId", SqlDbType.Int)		};
			parms[0].Value = jobId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public void GetElementDefinition(string elementId, out string programName, out string elementDescription, out string elementDefinition, out string elementNote) 
		{
			programName = "";
			elementDescription = "";
			elementDefinition = "";
			elementNote = "";

			string sql = @"
				SELECT DISTINCT ED.ElementId, P.ProgramId, P.Description ProgramDescription,EEC.Description ElementDescription,ED.Definition,ED.Note 
				FROM FSplitElement(@elementId) E 
				LEFT OUTER JOIN TElement_ElementCategory EEC ON E.ElementId = EEC.ElementId
				LEFT OUTER JOIN TProgram_Form_FormCell PFFC ON E.ElementId = PFFC.ElementId
				LEFT OUTER JOIN TProgram P ON P.ProgramId = PFFC.ProgramId
				LEFT OUTER JOIN TElementDefinition ED ON E.ElementId = ED.ElementId
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar,100)		};
			parms[0].Value = elementId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					programName = reader["ProgramDescription"].ToString();
					elementDescription = reader["ElementDescription"].ToString();
					elementDefinition = reader["Definition"].ToString();
					elementNote = reader["Note"].ToString();
				}
				reader.Close();
			}
		}

		
		public bool UseGrantYear(string programId, string formId) 
		{
			string sql = @"
				SELECT DISTINCT ISNULL(UseGrantYear, 0) UseGrantYear FROM TProgram_Form PF LEFT JOIN TXMappingSNP SNP ON SNP.FormId = PF.FormId AND SNP.ProgramId = PF.ProgramId 
				WHERE PF.ProgramId = @programId AND PF.FormId = @formId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			return Convert.ToBoolean(Convert.ToInt16(SqlAccess.ExecuteScalar(con, CommandType.Text, sql, parms)));
		}

		public DataSet GetSubmissionTypeList(string formId) 
		{
			string sql = @"
				SELECT DISTINCT FST.FormId, ST.SubmissionTypeId, ST.Description, ISNULL(ST.Description, '') Display, ST.SubmissionTypeWeight
				FROM TProgram_Form_SubmissionType FST
				INNER JOIN TSubmissionType ST ON FST.SubmissionTypeId = ST.SubmissionTypeId
				WHERE FormId = @formId
				ORDER BY ST.SubmissionTypeWeight
			";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parms[0].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetSubmissionTypeList(string programId, string formId) 
		{
			string sql = @"
				SELECT FST.FormId, ST.SubmissionTypeId, ST.Description, ISNULL(ST.Description, '') Display, ST.SubmissionTypeWeight
				FROM TProgram_Form_SubmissionType FST
				INNER JOIN TSubmissionType ST ON FST.SubmissionTypeId = ST.SubmissionTypeId
				WHERE FormId = @formId AND ProgramId = @programId
				ORDER BY ST.SubmissionTypeWeight
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetRevision(string agencyId, string programId, string formId, int grantYear, int onCYMonth, string submissionTypeId) 
		{
			//SELECT SubmissionId, (CAST(SubmissionId AS varchar(20)) + '|' + Version) ValueKey, Revision, Revision Display
			string sql = @"
				SELECT SubmissionId, Revision, Revision Display
				FROM TSubmission S
				INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
				WHERE AgencyId = @agencyId AND ProgramId = @programId AND FormId = @formId
				AND OnCYMonth = @onCYMonth AND SubmissionTypeId = @submissionTypeId
				AND T.FiscalYear = @grantYear
				ORDER BY Revision DESC
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@grantYear", SqlDbType.Int), 
														  new SqlParameter("@onCYMonth", SqlDbType.Int), 
														  new SqlParameter("@submissionTypeId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = agencyId;
			parms[1].Value = programId;
			parms[2].Value = formId;
			parms[3].Value = grantYear;
			parms[4].Value = onCYMonth;
			parms[5].Value = submissionTypeId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetFormTemplate(string formId, int version) 
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT *
				FROM dbo.TFormTemplateInput FT
				WHERE FormId = @formId AND Version = @version
				ORDER BY PageNumber, RowOrder
			");
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@version", SqlDbType.Int) 
													  };
			parms[0].Value = formId;
			parms[1].Value = version;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString(), parms);
		}

		public DataSet GetSubmissionData(long submissionId, string formId) 
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT SD.*, S.Version
				FROM dbo.TSubmissionData$FORMID$ SD
				INNER JOIN dbo.TSubmission S ON S.SubmissionId = SD.SubmissionId AND S.FormId = @formId
				WHERE SD.SubmissionId = @submissionId AND SD.FormId = @formId
			");
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@submissionId", SqlDbType.Decimal),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10) 
													  };
			parms[0].Value = submissionId;
			parms[1].Value = formId;
			string sqlGetSubmissionData = sql.Replace("$FORMID$", formId).ToString();
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sqlGetSubmissionData, parms);
		}


		public DataSet GetLowestLevelUpdateInfo() 
		{
			string sql = @"SELECT ElementId, AgencyId, CYMonth, CellValue FROM P1..TLowestLevelUpdate";
			//			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetJobReferenceId() 
		{
			string sql = @"SELECT ISNULL(MAX(ReferenceId), 0) MaxRefId FROM $DB$..TJob";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public int AddJob(int referenceId, string spName, string description) 
		{
			//return SqlAccess.ExecuteNonQuery(con, "PInsertJob", referenceId, spName, description);
			/*
			 * The string variable "con" contains the connection string for the default database,
			 * which points to D2I.  The stored procedure PInsertJob resides in the S1 database.
			 * Need to replace the substring "DATABASE=D2I" in the default connection string
			 * with "DATABASE=S1".
			 */
			string con2 = con.Replace("DATABASE=D2I", "DATABASE="+SqlAccess.SqlDB_Analysis);
			return SqlAccess.ExecuteNonQuery(con2, "PInsertJob", referenceId, spName, description);
		}

		public int StartProcessJobs(string jobName)
		{
			if (jobName.ToUpper() == "SPSTARTPROCESS")
			{
				/*
				 * The string variable "con" contains the connection string for the default database,
				 * which points to D2I.  The stored procedure spStartProcess resides in the S1 database.
				 * Need to replace the substring "DATABASE=D2I" in the default connection string
				 * with "DATABASE=S1".
				 */
				string con2 = con.Replace("DATABASE=D2I", "DATABASE="+SqlAccess.SqlDB_Analysis);
				return SqlAccess.ExecuteNonQuery(con2, jobName);
			}
			else
			{
				return SqlAccess.ExecuteNonQuery(con, jobName);
			}
		}

		public DataSet GetReportPointList() 
		{
			string sql = @"
				SELECT A.AgencyTypeId, 
				CASE  WHEN A.AgencyTypeId = 'PROJ' THEN A.Description + ' (Form 388A/101)'
				WHEN A.AgencyTypeId = 'IMPA' THEN A.Description + ' (Form 759)' 
				WHEN A.AgencyTypeId = 'INVPT' THEN A.Description + ' (Form 250)' 
				WHEN A.AgencyTypeId = 'MAIL' THEN A.Description + ' (Form 259)' 
				WHEN A.AgencyTypeId = 'RECON' THEN A.Description + ' (Form 46)' 
				ELSE A.Description END DescriptInfo
				FROM TAgencyType A
				WHERE AgencyTypeId IN ('IMPA','PROJ', 'INVPT', 'MAIL', 'RECON', 'SA') 
				ORDER BY A.AgencyTypeId
			";
		
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetAgencyList(int stateId, string programType) 
		{
			string sql = @"
				SELECT DISTINCT A.AgencyId, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display 
				FROM TAgency A
				INNER JOIN TState S ON A.StateId = S.StateId
				INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId
				WHERE S.StateId = @stateId";
			if(programType == "FSP")
				sql = sql + " AND AP.ProgramId LIKE 'FSP.%'";
			else if (programType == "SNP")
				sql = sql + " AND AP.ProgramId NOT LIKE 'FSP.%'";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@stateId", SqlDbType.Int)
													  };
			parms[0].Value = stateId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetStateProgramList(int stateId, string programType) 
		{
			string sql = @"
				SELECT DISTINCT ProgramId, ProgramId Display FROM TAgency_Program 
				WHERE AgencyId IN (
					SELECT DISTINCT A.AgencyId
					FROM TAgency A
					INNER JOIN TState S ON A.StateId = S.StateId
					INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId
					WHERE S.StateId = @stateId";
			if(programType == "FSP")
				sql = sql + " AND AP.ProgramId LIKE 'FSP.%')";
			else if (programType == "SNP")
				sql = sql + " AND AP.ProgramId NOT LIKE 'FSP.%')";
			else sql = sql + ")";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@stateId", SqlDbType.Int)
													  };
			parms[0].Value = stateId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyProgramList(string agencyId, string programType) 
		{
			string sql = @"SELECT ProgramId, ProgramId Display FROM TAgency_Program 
						WHERE AgencyId = @agencyId";
			if(programType == "FSP")
				sql = sql + " AND ProgramId LIKE 'FSP.%'";
			else if (programType == "SNP")
				sql = sql + " AND ProgramId NOT LIKE 'FSP.%'";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = agencyId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetProgramAgencyList(int stateId, string programId) 
		{

			string sql = @"
				SELECT DISTINCT A.AgencyId, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display 
				FROM TAgency A
				INNER JOIN TState S ON A.StateId = S.StateId
				INNER JOIN TAgency_Program AP ON A.AgencyId = AP.AgencyId
				WHERE S.StateId = @stateId AND AP.ProgramId = @ProgramId";
		
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@stateId", SqlDbType.Int),
														  new SqlParameter("@programId", SqlDbType.VarChar, 12)  
													  };
			parms[0].Value = stateId;
			parms[1].Value = programId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetFormList(string agencyId, string programId)
		{
            //CR 2200 commented out the following query and updated with new one
//            string sql = @"SELECT FormId, CYMonthStart, CYMonthEnd, FrequencyId
//			FROM TAgency_Program_FormWhen  WHERE ProgramId = @programId AND AgencyId = @agencyId";

            string sql = @"Select APFW.FormId, CYMonthStart, CYMonthEnd, FrequencyId
			                From TProgram_Form_Frequency PFF Join TAgency_Program_FormWhen APFW On PFF.ProgramId = APFW.ProgramId 
                            And PFF.FormId = APFW.FormId Where PFF.ProgramId = @programId And AgencyId = @agencyId";

//            SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12),
//                                                          new SqlParameter("@agencyId", SqlDbType.VarChar, 10)
//                                                      };

//            //CR 2202
//            string sql = @"SELECT FormId, CYMonthStart, CYMonthEnd, FrequencyId
//			FROM TAgency_Program_FormWhen  WHERE ProgramId = @programId AND AgencyId = @agencyId";
            SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = programId;
			parms[1].Value = agencyId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyInfo(string agencyId)
		{
			//			string sql = @"SELECT A.Name, CASE WHEN (LEN(A.PhoneNumber)=7) THEN LEFT(A.PhoneNumber,3)+'-'+RIGHT(A.PhoneNumber,5) ELSE '('+LEFT(A.PhoneNumber,3)+') '+SUBSTRING(A.PhoneNumber,4,3)+'-'+RIGHT(A.PhoneNumber,LEN(A.PhoneNumber)-6) END PhoneNumber, 
			//						A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, ISNULL(A.AgencyParent, '') AgencyParent, 
			//						CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END ZipCode, 						
			//						ISNULL(AAT.AgencyTypeId, '') AS AgencyTypeId, ISNULL(DA.DistributionAgencyId, 0) DistributionAgencyId, R.ShortName 
			//						FROM TAgency A 
			//						LEFT JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
			//						INNER JOIN TState S ON A.StateId = S.StateId
			//						INNER JOIN TRegion R ON S.RegionId = R.RegionId
			//						LEFT JOIN TDistributionAgency DA ON A.AgencyId = DA.AgencyId
			//						WHERE A.AgencyId = @agencyId";

			string sql = @"SELECT A.Name, CASE WHEN LEN(A.PhoneNumber) = 0 THEN NULL WHEN (LEN(A.PhoneNumber)=7) THEN LEFT(A.PhoneNumber,3)+'-'+RIGHT(A.PhoneNumber,5) ELSE '('+LEFT(A.PhoneNumber,3)+') '+SUBSTRING(A.PhoneNumber,4,3)+'-'+RIGHT(A.PhoneNumber,LEN(A.PhoneNumber)-6) END PhoneNumber, 
						A.Address1, A.Address2, A.Address3, A.Address4, A.City, A.State, ISNULL(A.AgencyParent, '') AgencyParent, 
						CASE WHEN(LEN(A.Zip)=9)THEN CASE WHEN(RIGHT(A.Zip,4)!='0000')THEN LEFT(A.Zip,5)+'-'+RIGHT(A.Zip,4)ELSE LEFT(A.Zip,5) END ELSE CASE WHEN (LEN(A.Zip)=5) THEN A.Zip ELSE ' 'END END ZipCode, 						
						ISNULL(AAT.AgencyTypeId, '') AS AgencyTypeId, ISNULL(DA.DistributionAgencyId, 0) DistributionAgencyId, R.ShortName, R.ShortName As RegionName, S.ShortName StateName
						FROM TAgency A 
						LEFT JOIN TAgency_AgencyType AAT ON A.AgencyId = AAT.AgencyId
						INNER JOIN TState S ON A.StateId = S.StateId
						INNER JOIN TRegion R ON S.RegionId = R.RegionId
						LEFT JOIN TDistributionAgency DA ON A.AgencyId = DA.AgencyId
						WHERE A.AgencyId = @agencyId";

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@agencyId", SqlDbType.VarChar, 10)
													  };
			parms[0].Value = agencyId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyProgramTime(string agencyId, string programId)
		{
			string sql = @"SELECT RIGHT(CYMonthStart,2)+'/'+LEFT(CYMonthStart,4) StartDate,
						RIGHT(CYMonthEnd,2)+'/'+LEFT(CYMonthEnd,4) EndDate						
						FROM TAgency_ProgramWhen						
						WHERE AgencyId = @agencyId AND ProgramId = @programId";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@agencyId", SqlDbType.VarChar, 10),
														  new SqlParameter("@programId", SqlDbType.VarChar, 12)
													  };
			parms[0].Value = agencyId;
			parms[1].Value = programId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public void GetAgencyReportPeriod(out int yearStart, out int yearEnd)
		{	
			string sql = "SELECT MIN(CYMonth)/100 StartYear, MAX(CYMonth)/100 EndYear FROM TCYMonth";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql) ) 
			{
				if (reader.Read()) 
				{
					yearStart = GetYearStart(Convert.ToInt32(reader["StartYear"]));
					yearEnd = GetYearEnd(Convert.ToInt32(reader["EndYear"]));
				} 
				else 
				{
					yearStart = GetYearStart(0);
					yearEnd = GetCurrentFiscalYear();
				}
				reader.Close();
			}
		}

		public DataSet GetRegionListWithAll() 
		{
			StringBuilder str = new StringBuilder();
			string sql = @"SELECT RegionId, Name, ShortName + ' ' + Name Display FROM TRegion
						UNION ALL SELECT 0 RegionId, 'ALL' Name, 'ALL' Display
						ORDER BY RegionId DESC";
			
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet GetStateListWithAll(int regionId) 
		{
			StringBuilder str = new StringBuilder();
			string sql = @"SELECT StateId, ShortName + ' ' + Name Display FROM TState";
			if(regionId != 0)
				sql += @" WHERE RegionId = @regionId";
			sql += @" UNION ALL SELECT 0 StateId, 'ALL' Display ORDER BY StateId";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@regionId", SqlDbType.Int)};
			parms[0].Value = regionId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public DataTable GetInventoryType()
		{
			string sql = @"SELECT InventoryTypeId, 'Total ' + Description + ':' Descrpt FROM TInventoryType ORDER BY InventoryTypeId";

			DataSet dsInventoryType = Ndb8.DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			return dsInventoryType.Tables[0];
		}

        public DataTable GetImplAgencyType()
        {
            string sql = @"Select InventoryTypeId, Description from TInventoryType 
                            Where InventoryTypeId like 'IA%'
                            order by InventoryTypeId";

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            return ds.Tables[0];
        }

		public DataSet GetBudgetElement (string TopNode) 
		{
			string sql = @"
				SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable 
				FROM TElementCategory EC
				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
				WHERE EC.ElementCategoryId = @TopNode
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@TopNode", SqlDbType.VarChar, 10) };
			parms[0].Value = TopNode;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public string GetProgramId(string ElementList) 
		{
			string sql = @"
				SELECT ProgramId FROM P1.DBO.TPermanentDataProgram
				WHERE ElementId = @ElementList
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@ElementList", SqlDbType.Int),
			};
			parms[0].Value = ElementList;
			return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms).ToString();
		}

		public string GetLocationId(string ElementList) 
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT DISTINCT AgencyId FROM P1.DBO.TElementLocation
				WHERE ElementId in ($ELEMENTLIST$) 
			");
			sql.Replace("$ELEMENTLIST$", ElementList);
			return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString()).ToString();
		}

		public DataSet GetP1Budget(string TimeIn, string ElementList, string LocationIn) 
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT M.AgencyId AgencyId, CM.CYMonth CYMonth, M.ElementId ElementId, M.CellValue CellValue, 
					CASE WHEN (CAST(M.IsLoaded AS int) = 0) THEN '1' WHEN (CAST(M.IsSystemEstimate AS int)+CAST(M.IsUserEstimate AS int) = 2) THEN '4' WHEN (CAST(M.IsSystemEstimate AS int)+CAST(M.IsUserEstimate AS int) = 0) THEN '5' WHEN (CAST(M.IsSystemEstimate AS int) = 1) THEN '2' WHEN (CAST(M.IsUserEstimate AS int) = 1) THEN '3' END EstimationFlag
				FROM P1.DBO.TPermanentData M
				RIGHT JOIN TCYMonth CM ON CM.CYMonth = M.CYMonth
					AND M.ElementId = $ELEMENTLIST$
					AND M.AgencyId in ($LOCATIONIN$)
				WHERE CM.CYMonth in ($TIMEIN$) 
				ORDER BY CM.CYMonth, M.AgencyId
			");
			sql.Replace("$ELEMENTLIST$",ElementList);
			sql.Replace("$TIMEIN$",TimeIn);
			sql.Replace("$LOCATIONIN$",LocationIn);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

		public DataSet GetPdbBudget(string TimeIn, string ElementList, string LocationIn) 
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT M.AgencyId AgencyId, CM.CYMonth CYMonth, M.ElementId ElementId, M.CellValue CellValue,
				CASE WHEN (CAST(M.IsSystemEstimate AS int)+CAST(M.IsUserEstimate AS int) = 2) THEN '4' 
				WHEN (CAST(M.IsSystemEstimate AS int) = 1) THEN '2' 
				WHEN (CAST(M.IsUserEstimate AS int) = 1) THEN '3' END EstimationFlag
				FROM $DB$.DBO.TMeasure M
				RIGHT JOIN TCYMonth CM ON CM.CYMonth = M.CYMonth 
					AND M.ElementId = $ELEMENTLIST$
					AND M.AgencyId in ($LOCATIONIN$)
				WHERE CM.CYMonth in ($TIMEIN$) 
				ORDER BY M.AgencyId, CM.CYMonth
			");
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$ELEMENTLIST$",ElementList);
			sql.Replace("$TIMEIN$",TimeIn);
			sql.Replace("$LOCATIONIN$",LocationIn);
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

		/*public int UpdateBudgetData(int ElementId, string AgencyId, int CYMonth, string ProgramId, decimal Cellvalue) {
			string sql = @"
				UPDATE P1.DBO.TPermanentData SET CellValue = @Cellvalue, IsLoaded=0, JournalId=dbo.FGetJournalId()+1, UpdateDateTime = getdate()  
					WHERE ElementId = @ElementId AND AgencyId = @AgencyId AND CYMonth = @CYMonth AND ProgramId = @ProgramId AND LookupId = char(0)
			";
			SqlParameter[] parms = new SqlParameter[] {
				new SqlParameter("@ElementId", SqlDbType.Int),
				new SqlParameter("@AgencyId", SqlDbType.Char),
				new SqlParameter("@CYMonth", SqlDbType.Int),
				new SqlParameter("@ProgramId", SqlDbType.Char),
				new SqlParameter("@Cellvalue", SqlDbType.Decimal),
			};
			parms[0].Value = ElementId;
			parms[1].Value = AgencyId;
			parms[2].Value = CYMonth;
			parms[3].Value = ProgramId;
			parms[4].Value = Cellvalue;
			return SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}*/

		public string UpdateBudgetSql(int ElementId, string AgencyId, int CYMonth, string ProgramId, decimal CellValue, string UserId) 
		{
			StringBuilder sql = new StringBuilder(@"
				UPDATE P1.DBO.TPermanentData SET CellValue = $CELLVALUE$, IsLoaded=0, JournalId=$DB$.dbo.FGetJournalId()+1, UpdateDateTime = d2i.dbo.FGetEasternTime(), LastUpdateUserId = '$UserId$' 
					WHERE ElementId = $ELEMENTID$ AND AgencyId = '$AGENCYID$' AND CYMonth = $CYMONTH$ AND ProgramId = '$PROGRAMID$' AND LookupId = char(0);
			");
			sql.Replace("$CELLVALUE$",CellValue.ToString());
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$ELEMENTID$",ElementId.ToString());
			sql.Replace("$AGENCYID$",AgencyId);
			sql.Replace("$CYMONTH$",CYMonth.ToString());
			sql.Replace("$PROGRAMID$",ProgramId);
			sql.Replace("$UserId$",UserId);
			return sql.ToString();
		}

		/*public int DeleteBudgetData(int ElementId, string AgencyId, int CYMonth, string ProgramId) {
			string sql = @"
				DELETE FROM P1.DBO.TPermanentData 
					WHERE ElementId = @ElementId AND AgencyId = @AgencyId AND CYMonth = @CYMonth AND ProgramId = @ProgramId AND LookupId = char(0)
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@ElementId", SqlDbType.Int),
														  new SqlParameter("@AgencyId", SqlDbType.Char),
														  new SqlParameter("@CYMonth", SqlDbType.Int),
														  new SqlParameter("@ProgramId", SqlDbType.Char),
			};
			parms[0].Value = ElementId;
			parms[1].Value = AgencyId;
			parms[2].Value = CYMonth;
			parms[3].Value = ProgramId;
			return SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}*/
		public string DeleteBudgetSql(int ElementId, string AgencyId, int CYMonth, string ProgramId) 
		{
			StringBuilder sql = new StringBuilder(@"
				DELETE FROM P1.DBO.TPermanentData 
					WHERE ElementId = $ELEMENTID$ AND AgencyId = '$AGENCYID$' AND CYMonth = $CYMONTH$ AND ProgramId = '$PROGRAMID$' AND LookupId = char(0);
			");
			sql.Replace("$ELEMENTID$",ElementId.ToString());
			sql.Replace("$AGENCYID$",AgencyId);
			sql.Replace("$CYMONTH$",CYMonth.ToString());
			sql.Replace("$PROGRAMID$",ProgramId);
			return sql.ToString();
		}

		/*public int InsertBudgetData(int ElementId, string AgencyId, int CYMonth, string ProgramId, decimal Cellvalue) {
			return SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, "PInsertBudget", ElementId, AgencyId, CYMonth, ProgramId, Cellvalue);
		}*/
		public string InsertBudgetSql(int ElementId, string AgencyId, int CYMonth, string ProgramId, decimal CellValue, string i, string UserId) 
		{
			StringBuilder sql = new StringBuilder(@"
				DECLARE @BudgetTemp$I$ table (ElementId int NOT NULL, AgencyId varchar(10) NOT NULL, CYMonth int NOT NULL, ProgramId varchar(12) NOT NULL, UserId varchar(10) NOT NULL )  
				INSERT INTO @BudgetTemp$I$ (ElementId, AgencyId, CYMonth, ProgramId, UserId) values ($ELEMENTID$, '$AGENCYID$', $CYMONTH$, '$PROGRAMID$', '$UserId$')
			");
			if (Int32.Parse(AgencyId) == 0) 
			{
				sql.Append(@"INSERT INTO P1.DBO.TPermanentData (ElementId, AgencyId, CYMonth, ProgramId, LookupId, CellValue, SubmissionId, RevisionWeight, AggregateMethod, IsA9, IsS10, FiscalYear, FiscalQuarter, FiscalMonth, CalendarMonth, StateId, RegionId, IsSystemEstimate, IsUserEstimate, IsBlend, IsCalc, IsLoaded, UpdateDateTime, JournalId, LastUpdateUserId) 
				SELECT E.ElementId, '0', CY.CYMonth, P.ProgramId, char(0), $CELLVALUE$, 0, 0, E.AggregateMethod, CY.ISA9, CY.IsS10, CY.FiscalYear,
					CY.FiscalQuarter, CY.FiscalMonth, CY.CalendarMonth, '0', '0', 0, 0, 0, 0, 0, d2i.dbo.FGetEasternTime(), $DB$.dbo.FGetJournalId()+1, TEM.UserId
				FROM @BudgetTemp$I$ TEM
				INNER JOIN TElement E ON TEM.ElementId = E.ElementId
				INNER JOIN TCYMonth CY ON TEM.CYMonth = CY.CYMonth
				INNER JOIN P1.DBO.TPermanentDataProgram P ON TEM.ElementId = P.ElementId");
			}
			else if (Int32.Parse(AgencyId) < 100)
			{
				sql.Append(@"INSERT INTO P1.DBO.TPermanentData (ElementId, AgencyId, CYMonth, ProgramId, LookupId, CellValue, SubmissionId, RevisionWeight, AggregateMethod, IsA9, IsS10, FiscalYear, FiscalQuarter, FiscalMonth, CalendarMonth, StateId, RegionId, IsSystemEstimate, IsUserEstimate, IsBlend, IsCalc, IsLoaded, UpdateDateTime, JournalId, LastUpdateUserId) 
				SELECT E.ElementId, S.StateId, CY.CYMonth, P.ProgramId, char(0), $CELLVALUE$, 0, 0, E.AggregateMethod, CY.ISA9, CY.IsS10, CY.FiscalYear,
					CY.FiscalQuarter, CY.FiscalMonth, CY.CalendarMonth, S.StateId, S.RegionId, 0, 0, 0, 0, 0, d2i.dbo.FGetEasternTime(), $DB$.dbo.FGetJournalId()+1	, TEM.UserId
				FROM @BudgetTemp$I$ TEM
				INNER JOIN TElement E ON TEM.ElementId = E.ElementId
				INNER JOIN TCYMonth CY ON TEM.CYMonth = CY.CYMonth
				INNER JOIN TState S ON TEM.AgencyId = S.StateId 
				INNER JOIN P1.DBO.TPermanentDataProgram P ON TEM.ElementId = P.ElementId");
			}
			else 
			{
				sql.Append(@"INSERT INTO P1.DBO.TPermanentData (ElementId, AgencyId, CYMonth, ProgramId, LookupId, CellValue, SubmissionId, RevisionWeight, AggregateMethod, IsA9, IsS10, FiscalYear, FiscalQuarter, FiscalMonth, CalendarMonth, StateId, RegionId, IsSystemEstimate, IsUserEstimate, IsBlend, IsCalc, IsLoaded, UpdateDateTime, JournalId, LastUpdateUserId) 
				SELECT E.ElementId, A.AgencyId, CY.CYMonth, P.ProgramId, char(0), $CELLVALUE$, 0, 0, E.AggregateMethod, CY.ISA9, CY.IsS10, CY.FiscalYear,
					CY.FiscalQuarter, CY.FiscalMonth, CY.CalendarMonth, S.StateId, S.RegionId, 0, 0, 0, 0, 0, d2i.dbo.FGetEasternTime(), $DB$.dbo.FGetJournalId()+1 , TEM.UserId
				FROM @BudgetTemp$I$ TEM
				INNER JOIN TElement E ON TEM.ElementId = E.ElementId
				INNER JOIN TCYMonth CY ON TEM.CYMonth = CY.CYMonth
				INNER JOIN TAgency A ON TEM.AgencyId = A.AgencyId
				INNER JOIN TState S ON A.StateId = S.StateId 
				INNER JOIN P1.DBO.TPermanentDataProgram P ON TEM.ElementId = P.ElementId");
			}
			sql.Replace("$CELLVALUE$",CellValue.ToString());
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$ELEMENTID$",ElementId.ToString());
			sql.Replace("$AGENCYID$",AgencyId);
			sql.Replace("$CYMONTH$",CYMonth.ToString());
			sql.Replace("$PROGRAMID$",ProgramId);
			sql.Replace("$I$",i);
			sql.Replace("$UserId$",UserId);
			
			return sql.ToString();
		}

		public string GetElementDesc(string ElementId) 
		{
			string sql = @"
				SELECT top 1 Description ElementDesc FROM TElement_ElementCategory
				WHERE ElementId = @ElementId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@ElementId", SqlDbType.Int),
			};
			parms[0].Value = ElementId;
			return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms).ToString();
		}

		public string GetLocationDesc(string LocationId) 
		{
			string sql = @"
				SELECT Name LocationDesc FROM TState 
				WHERE StateId = $LocationId$
				UNION
				SELECT Name LocationDesc FROM TAgency 
				WHERE AgencyId = '$LocationId$'
			";
			sql = sql.Replace("$LocationId$", LocationId.ToString());
			return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();
		}

		public DataSet GetReleaseNote(string NdbDatabaseId) 
		{
			string sql = @"
				SELECT S.ReleaseNoteDate, 
				LEFT(D.CYMonthStart,4) YearStart, LEFT(D.CYMonthEnd,4) YearEnd, D.CYMonthEnd				
				FROM TNdbReleaseNote S INNER JOIN TNdbDatabase D ON S.NdbDatabaseId = D.NdbDatabaseId
				WHERE S.NdbDatabaseId = @NdbDatabaseId 
				ORDER BY ReleaseNoteId DESC
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@NdbDatabaseId", SqlDbType.VarChar, 20)
													  };
			parms[0].Value = NdbDatabaseId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public DataSet GetStateList(string programId, string formId) 
		{
			string sql = @"
				SELECT DISTINCT ST.StateId, ST.Name, ST.ShortName + ' - ' + ISNULL(ST.Name, '') Display
				FROM TState ST
				INNER JOIN TAgency A ON A.StateId = ST.StateId
				INNER JOIN TAgency_Program_Form APF ON APF.AgencyId = A.AgencyId
				INNER JOIN TProgram P ON APF.ProgramId = P.ProgramId 
				WHERE P.ProgramId = @programId AND FormId = @formId
				ORDER BY ST.StateId					
			";

			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
			};
			parms[0].Value = programId;
			parms[1].Value = formId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		public DataSet GetAgencyList(string programId, string formId, int stateId) 
		{
			string sql = @"
				SELECT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
				FROM TAgency_Program_Form APF
				INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
				WHERE ProgramId = @programId AND FormId = @formId AND StateId = @stateId
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@stateId", SqlDbType.Int)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = stateId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}

		public DataSet GetSaList(string programId, string formId, int stateId) 
		{
			string sql = @"
				SELECT A.AgencyId, A.Name, A.AgencyId + ' - ' + ISNULL(A.Name, '') Display
				FROM TAgency_Program_Form APF
				INNER JOIN TAgency A ON A.AgencyId = APF.AgencyId
				INNER JOIN TAgency_AgencyType TAT ON TAT.AgencyId = A.AgencyId
				WHERE ProgramId = @programId AND FormId = @formId AND StateId = @stateId AND AGencyTypeId = 'SA'
			";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@stateId", SqlDbType.Int)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = stateId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql, parms);
		}
		
		public DataSet GetDataBaseUpdateTime(string NdbDatabaseId) 
		{
            string sql = @"
				SELECT RIGHT(D.CYMonthStart, 2)+'/'+LEFT(D.CYMonthStart,4) DStart, RIGHT(D.CYMonthEnd, 2)+'/'+LEFT(D.CYMonthEnd,4) DEnd, D.LastUpdate, D.Note		
				FROM TNdbDatabase D 
				WHERE D.NdbDatabaseId = @NdbDatabaseId 
			";

            
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@NdbDatabaseId", SqlDbType.VarChar, 20)
													  };
			parms[0].Value = NdbDatabaseId;
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}

		//       public DataSet GetLLUData() 
		//		{
		//			/*	string sql = @"
		//					SELECT ElementId, AgencyId, ProgramId, CYMonth,	CellValue
		//					FROM P1..TLowestLevelUpdate";*/
		//			string sql = @"
		//					SELECT DISTINCT CAST(LLU.ElementId AS VARCHAR(15))+ ISNULL(' '+EEC2.Description,'') ElementId, AgencyId, ProgramId, CYMonth,	CellValue
		//					FROM P1..TLowestLevelUpdate LLU LEFT OUTER JOIN TElement_ElementCategory EEC ON EEC.ElementId = LLU.ElementId
		//                             LEFT OUTER JOIN TElement_ElementCategory EEC2 ON EEC2.ElementId = EEC.ElementId AND EEC2.ElementCategoryId <=EEC.ElementCategoryId
		//					";
		//
		//
		//			
		//			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		//		}

		public DataSet GetElementDataFromTable(string tableName)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT DISTINCT CAST(LLU.ElementId AS VARCHAR(15))+ ISNULL(' '+EEC2.Description,'') ElementId, AgencyId, ProgramId, CYMonth,	CellValue
					FROM P1..$TLLU$ LLU LEFT OUTER JOIN TElement_ElementCategory EEC ON EEC.ElementId = LLU.ElementId
                             LEFT OUTER JOIN TElement_ElementCategory EEC2 ON EEC2.ElementId = EEC.ElementId AND EEC2.ElementCategoryId <=EEC.ElementCategoryId
					");
			
			sql.Replace("$TLLU$", tableName);
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

		}

		/*
		 * Add New function GetLLUData and commented the old function GetLLUData in the above 
		 * commented by SZheng . This function is called in copydatabase.aspx.cs
		 */
		public DataSet GetLLUData()
		{
			return GetElementDataFromTable("TLowestLevelUpdate");
		}

		/*
		  * Add New function GetPIDBData. This function is called in copyDatabase.aspx.cs 
		  * commented by SZheng 
		  */
		public DataSet GetPIDBData()
		{
			return GetElementDataFromTable("TPIDBLLU");
		}

		public string GetDatabaseDisplayText(string databaseName)
		{
			switch (databaseName.ToUpper()) 
			{
				case NdbConstant.DB_ANALYSIS :
					return "ANALYSIS";
				case NdbConstant.DB_PRELOAD :
					return "PRELOAD";
				case NdbConstant.DB_PUBLIC :
					return "PUBLIC USE";
				case NdbConstant.DB_GREENSHEETS :
					return "GREENSHEETS";
				case NdbConstant.DB_YEAREND :
					return "YEAR END";
				default :
					return "";
			}


		}

		public DataSet GetActive46ReportingPoints(bool isLocationUS, string sqlTime, string sqlBenefitType, string sqlLocation) 
		{
			string sql;
			if (isLocationUS)
			{
				sql = "SELECT DISTINCT CYM.CYMonth, ISNULL(S1.ActivePoints, 0) " +
					"FROM (" +
					"SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + 
					") CYM " +
					"LEFT JOIN (" + 
					"SELECT T.CYMonth, COUNT(*) AS ActivePoints " +
					"FROM TCYMonth T " +
					"CROSS JOIN TAgency_Program_FormWhen APFW " +
					"WHERE APFW.FormId = '46' " +
					"AND APFW." + sqlBenefitType + " " +
					"AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
					"AND T." + sqlTime +
					"GROUP BY T.CYMonth" +
					") S1 ON CYM.CYMonth = S1.CYMonth " +
					"ORDER BY CYM.CYMonth";
			}
			else
			{
				sql = "SELECT DISTINCT CYM.CYMonth, ISNULL(S1.ActivePoints, 0) " +
					"FROM (" +
					"SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + 
					") CYM " +
					"LEFT JOIN (" + 
					"SELECT T.CYMonth, COUNT(*) AS ActivePoints " +
					"FROM TCYMonth T " +
					"CROSS JOIN TAgency_Program_FormWhen APFW " +
					"INNER JOIN TAgency A ON A.AgencyId = APFW.AgencyId " +
					"INNER JOIN TState S ON A.StateId = S.StateId " +
					"WHERE APFW.FormId = '46' " +
					"AND APFW." + sqlBenefitType + " " +
					"AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
					"AND T." + sqlTime + " " +
					"AND S." + sqlLocation + " " +		//<---
					"GROUP BY T.CYMonth" +
					") S1 ON CYM.CYMonth = S1.CYMonth " +
					"ORDER BY CYM.CYMonth";
			}

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public DataSet Get46ReportsInSystem(string database, bool isLocationUS, string sqlTime, string sqlBenefitType, string sqlLocation)
		{
			string sql;
			if (isLocationUS)
			{
				sql = "SELECT DISTINCT CYM.CYMonth, ISNULL(S3.ActivePoints, 0) " +
					"FROM " +
					"(SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM " +
					"LEFT JOIN " +
					"(SELECT CYMonth, COUNT(*) AS ActivePoints " +
					"FROM (" +
					"SELECT DISTINCT S1.CYMonth, S1.ProgramId, S1.AgencyId " +
					"FROM (" +
					"SELECT T.CYMonth, APFW.ProgramId, APFW.AgencyId " +
					"FROM TCYMonth T " +
					"CROSS JOIN TAgency_Program_FormWhen APFW " +
					"WHERE APFW.FormId = '46' " +
					"AND APFW." + sqlBenefitType + " " +
					"AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
					"AND T." + sqlTime + 
					") S1 " +
					"LEFT JOIN $DB$..TMeasure032 M32 " +
					"ON S1.AgencyId = M32.AgencyId " +
					"AND S1.CYMonth = M32.CYMonth " +
					"AND S1.ProgramId = M32.ProgramId " +
					"AND M32.ElementId BETWEEN 32001 AND 32110 " +
					"WHERE M32.ElementId IS NOT NULL " +
					") S2 " +
					"GROUP BY S2.CYMonth " +
					") S3 ON CYM.CYMonth = S3.CYMonth " +
					"ORDER BY CYM.CYMonth";
			}
			else
			{
				sql = "SELECT DISTINCT CYM.CYMonth, ISNULL(S3.ActivePoints, 0) " +
					"FROM " +
					"(SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM " +
					"LEFT JOIN " +
					"(SELECT CYMonth, COUNT(*) AS ActivePoints " +
					"FROM (" +
					"SELECT DISTINCT S1.CYMonth, S1.ProgramId, S1.AgencyId " +
					"FROM (" +
					"SELECT T.CYMonth, APFW.ProgramId, APFW.AgencyId " +
					"FROM TCYMonth T " +
					"CROSS JOIN TAgency_Program_FormWhen APFW " +
					"WHERE APFW.FormId = '46' " +
					"AND APFW." + sqlBenefitType + " " +
					"AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
					"AND T." + sqlTime + 
					") S1 " +
					"LEFT JOIN $DB$..TMeasure032 M32 " +
					"ON S1.AgencyId = M32.AgencyId " +
					"AND S1.CYMonth = M32.CYMonth " +
					"AND S1.ProgramId = M32.ProgramId " +
					"AND M32.ElementId BETWEEN 32001 AND 32110 " +
					"INNER JOIN TAgency A ON A.AgencyId = S1.AgencyId " +	//<---
					"INNER JOIN TState S ON A.StateId = S.StateId " +		//<---
					"WHERE M32.ElementId IS NOT NULL " +
					"AND S." + sqlLocation + " " +							//<---
					") S2 " +
					"GROUP BY S2.CYMonth " +
					") S3 ON CYM.CYMonth = S3.CYMonth " +
					"ORDER BY CYM.CYMonth";

				/*
				 * Calculating 46ReportsInSystem from TSubmission46
				 * TSubmission46.ProgramId only contains generic 'FSP.46', therefore
				 * cannot query based on distinct ProgramId.
				 */
				//				sql = "SELECT DISTINCT CYM.CYMonth, ISNULL(S1.ReportsInSystem, 0) " +
				//					  "FROM " +
				//					  "(SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM " +
				//					  "LEFT JOIN " +
				//					  "(SELECT S.ForCYMonth, COUNT(*) AS ReportsInSystem " +
				//					   "FROM TSubmission46 S " +
				//					         "INNER JOIN TAgency A ON S.AgencyId = A.AgencyId " +
				//					         "INNER JOIN TState ST ON ST.StateId = A.StateId " +
				//					   "WHERE S.StatusId = 'P' " +
				//					   "AND S.FormId LIKE '46' " +
				//					   "AND ST." + sqlLocation + " " + 
				//					   "AND S.For" + sqlTime + " " +
				//					   "AND S.SubmissionTypeId <> 'ESTIMATE' " +
				//					   "GROUP BY S.ForCYMonth" +
				//					  ") S1 ON CYM.CYMonth = S1.ForCYMonth " +
				//					  "ORDER BY CYM.CYMonth";
			}

			sql = sql.Replace("$DB$", database);

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		public object[] GetPercentOf46ReportsAccepted(string database, bool isLocationUS, string sqlTime, string sqlBenefitType, string sqlLocation)
		{
			DataSet dsActive = GetActive46ReportingPoints(isLocationUS, sqlTime, sqlBenefitType, sqlLocation);
			DataSet dsReported = Get46ReportsInSystem(database, isLocationUS, sqlTime, sqlBenefitType, sqlLocation);

			int recordCount = dsActive.Tables[0].Rows.Count;
			double Active, Reported;
			object[] dataAR = new object[recordCount];

			for (int i=0; i<recordCount; i++)
			{
				Active = Convert.ToDouble(dsActive.Tables[0].Rows[i][1]);
				Reported = Convert.ToDouble(dsReported.Tables[0].Rows[i][1]);
				//----------------------------------------------------------
				if (Active == 0)
				{
					dataAR[i] = "NaN";
				}
				else
				{
					dataAR[i] = Convert.ToString((Reported/Active)*100);
				}
			}

			return dataAR;
		}

		public int GetFSPA004R1WorksheetCount(string Database, string LocationIn, string TimeIn)
		{
			string sqlLocation;
			string sqlTime;

			if (Convert.ToInt32(LocationIn) < 0)
			{
				sqlLocation = "RegionId = " + LocationIn;
			}
			else
			{
				sqlLocation = "StateId = " + LocationIn;
			}

			int Year = Convert.ToInt32(TimeIn.Substring(0, 4));
			string FY;
			if (TimeIn.Length == 4)
			{
				sqlTime = "BETWEEN " + Convert.ToString(Year-1) + "10 AND " + TimeIn + "09";
				FY = TimeIn;
			}
			else
			{
				int Month = Convert.ToInt32(TimeIn.Substring(4, 2));
				if (Month >= 10)
				{
					sqlTime = "BETWEEN " + Convert.ToInt32(Year) + "10 AND " + TimeIn;
					FY = Convert.ToString(Year+1);
				}
				else
				{
					sqlTime = "BETWEEN " + Convert.ToInt32(Year-1) + "10 AND " + TimeIn;
					FY = Convert.ToString(Year);
				}
			}

			string sql = "SELECT DISTINCT RTRIM(AgencyId) AS AgencyId " +
				"FROM $DB$.dbo.TMeasure025" + " " +
				"WHERE " + sqlLocation + " " +
				"AND CYMonth " + sqlTime;
			sql = sql.Replace("$DB$", Database);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			return ds.Tables[0].Rows.Count;
		}


		public int GetFSPA015R2WorksheetCount(string Database, string LocationIn, string TimeIn)
		{
			string sqlLocation;
			string sqlTime;

			if (Convert.ToInt32(LocationIn) < 0)
			{
				sqlLocation = "RegionId = " + LocationIn;
			}
			else
			{
				sqlLocation = "StateId = " + LocationIn;
			}

			int Year = Convert.ToInt32(TimeIn.Substring(0, 4));
			string FY;
			if (TimeIn.Length == 4)
			{
				sqlTime = "BETWEEN " + Convert.ToString(Year-1) + "10 AND " + TimeIn + "09";
				FY = TimeIn;
			}
			else
			{
				int Month = Convert.ToInt32(TimeIn.Substring(4, 2));
				if (Month >= 10)
				{
					sqlTime = "BETWEEN " + Convert.ToInt32(Year) + "10 AND " + TimeIn;
					FY = Convert.ToString(Year+1);
				}
				else
				{
					sqlTime = "BETWEEN " + Convert.ToInt32(Year-1) + "10 AND " + TimeIn;
					FY = Convert.ToString(Year);
				}
			}

			string sql = "SELECT DISTINCT RTRIM(AgencyId) AS AgencyId " +
				"FROM $DB$.dbo.TMeasure032 " +
				"WHERE " + sqlLocation + " " +
				"AND CYMonth " + sqlTime;
			sql = sql.Replace("$DB$", Database);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			return ds.Tables[0].Rows.Count;
		}


		public int GetSNCT013R1WorksheetCount(string LocationIn, string TimeIn)
		{
			string sqlLocation;
			string CYMonthStart, CYMonthEnd;
			int monthCount;

			if (Convert.ToInt32(LocationIn) < 0)
			{
				sqlLocation = "S.RegionId = " + LocationIn;
			}
			else
			{
				sqlLocation = "S.StateId = " + LocationIn;
			}

			int Year = Convert.ToInt32(TimeIn.Substring(0, 4));
			if (TimeIn.Length == 4)
			{
				CYMonthStart = Convert.ToString(Year-1) + "10";
				CYMonthEnd = TimeIn + "09";
				monthCount = 12;
			}
			else
			{
				int Month = Convert.ToInt32(TimeIn.Substring(4, 2));
				if (Month >= 10)
				{
					CYMonthStart = Convert.ToString(Year) + "10";
					monthCount = Month - 10 + 1;
				}
				else
				{
					CYMonthStart = Convert.ToString(Year-1) + "10";
					monthCount = 3 + Month;
				}
				CYMonthEnd = TimeIn;
			}

			StringBuilder sql = new StringBuilder(@"
				SELECT A.AgencyCount + B.StateCount
				FROM
				(
				 SELECT COUNT(DISTINCT APFW.AgencyId) AS AgencyCount
				 FROM TAgency_Program_FormWhen APFW
				 INNER JOIN TAgency A 
							ON APFW.AgencyId = A.AgencyId
							AND APFW.FormId = '152'
							AND APFW.ProgramId = 'FDPIR'
							AND APFW.CYMonthStart <= $CYMonthEnd$
							AND APFW.CYMonthEnd >= $CYMonthStart$
				 INNER JOIN TState S 
							ON A.StateId = S.StateId
							AND $LocationSQL$
				) AS A,
				(
				 SELECT COUNT(DISTINCT S.StateId) AS StateCount
				 FROM TAgency_Program_FormWhen APFW
				 INNER JOIN TAgency A 
							ON APFW.AgencyId = A.AgencyId
							AND APFW.FormId = '152'
							AND APFW.ProgramId = 'FDPIR'
							AND APFW.CYMonthStart <= $CYMonthEnd$
							AND APFW.CYMonthEnd >= $CYMonthStart$
				INNER JOIN TState S 
						   ON A.StateId = S.StateId
						   AND $LocationSQL$
				) AS B
			");
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);
			sql.Replace("$LocationSQL$", sqlLocation);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			/*
			 * ds.Tables[0].Rows.Count equals (# of agencies) + (# of states)
			 * Add one more for region
			 */
			if (monthCount > 1) monthCount++;
			return ((Convert.ToInt32(ds.Tables[0].Rows[0][0])+1) * monthCount);
		}

		public int IncrementCYMonthByTwo(int CYMonth)
		{
			int year = CYMonth / 100;
			int month = CYMonth - (year * 100);
			if (month <= 10)
				return (year * 100) + (month + 2);
			else if (month == 11)
				return ((year + 1)*100) + 1;
			else // (month == 12)
				return ((year + 1)*100) + 2;
		}

		public int IncrementCYMonthByOne(int CYMonth)
		{
			int year = CYMonth / 100;
			int month = CYMonth - (year * 100);
			if (month <= 10)
				return (year * 100) + (month + 1);
			else if (month == 11)
				return ((year + 1)*100) + 1;
			else // (month == 12)
				return ((year + 1)*100) + 2;
		}


		public string ConvertSQLToCurrentMonth(string sql)
		{
			int CYMonthEnd = GetNdbCutOffTime(NdbConstant.DB_ANALYSIS);
			int CYMonthCurrent = IncrementCYMonthByOne(CYMonthEnd);
			string oldValue = "(M.CYMonth <= " + CYMonthEnd.ToString() + " AND E.Is366A = 0)";
			string newValue = "(M.CYMonth <= " + CYMonthCurrent.ToString() + " AND E.Is366A = 0)";
           	return sql.Replace(oldValue, newValue);
		}

        //CR 2176
        public string ConvertSQLToCurrentMonth77SAE(string sql)
        {
            int CYMonthEnd = GetNdbCutOffTime(NdbConstant.DB_ANALYSIS);
            int CYMonthCurrent = IncrementCYMonthByOne(CYMonthEnd);
            string oldValue = "(M.CYMonth <= " + CYMonthEnd.ToString() + " AND E.Is366A = 0)";
            string newValue = "(M.CYMonth <= " + CYMonthCurrent.ToString() + " AND E.Is366A = 0) AND IsSystemEstimate =0";
            return sql.Replace(oldValue, newValue);
        }

		public string GetNSLPStateRevenueMatchingMinMaxSY()
		{
			int SY, minSY = 2006, maxSY = 2006;
			string[] dirs = Directory.GetFiles(System.Web.HttpContext.Current.Request.MapPath(".") + @"\NSLPStateRevenue", "*.xls");
			foreach (string dir in dirs)
			{
				SY = Convert.ToInt32(dir.Substring(dir.IndexOf(".xls")-4, 4));
				if (SY < minSY) minSY = SY;
				if (maxSY < SY) maxSY = SY;
			}
			return minSY + "," + maxSY;
		}

		//get latest school year for cutoffYear for NSLPStRev
		public int GetStateSchoolYear()
		{
			int retval = 0;
			string sql = "";
			SqlDataReader dr;

			sql = "Select Top 1 SchoolYear From TStateRevenueMatch Order By SchoolYear Desc";

			try
			{
				dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);

				if (dr.Read())
					retval = int.Parse(dr["SchoolYear"].ToString());

				dr.Close();
			}
			catch//(Exception eGSSY)
			{
			}
			finally
			{
				if (retval != 0)
					retval ++;
			}

			return retval;
		}
		public bool GetPIDBPermission(string userID)
		{
			string sql="select count(*) from TNdbUser_UserGroup where (UserGroupID='100' or UserGroupID='110') and UserID='"+userID+"'";
			int i=Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString,CommandType.Text,sql));
			if(i>0) 
				return true; 
			else 
				return false;
		}
		public void SendMail(string SenderEmail, string RecipientEmail, string Subject, string bodyMessage)
		{
			string SMTPSERVER = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"].ToString();

			//MailMessage message = new MailMessage();

			try
			{
				/*message.To = RecipientEmail;
				message.Subject = Subject;
				message.From = SenderEmail;
				message.BodyFormat = MailFormat.Html;	
				message.Body = bodyMessage;
 
				SmtpMail.SmtpServer = SMTPSERVER;
				SmtpMail.Send(message);*/
                MailAddress from = new MailAddress(SenderEmail);
                MailAddress to = new MailAddress(RecipientEmail);
                MailMessage msgMail = new MailMessage(from, to);
                msgMail.Subject = Subject;
                msgMail.Body = bodyMessage;
                msgMail.IsBodyHtml = true;
                SmtpClient client = new SmtpClient(SMTPSERVER);
                client.Send(msgMail);
			}
			catch 
			{
			}		
 
		}
        public DataSet GetCutOffInfo(string reportID)
        {
            StringBuilder sql = new StringBuilder(@" 
				select max(CYmonthEnd) CYMonthEnd, min(CYMonthStart) CYMonthStart
                from TProgram_form TPF
                where TPF.formid in 
                (select formid
                 from TReport  TR
                 where TR.programid=TPF.programid and TR.programid is not null and TR.reportID='$reportID$')");

            sql.Replace("$reportID$", reportID);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }
        /*
         * CR1922 Make dynamic template for keydata reports
         * get the report templatefileName based on reportID and time period 
         * */
        public string GetReportTemplate(string reportID, int year)
        {
            StringBuilder sql = new StringBuilder(@"
                 select TemplateFileName
                from TReportTemplate
                where reportID='$reportID$' and $year$>=startYear and $year$<endYear");
            sql.Replace("$reportID$", reportID);
            sql.Replace("$year$", Convert.ToString(year));
            return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString()).ToString();           
        }

        /*
         * CR2146 get the latest month for BFDLA form 
         */ 
        public int getLatestMonthforBFDLA()
        {
            StringBuilder sql = new StringBuilder(@"select max(forCYmonth) from TSubmissionBFDLA");
            return Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString()));
        }
	}
}
