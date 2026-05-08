/*
 * SubmissionSql
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/SubmissionSql.cs 1     6/03/13 2:02p Jshi $
 */
using System;
using Ndb8.DataAccess;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for SubmissionSql.
	/// </summary>
	public sealed class SubmissionSql {

		public SubmissionSql() {
		}

		public static string SqlSubmission = @"
			SELECT SUB.SubmissionId, SUB.AgencyId, SUB.FormId, SUB.Version, SUB.ProgramId, SUB.SubmissionTypeId, PFST.SubmissionTypeName, SUB.ForCYMonth, SUB.OnCYMonth, SUB.Revision, 
			SUB.SignDate, SUB.StampDate, SUB.ProcessDate, SUB.LastUpdateUserId, SUB.StatusId, SUB.Note, SUB.UpdateDateTime, SUB.JournalId, 
			TForm.Description FormDescription, 
			TAgency.Name AgencyName, TAgency.ShortName AgencyShortName, TAgency.Address1, TAgency.Address2, TAgency.Address3, TAgency.Address4, TAgency.City, TAgency.State, TAgency.Zip, TAgency.PhoneNumber, TAgency.FaxNumber, TAgency.AgencyParent,
            S.StateId StateId, S.ShortName StateCode, S.Name StateName,
			TProgram.Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId, 	
			ForCYMonth.Description ForCYMonthDescription, ForCYMonth.FiscalYear ForCYMonthFiscalYear, ForCYMonth.CalendarYear ForCYMonthCalendarYear, ForCYMonth.FiscalQuarter ForCYMonthFiscalQuarter, ForCYMonth.CalendarQuarter ForCYMonthCalendarQuarter, ForCYMonth.FiscalMonth ForCYMonthFiscalMonth, ForCYMonth.CalendarMonth ForCYMonthCalendarMonth, 
			OnCYMonth.Description OnCYMonthDescription, OnCYMonth.FiscalYear OnCYMonthFiscalYear, OnCYMonth.CalendarYear OnCYMonthCalendarYear, OnCYMonth.FiscalQuarter OnCYMonthFiscalQuarter, OnCYMonth.CalendarQuarter OnCYMonthCalendarQuarter, OnCYMonth.FiscalMonth OnCYMonthFiscalMonth, OnCYMonth.CalendarMonth OnCYMonthCalendarMonth, 
			TSubmissionType.Description SubmissionTypeDescription, 
			TStatus.Description StatusDescription, 
			TUser.Name UserName, TUser.Email, TUser.AgencyId UserAgencyId, 
			TDistributionAgency.DistributionAgencyId, 
			TLetterOfCredit.LetterOfCreditNumber, TLetterOfCredit.CYMonthStart LOCCYMonthStart, TLetterOfCredit.CYMonthEnd LOCCYMonthEnd 
			, TAgency.DUNSNumber DUNSNumber FROM $TSUBMISSION$ SUB 
			INNER JOIN TForm ON SUB.FormId = TForm.FormId 
			INNER JOIN TAgency ON SUB.AgencyId = TAgency.AgencyId 
            INNER JOIN TState S ON TAgency.StateId = S.StateId
			INNER JOIN TProgram ON SUB.ProgramId = TProgram.ProgramId 
			INNER JOIN TCYMonth ForCYMonth ON SUB.ForCYMonth = ForCYMonth.CYMonth 
			INNER JOIN TCYMonth OnCYMonth ON SUB.OnCYMonth = OnCYMonth.CYMonth 
			INNER JOIN TSubmissionType ON SUB.SubmissionTypeId = TSubmissionType.SubmissionTypeId 
            INNER JOIN TProgram_Form_SubmissionType PFST ON PFST.FormId = SUB.FormId AND PFST.ProgramId = SUB.ProgramId AND (PFST.SubmissionTypeId = case  when Sub.SubmissionTypeID='Estimate' then 'Initial' else Sub.SubmissionTypeID end)
			LEFT JOIN TStatus ON SUB.StatusId = TStatus.StatusId 
			LEFT JOIN TNdbUser TUser ON SUB.LastUpdateUserId = TUser.Name 
			LEFT JOIN TDistributionAgency ON SUB.AgencyId = TDistributionAgency.AgencyId AND SUB.ProgramId = TDistributionAgency.ProgramId
			LEFT JOIN TLetterOfCredit ON SUB.AgencyId = TLetterOfCredit.AgencyId AND SUB.ProgramId = TLetterOfCredit.ProgramId AND SUB.OnCYMonth BETWEEN TLetterOfCredit.CYMonthStart AND TLetterOfCredit.CYMonthEnd 
			WHERE SUB.SubmissionId = @submissionId
		";

        //Removed joining with TNDBUser, since such user should be FPRS User and add UEI
        //      public static string SqlSubmission_ForExcelReport = @"
        //	SELECT top 1 SUB.SubmissionId, SUB.AgencyId, SUB.FormId, SUB.Version, SUB.ProgramId, SUB.SubmissionTypeId, PFST.SubmissionTypeName, SUB.ForCYMonth, SUB.OnCYMonth, SUB.Revision, 
        //	SUB.SignDate, SUB.StampDate, SUB.ProcessDate, SUB.LastUpdateUserId, SUB.StatusId, SUB.Note, SUB.UpdateDateTime, SUB.JournalId, 
        //	TForm.Description FormDescription, 
        //	TAgency.Name AgencyName, TAgency.ShortName AgencyShortName, TAgency.Address1, TAgency.Address2, TAgency.Address3, TAgency.Address4, TAgency.City, TAgency.State, TAgency.Zip, TAgency.PhoneNumber, TAgency.FaxNumber, TAgency.AgencyParent,
        //          S.StateId StateId, S.ShortName StateCode, S.Name StateName,
        //	TProgram.Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId, 	
        //	ForCYMonth.Description ForCYMonthDescription, ForCYMonth.FiscalYear ForCYMonthFiscalYear, ForCYMonth.CalendarYear ForCYMonthCalendarYear, ForCYMonth.FiscalQuarter ForCYMonthFiscalQuarter, ForCYMonth.CalendarQuarter ForCYMonthCalendarQuarter, ForCYMonth.FiscalMonth ForCYMonthFiscalMonth, ForCYMonth.CalendarMonth ForCYMonthCalendarMonth, 
        //	OnCYMonth.Description OnCYMonthDescription, OnCYMonth.FiscalYear OnCYMonthFiscalYear, OnCYMonth.CalendarYear OnCYMonthCalendarYear, OnCYMonth.FiscalQuarter OnCYMonthFiscalQuarter, OnCYMonth.CalendarQuarter OnCYMonthCalendarQuarter, OnCYMonth.FiscalMonth OnCYMonthFiscalMonth, OnCYMonth.CalendarMonth OnCYMonthCalendarMonth, 
        //	TSubmissionType.Description SubmissionTypeDescription, 
        //	TStatus.Description StatusDescription, 
        //	TDistributionAgency.DistributionAgencyId, 
        //	TLetterOfCredit.LetterOfCreditId, TLetterOfCredit.LetterOfCreditNumber, TLetterOfCredit.CYMonthStart LOCCYMonthStart, TLetterOfCredit.CYMonthEnd LOCCYMonthEnd 
        //	, TAgency.DUNSNumber DUNSNumber, TD.Display ProgramDisplayName  FROM $TSUBMISSION$ SUB 
        //	INNER JOIN TForm ON SUB.FormId = TForm.FormId 
        //	INNER JOIN TAgency ON SUB.AgencyId = TAgency.AgencyId 
        //          INNER JOIN TState S ON TAgency.StateId = S.StateId
        //	INNER JOIN TProgram ON SUB.ProgramId = TProgram.ProgramId 
        //	INNER JOIN TCYMonth ForCYMonth ON SUB.ForCYMonth = ForCYMonth.CYMonth 
        //	INNER JOIN TCYMonth OnCYMonth ON SUB.OnCYMonth = OnCYMonth.CYMonth 
        //	INNER JOIN TSubmissionType ON SUB.SubmissionTypeId = TSubmissionType.SubmissionTypeId 
        //          LEFT JOIN TProgram_Form_SubmissionType PFST ON PFST.FormId = SUB.FormId AND PFST.ProgramId = SUB.ProgramId AND (PFST.SubmissionTypeId = case  when Sub.SubmissionTypeID='Estimate' then 'Initial' else Sub.SubmissionTypeID end)
        //	LEFT JOIN TStatus ON SUB.StatusId = TStatus.StatusId 
        //	LEFT JOIN TDistributionAgency ON SUB.AgencyId = TDistributionAgency.AgencyId AND SUB.ProgramId = TDistributionAgency.ProgramId
        //	LEFT JOIN TLetterOfCredit ON SUB.AgencyId = TLetterOfCredit.AgencyId AND SUB.ProgramId = TLetterOfCredit.ProgramId AND SUB.OnCYMonth BETWEEN TLetterOfCredit.CYMonthStart AND TLetterOfCredit.CYMonthEnd 
        //	LEFT JOIN TDisplay TD on SUB.ProgramId = TD.Id AND TD.Category='ProgramId' 
        //          WHERE SUB.SubmissionId = @submissionId
        //          Order By LetterOfCreditId DESC
        //";

        public static string SqlSubmission_ForExcelReport = @"
			SELECT top 1 SUB.SubmissionId, SUB.AgencyId, SUB.FormId, SUB.Version, SUB.ProgramId, SUB.SubmissionTypeId, PFST.SubmissionTypeName, SUB.ForCYMonth, SUB.OnCYMonth, SUB.Revision, 
			SUB.SignDate, SUB.StampDate, SUB.ProcessDate, SUB.LastUpdateUserId, SUB.StatusId, SUB.Note, SUB.UpdateDateTime, SUB.JournalId, 
			TForm.Description FormDescription, 
			TAgency.Name AgencyName, TAgency.ShortName AgencyShortName, TAgency.Address1, TAgency.Address2, TAgency.Address3, TAgency.Address4, TAgency.City, TAgency.State, TAgency.Zip, TAgency.PhoneNumber, TAgency.FaxNumber, TAgency.AgencyParent,
            S.StateId StateId, S.ShortName StateCode, S.Name StateName,
			TProgram.Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId, 	
			ForCYMonth.Description ForCYMonthDescription, ForCYMonth.FiscalYear ForCYMonthFiscalYear, ForCYMonth.CalendarYear ForCYMonthCalendarYear, ForCYMonth.FiscalQuarter ForCYMonthFiscalQuarter, ForCYMonth.CalendarQuarter ForCYMonthCalendarQuarter, ForCYMonth.FiscalMonth ForCYMonthFiscalMonth, ForCYMonth.CalendarMonth ForCYMonthCalendarMonth, 
			OnCYMonth.Description OnCYMonthDescription, OnCYMonth.FiscalYear OnCYMonthFiscalYear, OnCYMonth.CalendarYear OnCYMonthCalendarYear, OnCYMonth.FiscalQuarter OnCYMonthFiscalQuarter, OnCYMonth.CalendarQuarter OnCYMonthCalendarQuarter, OnCYMonth.FiscalMonth OnCYMonthFiscalMonth, OnCYMonth.CalendarMonth OnCYMonthCalendarMonth, 
			TSubmissionType.Description SubmissionTypeDescription, 
			TStatus.Description StatusDescription, 
			TDistributionAgency.DistributionAgencyId, 
			TLetterOfCredit.LetterOfCreditId, TLetterOfCredit.LetterOfCreditNumber, TLetterOfCredit.CYMonthStart LOCCYMonthStart, TLetterOfCredit.CYMonthEnd LOCCYMonthEnd 
			, TAgency.DUNSNumber DUNSNumber, TAgency.UEI UEI, TD.Display ProgramDisplayName  FROM $TSUBMISSION$ SUB 
			INNER JOIN TForm ON SUB.FormId = TForm.FormId 
			INNER JOIN TAgency ON SUB.AgencyId = TAgency.AgencyId 
            INNER JOIN TState S ON TAgency.StateId = S.StateId
			INNER JOIN TProgram ON SUB.ProgramId = TProgram.ProgramId 
			INNER JOIN TCYMonth ForCYMonth ON SUB.ForCYMonth = ForCYMonth.CYMonth 
			INNER JOIN TCYMonth OnCYMonth ON SUB.OnCYMonth = OnCYMonth.CYMonth 
			INNER JOIN TSubmissionType ON SUB.SubmissionTypeId = TSubmissionType.SubmissionTypeId 
            LEFT JOIN TProgram_Form_SubmissionType PFST ON PFST.FormId = SUB.FormId AND PFST.ProgramId = SUB.ProgramId AND (PFST.SubmissionTypeId = case  when Sub.SubmissionTypeID='Estimate' then 'Initial' else Sub.SubmissionTypeID end)
			LEFT JOIN TStatus ON SUB.StatusId = TStatus.StatusId 
			LEFT JOIN TDistributionAgency ON SUB.AgencyId = TDistributionAgency.AgencyId AND SUB.ProgramId = TDistributionAgency.ProgramId
			LEFT JOIN TLetterOfCredit ON SUB.AgencyId = TLetterOfCredit.AgencyId AND SUB.ProgramId = TLetterOfCredit.ProgramId AND SUB.OnCYMonth BETWEEN TLetterOfCredit.CYMonthStart AND TLetterOfCredit.CYMonthEnd 
			LEFT JOIN TDisplay TD on SUB.ProgramId = TD.Id AND TD.Category='ProgramId' 
            WHERE SUB.SubmissionId = @submissionId
            Order By LetterOfCreditId DESC
		";

        public static string SqlSubmissions259 = @"
			SELECT S.SubmissionId 
			FROM TSubmission259 S
			INNER JOIN TSubmission259 SQ ON S.ProgramId = SQ.ProgramId AND S.FormId = SQ.FormId AND S.Version = SQ.Version
				AND S.AgencyId = SQ.AgencyId AND S.SubmissionTypeId = SQ.SubmissionTypeId AND S.Revision = SQ.Revision AND S.StatusId = SQ.StatusId
			INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
			INNER JOIN TCYMonth TQ ON SQ.ForCYMonth = TQ.CYMonth AND T.FiscalYear = TQ.FiscalYear AND T.FiscalQuarter = TQ.FiscalQuarter
			WHERE SQ.SubmissionId = @submissionId
			ORDER BY S.ForCYMonth
		";

		public static string SqlSubmissions259FormView() {
			string sql = @"
				SELECT S.SubmissionId 
				FROM $FORMVIEWDB$.dbo.TSubmission259 S
				INNER JOIN $FORMVIEWDB$.dbo.TSubmission259 SQ ON S.ProgramId = SQ.ProgramId AND S.FormId = SQ.FormId AND S.Version = SQ.Version
				AND S.AgencyId = SQ.AgencyId AND S.SubmissionTypeId = SQ.SubmissionTypeId AND S.Revision = SQ.Revision AND S.StatusId = SQ.StatusId
				INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
				INNER JOIN TCYMonth TQ ON SQ.ForCYMonth = TQ.CYMonth AND T.FiscalYear = TQ.FiscalYear AND T.FiscalQuarter = TQ.FiscalQuarter
				WHERE SQ.SubmissionId = @submissionId
				ORDER BY S.ForCYMonth
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissions388A() {
			string sql = @"
				SELECT DISTINCT S.SubmissionId, S.AgencyId FROM (
				SELECT S.*, A.AgencyParent
				FROM TSubmission388A S
				INNER JOIN TAgency A ON A.AgencyId = S.AgencyId
				) S INNER JOIN (
				SELECT S.*, A.AgencyParent
				FROM TSubmission388A S
				INNER JOIN TAgency A ON A.AgencyId = S.AgencyId
				) SRpt ON S.ProgramId = SRpt.ProgramId AND S.Version = SRpt.Version AND S.ForCYMonth = SRpt.ForCYMonth AND S.AgencyParent = SRpt.AgencyParent
				INNER JOIN (
					SELECT S.AgencyId, S.ProgramId, S.Version, S.ForCYMonth, A.AgencyParent, MAX(S.Revision) Revision
					FROM TSubmission388A S
					INNER JOIN TAgency A ON A.AgencyId = S.AgencyId    
					GROUP BY S.AgencyId, S.ProgramId, S.Version, S.ForCYMonth, A.AgencyParent
				) M ON S.ProgramId = M.ProgramId AND S.Version = M.Version AND S.ForCYMonth = M.ForCYMonth AND S.AgencyParent = M.AgencyParent AND S.Revision = M.Revision AND S.AgencyId = M.AgencyId
				WHERE SRpt.SubmissionId = @submissionId
				ORDER BY S.AgencyId, S.SubmissionId
				";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissions388AFormView() {
			string sql = @"
				SELECT DISTINCT S.SubmissionId, S.AgencyId FROM (
				SELECT S.*, A.AgencyParent
				FROM $FORMVIEWDB$.dbo.TSubmission388A S
				INNER JOIN TAgency A ON A.AgencyId = S.AgencyId
				) S INNER JOIN (
				SELECT S.*, A.AgencyParent
				FROM $FORMVIEWDB$.dbo.TSubmission388A S
				INNER JOIN TAgency A ON A.AgencyId = S.AgencyId
				) SRpt ON S.ProgramId = SRpt.ProgramId AND S.Version = SRpt.Version AND S.ForCYMonth = SRpt.ForCYMonth AND S.AgencyParent = SRpt.AgencyParent
				INNER JOIN (
					SELECT S.AgencyId, S.ProgramId, S.Version, S.ForCYMonth, A.AgencyParent, MAX(S.Revision) Revision
					FROM TSubmission388A S
					INNER JOIN TAgency A ON A.AgencyId = S.AgencyId    
					GROUP BY S.AgencyId, S.ProgramId, S.Version, S.ForCYMonth, A.AgencyParent
				) M ON S.ProgramId = M.ProgramId AND S.Version = M.Version AND S.ForCYMonth = M.ForCYMonth AND S.AgencyParent = M.AgencyParent AND S.Revision = M.Revision AND S.AgencyId = M.AgencyId
				WHERE SRpt.SubmissionId = @submissionId
				ORDER BY S.AgencyId, S.SubmissionId
				";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissionAggregate = @"
			SELECT TProgram.ProgramId, TProgram.Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId, 
			TForm.FormId FormId, TForm.Description FormDescription, TFormVersion.Version, 
			TCYMonth.CYMonth, TCYMonth.Description CYMonthDescription, TCYMonth.FiscalYear FiscalYear, TCYMonth.CalendarYear CalendarYear, TCYMonth.FiscalQuarter FiscalQuarter, TCYMonth.CalendarQuarter CalendarQuarter, TCYMonth.FiscalMonth FiscalMonth, TCYMonth.CalendarMonth CalendarMonth 
			FROM TProgram_Form
			INNER JOIN TForm ON TForm.FormId = TProgram_Form.FormId
			INNER JOIN TFormVersion ON TForm.FormId = TFormVersion.FormId
			INNER JOIN TProgram ON TProgram.ProgramId = TProgram_Form.ProgramId
			INNER JOIN TCYMonth ON TCYMonth.CYMonth BETWEEN TFormVersion.CYMonthStart AND TFormVersion.CYMonthEnd
			WHERE TProgram_Form.FormId = @formId AND TProgram_Form.ProgramId = @programId AND TCYMonth.CYMonth = @cyMonth
		";

		/*
		public static string SqlSubmissions388A = @"
			SELECT S.SubmissionId
			FROM FSubmissionMaxRevision('388A') S
			INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
			WHERE A.AgencyParent = @agencyId AND S.ProgramId = @programId AND S.ForCYMonth = @forCYMonth
		";
		*/

		///CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
		public static string SqlSubmissionRowTemplateNew = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionRowTemplateNew(@submissionId, @formId)
			ORDER BY RowOrder
		";

        //CR2160 for form 640 tab A
        public static string SqlSubmissionRowTemplate640TabA = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionRowTemplate640TabA(@submissionId)
			ORDER BY RowId
		";

        //CR2160 for form 640 tab B
        public static string SqlSubmissionRowTemplate640TabB = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionRowTemplate640TabB(@submissionId)
			ORDER BY RowId
		";
       

		public static string SqlAgencyProgramForm = @"
			SELECT TForm.FormId, TForm.Description FormDescription, 
			TAgency.AgencyId, TAgency.Name AgencyName, TAgency.ShortName AgencyShortName, TAgency.Address1, TAgency.Address2, TAgency.Address3, TAgency.Address4, TAgency.City, TAgency.State, TAgency.Zip, TAgency.PhoneNumber, TAgency.FaxNumber,
            S.StateId StateId, S.ShortName StateCode, S.Name StateName, 
			TProgram.ProgramId, TProgram.Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId
			FROM TAgency_Program_Form APF
			INNER JOIN TAgency ON TAgency.AgencyId = APF.AgencyId
            INNER JOIN TState S ON TAgency.StateId = S.StateId
			INNER JOIN TForm ON TForm.FormId = APF.FormId
			INNER JOIN TProgram ON TProgram.ProgramId = APF.ProgramId
			WHERE APF.FormId = @formId AND APF.ProgramId = @programId AND APF.AgencyId = @agencyId
		";

		public static string SqlAgency = @"
			SELECT TAgency.AgencyId, TAgency.StateId StateId, S.ShortName StateCode, S.Name StateName, TAgency.Name AgencyName, TAgency.ShortName AgencyShortName, TAgency.Address1, TAgency.Address2, TAgency.Address3, TAgency.Address4, TAgency.City, TAgency.State, TAgency.Zip, TAgency.PhoneNumber, TAgency.FaxNumber
			FROM TAgency
            INNER JOIN TState S ON TAgency.StateId = S.StateId
			WHERE AgencyId = @agencyId
		";

		public static string SqlAgencyParent = @"
			SELECT AP.AgencyId, AP.StateId StateId, S.ShortName StateCode, S.Name StateName, AP.Name AgencyName, AP.ShortName AgencyShortName, AP.Address1, AP.Address2, AP.Address3, AP.Address4, AP.City, AP.State, AP.Zip, AP.PhoneNumber, AP.FaxNumber
			FROM TAgency AP
            INNER JOIN TState S ON AP.StateId = S.StateId
			LEFT JOIN TAgency A ON A.AgencyParent = AP.AgencyId
			WHERE A.AgencyId = @agencyId
		";

		public static string SqlState = @"
			SELECT StateId, Name StateName, ShortName StateShortName
			FROM TState
			WHERE StateId = @stateId
		";

		public static string SqlRegion = @"
			SELECT RegionId, Name RegionName, ShortName RegionShortName
			FROM TRegion
			WHERE RegionId = @regionId
		";

		public static string SqlForm = @"
			SELECT FormId, Description FormDescription, CYMonthStart FormCYMonthStart, CYMonthEnd FormCYMonthEnd
			FROM TForm
			WHERE FormId = @formId
		";

		public static string SqlFormVersion = @"
			SELECT F.FormId, FV.Version, F.Description FormDescription, F.CYMonthStart FormCYMonthStart, F.CYMonthEnd FormCYMonthEnd
			FROM TForm F
			INNER JOIN TFormVersion FV ON F.FormId = FV.FormId
			WHERE F.FormId = @formId AND @cyMonth BETWEEN FV.CYMonthStart AND FV.CYMonthEnd
		";

		public static string SqlProgram = @"
			SELECT ProgramId, Description ProgramDescription, TProgram.MainProgramId, TProgram.BenefitId, CYMonthStart ProgramCYMonthStart, CYMonthEnd ProgramCYMonthEnd
			FROM TProgram
			WHERE ProgramId = @programId
		";

		public static string SqlSubmissionDataTemplate = @"
			SELECT * 
			FROM FSubmissionDataTemplate(@submissionId, @formId)
		";

		public static string SqlSubmissionDataTemplateFormView() {
			string sql = @"
				SELECT * 
				FROM $FORMVIEWDB$.dbo.FSubmissionDataTemplate(@submissionId, @formId)
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissionDataTextTemplate = @"
			SELECT * 
			FROM FSubmissionDataTextTemplate(@submissionId, @formId)
		";

        public static string SqlSubmissionDataTextfor425and778Template = @"
			SELECT * 
			FROM FSubmissionDataTextfor425and778Template(@submissionId, @formId)
		";


		public static string SqlSubmissionDataTextTemplateFormView() {
			string sql = @"
				SELECT * 
				FROM $FORMVIEWDB$.dbo.FSubmissionDataTextTemplate(@submissionId, @formId)
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissionDataRowTemplate = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionDataRowTemplate(@submissionId, @formId)
			ORDER BY RowOrder
		";



		public static string SqlSubmissionDataRowTemplateFormView() {
			string sql = @"
				SELECT *, '' Description1, '' Description2 
				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId)
				ORDER BY RowOrder
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		///CER#2135; Changed By: EWu;  Purpose:for form 292 excel report; List of other components affected: SubmissionItem.cs;SubmissionSql.cs;form292_v200501.xsl;form292_v199202.xsl
		public static string SqlSubmissionDataRowTemplate292 = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionDataRowTemplate(@submissionId, @formId)
			ORDER BY RowIdentifier+10000
		";

		/* Francis Zhu modified the SQL Template to fix the CER1527
		public static string SqlSubmissionDataRowTemplateCommodity = @"
			SELECT SD.*, COM.ShortName Description1, CAST(COM.PackageSize AS varchar(20)) + '/' + CAST(COM.MeasureUnit AS varchar(20)) Description2
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD
			LEFT JOIN TCommodity COM ON SD.LookupId = COM.CommodityCode			
			ORDER BY SD.RowOrder, SD.LookupId
		";
		*/

		public static string SqlSubmissionDataRowTemplateCommodity = @"
			SELECT SD.*, COM.Name Description1, CAST(COM.PackageSize AS varchar(20)) + '/' + CAST(COM.MeasureUnit AS varchar(20)) Description2
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD 
			LEFT JOIN TCommodity COM ON SD.LookupId = COM.CommodityCode	
			INNER join TCommodityCategory COMC on COMC.CommodityID = COM.CommodityID 
			WHERE COMC.ProgramID = $PROGRAMID$ and ($TIMEID$ between COMC.CYMonthStart and COMC.CYMonthEnd)		
			ORDER BY SD.RowOrder, SD.LookupId
		";

		public static string SqlSubmissionDataRowTemplateAgency = @"
			SELECT *, A.Name Description1, A.ShortName Description2 
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD 
			LEFT JOIN TAgency A ON SD.LookupId = A.AgencyId
			ORDER BY RowOrder, SD.LookupId
		";

		public static string SqlSubmissionDataRowTemplateAgency101 = @"
			SELECT *, A.Name Description1, A.ShortName Description2 
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD 
			LEFT JOIN TAgency A ON SD.LookupId = A.AgencyId WHERE SD.ROWORDER =1
			ORDER BY RowOrder, SD.LookupId
		";

		public static string SqlSubmissionDataRowTemplateAgencyFormView() {
			string sql = @"
				SELECT SD.*, A.Name Description1, A.Shortname Description2
				FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD
				LEFT JOIN TAgency A ON SD.LookupId = A.AgencyId
				ORDER BY SD.RowOrder, SD.LookupId
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		/* Francis Zhu modified the SQL Template to fix the CER1527

		public static string SqlSubmissionDataRowTemplateCommodityFormView() {
			string sql = @"
				SELECT SD.*, COM.ShortName Description1, CAST(COM.PackageSize AS varchar(20)) + '/' + CAST(COM.MeasureUnit AS varchar(20)) Description2
				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId) SD
				LEFT JOIN TCommodity COM ON SD.LookupId = COM.CommodityCode
				ORDER BY SD.RowOrder, SD.LookupId
			";	

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}
		*/
		public static string SqlSubmissionDataRowTemplateCommodityFormView() {
			string sql = @"
				SELECT SD.*, COM.Name Description1, CAST(COM.PackageSize AS varchar(20)) + '/' + CAST(COM.MeasureUnit AS varchar(20)) Description2
				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId) SD
				LEFT JOIN TCommodity COM ON SD.LookupId = COM.CommodityCode 
				INNER join TCommodityCategory COMC on COMC.CommodityID = COM.CommodityID 
				WHERE COMC.ProgramID = $PROGRAMID$ and ($TIMEID$ between COMC.CYMonthStart and COMC.CYMonthEnd)	
				ORDER BY SD.RowOrder, SD.LookupId
			";	

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

        /*
         * Use FPRS..TLookup table instead of TETComponent and TETExempt in NDB for Form 583. We have not loaded TLookup from FPRS to NDB
         */ 
        /*
		public static string SqlSubmissionDataRowTemplateET = @"
			SELECT SD.*, ISNULL(ISNULL(ETComponent.Description, ETExempt.Description), '') Description1, '' Description2
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD
			LEFT JOIN TETComponent ETComponent ON SD.LookupId = ETComponent.ETComponentId
			LEFT JOIN TETExempt ETExempt ON SD.LookupId = ETExempt.ETExemptId
			ORDER BY SD.RowOrder, SD.LookupId
		";
         */

//        public static string SqlSubmissionDataRowTemplateET = @"
//			
//			SELECT SD.*, ISNULL(T.Description,SD.LookupId) Description1, '' Description2
//			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD
//			LEFT JOIN FPRS..TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('ETC','ETX','ETI') AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)
//			ORDER BY SD.RowOrder, SD.LookupId
//           
//		";
        //CR 2202
        public static string SqlSubmissionDataRowTemplateET = @"
			
			SELECT SD.*, ISNULL(T.Description,SD.LookupId) Description1, '' Description2
			FROM FSubmissionDataRowTemplate(@submissionId, @formId) SD
			LEFT JOIN D2i..TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('ETC','ETX','ETI') AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)
			ORDER BY SD.RowOrder, SD.LookupId
		";

		public static string SqlSubmissionDataRowTemplateETFormView() {
//            string sql = @"
//				SELECT SD.*, ISNULL(T.Description,SD.LookupId) Description1, '' Description2
//				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId) SD
//				LEFT JOIN FPRS..TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('ETC','ETX','ETI') AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)
//			    ORDER BY SD.RowOrder, SD.LookupId
//			";

            //CR 2202
            string sql = @"
				SELECT SD.*, ISNULL(T.Description,SD.LookupId) Description1, '' Description2
				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId) SD
				LEFT JOIN D2i..TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('ETC','ETX','ETI') AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)
			    ORDER BY SD.RowOrder, SD.LookupId
			";
			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}
        
        /*
         * Use FPRS..TLookup table instead of TETComponent and TETExempt in NDB for Form 583. We have not loaded TLookup from FPRS to NDB
         */ 
        /*
        public static string SqlSubmissionDataRowTemplateETFormView()
        {
            string sql = @"
				SELECT SD.*, ISNULL(ISNULL(ETComponent.Description, ETExempt.Description), '') Description1, '' Description2
				FROM $FORMVIEWDB$.dbo.FSubmissionDataRowTemplate(@submissionId, @formId) SD
				LEFT JOIN TETComponent ETComponent ON SD.LookupId = ETComponent.ETComponentId
			    LEFT JOIN TETExempt ETExempt ON SD.LookupId = ETExempt.ETExemptId
			    ORDER BY SD.RowOrder, SD.LookupId
			";

            return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
        }
        */

		public static string SqlSubmissionDataRow46Column = @"
			SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
			FROM TSubmissionDataRow46 SD
			INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
			WHERE SD.SubmissionId = @submissionId AND FC.RowNumber NOT IN ('4a', '4b')
			GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
			ORDER BY FC.ColumnNumber, SD.LookupId
		";

		public static string SqlSubmissionDataRow46ColumnFormView() {
			string sql = @"
				SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
				FROM $FORMVIEWDB$.dbo.TSubmissionDataRow46 SD
				INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
				WHERE SD.SubmissionId = @submissionId AND FC.RowNumber NOT IN ('4a', '4b')
				GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
				ORDER BY FC.ColumnNumber, SD.LookupId
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

//		public static string SqlSubmissionRowTemplateFBCI = @"
//			
//			SELECT SD.*, ISNULL(T.Description,SD.LookupId) Description1, '' Description2
//			FROM FSubmissionRowTemplate(@submissionId, @formId) SD
//			LEFT JOIN TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('FBCI') 
//			ORDER BY SD.RowOrder,CAST(SD.LookupId AS INT)
//		";
		//AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)

		///CER#1834; Changed By: EWu;  Purpose:for form 759 excel report; List of other components affected: SubmissionSql.cs;SubmissionItem.cs;form759_v200708.xsl
		public static string SqlSubmissionRowTemplate759 = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionRowTemplate(@submissionId, @formId)
			ORDER BY RowIdentifier+10000
		";

		public static string SqlSubmissionRowTemplate = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionRowTemplate(@submissionId, @formId)
			ORDER BY RowOrder
		";

		public static string SqlSubmissionDataTextRowTemplate = @"
			SELECT *, '' Description1, '' Description2 
			FROM FSubmissionDataTextRowTemplate(@submissionId, @formId)
			ORDER BY RowOrder
		";

		public static string SqlSubmissionDataTextRowTemplateFormView() {
			string sql = @"
				SELECT *, '' Description1, '' Description2 
				FROM $FORMVIEWDB$.dbo.FSubmissionDataTextRowTemplate(@submissionId, @formId)
				ORDER BY RowOrder
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}


		public static string SqlSubmissionIsFinal = @"
			SELECT COUNT(1) FROM FSubmissionRecentType(@formId)
			WHERE SubmissionId = @submissionId
			AND SubmissionTypeId IN ('CLOSE', 'CLOSESAE')
		";

		public static string SqlSubmissionIsFinalFormView() {
			string buffer = @"
			SELECT COUNT(1) FROM $FORMVIEWDB$.dbo.FSubmissionRecentType(@formId)
			WHERE SubmissionId = @submissionId
			AND SubmissionTypeId IN ('CLOSE', 'CLOSESAE')
			";
			return buffer.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlSubmissionLatest = @"
			SELECT MAX(OnCYMonth * 100 + Revision) FROM dbo.FSubmissionRecentType(@formId) S
			INNER JOIN dbo.TCYMonth T ON S.ForCYMonth = T.CYMonth
			WHERE T.FiscalYear = @fiscalYear AND S.AgencyId = @agencyId AND ProgramId = @programId
		";

		public static string SqlSubmissionLatestFormView() {
			string sql = @"
				SELECT MAX(OnCYMonth * 100 + Revision) FROM $FORMVIEWDB$.dbo.FSubmissionRecentType(@formId) S
				INNER JOIN dbo.TCYMonth T ON S.ForCYMonth = T.CYMonth
				WHERE T.FiscalYear = @fiscalYear AND S.AgencyId = @agencyId AND ProgramId = @programId
			";

			return sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
		}

		public static string SqlCYMonth = @"
			SELECT * FROM TCYMonth WHERE CYMonth = @cyMonth
		";

		public static string SqlCYMonthQuarter = @"
			SELECT TOP 1 TQ.*
			FROM TCYMonth T
			INNER JOIN TCYMonth TQ ON TQ.FiscalYear = T.FiscalYear AND TQ.FiscalQuarter = T.FiscalQuarter
			WHERE T.CYMonth = @cyMonth
			ORDER BY TQ.CYMonth DESC
		";

		public static string SqlAggregateFormAgencyYearTemplate = @"
			SELECT * FROM FAggregateFormAgencyYearTemplate(@programId, @formId, @agencyId, @fiscalYear)
		";

		public static string SqlAggregateFormAgencyQuarterTemplate = @"
			SELECT * FROM FAggregateFormAgencyQuarterTemplate(@programId, @formId, @agencyId, @fiscalYear, @fiscalQuarter)
		";

		public static string SqlSubmissionDataAggregateTemplate = @"
			SELECT *, '' Description1, '' Description2 
			FROM dbo.FAggregateFormTemplate(@programId, @formId, @timeId, @locationId)
			ORDER BY RowOrder
		";

		public static string SqlSubmissionDataAggregateTemplateCommodity = @"
			SELECT SD.*, COM.ShortName Description1, CAST(COM.PackageSize AS varchar(20)) + '/' + CAST(COM.MeasureUnit AS varchar(20)) Description2
			FROM dbo.FAggregateFormTemplate(@programId, @formId, @timeId, @locationId) SD
			LEFT JOIN TCommodity COM ON SD.LookupId = COM.CommodityCode
			ORDER BY SD.RowOrder, SD.LookupId
		";

	
        /*
         * Use D2i..TLookup table instead of TETComponent and TETExempt in NDB for Form 583. We have loaded TLookup from FPRS to NDB
         */
        /*
        public static string SqlSubmissionDataAggregateTemplateET = @"
            SELECT SD.*, ISNULL(ISNULL(ETComponent.Description, ETExempt.Description), '') Description1, '' Description2
            FROM dbo.FAggregateFormTemplate(@programId, @formId, @timeId, @locationId) SD
            LEFT JOIN TETComponent ETComponent ON SD.LookupId = ETComponent.ETComponentId
            LEFT JOIN TETExempt ETExempt ON SD.LookupId = ETExempt.ETExemptId
            ORDER BY SD.RowOrder, SD.LookupId
        ";
        */

        public static string SqlSubmissionDataAggregateTemplateET = @"
			SELECT SD.*, ISNULL(ISNULL(ETComponent.Description, ETExempt.Description), '') Description1, '' Description2
			FROM dbo.FAggregateFormTemplate(@programId, @formId, @timeId, @locationId) SD
			LEFT JOIN D2i..TLookup T ON SD.LookupId = T.LookupId  AND T.LookupTypeId IN ('ETC','ETX','ETI') AND (@forCYMonth BETWEEN T.CYMonthStart AND T.CYMonthEnd)

			ORDER BY SD.RowOrder, SD.LookupId
		";

		public static string SqlSubmissionDataAggregate46Column = @"
			SELECT FC.ColumnDescription, SD.ProgramId ProgramId, FC.ColumnNumber 
			FROM dbo.FAggregateForm(@programId, @formId, @timeId, @locationId) SD
			INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
			WHERE FC.RowNumber NOT IN ('4a', '4b')
			GROUP BY SD.ProgramId, FC.ColumnNumber, FC.ColumnDescription
			ORDER BY FC.ColumnNumber, SD.ProgramId
		";
        #region FNS-46(PR)
        // CR 1994 Release 6.5 - Shanyu Zheng
        // NAP-EBT (SNAP-TERR) Program should be first column in the excel style sheet that was the reason UNION ALL and 'NAP-EBT' hard code value used in this below query
        public static string SqlSubmissionDataRow46PRColumn = @"
		SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
		FROM TSubmissionDataRow46PR SD
		INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
		WHERE SD.SubmissionId = @submissionId AND SD.LookupId = 'NAP-EBT'
		GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
		--ORDER BY SD.LookupId DESC
        UNION ALL
        SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
		FROM TSubmissionDataRow46PR SD
		INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
		WHERE SD.SubmissionId = @submissionId AND SD.LookupId != 'NAP-EBT'
		GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
		";
        #endregion

        //FPRS Release 6.6 CR 22414; Pai L
        public static string SqlUser = @"
            SELECT *
            FROM FPRS..TUser
            WHERE UserId = @userId
        ";

        public static string SqlSubmissionStatusUpdatedBy = @"
                SELECT TOP 1 UserId 
                FROM FPRS..TSubmissionStatus
				WHERE SubmissionId = @submissionId 
                AND StatusId = @statusId
        ";


        public static string SqlSubmissionDataTranspose = @"
DECLARE @cols1 AS NVARCHAR(MAX), @cols2 AS NVARCHAR(MAX), @query  AS NVARCHAR(MAX) 
select @cols1 = 
STUFF((SELECT ',' + QUOTENAME(FormcellId) 
from $TSUBMISSIONData$ 
where SubmissionId = '$SUBMISSIONID$' 
group by FormCellId 
order by FormCellId 
FOR XML PATH(''), TYPE ).value('.', 'NVARCHAR(MAX)'),1,1,'')
 
select @cols2 = 
STUFF((SELECT ',' + QUOTENAME(FormcellId) 
from $TSUBMISSIONDataText$ 
where SubmissionId = '$SUBMISSIONID$' 
group by FormCellId 
order by FormCellId 
FOR XML PATH(''), TYPE).value('.', 'NVARCHAR(MAX)'),1,1,'')

if (LEN(@cols2)>0) 
begin 
if (LEN(@cols1)>0) 
begin
set @query = 'Select T1.*, T2.* from 
(SELECT SubmissionId, ' + @cols1 + ' 
from 
(
select SubmissionId, FormCellId, cellvalue 
from $TSUBMISSIONData$ 
where SubmissionId = ''$SUBMISSIONID$''			
) x 
pivot 
(
MAX(cellvalue) 
for FormCellId in (' + @cols1+ ') 
) p ) T1 
inner join 
(SELECT SubmissionId, ' + @cols2 + ' 
from 
(
select SubmissionId, FormCellId, cellvalue 
from $TSUBMISSIONDataText$ 
where SubmissionId = ''$SUBMISSIONID$''			
) x 
pivot 
(
MAX(cellvalue) 
for FormCellId in (' + @cols2+ ') 
) p ) T2 
on T1.SubmissionId = T2.SubmissionId' 
end 
else
begin
set @query = 'SELECT SubmissionId, ' + @cols2 + ' 
from 
(
select SubmissionId, FormCellId, cellvalue 
from $TSUBMISSIONDataText$ 
where SubmissionId = ''$SUBMISSIONID$''			
) x 
pivot 
(
MAX(cellvalue) 
for FormCellId in (' + @cols2+ ') 
) p'
end
end
else 		
begin 
if (LEN(@cols1)>0) 
begin
set @query = 'SELECT SubmissionId, ' + @cols1 + ' 
from 
(
select SubmissionId, FormCellId, cellvalue 
from $TSUBMISSIONData$ 
where SubmissionId = ''$SUBMISSIONID$''			
) x 
pivot 
(
MAX(cellvalue) 
for FormCellId in (' + @cols1+ ') 
) p'
end
else
begin
set @query = 'SELECT SubmissionId = ''$SUBMISSIONID$''	'
end 
end
execute(@query);";

        //CR 2356 Add new query to get data of rows
        public static string SqlSubmission_ForListData = @"SELECT * FROM [dbo].[FSubmissionRowTemplate](@submissionId, @formId) order by RowIdentifier";
    }
}
