/*
 * Constant
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Common/NdbConstant.cs 1     6/03/13 2:02p Jshi $
 */
using System;

namespace Ndb8.Common {

	public sealed class SubmissionFrequency {
		public const string MONTH = "M";
		public const string QUARTER = "Q";
		public const string SEMIANNUAL = "S";
		public const string ANNUAL = "A";
	}

	public sealed class AgencyUnitType {
		public const string STATE_AGENCY = "SA";
		public const string REPORTING_POINT = "RP";
	}

	public sealed class NdbConstant {
		public const string LocationAgency = "Agency";
		public const string LocationState = "State";
		public const string LocationRegion = "Region";
		public const string LocationUS = "US";

		public const string TimeMonth = "Month";
		public const string TimeQuarter = "Quarter";
		public const string TimeYear = "Year";

		public const string ProgramMainProgram = "M";
		public const string ProgramBenefit = "B";
		public const string ProgramSubProgram = "P";

		public const string CalculationHigh = "H";
		public const string CalculationLow = "L";
		// Added by Francis Zhu on 10/16/2007 to add 'I' and 'C' calculationtype
		public const string CalculationMiddle = "I";
		public const string CalculationAggregation = "C";


		public const string DB_ANALYSIS = "ANALYSIS";
		public const string DB_PRELOAD = "PRELOAD";
		public const string DB_PUBLIC = "PUBLIC";
		public const string DB_GREENSHEETS = "GREENSHEETS";
		public const string DB_YEAREND = "YEAREND";
		public const string DB_FORMVIEW = "FORMVIEW";
		public const string DB_SUBMISSION = "SUBMISSION";
		public const string DB_USERDATA = "USERDATA";

		public static string PREF_FIRSTPAGE = "FIRSTPAGE";
		public static int DB_FIRSTYEAR = 1989;
		/*
		 * Add DB_EXTENDYEAR for Extend year from 1980 to 1988
		 * Commented  by SZheng 
		 */
		public static int DB_EXTENDYEAR = 1980;
	}

	public sealed class UserGroupId {
		public const string UserGroupId_PublicUse = "010";
		public const string UserGroupId_SecurityOfficer = "070";
		public const string UserGroupId_ProgramDivisionUser = "080";
		public const string UserGroupId_PRAMBAnalyst = "090";
		public const string UserGroupId_SystemAdmin = "100";
		public const string UserGroupId_AcuSysContractor = "110";
	}

	[Flags()]
	public enum NdbDatabase {
		GreenSheets = 1,
		Public = 2,
		YearEnd = 4,
		Preload = 8,
		Analysis = 16
	}
}