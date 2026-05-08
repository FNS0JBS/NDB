/*
 * NdbPageBase
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/NdbPageBase.cs 1     6/03/13 2:06p Jshi $
 */

using System;
using System.Web;

using Ndb8.Web;
using Ndb8.Common;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for NdbPageBase.
	/// </summary>
	public class NdbPageBase : PageBase {

		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;
		protected string databaseName;

		public NdbPageBase() {
		}

		protected void SetupPage(string db) {
			switch (db) {
				case NdbConstant.DB_ANALYSIS :
					TabMenu.TabId = 7;
					Header.Title = "Analysis Database: ";
					break;
				case NdbConstant.DB_PRELOAD :
					TabMenu.TabId = 4;
					Header.Title = "Preload Database: ";
					break;
				case NdbConstant.DB_PUBLIC :
					TabMenu.TabId = 2;
					Header.Title = "Public Use Database: ";
					break;
				case NdbConstant.DB_GREENSHEETS :
					TabMenu.TabId = 8;
					Header.Title = "Greensheets Database: ";
					break;
				case NdbConstant.DB_YEAREND :
					TabMenu.TabId = 9;
					Header.Title = "Year End Database: ";
					break;
				case NdbConstant.DB_FORMVIEW :
					TabMenu.TabId = 3;
					Header.Title = "Form View Database: ";
					break;
				case NdbConstant.DB_SUBMISSION :
					TabMenu.TabId = 5;
					Header.Title = "Submission Database: ";
					break;
				case "OutputReport" :
					TabMenu.TabId = 5;
					Header.Title="";
					break;
			}
		}
	}
}
