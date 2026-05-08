/*
 * NdbReportFactory
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/NdbReportFactory.cs 1     6/03/13 2:02p Jshi $
 */

using System;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbReportFactory.
	/// </summary>
	public sealed class NdbReportFactory {

		//private static NdbReport report = null;

		public NdbReportFactory() {}

		public static NdbReport GetNdbReport(string reportName) 
		{			
			string className;
			if (reportName.StartsWith("KD") && (reportName.EndsWith("AllFY")))
			{
				if(reportName.ToUpper()=="KDALLALLFY" || 
					reportName.ToUpper()=="KD3ALLFY" || 
					reportName.ToUpper()=="KD21ALLFY" || 
					reportName.ToUpper()=="KD2ALLFY")
				{
					className = "Ndb8.Business."+reportName+"Report";
				}
				else
				{
					className = "Ndb8.Business.KDAllFYReport";
				}
			}
			
			else if(reportName.StartsWith("KD") && !(reportName.EndsWith("AllFY")))
			{
				if(reportName.ToUpper()=="KDALL" || 
					reportName.ToUpper()=="KD3" || 				   
					reportName.ToUpper()=="KD21"	|| 				   
                    reportName.ToUpper()=="KD2" ||
                    reportName.ToUpper() == "KDALLADMIN")    //CR 2198 added
				{
					className = "Ndb8.Business."+reportName.ToUpper()+"Report";
				}
				else
				{
					className = "Ndb8.Business.KDReport";
				}
			}
            else
            {
                className = "Ndb8.Business.Ndb" + reportName;
            }

            return (NdbReport) System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);
             

			/*
			if (report == null) {

				string className = "Ndb8.Business.Ndb" + reportName;
				report = (NdbReport) System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);

			}
			return report;
			*/
		}


		public static NdbReport GetNdbReport(string reportName, string className) 
		{           
           return (NdbReport) System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);
		}
		public static NdbReportWord GetNdbReportWord(string reportName) 
		{			
			string className;
			className = "Ndb8.Business.Ndb" + reportName;
			return (NdbReportWord) System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);
		}

        public static NdbOfficeWriterReport GetNdbOfficeWriterReport(string reportName)
        {
            string className;
            
            className = "Ndb8.Business.NdbOfficeWriter" + reportName;
           
            return (NdbOfficeWriterReport)System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);
            
        }
        public static NdbOfficeWriterReport GetNdbOfficeWriterReport(string reportName, string className)
        {
            return (NdbOfficeWriterReport)System.Reflection.Assembly.Load("Ndb8").CreateInstance(className);
        }
	}
}
