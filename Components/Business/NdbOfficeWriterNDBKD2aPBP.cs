using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Ndb8.Business;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

// CR 2539
namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBKD2aPBP : NdbOfficeWriterNDBKD2aPR
    {
        public NdbOfficeWriterNDBKD2aPBP()
        {
            this.ReportName = "NDBKD2aPBP";
            this.database_name = "PUBLIC";
        }
    }
}