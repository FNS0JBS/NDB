using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRMK777SAE : NdbOfficeWriterNDBRMK777
    {
        //CR 2375 - Remarks 777SAE
        public NdbOfficeWriterNDBRMK777SAE()
        {

            ReportId = "NDBRMK777SAE";
            ReportName = "CN FNS-777SAE Remarks";
            TemplateFileName = "Remarks777SAE.xlsx";
            FormId = "777SAE";
        }
    }
}