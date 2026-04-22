using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EDIuploadFile
{
    class Recipient
    {

        public int IdR { get; set; }
        public int Client { get; set; }
        public int User { get; set; }
        public string Id { get; set; }
        public string Contact { get; set; }
        public string Company { get; set; }
        public string Country { get; set; }
        public string State { get; set; }

        public string City { get; set; }

        public string Postal { get; set; }

        public string Address1 { get; set; }

        public string Address2 { get; set; }

        public string Address3 { get; set; }

        public string Tel { get; set; }

        public string Extension { get; set; }

        public string Fax { get; set; }

        public string Email { get; set; }

        public string Location { get; set; }

        public int Residential { get; set; }// in SQL is bit, in C# is bool

        public string TaxID { get; set; }

        public int BrokerID { get; set; }


        public string Email1 { get; set; }

        public string Email2 { get; set; }

        public int PreferredCarrier { get; set; }

        public string PreferredService { get; set; }
        decimal _markup = 0.0M;
        public decimal MarkupValue
        {
            get { return _markup; }
            set
            {
                bool success = false;
                decimal markup = 0;
                success = Decimal.TryParse(value.ToString(), out markup);
                _markup = success ? markup : 0;
            }
        }

        public string MarkupType { get; set; }
        public int BillingMethod3Party { get; set; }

        public string RecipientType { get; set; }

    }
}
