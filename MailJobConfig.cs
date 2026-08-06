
namespace BekleyenSiparisMailService
{
    internal class MailJobConfig
    {
        public string JobName { get; set; }
        public string ConnectionStringName { get; set; }
        public string ViewName { get; set; }
        public string MailFrom { get; set; }
        public string MailTo { get; set; }
        public string MailBcc { get; set; }
        public string MailSubject { get; set; }
    }
}