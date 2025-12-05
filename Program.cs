using System.Text;
namespace PExcel
{
    internal class Program
    {
        static void Main(string[] args)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            Book1.ReadAllRows();
            Book1.ReadAllRowsWithLoop();
            Book1.Read4LINQ();
        }
    }
}
