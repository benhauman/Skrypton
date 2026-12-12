using System;

namespace Skrypton.RuntimeSupport.Attributes
{
    /// <summary>
    /// The error of a call statement of a property of a component ("rs.EOF" alone on its line) as its COM object raises it, where that is not 438
    /// (Object doesn't support this property or method - issue #422 T5): ADODB 450, htmlfile 445, Excel 1004, Word 5863; Number 0: the statement
    /// reads the property (Outlook, WinHttp). Description is a format with the name of the property as {0} - empty: the description of VBScript
    /// </summary>
    [AttributeUsage(AttributeTargets.Class)]
    internal sealed class PropertyCallStatementErrorAttribute : Attribute
    {
        internal PropertyCallStatementErrorAttribute(int number, string source = "", string description = "")
        {
            Number = number;
            Source = source ?? throw new ArgumentNullException(nameof(source));
            Description = description ?? throw new ArgumentNullException(nameof(description));
        }

        internal int Number { get; }

        internal string Source { get; }

        internal string Description { get; }
    }
}
