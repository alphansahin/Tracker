using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace Tracker;

// Normalize before native single-line edit controls can truncate pasted line breaks.
internal sealed class SingleLineMetadataBox : TextBox
{
    static string OneLine(string? text)=>Regex.Replace(text??"",@"\s+"," ").Trim();
    [AllowNull]
    public override string Text {get=>base.Text;set=>base.Text=OneLine(value);}
    [AllowNull]
    public override string SelectedText {get=>base.SelectedText;set=>base.SelectedText=OneLine(value);}
    protected override void WndProc(ref Message message)
    {
        const int PasteMessage=0x0302;
        if(message.Msg==PasteMessage&&!ReadOnly)
        {
            try
            {
                if(Clipboard.ContainsText())
                {
                    SelectedText=Clipboard.GetText();
                    return;
                }
            }
            catch(ExternalException) { /* Let the normal edit control handle a busy clipboard. */ }
        }
        base.WndProc(ref message);
    }
}
