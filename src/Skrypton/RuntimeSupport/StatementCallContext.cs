namespace Skrypton.RuntimeSupport
{
    /// <summary>
    /// The context of a CALL of a call statement ("d.Count", "o.M 1", "d("a")" - STATEMENTCALL): the member is called as a method, as VBScript does
    /// (issue #422 T5); Context is the context of the call (the instance that calls, for its private members)
    /// </summary>
    internal sealed class StatementCallContext
    {
        internal StatementCallContext(object? context)
        {
            Context = context;
        }

        internal object? Context { get; }
    }
}
