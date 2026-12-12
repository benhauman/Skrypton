
            _.CALLm1v0(_.STATEMENTCALL(this), _outer, "Func1");
            _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", "Test2");
        public object Func1()
        {
            object Func1_retVal = null;
            int errOn = _.GETERRORTRAPPINGTOKEN();
            _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn);
            _.HANDLEERROR(errOn, () => {
                _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", "Test1");
            });
            _.RELEASEERRORTRAPPINGTOKEN(errOn);
            return Func1_retVal;
        }
