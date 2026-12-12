
            if (_.IF(_.EQ(_.NullableSTR(_env.x), "(")))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", "Open");
            }
            else if (_.IF(_.EQ(_.NullableSTR(_env.x), ")")))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", "Close");
            }
            else if (_.IF(_.EQ(_.NullableSTR(_env.x), ",")))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", "Split");
            }
