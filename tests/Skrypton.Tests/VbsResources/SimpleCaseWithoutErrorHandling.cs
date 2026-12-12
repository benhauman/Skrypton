
            var enumerationContent = _.ENUMERABLE(_env.values).GetEnumerator();
            while (true)
            {
                if (!enumerationContent.MoveNext())
                {
                    _env.value = null;
                    break;
                }
                _env.value = enumerationContent.Current;
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.WScript, null), "Echo", _.ARGS.Ref(_env.value, v => { _env.value = v; }));
            }
