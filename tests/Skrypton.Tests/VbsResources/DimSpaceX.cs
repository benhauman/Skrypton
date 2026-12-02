            _outer.Space = "+";
            _outer.URLEncode = _.VAL(_outer.Space);
            _outer.URLEncode = _.CONCAT(_outer.Space, "x", _outer.Space);
            _outer.URLEncode = _.CONCAT("y", _outer.Space);
            _outer.URLEncode = _.CONCAT(_outer.Space, "z");
            _outer.URLEncode = _.VAL(_.CALLm1argp(this, _outer, "F1", _.ARGS.Ref(_outer.Space, v => { _outer.Space = v; })));
            _outer.URLEncode = _.VAL(_.CALLm1argp(this, _outer, "F2", _.ARGS.Ref(_outer.Space, v2 => { _outer.Space = v2; })));
            _outer.URLEncode = _.VAL(_.CALLm1argp(this, _outer, "F3", _.ARGS.Ref(_outer.Space, v3 => { _outer.Space = v3; })));
            _outer.URLEncode = _.VAL(_.CALLm1argp(this, _outer, "F4", _.ARGS.Ref(_outer.Space, v4 => { _outer.Space = v4; })));
            _outer.URLEncode = _.VAL(_.CALLm1argp(this, _outer, "F5", _.ARGS.Ref(_outer.Space, v5 => { _outer.Space = v5; })));
        public object F1()
        {
            object F1_retVal = null;
            object Space = null;
            return F1_retVal;
        }
        public object F2(ref object Space)
        {
            return _.VAL(Space);
        }
        public object F3(ref object Space)
        {
            return _.VAL(Space);
        }
        public object F4(object Space)
        {
            return _.VAL(Space);
        }
        public object F5(ref object txt)
        {
            return _.CONCAT(txt, _.CALLm0argp(this, _outer.Space, _.ARGS.Val((Int16)77)));
        }
