using System;
using System.Collections;
using Skrypton.RuntimeSupport;
namespace TranslatedProgram
{
    public sealed class Runner : RunnerBaseT<EnvironmentReferences, GlobalReferences>
    {
        private readonly IProvideVBScriptCompatFunctionalityToIndividualRequests _;
        public Runner(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer) : base(compatLayer)
        {
            _ = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));
        }
        protected override GlobalReferences CreateGlobalReferences(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, EnvironmentReferences env) => new GlobalReferences(compatLayer, env);
        protected override void Go(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, EnvironmentReferences env, GlobalReferences globalReferences)
        {
            var _env = env ?? throw new ArgumentNullException(nameof(env));
            var _outer = globalReferences ?? throw new ArgumentNullException(nameof(globalReferences));

            //---------------------------------------------------------------------------------------- main ---
            _.CALLm1v0(_.STATEMENTCALL(this), _outer, "ProcessIn");
        }
    }
    public sealed class GlobalReferences : GlobalReferencesBaseT<EnvironmentReferences>
    {
        private readonly IProvideVBScriptCompatFunctionalityToIndividualRequests _;
        private readonly GlobalReferences _outer;
        private readonly EnvironmentReferences _env;
        public GlobalReferences(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, EnvironmentReferences env) : base(compatLayer, env)
        {
            _ = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));
            _env = env ?? throw new ArgumentNullException(nameof(env));
            _outer = this;
        }
        //--------------------------------------------------------------------------------------- ProcessIn ---
        public void ProcessIn()
        {
            _.CHECKABORT();
            object mailRequest = null;
            object extendCaseSuccess = null;
            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "ProcessRequestMail start.");

            mailRequest = _.OBJ(_.CALLm0argp(this, _env.session, _.ARGS.Val("mailrequest")));

            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", _.CONCAT("mail subject: ", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "subject")));
            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", _.CONCAT("mail To: ", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "To")));

            if (_.IF(_.CALLm1v1(this, _outer, "IsAutoReplyMail", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "Subject"))))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "Out of Office AutoReply");
                return;
            }

            extendCaseSuccess = _.VAL(_.CALLm1v1(this, _outer, "TryExtendCase", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "Subject")));
            if (_.IF(_.OPN("EQ", extendCaseSuccess, false, "extendCaseSuccess", null, null, null)))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "Extend case failed. Start new process");
                if (_.IF(_.CALLm1v1(this, _outer, "IsFMMail", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "To"))))
                {
                    _.CALLm1v1(_.STATEMENTCALL(this), _outer, "StartNewFMWorkflow", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "Subject"));
                }
                else if (_.IF(_.CALLm1v1(this, _outer, "IsHRMail", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "To"))))
                {
                    _.CALLm1v1(_.STATEMENTCALL(this), _outer, "StartNewHRWorkflow", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "Subject"));
                }
                else
                {
                    _.CALLm1v1(_.STATEMENTCALL(this), _outer, "StartNewWorkflow", _.CALLm1v0(this, _.NnO(mailRequest, "mailRequest"), "Subject"));
                }
            }

            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "ProcessRequestMail end.");
        }
        //--------------------------------------------------------------------------------------- IsAutoReplyMail ---
        public object IsAutoReplyMail(ref object mailSubject)
        {
            _.CHECKABORT();
            object IsAutoReplyMail_retVal = null;
            object autoReplyList = null;
            object item = null;
            object retVal = null;
            retVal = false;
            autoReplyList = _.VAL(_.ARRAY("Out of Office:", "Abwesend:"));

            var enumerationContent = _.ENUMERABLE(autoReplyList).GetEnumerator();
            while (true)
            {
                _.CHECKABORT();
                if (!enumerationContent.MoveNext())
                {
                    item = null;
                    break;
                }
                item = enumerationContent.Current;
                if (_.IF(_.GT(_.NullableNUM(_.INSTR((Int16)1, mailSubject, item, (Int16)1)), (Int16)0)))
                {
                    retVal = true;
                }
            }
            IsAutoReplyMail_retVal = _.VAL(retVal);
            return IsAutoReplyMail_retVal;
        }
        //--------------------------------------------------------------------------------------- TryExtendCase ---
        public object TryExtendCase(ref object mailSubject)
        {
            _.CHECKABORT();
            object TryExtendCase_retVal = null;
            object refNumber = null;
            object caseToExtend = null;
            object reportText = null;
            object retVal = null;
            retVal = false;

            object mailSubject_vref = mailSubject;
            try
            {
                refNumber = _.VAL(_.CALLm1argp(this, _outer, "ExtractRefNumber", _.ARGS.Ref(mailSubject_vref, v => { mailSubject_vref = v; })));
            }
            finally { mailSubject = mailSubject_vref; }
            if (_.IF(_.GT(_.NullableNUM(_.LEN(refNumber)), (Int16)0)))
            {
                _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "RefNumber > 0");
                caseToExtend = _.OBJ(_.CALLm1argp(this, _.NnO(_env.session, null), "GetCaseByReferenceNumber", _.ARGS.Ref(refNumber, v2 => { refNumber = v2; })));
                if (_.IF(_.CALLm1argp(this, _.NnO(_env.session, null), "CanExtendWorkflowCase", _.ARGS.Ref(caseToExtend, v3 => { caseToExtend = v3; }))))
                {
                    _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "CanExtend");
                    reportText = _.VAL(_.CALLm1argp(this, _.NnO(_env.session, null), "DoExtendWorkflowCase", _.ARGS.Ref(caseToExtend, v4 => { caseToExtend = v4; })));
                    _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v5 => { reportText = v5; }));
                    retVal = true;
                }
            }
            TryExtendCase_retVal = _.VAL(retVal);
            return TryExtendCase_retVal;
        }
        //--------------------------------------------------------------------------------------- StartNewWorkflow ---
        public void StartNewWorkflow(ref object mailSubject)
        {
            _.CHECKABORT();
            object imKeywords = null;
            object rfKeywords = null;
            object cmKeywords = null;
            object fmKeywords = null;
            object hrKeywords = null;
            object reportText = null;
            rfKeywords = _.VAL(_.ARRAY("[ServiceRequest]", "Anfrage", "request", "Frage", "question"));
            imKeywords = _.VAL(_.ARRAY("[Incident]", "Incident", "Störung", "Hilfe", "help"));
            cmKeywords = _.VAL(_.ARRAY("[RFC]", "Änderung", "Change"));
            fmKeywords = _.VAL(_.ARRAY("[Facility]", "Haustechnik", "FM"));
            hrKeywords = _.VAL(_.ARRAY("[HR]", "Personal"));

            bool ifResult;
            object mailSubject_vref2 = mailSubject;
            try
            {
                ifResult = _.IF(_.EQ(_.CALLm1argp(this, _outer, "IsWFEmail", _.ARGS.Ref(mailSubject_vref2, v8 => { mailSubject_vref2 = v8; }).Ref(rfKeywords, v9 => { rfKeywords = v9; })), true));
            }
            finally { mailSubject = mailSubject_vref2; }
            if (ifResult)
            {
                reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "RequestFulfillment"));
                _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v10 => { reportText = v10; }));
                return;
            }
            bool ifResult2;
            object mailSubject_vref3 = mailSubject;
            try
            {
                ifResult2 = _.IF(_.EQ(_.CALLm1argp(this, _outer, "IsWFEmail", _.ARGS.Ref(mailSubject_vref3, v13 => { mailSubject_vref3 = v13; }).Ref(imKeywords, v14 => { imKeywords = v14; })), true));
            }
            finally { mailSubject = mailSubject_vref3; }
            if (ifResult2)
            {
                reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "IncidentManagement"));
                _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v15 => { reportText = v15; }));
                return;
            }
            bool ifResult3;
            object mailSubject_vref4 = mailSubject;
            try
            {
                ifResult3 = _.IF(_.EQ(_.CALLm1argp(this, _outer, "IsWFEmail", _.ARGS.Ref(mailSubject_vref4, v18 => { mailSubject_vref4 = v18; }).Ref(cmKeywords, v19 => { cmKeywords = v19; })), true));
            }
            finally { mailSubject = mailSubject_vref4; }
            if (ifResult3)
            {
                reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "ChangeManagement"));
                _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v20 => { reportText = v20; }));
                return;
            }
            bool ifResult4;
            object mailSubject_vref5 = mailSubject;
            try
            {
                ifResult4 = _.IF(_.EQ(_.CALLm1argp(this, _outer, "IsWFEmail", _.ARGS.Ref(mailSubject_vref5, v23 => { mailSubject_vref5 = v23; }).Ref(fmKeywords, v24 => { fmKeywords = v24; })), true));
            }
            finally { mailSubject = mailSubject_vref5; }
            if (ifResult4)
            {
                reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "FacilityIncidentManagement"));
                _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v25 => { reportText = v25; }));
                return;
            }
            bool ifResult5;
            object mailSubject_vref6 = mailSubject;
            try
            {
                ifResult5 = _.IF(_.EQ(_.CALLm1argp(this, _outer, "IsWFEmail", _.ARGS.Ref(mailSubject_vref6, v28 => { mailSubject_vref6 = v28; }).Ref(hrKeywords, v29 => { hrKeywords = v29; })), true));
            }
            finally { mailSubject = mailSubject_vref6; }
            if (ifResult5)
            {
                reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "HRRequestManagement"));
                _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v30 => { reportText = v30; }));
                return;
            }
            reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "Request"));
            _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v31 => { reportText = v31; }));
        }
        //--------------------------------------------------------------------------------------- StartNewFMWorkflow ---
        public void StartNewFMWorkflow(ref object mailSubject)
        {
            _.CHECKABORT();
            object reportText = null;

            reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "FacilityIncidentManagement"));
            _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v32 => { reportText = v32; }));
        }
        //--------------------------------------------------------------------------------------- StartNewHRWorkflow ---
        public void StartNewHRWorkflow(ref object mailSubject)
        {
            _.CHECKABORT();
            object reportText = null;

            reportText = _.VAL(_.CALLm1v1(this, _.NnO(_env.session, null), "NewWorkflowFromMail", "HRRequestManagement"));
            _.CALLm1argp(_.STATEMENTCALL(this), _outer, "LogText", _.ARGS.Ref(reportText, v33 => { reportText = v33; }));
        }
        //--------------------------------------------------------------------------------------- LogText ---
        public void LogText(ref object sText)
        {
            _.CHECKABORT();
            //Uncomment to enable logging
            _.SETm0a1(this, _.NnO(_env.session, null), "processtext", _.CONCAT(_.CALLm0argp(this, _env.session, _.ARGS.Val("processtext")), sText, VBScriptConstants.vbNewLine));
        }
        //---------------------------------------------------------------------------------------- ExtractRefNumber ---
        public object ExtractRefNumber(ref object mailSubject)
        {
            _.CHECKABORT();
            object ExtractRefNumber_retVal = null;
            object refNum = null;
            object startPos = null;
            object endPos = null;
            refNum = "";

            startPos = _.VAL(_.INSTR((Int16)1, mailSubject, "[#", (Int16)1));
            if (_.IF(_.OPN("GT", startPos, (Int16)0, "startPos", null, "NUM", null)))
            {
                startPos = _.OPN("ADD", startPos, (Int16)2, "startPos", null, null, null); // skip "[#"
                endPos = _.VAL(_.INSTR(startPos, mailSubject, "]", (Int16)1));
                if (_.IF(_.OPN("GT", endPos, (Int16)0, "endPos", null, "NUM", null)))
                {
                    refNum = _.VAL(_.MID(mailSubject, startPos, _.OPN("SUBT", endPos, startPos, "endPos", "startPos", null, null)));
                }
            }
            ExtractRefNumber_retVal = _.VAL(refNum);
            return ExtractRefNumber_retVal;
        }
        //--------------------------------------------------------------------------------------- IsFMMail ---
        public object IsFMMail(ref object mailTo)
        {
            _.CHECKABORT();
            object IsFMMail_retVal = null;
            object retVal = null;
            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "IsFMMail called");
            retVal = false;
            if (_.IF(_.OPN("EQ", mailTo, "haustechnik@helplinedemo.de", "mailTo", null, "STR", null)))
            {
                retVal = true;
            }

            IsFMMail_retVal = _.VAL(retVal);
            return IsFMMail_retVal;
        }
        //--------------------------------------------------------------------------------------- IsFMMail ---
        public object IsHRMail(ref object mailTo)
        {
            _.CHECKABORT();
            object IsHRMail_retVal = null;
            object retVal = null;
            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "IsHRMail called");
            retVal = false;
            if (_.IF(_.OPN("EQ", mailTo, "personal@helplinedemo.de", "mailTo", null, "STR", null)))
            {
                retVal = true;
            }

            IsHRMail_retVal = _.VAL(retVal);
            return IsHRMail_retVal;
        }
        //---------------------------------------------------------------------------------------- IsWorkflowEmail ---
        public object IsWFEmail(ref object mailSubject, ref object keywordList)
        {
            _.CHECKABORT();
            object IsWFEmail_retVal = null;
            object item = null;
            object retVal = null;
            _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", "IsWFEmail called");
            retVal = false;

            var enumerationContent2 = _.ENUMERABLE(keywordList).GetEnumerator();
            while (true)
            {
                _.CHECKABORT();
                if (!enumerationContent2.MoveNext())
                {
                    item = null;
                    break;
                }
                item = enumerationContent2.Current;
                if (_.IF(_.GT(_.NullableNUM(_.INSTR((Int16)1, mailSubject, item, (Int16)1)), (Int16)0)))
                {
                    _.CALLm1v1(_.STATEMENTCALL(this), _outer, "LogText", _.CONCAT("IsWFEmail - ", item));
                    retVal = true;
                    break;
                }
            }
            IsWFEmail_retVal = _.VAL(retVal);
            return IsWFEmail_retVal;
        }
    }
    public sealed class EnvironmentReferences : EnvironmentReferencesBase
    {
        public object session { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
    }
}
