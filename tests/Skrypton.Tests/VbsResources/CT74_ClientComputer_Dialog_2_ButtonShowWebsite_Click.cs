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
        public void ButtonShowWebsite_Click()
        {
            _.CHECKABORT();
            using var procedureFrame = _env.EnterProcedure();
            object sServer = null;
            object sConn = null;
            object oConn = null;
            object sDatabaseName = null;
            object sUser = null;
            object sPassword = null;
            using var _scope = CreateProcedureScope(Local(nameof(sServer), () => sServer, __value => sServer = __value), Local(nameof(sConn), () => sConn, __value => sConn = __value), Local(nameof(oConn), () => oConn, __value => oConn = __value), Local(nameof(sDatabaseName), () => sDatabaseName, __value => sDatabaseName = __value), Local(nameof(sUser), () => sUser, __value => sUser = __value), Local(nameof(sPassword), () => sPassword, __value => sPassword = __value));
            const Int16 adCmdStoredProc = (Int16)4;
            const Int16 adInteger = (Int16)3;
            const Int16 adVarWChar = (Int16)202;
            const Int16 adParamInput = (Int16)1;
            const Int16 adParamOutput = (Int16)2;
            const Int16 adParamReturnValue = (Int16)4;
            object parmname = null;
            object parmval = null;
            object FirstCharName = null;
            object xvIdentifier = null;
            object rewritten_group = null;
            object adoSQLCmdParam = null; /* Undeclared in source */
            object adoSQLCmdParam2 = null; /* Undeclared in source */

            //If hlObj.HasContent("PersonBilling.CostCenter_CA",0,0) = 0 Then
            //	model.MsgBox "Bitte zuerst eine Kostenstelle erfassen!"
            //	model.CurrentCommand.abort"OnSave"
            //End if

            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.hlObj, null), "IsNew")), (Int16)1)))
            {

                sDatabaseName = "HLData";
                sServer = "MSSQLB";
                sUser = "helplinedata";
                sPassword = "helplinedata";
                sConn = _.CONCAT("provider=sqloledb;data source=", sServer, ";initial catalog=", sDatabaseName);
                oConn = _.CREATEOBJECT("ADODB.Connection");
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(oConn, "oConn"), "Open", _.ARGS.Ref(sConn, v => { sConn = v; }).Ref(sUser, v2 => { sUser = v2; }).Ref(sPassword, v3 => { sPassword = v3; }));

                FirstCharName = _.VAL(_.LEFT(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonGeneral.Name", (Int16)0, (Int16)0, (Int16)0, (Int16)0), (Int16)1));

                //SB Code ermitteln
                parmname = "runScript";
                adoSQLCmdParam = _.CREATEOBJECT("ADODB.Command");
                var with = _.OBJ(adoSQLCmdParam);
                _.SETm1a0(this, _.NnO(with, "with"), "ActiveConnection", _.OBJ(oConn));
                _.SETm1a0(this, _.NnO(with, "with"), "CommandText", "CreateNewSBCode");
                _.SETm1a0(this, _.NnO(with, "with"), "CommandType", _.VAL(adCmdStoredProc));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with, "with"), "Parameters", "Append", _.CALLm1v3(this, _.NnO(with, "with"), "CreateParameter", "RETURN_VALUE", adInteger, adParamReturnValue));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with, "with"), "Parameters", "Append", _.CALLm1argp(this, _.NnO(with, "with"), "CreateParameter", _.ARGS.Val("@FirstCharName").Val(adVarWChar).Val(adParamInput).Val((Int16)1).Ref(FirstCharName, v4 => { FirstCharName = v4; })));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with, "with"), "Parameters", "Append", _.CALLm1v4(this, _.NnO(with, "with"), "CreateParameter", "@NewSBCode", adVarWChar, adParamOutput, (Int16)10));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(with, "with"), "Execute");
                parmval = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(with, "with"), "Parameters", (Int16)2), null), "Value"));

                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("PersonInformation.SBCode").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(parmval, v5 => { parmval = v5; }));

                rewritten_group = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonGeneral.Group", (Int16)0, (Int16)0, (Int16)0, (Int16)0));

                if (_.IF(_.OR(_.OPN("EQ", rewritten_group, "GroupMainova", "group", null, "STR", null), _.OPN("EQ", rewritten_group, "GroupHolding", "group", null, "STR", null))))
                {
                    xvIdentifier = "X";
                }
                else
                {
                    xvIdentifier = "V";
                }

                //X/V Personalnummer ermitteln
                adoSQLCmdParam2 = _.CREATEOBJECT("ADODB.Command");
                var with2 = _.OBJ(adoSQLCmdParam2);
                _.SETm1a0(this, _.NnO(with2, "with2"), "ActiveConnection", _.OBJ(oConn));
                _.SETm1a0(this, _.NnO(with2, "with2"), "CommandText", "CreateNewPersonalID");
                _.SETm1a0(this, _.NnO(with2, "with2"), "CommandType", _.VAL(adCmdStoredProc));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with2, "with2"), "Parameters", "Append", _.CALLm1v3(this, _.NnO(with2, "with2"), "CreateParameter", "RETURN_VALUE", adInteger, adParamReturnValue));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with2, "with2"), "Parameters", "Append", _.CALLm1argp(this, _.NnO(with2, "with2"), "CreateParameter", _.ARGS.Val("@TypeCode").Val(adVarWChar).Val(adParamInput).Val((Int16)1).Ref(xvIdentifier, v6 => { xvIdentifier = v6; })));
                _.CALLm2v1(_.STATEMENTCALL(this), _.NnO(with2, "with2"), "Parameters", "Append", _.CALLm1v4(this, _.NnO(with2, "with2"), "CreateParameter", "@NewPersonalID", adVarWChar, adParamOutput, (Int16)10));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(with2, "with2"), "Execute");
                parmval = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(with2, "with2"), "Parameters", (Int16)2), null), "Value"));

                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("PersonGeneral.PersonalID").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(parmval, v7 => { parmval = v7; }));

                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(oConn, "oConn"), "Close");
                oConn = VBScriptConstants.Nothing;

            }
        }
    }
    public sealed class EnvironmentReferences : EnvironmentReferencesBase
    {
        public object ButtonShowWebsite_Click { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object hlObj { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object model { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
    }
}
