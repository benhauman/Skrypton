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
        public void IncReqOnLoad()
        {
            _.CHECKABORT();
            object rewritten_ReadOnly = null;
            object NoPerson = null;
            object NoAsset = null;
            object Anfrageart = null;
            object Valid = null; /* Undeclared in source */
            object VIP = null; /* Undeclared in source */
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            object varString = null; /* Undeclared in source */
            object varAType = null; /* Undeclared in source */
            rewritten_ReadOnly = true;
            NoPerson = true;
            NoAsset = true;

            //Zunächst überprüfen ob der Vorgang schreibgeschützt ist
            //First of all check whether the Case is write protected
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "IsReadOnly", "CaseGeneral.Subject", (Int16)0)), (Int16)0)))
            {
                rewritten_ReadOnly = false;
            }

            //Prüft ob ein Anfrager Objekt vorhanden ist und ob dieses auch angezeigt wird
            //Check wether the Caller object exist
            if (_.IF(_.AND(_.EQ(_.ISOBJECT(_env.hlCaller), true), _.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditSurname, null), "Text")), ""))))
            {
                NoPerson = false;
            }

            //VIP-Status des Anfragers abfragen und im Vorgang setzen
            Valid = _.VAL(_.CALLm1v3(this, _.NnO(_env.hlCaller, null), "HasContent", "PersonGeneral.VIPLevel", (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", Valid, (Int16)1, "Valid", null, "NUM", null)))
            {
                VIP = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonGeneral.VIPLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                //If VIP = VIPLevelNone Then hlObj.SetValue "IncidentAttribute.VIPStatus",0,0,0,"VIPStatusNone"
                if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelVIP")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)1);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)142, (Int16)139, (Int16)254)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelITAdminDitzingen")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)2);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelITAdminTG")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)3);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelSAPKeyUserTUS")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)4);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelNon")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)0);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", "");
                }
            }

            //Prüft ob ein Produkt Objekt vorhanden ist und ob dieses auch angezeigt wird
            //Check wether the Product object exist
            if (_.IF(_.AND(_.EQ(_.ISOBJECT(_env.hlProduct), true), _.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text")), ""))))
            {
                NoAsset = false;
            }

            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v => { lcid = v; })));

            //Status der Anfragersuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check requester search status to set the caption of the button
            if (_.IF(_.OPN("EQ", NoPerson, false, "NoPerson", null, null, null)))
            {
                if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchCaller, null), "GetSearchState")), (Int16)3)))
                {
                    _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Reset");
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Betroffener");
                }
            }

            //Status der Inventarsuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check Asset search status to set the caption of the button
            if (_.IF(_.OPN("EQ", NoAsset, false, "NoAsset", null, null, null)))
            {
                if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchAsset, null), "GetSearchState")), (Int16)3)))
                {
                    _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Reset");
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Inventar");
                }
            }

            if (_.IF(_.OPN("EQ", NoAsset, false, "NoAsset", null, null, null)))
            {
                //Setzen des Inventars
                //Setting the asset
                varString = "";
                varAType = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlProduct, null), "GetType", _.ARGS.ForceBrackets()));
                if (_.IF(_.OR(_.OR(_.OR(_.OPN("EQ", varAType, "DesktopComputer", "varAType", null, "STR", null), _.OPN("EQ", varAType, "ServerComputer", "varAType", null, "STR", null)), _.OPN("EQ", varAType, "NotebookComputer", "varAType", null, "STR", null)), _.OPN("EQ", varAType, "Printer", "varAType", null, "STR", null))))
                {
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text")), "")))
                    {
                        varString = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text"));
                    }
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text")), "")))
                    {
                        varString = _.CONCAT(varString, " ", _.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text"));
                    }
                }
                else
                {
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text")), "")))
                    {
                        varString = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text"));
                    }
                    else
                    {
                        _.SETm1a0(this, _.NnO(_env.EditAssetModel, null), "Text", " ");
                    }
                }
                _.SETm1a0(this, _.NnO(_env.EditAssetModel, null), "Text", _.VAL(varString));
            }

            //Abhängig von der Anfrageart werden Teile des Dialogs aktiviert oder deaktiviert
            Anfrageart = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0));

            if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeIncident", "Anfrageart", null, "STR", null)))
            {
                _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", true);
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", false);
            }

            if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeContact", "Anfrageart", null, "STR", null)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);

            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboProductionalRelevanz, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", true);
            }

            //Zugriff auf Übersichts-Buttons regeln
            if (_.IF(_.OPN("EQ", rewritten_ReadOnly, false, "ReadOnly", null, null, null)))
            {
                _.SETm1a0(this, _.NnO(_env.ButtonShowOverView, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ButtonEmailPreview, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Disabled", false);
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.ButtonShowOverView, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ButtonEmailPreview, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Disabled", true);
            }

            //Einfärben der GrupBox CaseAttributes je nach Priorität
            object targetCaseExpr = _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseClassificationAttribute.Priority", (Int16)0, (Int16)0, (Int16)0, (Int16)0);
            if (_.IF(_.EQ(_.NullableSTR(targetCaseExpr), "Priority1")))
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)107, (Int16)105, (Int16)248)));
            }
            else if (_.IF(_.EQ(_.NullableSTR(targetCaseExpr), "Priority2")))
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)119, (Int16)170, (Int16)251)));
            }
            else if (_.IF(_.EQ(_.NullableSTR(targetCaseExpr), "Priority3")))
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)132, (Int16)235, (Int16)255)));
            }
            else if (_.IF(_.EQ(_.NullableSTR(targetCaseExpr), "Priority4")))
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)128, (Int16)213, (Int16)177)));
            }
            else if (_.IF(_.EQ(_.NullableSTR(targetCaseExpr), "Priority5")))
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)123, (Int16)190, (Int16)99)));
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "BackColor", _.VAL(_.RGB((Int16)248, (Int16)245, (Int16)240)));
            }

            //Bei Status ToProof wird die Email-Tab angewählt
            if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0)), "IncidentStatusToProof")))
            {
                _.SETm1a0(this, _.NnO(_env.TabPageEmail, null), "UiActive", true);
            }
            else
            {
            }

        }
        public void OnSUIDAdded()
        {
            _.CHECKABORT();
            object rewritten_ReadOnly = null;
            object NoPerson = null;
            object NoAsset = null;
            object GetLastSUIdx = null;
            object suindices = null;
            object agent = null;
            object Person = null;
            object helper = null;
            object responsibilty = null;
            object Anfrageart = null;
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            object responsibility = null; /* Undeclared in source */
            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v2 => { lcid = v2; })));

            rewritten_ReadOnly = true;
            NoPerson = true;
            NoAsset = true;

            //Zunächst überprüfen ob der Vorgang schreibgeschützt ist
            //First of all check whether the Case is write protected
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "IsReadOnly", "CaseGeneral.Subject", (Int16)0)), (Int16)0)))
            {
                rewritten_ReadOnly = false;
            }

            //Status auf "In Bearbeitung" setzen
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, "IncidentStatusInProgress");

            //Wenn Vorgang erweitert wird, wird die Zuständigkeit des Agenten ermittelt und gestezt.
            GetLastSUIdx = (Int16)0;
            suindices = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetSvcUnitIndices", _.ARGS.ForceBrackets()));
            GetLastSUIdx = _.UBOUND(suindices);
            if (_.IF(_.OPN("GT", GetLastSUIdx, (Int16)0, "GetLastSUIdx", null, "NUM", null)))
            {
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "SUINFO.EDITOR", (Int16)0, (Int16)0, _.OPN("ADD", GetLastSUIdx, (Int16)1, "GetLastSUIdx", null, null, null), (Int16)1));
                helper = _.CREATEOBJECT("helpline.hlcontrols.HLHelperPFA");
                Person = _.OBJ(_.CALLm1v2(this, _.NnO(helper, "helper"), "GetPersonForAgent", _.CALLm1v0(this, _.NnO(_env.model, null), "GetClientContext"), _.CLNG(agent)));
                if (_.IF(_.EQ(_.ISOBJECT(Person), true)))
                {
                    responsibility = _.VAL(_.CALLm1v5(this, _.NnO(Person, "Person"), "GetValue", "PersonGeneralTrumpf.Responsibility", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                    if (_.IF(_.OPN("EQ", responsibility, "ResponsibilityBSZDitzingen", "responsibility", null, "STR", null)))
                    {
                        _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.Responsibility", (Int16)0, (Int16)0, (Int16)0, "ResponsibilityBSZDitzingen");
                    }
                    else
                    {
                        _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.Responsibility", (Int16)0, (Int16)0, (Int16)0, "ResponsibilityLocalIT");
                    }
                }
            }

            //Zugriff auf Übersichts-Buttons regeln
            if (_.IF(_.OPN("EQ", rewritten_ReadOnly, false, "ReadOnly", null, null, null)))
            {
                _.SETm1a0(this, _.NnO(_env.ButtonShowOverView, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ButtonEmailPreview, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Disabled", false);
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.ButtonShowOverView, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ButtonEmailPreview, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Disabled", true);
            }
            //Abhängig von der Anfrageart werden Teile des Dialogs aktiviert oder deaktiviert
            Anfrageart = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeContact", "Anfrageart", null, "STR", null)))
            {
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", true);
            }

            //Bei 2nd Level Dialog setzen der Benachrichtigung auf Email
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.DefaultNotification", (Int16)0, (Int16)0, (Int16)0, "DefaultNotificationEmail");

        }
        public void SearchAsset_AfterExecute()
        {
            _.CHECKABORT();
            //Status der Inventarsuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check Asset search status to set the caption of the button
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchAsset, null), "GetSearchState")), (Int16)3)))
            {
                _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Reset");
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Inventar");
            }

        }
        public void SearchAsset_AfterReset()
        {
            _.CHECKABORT();
            object objO = null; /* Undeclared in source */
            object objT = null; /* Undeclared in source */
            objO = _.OBJ(_.CALLm1v2(this, _.NnO(_env.SearchAsset, null), "GetObject", "product", false));
            objT = _.OBJ(_.CALLm1v2(this, _.NnO(_env.SearchAsset, null), "GetObject", "product", true));

            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "AssetGeneral.AssetName", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "AssetGeneral.Hostname", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "TrumpfAssetGeneral.CINumber", (Int16)0, (Int16)0, (Int16)0, "");

            //Prüft ob Anfrager Objekt nicht vorhanden ist
            //Check wether the Caller object exist
            if (_.IF(_.OR(_.EQ(_.ISOBJECT(_env.hlCaller), false), _.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.hlCaller, null), "objID")), (Int16)0))))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.CostCenter", (Int16)0, (Int16)0, (Int16)0, "");
            }

            //Status der Inventarsuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check Asset search status to set the caption of the button
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchAsset, null), "GetSearchState")), (Int16)3)))
            {
                _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Reset");
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.SearchAsset, null), "Caption", "Inventar");
            }

        }
        public void SearchAsset_Click()
        {
            _.CHECKABORT();
            object rewritten_ReadOnly = null;
            object NoProduct = null;
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            object varString = null; /* Undeclared in source */
            object varAType = null; /* Undeclared in source */
            rewritten_ReadOnly = true;
            NoProduct = true;

            //Wenn kein Inventar gefunden wurde, abbrechen
            //Cancel If no Asset was found
            if (_.IF(_.EQ(_.NullableSTR(_.CALLm1argp(this, _.NnO(_env.hlProduct, null), "GetType", _.ARGS.ForceBrackets())), "TEMPOBJECT")))
            {
                return;
            }

            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v3 => { lcid = v3; })));

            //Zunächst überprüfen ob der Vorgang schreibgeschützt ist
            //First of all check whether the Case is write protected
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "IsReadOnly", "CaseGeneral.Subject", (Int16)0)), (Int16)0)))
            {
                rewritten_ReadOnly = false;
            }

            //Prüft ob ein Anfrager Objekt vorhanden ist und ob dieses auch angezeigt wird
            //Check wether the Caller object exist
            if (_.IF(_.AND(_.EQ(_.ISOBJECT(_env.hlProduct), true), _.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text")), ""))))
            {
                NoProduct = false;
            }

            if (_.IF(_.OPN("EQ", rewritten_ReadOnly, false, "ReadOnly", null, null, null)))
            {
                //Setzen des Inventars
                //Setting the asset
                varString = "";
                varAType = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlProduct, null), "GetType", _.ARGS.ForceBrackets()));
                if (_.IF(_.OR(_.OR(_.OR(_.OPN("EQ", varAType, "DesktopComputer", "varAType", null, "STR", null), _.OPN("EQ", varAType, "ServerComputer", "varAType", null, "STR", null)), _.OPN("EQ", varAType, "NotebookComputer", "varAType", null, "STR", null)), _.OPN("EQ", varAType, "Printer", "varAType", null, "STR", null))))
                {
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text")), "")))
                    {
                        varString = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text"));
                    }
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text")), "")))
                    {
                        varString = _.CONCAT(varString, " ", _.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text"));
                    }
                }
                else
                {
                    if (_.IF(_.NOTEQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text")), "")))
                    {
                        varString = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditAssetModel, null), "Text"));
                    }
                    else
                    {
                        _.SETm1a0(this, _.NnO(_env.EditAssetModel, null), "Text", " ");
                    }
                }
                _.SETm1a0(this, _.NnO(_env.EditAssetModel, null), "Text", _.VAL(varString));
            }

        }
        public void SearchCaller_AfterExecute()
        {
            _.CHECKABORT();
            object tempmail = null;
            object strIncStatus = null;
            object CaseCallers = null;
            object Valid = null; /* Undeclared in source */
            object VIP = null; /* Undeclared in source */
            object sendmail = null; /* Undeclared in source */
            object strSubject = null; /* Undeclared in source */
            object strEmail = null; /* Undeclared in source */
            object CallerCount = null; /* Undeclared in source */
            object Caller = null; /* Undeclared in source */
            object CallerType = null; /* Undeclared in source */
            object mailadr = null; /* Undeclared in source */
            //Status der Anfragersuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check requester search status to set the caption of the button
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchCaller, null), "GetSearchState")), (Int16)3)))
            {
                _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Reset");
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Search");
            }

            //VIP-Status des Anfragers abfragen und Imp Vorgang setzen
            Valid = _.VAL(_.CALLm1v3(this, _.NnO(_env.hlCaller, null), "HasContent", "PersonGeneral.VIPLevel", (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", Valid, (Int16)1, "Valid", null, "NUM", null)))
            {
                VIP = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonGeneral.VIPLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                //If VIP = VIPLevelNone Then hlObj.SetValue "IncidentAttribute.VIPStatus",0,0,0,"VIPStatusNone"
                if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelVIP")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)1);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)142, (Int16)139, (Int16)254)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelITAdminDitzingen")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)2);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelITAdminTG")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)3);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelSAPKeyUserTUS")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)4);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)205, (Int16)250, (Int16)255)));
                }
                else if (_.IF(_.EQ(_.NullableSTR(VIP), "VIPLevelNon")))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", false);
                    _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)0);
                    _.SETm1a0(this, _.NnO(_env.ComboVIPStatus, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", "");
                }
            }

            sendmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            tempmail = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditEmailAddress, null), "text"));
            //Rote Titel-Beschriftung des Lösungstextfeldes bei Inc.-Status Gelöst/Geschlosssen.
            //Redcoloured title of the solutiontext-frame if Inc.-status Solved or Closed.
            strIncStatus = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strEmail = "";
            CallerCount = (Int16)0;
            CallerCount = _.VAL(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "GetItemCount", (Int16)0, (Int16)130));

            if (_.IF(_.OPN("GT", CallerCount, (Int16)0, "CallerCount", null, "NUM", null)))
            {
                CaseCallers = VBScriptConstants.Nothing;
                CaseCallers = _.VAL(_.CALLm1v4(this, _.NnO(_env.hlObj, null), "GetItems", (Int16)0, _.SUBT((Int16)1), _.SUBT((Int16)1), (Int16)130));
                var enumerationContent = _.ENUMERABLE(CaseCallers).GetEnumerator();
                while (true)
                {
                    _.CHECKABORT();
                    if (!enumerationContent.MoveNext())
                    {
                        Caller = null;
                        break;
                    }
                    Caller = enumerationContent.Current;
                    CallerType = _.VAL(_.CALLm1v0(this, _.NnO(Caller, "Caller"), "GetType"));
                    if (_.IF(_.OPN("EQ", CallerType, "Employee", "CallerType", null, "STR", null)))
                    {
                        mailadr = "";
                        mailadr = _.VAL(_.CALLm1v5(this, _.NnO(Caller, "Caller"), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                        if (_.IF(_.OPN("NOTEQ", mailadr, "", "mailadr", null, "STR", null)))
                        {
                            strEmail = _.ADD(_.OPN("ADD", strEmail, mailadr, "strEmail", "mailadr", null, null), ";");
                        }
                    }
                }

            }
            else
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }

            if (_.IF(_.GT(_.NullableNUM(_.INSTR(strEmail, tempmail)), (Int16)0)))
            {
            }
            else
            {
                strEmail = _.OPN("ADD", _.OPN("ADD", tempmail, ";", "tempmail", null, null, null), strEmail, null, "strEmail", null, null);
            }

            if (_.IF(_.OPN("EQ", strEmail, "", "strEmail", null, "STR", null)))
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("EQ", strEmail, "-", "strEmail", null, "STR", null)))
            {
                strEmail = "";
            }
            if (_.IF(_.OPN("EQ", sendmail, "EmailCallerYes", "sendmail", null, "STR", null)))
            {
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v4 => { strEmail = v4; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v5 => { strSubject = v5; }));
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
            }
            else
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSearchName", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSearchResult", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.RAWTEXT", (Int16)0, (Int16)0, (Int16)0, "");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", false);
            }

        }
        public void SearchCaller_AfterReset()
        {
            _.CHECKABORT();
            object objO = null; /* Undeclared in source */
            object objT = null; /* Undeclared in source */
            objO = _.OBJ(_.CALLm1v2(this, _.NnO(_env.SearchCaller, null), "GetObject", "caller", false));
            objT = _.OBJ(_.CALLm1v2(this, _.NnO(_env.SearchCaller, null), "GetObject", "caller", true));

            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "PersonGeneral.PersonSurname", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "PersonGeneral.PersonGivenName", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "PersonInformation.PersonOrganisation", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(objT, "objT"), "SetValue", "PersonInformation.PhoneNumber", (Int16)0, (Int16)0, (Int16)0, "");
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.CostCenter", (Int16)0, (Int16)0, (Int16)0, "");

            //Status der Anfragersuche prüfen, um die Bezeichnung des Suchbuttons zu setzen
            //Check requester search status to set the caption of the button
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v0(this, _.NnO(_env.SearchCaller, null), "GetSearchState")), (Int16)3)))
            {
                _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Reset");
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.EditSurname, null), "Text", "");
                _.SETm1a0(this, _.NnO(_env.SearchCaller, null), "Caption", "Search");
            }

            //VIP-Status zurücksetzen
            _.CALLm1v2(_.STATEMENTCALL(this), _.NnO(_env.ComboVIPStatus, null), "SelectItem", (Int16)0, (Int16)0);
            _.SETm1a0(this, _.NnO(_env.Person, null), "BackColor", _.VAL(_.RGB((Int16)248, (Int16)245, (Int16)240)));

        }
        public void SearchCaller_Click()
        {
            _.CHECKABORT();
            object rewritten_ReadOnly = null;
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            rewritten_ReadOnly = true;

            //Wenn keine Person gefunden wurde, abbrechen
            //Cancel If no person was found
            if (_.IF(_.EQ(_.NullableSTR(_.CALLm1argp(this, _.NnO(_env.hlCaller, null), "GetType", _.ARGS.ForceBrackets())), "TEMPOBJECT")))
            {
                return;
            }

            //Zunächst überprüfen ob der Vorgang schreibgeschützt ist
            //First of all check whether the Case is write protected
            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "IsReadOnly", "CaseGeneral.Subject", (Int16)0)), (Int16)0)))
            {
                rewritten_ReadOnly = false;
            }

            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v6 => { lcid = v6; })));

        }
        public void SetProblemText2Subject()
        {
            _.CHECKABORT();
            object varSubject = null; /* Undeclared in source */
            varSubject = _.VAL(_.LEFT(_.CALLm1v0(this, _.NnO(_env.EditProblem, null), "Text"), (Int16)100));
            if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text")), "")))
            {
                _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Text", _.REPLACE(varSubject, _.CONCAT(_.CHR((Int16)13), _.CHR((Int16)10)), " "));
            }

        }
        public void ComboIncidentStatus_SelectionChanged()
        {
            _.CHECKABORT();
            object tempmail = null;
            object strIncStatus = null;
            object CaseCallers = null;
            object strSubject = null; /* Undeclared in source */
            object strEmail = null; /* Undeclared in source */
            object CallerCount = null; /* Undeclared in source */
            object Caller = null; /* Undeclared in source */
            object CallerType = null; /* Undeclared in source */
            object mailadr = null; /* Undeclared in source */
            tempmail = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditEmailAddress, null), "text"));
            strIncStatus = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strEmail = "";
            CallerCount = (Int16)0;
            CallerCount = _.VAL(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "GetItemCount", (Int16)0, (Int16)130));

            if (_.IF(_.OPN("GT", CallerCount, (Int16)0, "CallerCount", null, "NUM", null)))
            {
                CaseCallers = VBScriptConstants.Nothing;
                CaseCallers = _.VAL(_.CALLm1v4(this, _.NnO(_env.hlObj, null), "GetItems", (Int16)0, _.SUBT((Int16)1), _.SUBT((Int16)1), (Int16)130));
                var enumerationContent2 = _.ENUMERABLE(CaseCallers).GetEnumerator();
                while (true)
                {
                    _.CHECKABORT();
                    if (!enumerationContent2.MoveNext())
                    {
                        Caller = null;
                        break;
                    }
                    Caller = enumerationContent2.Current;
                    CallerType = _.VAL(_.CALLm1v0(this, _.NnO(Caller, "Caller"), "GetType"));
                    if (_.IF(_.OPN("EQ", CallerType, "Employee", "CallerType", null, "STR", null)))
                    {
                        mailadr = "";
                        mailadr = _.VAL(_.CALLm1v5(this, _.NnO(Caller, "Caller"), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                        if (_.IF(_.OPN("NOTEQ", mailadr, "", "mailadr", null, "STR", null)))
                        {
                            strEmail = _.ADD(_.OPN("ADD", strEmail, mailadr, "strEmail", "mailadr", null, null), ";");
                        }
                    }
                }
            }
            else
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }

            if (_.IF(_.GT(_.NullableNUM(_.INSTR(strEmail, tempmail)), (Int16)0)))
            {
            }
            else
            {
                strEmail = _.OPN("ADD", _.OPN("ADD", tempmail, ";", "tempmail", null, null, null), strEmail, null, "strEmail", null, null);
            }

            if (_.IF(_.OPN("EQ", strEmail, "", "strEmail", null, "STR", null)))
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("EQ", strEmail, "-", "strEmail", null, "STR", null)))
            {
                strEmail = "";
            }
            if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusSolved")))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerYes");
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v7 => { strEmail = v7; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v8 => { strSubject = v8; }));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "SUINFO.PUBLISHED", (Int16)0, (Int16)0, (Int16)0, "1");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Red");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusClosed")))
            {
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v9 => { strEmail = v9; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v10 => { strSubject = v10; }));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "SUINFO.PUBLISHED", (Int16)0, (Int16)0, (Int16)0, "1");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Red");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", true);
                if (_.IF(_.OPN("EQ", strEmail, "", "strEmail", null, "STR", null)))
                {
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerNo");
                }
                else
                {
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerYes");
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                }
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusTimephased")))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerYes");
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v11 => { strEmail = v11; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v12 => { strSubject = v12; }));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "SUINFO.PUBLISHED", (Int16)0, (Int16)0, (Int16)0, "1");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Red");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusWaitingforCustomer")))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerYes");
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v13 => { strEmail = v13; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v14 => { strSubject = v14; }));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "SUINFO.PUBLISHED", (Int16)0, (Int16)0, (Int16)0, "1");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Red");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusWaitingforExtern")))
            {
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Black");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusToProof")))
            {
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Black");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusRouted")))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerNo");
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Black");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusNew")))
            {
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Black");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
            }
            else if (_.IF(_.EQ(_.NullableSTR(strIncStatus), "IncidentStatusInProgress")))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, "EmailCallerNo");
                _.SETm1a0(this, _.NnO(_env.LabelEmailBody, null), "TextColor", "Black");
                _.SETm1a0(this, _.NnO(_env.ComplexTextEmailBody, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.EditResubmissionTime, null), "Disabled", true);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.EditResubmissionTime, null), "DeleteContent");
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
            }

        }
        public void ComboRequestType_SelectionChanged()
        {
            _.CHECKABORT();
            object Anfrageart = null;
            object Status = null;
            Anfrageart = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            Status = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));

            _.SETm1a0(this, _.NnO(_env.ComboProductionalRelevanz, null), "Disabled", false);

            if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeIncident", "Anfrageart", null, "STR", null)))
            {
                _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", true);
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, "ImpactOne");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, "FunctionalRangePartFailure");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, "ProductionalRelevanzAdministrativeProcess");
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", false);
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, "ProductionalRelevanzSupportProcess");
            }

            if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeContact", "Anfrageart", null, "STR", null)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                if (_.IF(_.OPN("NOTEQ", Status, "IncidentStatusClosed", "Status", null, "STR", null)))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
                }
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }
            else
            {
                _.SETm1a0(this, _.NnO(_env.EditProblem, null), "Text", "");
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.EditDiagnosis, null), "Text", "");
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboRequestType, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboProductionalRelevanz, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", true);
            }

        }
        public void OnSave()
        {
            _.CHECKABORT();
            object CheckOverView = null; /* Undeclared in source */
            object CheckSummaryHTML = null; /* Undeclared in source */
            //Priorität leeren, damit globale SLA´s auch runterstufen können
            _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseClassificationAttribute.Priority", (Int16)0, (Int16)0, (Int16)0, "Priority5");

            CheckOverView = "";
            CheckOverView = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Overview", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("NOTEQ", CheckOverView, "", "CheckOverView", null, "STR", null)))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.Overview", (Int16)0, (Int16)0, (Int16)0, "");
            }
            CheckSummaryHTML = "";
            CheckSummaryHTML = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.SummaryHTML.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("NOTEQ", CheckSummaryHTML, "", "CheckSummaryHTML", null, "STR", null)))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.SummaryHTML.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.SummaryHTML.RAWTEXT", (Int16)0, (Int16)0, (Int16)0, "");
                //Button "Übersicht" entsperren
                _.SETm1a0(this, _.NnO(_env.ButtonShowOverView, null), "Disabled", false);
            }

        }
        public void TreeKeyword_ondatachange()
        {
            _.CHECKABORT();
            using var procedureFrame = _env.EnterProcedure();
            object isreserved = null;
            object agent = null;
            object agentid = null;
            object responsibility = null;
            object kw = null;
            object kwo = null;
            object cn = null; /* Undeclared in source */
            object rs_resp = null; /* Undeclared in source */
            object rs_kwkwo = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(agentid), () => agentid, __value => agentid = __value), Local(nameof(responsibility), () => responsibility, __value => responsibility = __value), Local(nameof(kw), () => kw, __value => kw = __value), Local(nameof(kwo), () => kwo, __value => kwo = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_resp), () => rs_resp, __value => rs_resp = __value), Local(nameof(rs_kwkwo), () => rs_kwkwo, __value => rs_kwkwo = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Bitte zuerst das Ticket reservieren.");
            }
            else
            {
                //Aktuellen Agent auslesen
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Datenbankverbindung zu helpline_replication
                cn = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Ditzingen oder TG auslesen
                rs_resp = _.CREATEOBJECT("ADODB.Recordset");
                rs_resp = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select responsibility from AgentID_responsibility where agentid = ", _.CSTR(agent))));
                responsibility = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_resp, "rs_resp"), "fields", "responsibility"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_resp, "rs_resp"), "close");

                //Keyword einlesen
                kw = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)1));
                if (_.IF(_.OPN("EQ", responsibility, 112545, "responsibility", null, "NUM", null)))
                {
                    //KeywordOrga Wert aus Vergleichstabelle einlesen
                    rs_kwkwo = _.CREATEOBJECT("ADODB.Recordset");
                    rs_kwkwo = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select keywordorga from kw_kwo_mapping where keywordid = ", _.CSTR(kw))));
                    while (_.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs_kwkwo, "rs_kwkwo"), "EOF"))))
                    {
                        _.CHECKABORT();
                        kwo = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_kwkwo, "rs_kwkwo"), "fields", "keywordorga"), null), "value"));
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kwkwo, "rs_kwkwo"), "MoveNext");
                    }
                    if (_.IF(_.NOT(_.OPN("EQ", kwo, "", "kwo", null, "STR", null))))
                    {
                        _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("Keywords.KeywordOrga").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(kwo, v15 => { kwo = v15; }));
                        _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.TreeKeywordOrga, null), "SelectTreeItem", _.ARGS.Ref(kwo, v16 => { kwo = v16; }));
                    }
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kwkwo, "rs_kwkwo"), "close");
                }
                else
                {
                    //Wert für die TG setzen
                    //Dim tg
                    //tg = HIER TG Value einlesen
                    //hlObj.SetValue "Keywords.KeywordOrga",0,0,0,tg
                    //TreeKeywordOrga.SelectTreeItem tg
                }

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                cn = VBScriptConstants.Nothing;
            }

        }
        public void ComboLevel_SelectionChanged()
        {
            _.CHECKABORT();
            object level = null;
            //Bei Änderung des Supportlevels automatisch den Status auf "Weitergeleitet" setzen
            level = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.EscalationLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0));

            if (_.IF(_.OPN("EQ", level, "EscalationLevelLevel2", "level", null, "STR", null)))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, "IncidentStatusRouted");
            }
            if (_.IF(_.OPN("EQ", level, "EscalationLevelLevel1", "level", null, "STR", null)))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, "IncidentStatusRouted");
            }

        }
        public void ButtonDiscovery_Click()
        {
            _.CHECKABORT();
            object Hostname = null;
            object wshshell = null;
            object oExec = null;
            object Command1 = null; /* Undeclared in source */
            Hostname = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlProduct, null), "getvalue", "AssetGeneral.Hostname", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            wshshell = _.CREATEOBJECT("Wscript.Shell");
            Command1 = _.ADD(_.OPN("ADD", "c:\\program files\\internet explorer\\iexplore.exe http://srv01inv1/discovery/Reports/List.aspx?q=", Hostname, null, "Hostname", null, null), "&flgDevice=1");
            oExec = _.OBJ(_.CALLm1argp(this, _.NnO(wshshell, "wshshell"), "Exec", _.ARGS.Ref(Command1, v17 => { Command1 = v17; })));

        }
        public void b_template_save_Click()
        {
            _.CHECKABORT();
            using var procedureFrame2 = _env.EnterProcedure();
            object isreserved = null;
            object name = null;
            object agent = null;
            object teamID = null;
            object teamDisplayname = null;
            object agent_displayname = null;
            object result = null;
            object cn = null; /* Undeclared in source */
            object rs_team = null; /* Undeclared in source */
            object rs = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(name), () => name, __value => name = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(teamID), () => teamID, __value => teamID = __value), Local(nameof(teamDisplayname), () => teamDisplayname, __value => teamDisplayname = __value), Local(nameof(agent_displayname), () => agent_displayname, __value => agent_displayname = __value), Local(nameof(result), () => result, __value => result = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_team), () => rs_team, __value => rs_team = __value), Local(nameof(rs), () => rs, __value => rs = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Please reserve the ticket first.");

            }
            else
            {

                //Templatenamen eingeben
                name = _.VAL(_.INPUTBOX("Please type in a descriptive name for the template:", "templatename", "Maximum of 100 characters."));

                //Bei Abbruch nichts unternehmen, sonst weiter im Script
                if (_.IF(_.OPN("EQ", name, false, "name", null, null, null)))
                {
                }
                else
                {

                    //Agentid auslesen anhand des aktuellen Agenten
                    agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                    //Datenbankverbindung zu helpline_replication
                    cn = _.CREATEOBJECT("ADODB.Connection");
                    //DB Verbindung öffnen
                    _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                    _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                    //Teamname auslesen
                    rs_team = _.CREATEOBJECT("ADODB.Recordset");
                    rs_team = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select AgentTeam_ID,AgentTeam_Displayname,Agent_Displayname from IM_Agent_Supportteam where Agent_ID = ", _.CSTR(agent))));
                    teamDisplayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "AgentTeam_Displayname"), null), "value"));
                    teamID = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "AgentTeam_ID"), null), "value"));
                    agent_displayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "Agent_Displayname"), null), "value"));
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "close");

                    //Abfrage ob Speicherung als persönliches oder als Teamtemplate gewünscht wird
                    result = _.VAL(_.MSGBOX(_.CONCAT("Button YES => personal template for: ", agent_displayname, _.CHR((Int16)10), _.CHR((Int16)13), _.CHR((Int16)13), "or", _.CHR((Int16)10), _.CHR((Int16)13), _.CHR((Int16)13), "Button NO => team template for: ''", teamDisplayname, "''"), (Int16)4, "personal template or team template?"));
                    if (_.IF(_.OPN("EQ", result, (Int16)6, "result", null, "NUM", null)))
                    {
                        //Persönliches Insert auf Datenbank starten
                        rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "execute", _.CONCAT("INSERT INTO templater (agentid, templatename,requesttype,descriptiontext,diagnosistext,solutiontext,keyword,keywordorga,escalationlevel,impact,functionalrange,productionalrelevance,emailcaller,incidentstatus,defaultnotification,editor,PCAssoziated,EmailBodyRawtext,EmailBodytext,EmailTo,EmailCC,EmailSubject) Values ('", _.CSTR(agent), "','", name, "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDiagnosis.DiagnosisText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseSolution.SolutionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.KeywordOrga", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.EscalationLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.DefaultNotification", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CSTR(agent), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.Convenience", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.Rawtext", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "')")));
                    }
                    else
                    {
                        //Team Insert auf Datenbank starten
                        rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "execute", _.CONCAT("INSERT INTO templater (agentid, templatename,requesttype,descriptiontext,diagnosistext,solutiontext,keyword,keywordorga,escalationlevel,impact,functionalrange,productionalrelevance,emailcaller,incidentstatus,defaultnotification,editor,PCAssoziated,EmailBodyRawtext,EmailBodytext,EmailTo,EmailCC,EmailSubject) Values ('", _.CSTR(teamID), "','", name, "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDiagnosis.DiagnosisText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseSolution.SolutionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.KeywordOrga", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.EscalationLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.DefaultNotification", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CSTR(agent), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.Convenience", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.Rawtext", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "','", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "')")));

                    }
                    //Verbindung schließen
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");

                }
            }

        }
        public void b_template_load_Click()
        {
            _.CHECKABORT();
            using var procedureFrame3 = _env.EnterProcedure();
            object msg = null;
            object agent = null;
            object templateid = null;
            object tempmail = null;
            object CaseCallers = null;
            object Status = null;
            object cn = null; /* Undeclared in source */
            object rs = null; /* Undeclared in source */
            object strSubject = null; /* Undeclared in source */
            object varSubject = null; /* Undeclared in source */
            object strEmail = null; /* Undeclared in source */
            object CallerCount = null; /* Undeclared in source */
            object Caller = null; /* Undeclared in source */
            object CallerType = null; /* Undeclared in source */
            object mailadr = null; /* Undeclared in source */
            object sendmail = null; /* Undeclared in source */
            object Anfrageart = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(msg), () => msg, __value => msg = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(templateid), () => templateid, __value => templateid = __value), Local(nameof(tempmail), () => tempmail, __value => tempmail = __value), Local(nameof(CaseCallers), () => CaseCallers, __value => CaseCallers = __value), Local(nameof(Status), () => Status, __value => Status = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs), () => rs, __value => rs = __value), Local(nameof(strSubject), () => strSubject, __value => strSubject = __value), Local(nameof(varSubject), () => varSubject, __value => varSubject = __value), Local(nameof(strEmail), () => strEmail, __value => strEmail = __value), Local(nameof(CallerCount), () => CallerCount, __value => CallerCount = __value), Local(nameof(Caller), () => Caller, __value => Caller = __value), Local(nameof(CallerType), () => CallerType, __value => CallerType = __value), Local(nameof(mailadr), () => mailadr, __value => mailadr = __value), Local(nameof(sendmail), () => sendmail, __value => sendmail = __value), Local(nameof(Anfrageart), () => Anfrageart, __value => Anfrageart = __value));
            //Prüfen ob Template in der Checkbox ausgewählt wurde
            if (_.IF(_.OR(_.EQ(_.CALLm1v0(this, _.NnO(_env.cb_template_load, null), "GetCurSel"), (Int16)(-1)), _.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "text")), ""))))
            {
                msg = _.VAL(_.MSGBOX(_.CONCAT("Please select a template from the list.", _.CHR((Int16)13), _.CHR((Int16)10), "If the list is empty, there is no template existing."), VBScriptConstants.vbOKOnly, "No data record available."));
            }
            else
            {

                //Agentid auslesen anhand des aktuellen Agenten
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Angewählte ID aus Label auslesen
                templateid = _.VAL(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "Text"));

                //Datenbankverbindung zu helpline_replication
                cn = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Inhalte von agent_templates in das Recordset einlesen
                rs = _.CREATEOBJECT("ADODB.Recordset");
                rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select * from templater where template_id = ", templateid)));

                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "Requesttype"), null), "value"));
                if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0)), "")))
                {
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "descriptiontext"), null), "value"));
                }
                else
                {
                }
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseDiagnosis.DiagnosisText", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "diagnosistext"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseSolution.SolutionText", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "solutiontext"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "keyword"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "Keywords.KeywordOrga", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "keywordorga"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.EscalationLevel", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EscalationLevel"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "Impact"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "FunctionalRange"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "ProductionalRelevance"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EmailCaller"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "IncidentStatus"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseGeneral.DefaultNotification", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "DefaultNotification"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.Convenience", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "PCAssoziated"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EmailBodytext"), null), "value"));
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.RAWTEXT", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EmailBodyRawtext"), null), "value"));
                //hlObj.SetValue "EmailSUAttribute.EmailTo",0,0,0,rs.fields("EmailTo").value
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EmailCC"), null), "value"));
                strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v18 => { strSubject = v18; }));
                if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, (Int16)0)), "")))
                {
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "EmailSubject"), null), "value"));
                }

                //Subject Setzen
                varSubject = _.VAL(_.LEFT(_.CALLm1v0(this, _.NnO(_env.EditProblem, null), "Text"), (Int16)100));
                if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text")), "")))
                {
                    _.SETm1a0(this, _.NnO(_env.EditSubjectCase, null), "Text", _.REPLACE(varSubject, _.CONCAT(_.CHR((Int16)13), _.CHR((Int16)10)), " "));
                }

                //Übertrag der Caller in das An-Feld
                tempmail = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditEmailAddress, null), "text"));
                strEmail = "";
                CallerCount = (Int16)0;
                CallerCount = _.VAL(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "GetItemCount", (Int16)0, (Int16)130));

                if (_.IF(_.OPN("GT", CallerCount, (Int16)0, "CallerCount", null, "NUM", null)))
                {
                    CaseCallers = VBScriptConstants.Nothing;
                    CaseCallers = _.VAL(_.CALLm1v4(this, _.NnO(_env.hlObj, null), "GetItems", (Int16)0, _.SUBT((Int16)1), _.SUBT((Int16)1), (Int16)130));
                    var enumerationContent3 = _.ENUMERABLE(CaseCallers).GetEnumerator();
                    while (true)
                    {
                        _.CHECKABORT();
                        if (!enumerationContent3.MoveNext())
                        {
                            Caller = null;
                            break;
                        }
                        Caller = enumerationContent3.Current;
                        CallerType = _.VAL(_.CALLm1v0(this, _.NnO(Caller, "Caller"), "GetType"));
                        if (_.IF(_.OPN("EQ", CallerType, "Employee", "CallerType", null, "STR", null)))
                        {
                            mailadr = "";
                            mailadr = _.VAL(_.CALLm1v5(this, _.NnO(Caller, "Caller"), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                            if (_.IF(_.OPN("NOTEQ", mailadr, "", "mailadr", null, "STR", null)))
                            {
                                strEmail = _.ADD(_.OPN("ADD", strEmail, mailadr, "strEmail", "mailadr", null, null), ";");
                            }
                        }
                    }
                }
                else
                {
                    strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                }

                if (_.IF(_.GT(_.NullableNUM(_.INSTR(strEmail, tempmail)), (Int16)0)))
                {
                }
                else
                {
                    strEmail = _.OPN("ADD", _.OPN("ADD", tempmail, ";", "tempmail", null, null, null), strEmail, null, "strEmail", null, null);
                }

                if (_.IF(_.OPN("EQ", strEmail, "", "strEmail", null, "STR", null)))
                {
                    strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                }
                if (_.IF(_.OPN("EQ", strEmail, "-", "strEmail", null, "STR", null)))
                {
                    strEmail = "";
                }

                //Aktivieren der Felder je nach EmailCaller Wert
                sendmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                if (_.IF(_.OPN("EQ", sendmail, "EmailCallerYes", "sendmail", null, "STR", null)))
                {
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", true);
                    _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
                    _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v19 => { strEmail = v19; }));
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                    _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", false);
                    _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", true);
                }

                //Aktivieren/Deaktivieren der Felder je nach gesetzter Anfrageart
                _.SETm1a0(this, _.NnO(_env.ComboProductionalRelevanz, null), "Disabled", false);
                if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeIncident", "Anfrageart", null, "STR", null)))
                {
                    _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", true);
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, "ImpactOne");
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, "FunctionalRangePartFailure");
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, "ProductionalRelevanzAdministrativeProcess");
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.ComboImpact, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.ComboFunctionalRange, null), "Disabled", false);
                    _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, "ProductionalRelevanzSupportProcess");
                }

                if (_.IF(_.OPN("NOTEQ", Anfrageart, "RequestTypeContact", "Anfrageart", null, "STR", null)))
                {
                    _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                    Status = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                    if (_.IF(_.OPN("NOTEQ", Status, "IncidentStatusClosed", "Status", null, "STR", null)))
                    {
                        _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                    }
                    else
                    {
                        _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
                    }
                    _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
                }
                else
                {
                    _.SETm1a0(this, _.NnO(_env.EditProblem, null), "Text", "");
                    _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.EditDiagnosis, null), "Text", "");
                    _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.ComboRequestType, null), "Disabled", false);
                    _.SETm1a0(this, _.NnO(_env.ComboProductionalRelevanz, null), "Disabled", true);
                    _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", true);
                }

                //Recordset schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs, "rs"), "close");
                rs = VBScriptConstants.Nothing;

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                cn = VBScriptConstants.Nothing;

            }

        }
        public void b_template_change_Click()
        {
            _.CHECKABORT();
            using var procedureFrame4 = _env.EnterProcedure();
            object agent = null;
            object templateid = null;
            object templatename = null;
            object editor = null;
            object agent_displayname = null;
            object msg2 = null;
            object name = null;
            object result = null;
            object cn = null; /* Undeclared in source */
            object rs = null; /* Undeclared in source */
            object rs_team = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(templateid), () => templateid, __value => templateid = __value), Local(nameof(templatename), () => templatename, __value => templatename = __value), Local(nameof(editor), () => editor, __value => editor = __value), Local(nameof(agent_displayname), () => agent_displayname, __value => agent_displayname = __value), Local(nameof(msg2), () => msg2, __value => msg2 = __value), Local(nameof(name), () => name, __value => name = __value), Local(nameof(result), () => result, __value => result = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs), () => rs, __value => rs = __value), Local(nameof(rs_team), () => rs_team, __value => rs_team = __value));
            if (_.IF(_.OR(_.EQ(_.CALLm1v0(this, _.NnO(_env.cb_template_load, null), "GetCurSel"), (Int16)(-1)), _.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "text")), ""))))
            {
                _.MSGBOX("Please select template from list first.");
            }
            else
            {

                //Agentid auslesen anhand des aktuellen Agenten
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Angewählte ID aus Label auslesen
                templateid = _.VAL(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "Text"));

                //Datenbankverbindung zu helpline_replication
                cn = _.CREATEOBJECT("ADODB.Connection");
                //DB Verbindung öffnen
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Recordset anlegen und templatenamen auslesen
                rs = _.CREATEOBJECT("ADODB.Recordset");
                rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select templatename,editor from templater where template_id = ", _.CSTR(templateid))));
                templatename = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "templatename"), null), "value"));
                editor = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "editor"), null), "value"));

                //Agent Name auslesen
                rs_team = _.CREATEOBJECT("ADODB.Recordset");
                rs_team = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select Agent_Displayname from IM_Agent_Supportteam where Agent_ID = ", _.CSTR(editor))));
                agent_displayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "Agent_Displayname"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "close");

                //Nur wenn Agent = Editor überschreiben, sonst Abbruch
                if (_.IF(_.OPN("NOTEQ", editor, _.CSTR(agent), "editor", null, null, null)))
                {
                    msg2 = _.VAL(_.MSGBOX(_.CONCAT("You can only overwrite self-created templates.", _.CHR((Int16)10), _.CHR((Int16)13), "template: ", templateid, " was created by: ", agent_displayname, ""), VBScriptConstants.vbOKOnly, "Overwrite is not allowed"));
                }
                else
                {
                    name = _.VAL(_.INPUTBOX("Please type in a descriptive name: ", "overwrite template", templatename));
                    if (_.IF(_.OPN("EQ", name, false, "name", null, null, null)))
                    {
                    }
                    else
                    {

                        //Abfrage ob Update erwünscht
                        result = _.VAL(_.MSGBOX(_.CONCAT("Möchten Sie das Template:  ''", templatename, "''  überschreiben?"), (Int16)4, "Template überschreiben?"));
                        if (_.IF(_.OPN("EQ", result, (Int16)6, "result", null, "NUM", null)))
                        {

                            //Update auf Datenbank wird ausgeführt
                            rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "execute", _.CONCAT("Update templater set templatename = '", name, "', Requesttype = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.RequestType", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',descriptiontext = '", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "', diagnosistext = '", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDiagnosis.DiagnosisText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "', solutiontext = '", _.REPLACE(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseSolution.SolutionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "'", "''"), "', keyword = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "', keywordorga = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.KeywordOrga", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "', EscalationLevel = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.EscalationLevel", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',Impact = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseClassificationAttribute.Impact", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',FunctionalRange = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.FunctionalRange", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',ProductionalRelevance = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.ProductionalRelevanz", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailCaller = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',IncidentStatus = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',DefaultNotification = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.DefaultNotification", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',editor = '", _.CSTR(agent), "',PCAssoziated = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.Convenience", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailBodyRawtext = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.Rawtext", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailBodytext = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailTo = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailCC = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "',EmailSubject = '", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "' where template_id = ", _.CSTR(templateid))));
                            rs = VBScriptConstants.Nothing;
                        }
                        else
                        {
                        }

                        //EndIF Überschreiben
                    }

                    //EndIf Agent = Editor
                }

                //Verbindung schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");

                //EndIf Wurde ein Checkbox-Wert zuvor angewählt
            }

        }
        public void cb_template_load_onfocus()
        {
            _.CHECKABORT();
            using var procedureFrame5 = _env.EnterProcedure();
            int errOn = _.GETERRORTRAPPINGTOKEN();
            object isreserved = null;
            object agent = null;
            object teamID = null;
            object teamDisplayname = null;
            object anzahl_agent_templates = null;
            object anzahl_team_templates = null;
            object cn = null; /* Undeclared in source */
            object rs_team = null; /* Undeclared in source */
            object rs = null; /* Undeclared in source */
            object rs2 = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(teamID), () => teamID, __value => teamID = __value), Local(nameof(teamDisplayname), () => teamDisplayname, __value => teamDisplayname = __value), Local(nameof(anzahl_agent_templates), () => anzahl_agent_templates, __value => anzahl_agent_templates = __value), Local(nameof(anzahl_team_templates), () => anzahl_team_templates, __value => anzahl_team_templates = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_team), () => rs_team, __value => rs_team = __value), Local(nameof(rs), () => rs, __value => rs = __value), Local(nameof(rs2), () => rs2, __value => rs2 = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Please reserve the ticket first.");
                _.SETm1a0(this, _.NnO(_env.EditSurname, null), "RequestFocus", true);
            }
            else
            {

                //Vorhandene Checkbox Werte entfernen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "ResetContent");

                //Agentid auslesen anhand des aktuellen Agenten
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Datenbankverbindung zu helpline_replication
                cn = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Teamname auslesen
                rs_team = _.CREATEOBJECT("ADODB.Recordset");
                rs_team = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select AgentTeam_ID,AgentTeam_Displayname from IM_Agent_Supportteam where Agent_ID = ", _.CSTR(agent))));
                teamDisplayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "AgentTeam_Displayname"), null), "value"));
                teamID = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "AgentTeam_ID"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "close");

                //Für Agent Templates ID bestimmen und selektierten Wert in Label schreiben
                anzahl_agent_templates = (Int16)0;
                rs = _.CREATEOBJECT("ADODB.Recordset");
                rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select template_id,templatename from templater where agentid = ", _.CSTR(agent), " order by agentid, cast(Templatename as varchar(500))")));
                _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn);
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs, "rs"), "MoveFirst");
                });
                while (_.IF(() => _.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs, "rs"), "eof"))), errOn))
                {
                    _.CHECKABORT();
                    _.HANDLEERROR(errOn, () => {
                        _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "AddItem", _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs, "rs"), "fields", "templatename"), null), "value"));
                    });
                    _.HANDLEERROR(errOn, () => {
                        anzahl_agent_templates = _.OPN("ADD", anzahl_agent_templates, (Int16)1, "anzahl_agent_templates", null, null, null);
                    });
                    _.HANDLEERROR(errOn, () => {
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs, "rs"), "MoveNext");
                    });
                }

                //Trennlinie zwischen Agent-Templates einfügen
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "AddItem", "---------------------------------Team templates below---------------------------------");
                });

                //Für Team Templates ID bestimmen und selektierten Wert in Label schreiben
                _.HANDLEERROR(errOn, () => {
                    anzahl_team_templates = (Int16)0;
                });
                _.HANDLEERROR(errOn, () => {
                    rs2 = _.CREATEOBJECT("ADODB.Recordset");
                });
                _.HANDLEERROR(errOn, () => {
                    rs2 = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select template_id,templatename from templater where agentid = ", _.CSTR(teamID), " order by agentid, cast(Templatename as varchar(500))")));
                });
                _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn);
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs2, "rs2"), "MoveFirst");
                });
                while (_.IF(() => _.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs2, "rs2"), "eof"))), errOn))
                {
                    _.CHECKABORT();
                    _.HANDLEERROR(errOn, () => {
                        _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "AddItem", _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs2, "rs2"), "fields", "templatename"), null), "value"));
                    });
                    _.HANDLEERROR(errOn, () => {
                        anzahl_team_templates = _.OPN("ADD", anzahl_team_templates, (Int16)1, "anzahl_team_templates", null, null, null);
                    });
                    _.HANDLEERROR(errOn, () => {
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs2, "rs2"), "MoveNext");
                    });
                }

                //Recordset schließen
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs, "rs"), "close");
                });
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs2, "rs2"), "close");
                });

                //Datenbankverbindung zu helpline_replication schließen
                _.HANDLEERROR(errOn, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                });
                _.HANDLEERROR(errOn, () => {
                    cn = VBScriptConstants.Nothing;
                });

            }

            _.RELEASEERRORTRAPPINGTOKEN(errOn);
        }
        public void b_template_delete_Click()
        {
            _.CHECKABORT();
            using var procedureFrame6 = _env.EnterProcedure();
            object msg = null;
            object agent = null;
            object templateid = null;
            object editor = null;
            object agent_displayname = null;
            object msg2 = null;
            object result = null;
            object cn = null; /* Undeclared in source */
            object rs_editor = null; /* Undeclared in source */
            object rs_team = null; /* Undeclared in source */
            object rs = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(msg), () => msg, __value => msg = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(templateid), () => templateid, __value => templateid = __value), Local(nameof(editor), () => editor, __value => editor = __value), Local(nameof(agent_displayname), () => agent_displayname, __value => agent_displayname = __value), Local(nameof(msg2), () => msg2, __value => msg2 = __value), Local(nameof(result), () => result, __value => result = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_editor), () => rs_editor, __value => rs_editor = __value), Local(nameof(rs_team), () => rs_team, __value => rs_team = __value), Local(nameof(rs), () => rs, __value => rs = __value));
            //Prüfen ob Template in der Checkbox ausgewählt wurde
            if (_.IF(_.OR(_.EQ(_.CALLm1v0(this, _.NnO(_env.cb_template_load, null), "GetCurSel"), (Int16)(-1)), _.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "text")), ""))))
            {
                msg = _.VAL(_.MSGBOX(_.CONCAT("Please select a template from the list.", _.CHR((Int16)13), _.CHR((Int16)10), "If the list is empty, there is no template existing."), VBScriptConstants.vbOKOnly, "No data record available."));

            }
            else
            {

                //Agentid auslesen anhand des aktuellen Agenten
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Angewählte ID aus Label auslesen
                templateid = _.VAL(_.CALLm1v0(this, _.NnO(_env.l_templateID, null), "Text"));

                //Datenbankverbindung zu helpline_replication
                cn = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Editor bestimmen
                rs_editor = _.CREATEOBJECT("ADODB.Recordset");
                rs_editor = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select editor from templater where template_id = ", _.CSTR(templateid))));
                editor = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_editor, "rs_editor"), "fields", "editor"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_editor, "rs_editor"), "close");

                //Agent Name auslesen
                rs_team = _.CREATEOBJECT("ADODB.Recordset");
                rs_team = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select Agent_Displayname from IM_Agent_Supportteam where Agent_ID = ", _.CSTR(editor))));
                agent_displayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "Agent_Displayname"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "close");

                if (_.IF(_.OPN("NOTEQ", editor, _.CSTR(agent), "editor", null, null, null)))
                {
                    msg2 = _.VAL(_.MSGBOX(_.CONCAT("You are only allowed to delete self-created tickets.", _.CHR((Int16)10), _.CHR((Int16)13), "Template ID: ", templateid, " was created by:", agent_displayname, ""), VBScriptConstants.vbOKOnly, "Delete not allowed."));
                }
                else
                {

                    //Abfrage ob Löschen erwünscht
                    result = _.VAL(_.MSGBOX("Do you really want to delete the template?", (Int16)4, "Delete template?"));
                    if (_.IF(_.OPN("EQ", result, (Int16)6, "result", null, "NUM", null)))
                    {

                        //Zeile von agent_templates löschen
                        rs = _.CREATEOBJECT("ADODB.Recordset");
                        rs = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Delete from templater where template_id = ", _.CSTR(templateid))));

                        //Auswahl der Checkbox zurücksetzen und ID auf Null
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "ResetContent");
                        _.SETm1a0(this, _.NnO(_env.l_templateID, null), "text", "");

                        //Recordset schließen
                        rs = VBScriptConstants.Nothing;
                    }
                    else
                    {
                    }

                    //End If Editor = Agent
                }

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                cn = VBScriptConstants.Nothing;

                //Vorhandene Checkbox Werte entfernen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.cb_template_load, null), "ResetContent");
                _.SETm1a0(this, _.NnO(_env.l_templateID, null), "Text", "");

            }

        }
        public void cb_template_load_SelectionEndOK()
        {
            _.CHECKABORT();
            using var procedureFrame7 = _env.EnterProcedure();
            int errOn2 = _.GETERRORTRAPPINGTOKEN();
            object agent = null;
            object team = null;
            object position = null;
            object teamID = null;
            object teamDisplayname = null;
            object anzahl_agent_templates = null;
            object cn = null; /* Undeclared in source */
            object rs_teamid = null; /* Undeclared in source */
            object rs_anzahl = null; /* Undeclared in source */
            object rs_agent = null; /* Undeclared in source */
            object i = null; /* Undeclared in source */
            object rs_team = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(team), () => team, __value => team = __value), Local(nameof(position), () => position, __value => position = __value), Local(nameof(teamID), () => teamID, __value => teamID = __value), Local(nameof(teamDisplayname), () => teamDisplayname, __value => teamDisplayname = __value), Local(nameof(anzahl_agent_templates), () => anzahl_agent_templates, __value => anzahl_agent_templates = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_teamid), () => rs_teamid, __value => rs_teamid = __value), Local(nameof(rs_anzahl), () => rs_anzahl, __value => rs_anzahl = __value), Local(nameof(rs_agent), () => rs_agent, __value => rs_agent = __value), Local(nameof(i), () => i, __value => i = __value), Local(nameof(rs_team), () => rs_team, __value => rs_team = __value));
            //Agentid auslesen anhand des aktuellen Agenten
            agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

            //Angewählte Position bestimmen
            position = _.ADD(_.CALLm1v0(this, _.NnO(_env.cb_template_load, null), "GetCurSel"), (Int16)1);

            //Datenbankverbindung zu helpline_replication
            cn = _.CREATEOBJECT("ADODB.Connection");
            _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
            _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
            _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

            //Teamname auslesen
            rs_teamid = _.CREATEOBJECT("ADODB.Recordset");
            rs_teamid = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select AgentTeam_ID,AgentTeam_Displayname from IM_Agent_Supportteam where Agent_ID = ", _.CSTR(agent))));
            teamDisplayname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_teamid, "rs_teamid"), "fields", "AgentTeam_Displayname"), null), "value"));
            teamID = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_teamid, "rs_teamid"), "fields", "AgentTeam_ID"), null), "value"));
            _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_teamid, "rs_teamid"), "close");

            //Anzahl der Agenten-Templates bestimmen
            anzahl_agent_templates = (Int16)0;
            rs_anzahl = _.CREATEOBJECT("ADODB.Recordset");
            rs_anzahl = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select template_id,templatename from templater where agentid = ", _.CSTR(agent))));
            _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn2);
            _.HANDLEERROR(errOn2, () => {
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_anzahl, "rs_anzahl"), "MoveFirst");
            });
            while (_.IF(() => _.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs_anzahl, "rs_anzahl"), "eof"))), errOn2))
            {
                _.CHECKABORT();
                _.HANDLEERROR(errOn2, () => {
                    anzahl_agent_templates = _.OPN("ADD", anzahl_agent_templates, (Int16)1, "anzahl_agent_templates", null, null, null);
                });
                _.HANDLEERROR(errOn2, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_anzahl, "rs_anzahl"), "MoveNext");
                });
            }
            _.HANDLEERROR(errOn2, () => {
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_anzahl, "rs_anzahl"), "close");
            });

            if (_.IF(() => _.OPN("LTE", position, anzahl_agent_templates, "position", "anzahl_agent_templates", null, null), errOn2))
            {
                //Select für Agententemplate ausführen
                _.HANDLEERROR(errOn2, () => {
                    rs_agent = _.CREATEOBJECT("ADODB.Recordset");
                });
                _.HANDLEERROR(errOn2, () => {
                    rs_agent = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select template_id from templater where agentid = '", _.CSTR(agent), "' order by agentid, cast(Templatename as varchar(500))")));
                });
                _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn2);
                _.HANDLEERROR(errOn2, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_agent, "rs_agent"), "MoveFirst");
                });
                object loopEnd = 0, loopStart = 0;
                var loopConstraintsInitialized = false;
                _.HANDLEERROR(errOn2, () => {
                    loopEnd = _.NUM(position);
                    loopStart = _.NUM((Int16)1);
                    if ((loopStart is DateTime) || (loopStart is Decimal))
                        i = loopStart;
                    loopStart = _.NUM((Int16)1, loopEnd);
                    loopConstraintsInitialized = true;
                });
                if (_.StrictLTE(loopStart, loopEnd))
                {
                    if (loopConstraintsInitialized)
                        i = loopStart;
                    while (true)
                    {
                        _.CHECKABORT();
                        _.HANDLEERROR(errOn2, () => {
                            _.SETm1a0(this, _.NnO(_env.l_templateID, null), "Text", _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_agent, "rs_agent"), "fields", "template_id"), null), "value")));
                        });
                        _.HANDLEERROR(errOn2, () => {
                            _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_agent, "rs_agent"), "MoveNext");
                        });
                        if (!loopConstraintsInitialized)
                            break;
                        var continueLoop = false;
                        _.HANDLEERROR(errOn2, () => {
                            i = _.ADD(i, (Int16)1);
                            continueLoop = _.StrictLTE(i, loopEnd);
                        });
                        if (!continueLoop)
                            break;
                    }
                }
                else
                {
                    if (loopConstraintsInitialized) i = loopStart;
                }
                //Dataset schließen
                _.HANDLEERROR(errOn2, () => {
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_agent, "rs_agent"), "close");
                });

            }
            else
            {

                //Prüfung, ob Trennlinie ausgewählt wurde.
                if (_.IF(() => _.OPN("EQ", _.CALLm1v0(this, _.NnO(_env.cb_template_load, null), "GetCurSel"), anzahl_agent_templates, null, "anzahl_agent_templates", null, null), errOn2))
                {
                    _.HANDLEERROR(errOn2, () => {
                        _.SETm1a0(this, _.NnO(_env.l_templateID, null), "Text", "");
                    });
                    //cb_template_load.ResetContent

                }
                else
                {
                    //Select für Teamtemplate ausführen  - "Position -1" wegen Trennzeile zwischen Templatetypen
                    _.HANDLEERROR(errOn2, () => {
                        position = _.SUBT(_.OPN("SUBT", position, anzahl_agent_templates, "position", "anzahl_agent_templates", null, null), (Int16)1);
                    });
                    _.HANDLEERROR(errOn2, () => {
                        rs_team = _.CREATEOBJECT("ADODB.Recordset");
                    });
                    _.HANDLEERROR(errOn2, () => {
                        rs_team = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select template_id from templater where agentid = '", _.CSTR(teamID), "' order by agentid, cast(Templatename as varchar(500))")));
                    });
                    _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn2);
                    _.HANDLEERROR(errOn2, () => {
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "MoveFirst");
                    });
                    object loopEnd2 = 0, loopStart2 = 0;
                    var loopConstraintsInitialized2 = false;
                    _.HANDLEERROR(errOn2, () => {
                        loopEnd2 = _.NUM(position);
                        loopStart2 = _.NUM((Int16)1);
                        if ((loopStart2 is DateTime) || (loopStart2 is Decimal))
                            i = loopStart2;
                        loopStart2 = _.NUM((Int16)1, loopEnd2);
                        loopConstraintsInitialized2 = true;
                    });
                    if (_.StrictLTE(loopStart2, loopEnd2))
                    {
                        if (loopConstraintsInitialized2)
                            i = loopStart2;
                        while (true)
                        {
                            _.CHECKABORT();
                            _.HANDLEERROR(errOn2, () => {
                                _.SETm1a0(this, _.NnO(_env.l_templateID, null), "Text", _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_team, "rs_team"), "fields", "template_id"), null), "value")));
                            });
                            _.HANDLEERROR(errOn2, () => {
                                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "MoveNext");
                            });
                            if (!loopConstraintsInitialized2)
                                break;
                            var continueLoop2 = false;
                            _.HANDLEERROR(errOn2, () => {
                                i = _.ADD(i, (Int16)1);
                                continueLoop2 = _.StrictLTE(i, loopEnd2);
                            });
                            if (!continueLoop2)
                                break;
                        }
                    }
                    else
                    {
                        if (loopConstraintsInitialized2) i = loopStart2;
                    }
                    //Dataset schließen
                    _.HANDLEERROR(errOn2, () => {
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_team, "rs_team"), "close");
                    });

                }
            }

            //DB schließen
            _.HANDLEERROR(errOn2, () => {
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
            });

            _.RELEASEERRORTRAPPINGTOKEN(errOn2);
        }
        public void ButtonSCCMRemote_Click()
        {
            _.CHECKABORT();
            int errOn3 = _.GETERRORTRAPPINGTOKEN();
            object wshshell = null;
            object oExec = null;
            object OsType = null;
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            object objType = null; /* Undeclared in source */
            object host = null; /* Undeclared in source */
            object Command1 = null; /* Undeclared in source */
            object RemoteTool = null; /* Undeclared in source */
            wshshell = _.CREATEOBJECT("Wscript.Shell");

            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v20 => { lcid = v20; })));

            if (_.IF(_.EQ(_.NullableNUM(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "IsReadOnly", "CASEINFO.REACTIONTIME", (Int16)0)), (Int16)0)))
            {

                objType = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlProduct, null), "GetType"));
                if (_.IF(_.OR(_.OR(_.OPN("EQ", objType, "DesktopComputer", "objType", null, "STR", null), _.OPN("EQ", objType, "ServerComputer", "objType", null, "STR", null)), _.OPN("EQ", objType, "NotebookComputer", "objType", null, "STR", null))))
                {
                    //Auslesen des gewählten Computers
                    //Reading the selected computer
                    host = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditHostname, null), "Text"));

                    if (_.IF(_.OPN("NOTEQ", host, "", "host", null, "STR", null)))
                    {
                        _.STARTERRORTRAPPINGANDCLEARANYERROR(errOn3);
                        //Kommandozeile für den Aufruf von On Command Remote Master
                        //Command lin for calling On Command Remote Master
                        //Command1="""%programfiles%"\smsadmin\bin\i386\remote.exe 2 "" & host
                        _.HANDLEERROR(errOn3, () => {
                            OsType = _.VAL(_.CALLm1v0(this, _.NnO(_.GETOBJECT("winmgmts:root\\cimv2:Win32_Processor='cpu0'"), null), "AddressWidth"));
                        });
                        if (_.IF(() => _.OPN("EQ", OsType, (Int16)32, "OsType", null, "NUM", null), errOn3))
                        {
                            //x86
                            _.HANDLEERROR(errOn3, () => {
                                Command1 = _.CONCAT("c:\\Program Files\\Microsoft Configuration Manager Console\\AdminUI\\bin\\i386\\rc.exe 1 ", host);
                            });
                        }
                        else
                        {
                            //x64
                            _.HANDLEERROR(errOn3, () => {
                                Command1 = _.CONCAT("c:\\Program Files (x86)\\Microsoft Configuration Manager Console\\AdminUI\\bin\\i386\\rc.exe 1 ", host);
                            });
                        }

                        _.HANDLEERROR(errOn3, () => {
                            RemoteTool = "SCCM Remote";
                        });

                        _.HANDLEERROR(errOn3, () => {
                            oExec = _.OBJ(_.CALLm1argp(this, _.NnO(wshshell, "wshshell"), "Exec", _.ARGS.Ref(Command1, v21 => { Command1 = v21; })));
                        });
                        if (_.IF(() => _.EQ(_.CALLm1v0(this, _.NnO(_.ERR, null), "Number"), -2147024893), errOn3))
                        {
                            if (_.IF(() => _.OPN("EQ", LangID, (Int16)7, "LangID", null, "NUM", null), errOn3))
                            {
                                _.HANDLEERROR(errOn3, () => {
                                    _.MSGBOX(_.CONCAT("Auf Ihrem Computer ist das Remote Tool ", RemoteTool, " nicht installiert.", VBScriptConstants.vbLf, "Bitte wenden Sie sich an Ihren Administrator."), VBScriptConstants.vbExclamation, "helpLine - ClassicDesk");
                                });
                            }
                            else
                            {
                                _.HANDLEERROR(errOn3, () => {
                                    _.MSGBOX(_.CONCAT("The remote tool ", RemoteTool, " is not installed on your computer.", VBScriptConstants.vbLf, "Please consult your administrator."), VBScriptConstants.vbExclamation, "helpLine - ClassicDesk");
                                });
                            }
                        }
                    }
                }
                else
                {
                    if (_.IF(() => _.OPN("EQ", LangID, (Int16)7, "LangID", null, "NUM", null), errOn3))
                    {
                        _.HANDLEERROR(errOn3, () => {
                            _.MSGBOX(_.CONCAT("Es wurde kein Computer als Inventar ausgewählt.", VBScriptConstants.vbLf, "Bitte wählen Sie einen Computer für den Vorgang aus."), VBScriptConstants.vbExclamation, "helpLine - ClassicDesk");
                        });
                    }
                    else
                    {
                        _.HANDLEERROR(errOn3, () => {
                            _.MSGBOX(_.CONCAT("No computer has been selected.", VBScriptConstants.vbLf, "Please select a computer for this Case."), VBScriptConstants.vbExclamation, "helpLine - ClassicDesk");
                        });
                    }
                }
            }

            _.RELEASEERRORTRAPPINGTOKEN(errOn3);
        }
        public void ButtonShowOverView_Click()
        {
            _.CHECKABORT();
            object lcid = null; /* Undeclared in source */
            object LangID = null; /* Undeclared in source */
            object CaseOwner = null; /* Undeclared in source */
            object agent = null; /* Undeclared in source */
            object Problemtitle = null; /* Undeclared in source */
            object Diagnosistitle = null; /* Undeclared in source */
            object Solutiontitle = null; /* Undeclared in source */
            object DescrText = null; /* Undeclared in source */
            object ProblemAll = null; /* Undeclared in source */
            object actStatus = null; /* Undeclared in source */
            object SolText = null; /* Undeclared in source */
            object SolutionAll = null; /* Undeclared in source */
            object SUIdx = null; /* Undeclared in source */
            object SUDiagnosisIntern = null; /* Undeclared in source */
            object SUDiagnosis = null; /* Undeclared in source */
            object i = null; /* Undeclared in source */
            object SUDiagnosisExtern = null; /* Undeclared in source */
            object SUDiagnosisExt = null; /* Undeclared in source */
            object SUActivity = null; /* Undeclared in source */
            object SURegTime = null; /* Undeclared in source */
            object DiagnosisAll = null; /* Undeclared in source */
            //Ermitteln der Locale ID für die Sprachauswahl
            //Selecting the Locale ID for the desired language
            lcid = _.VAL(_.CALLm1v0(this, _.NnO(_env.hlSession, null), "GetLocaleID"));
            LangID = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlSession, null), "LangIDFromLCID", _.ARGS.Ref(lcid, v22 => { lcid = v22; })));

            CaseOwner = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "HLOBJECTINFO.OWNER", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            agent = "";
            if (_.IF(_.OPN("EQ", LangID, (Int16)7, "LangID", null, "NUM", null)))
            {
                Problemtitle = _.CONCAT("<b>====== Problembeschreibung ======", " [von Agent : ", CaseOwner, "]</b>", VBScriptConstants.vbNewLine);
                Diagnosistitle = _.CONCAT("<b>====== Kommunikation ======</b>", VBScriptConstants.vbNewLine);
                Solutiontitle = _.CONCAT("<b>====== Lösungsbeschreibung ======", " [von Agent : ", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "SUINFO.EDITOR", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "]</b>", VBScriptConstants.vbNewLine);
            }
            else
            {
                Problemtitle = _.CONCAT("<b>====== Problemdescription ======", " [by Agent : ", CaseOwner, "]</b>", VBScriptConstants.vbNewLine);
                Diagnosistitle = _.CONCAT("<b>====== Diagnosisactivities ======</b>", VBScriptConstants.vbNewLine);
                Solutiontitle = _.CONCAT("<b>====== Final solution ======", " [by Agent : ", _.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "SUINFO.EDITOR", (Int16)0, (Int16)0, (Int16)0, (Int16)0), "]</b>", VBScriptConstants.vbNewLine);
            }
            //VG-Beschreibung
            DescrText = "";
            DescrText = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)1, (Int16)0));
            if (_.IF(_.OPN("EQ", DescrText, "", "DescrText", null, "STR", null)))
            {
                DescrText = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("NOTEQ", DescrText, "", "DescrText", null, "STR", null)))
            {
                DescrText = _.REPLACE(DescrText, VBScriptConstants.vbCrLf, "<br>");
                ProblemAll = _.CONCAT(Problemtitle, DescrText, VBScriptConstants.vbNewLine);
            }
            //VG-Lösung
            //nur bei Status "Geschlossen" aus der aktuellen SU den Text holen
            actStatus = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            SolText = "";
            if (_.IF(_.OPN("EQ", actStatus, "IncidentStatusClosed", "actStatus", null, "STR", null)))
            {
                SolText = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("EQ", SolText, "", "SolText", null, "STR", null)))
            {
                SolText = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseSolution.SolutionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("NOTEQ", SolText, "", "SolText", null, "STR", null)))
            {
                SolText = _.REPLACE(SolText, VBScriptConstants.vbCrLf, "<br>");
                SolutionAll = _.CONCAT(Solutiontitle, SolText);
            }

            SUIdx = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "SUINFO.INDEX", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("GT", SUIdx, (Int16)0, "SUIdx", null, "NUM", null)))
            {
                //Pro SU prüfen, ob Tätigkeitsbeschreibung eingetragen ist
                var loopEnd3 = _.NUM(SUIdx);
                var loopStart3 = _.NUM((Int16)1, loopEnd3);
                if (_.StrictLTE(loopStart3, loopEnd3))
                {
                    for (i = loopStart3; _.StrictLTE(i, loopEnd3); i = _.ADD(i, (Int16)1))
                    {
                        _.CHECKABORT();
                        SUDiagnosisIntern = "<b> --- intern --- </b>";
                        SUDiagnosis = "";
                        SUDiagnosis = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("CaseDiagnosis.DiagnosisText").Val((Int16)0).Val((Int16)0).Ref(i, v23 => { i = v23; }).Val((Int16)0)));
                        //SUDiagnosis = Replace(SUDiagnosis, Chr(13) & Chr(10), " ")
                        SUDiagnosis = _.REPLACE(SUDiagnosis, VBScriptConstants.vbCrLf, "<br>");
                        SUDiagnosisExtern = "<b> --- extern --- </b>";
                        SUDiagnosisExt = "";
                        SUDiagnosisExt = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("EmailSUAttribute.EmailBody.TEXTVALUE").Val((Int16)0).Val((Int16)0).Ref(i, v24 => { i = v24; }).Val((Int16)0)));
                        if (_.IF(_.OPN("NOTEQ", SUDiagnosis, "", "SUDiagnosis", null, "STR", null)))
                        {
                            SUActivity = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentSUAttribute.IncidentOperation").Ref(LangID, v25 => { LangID = v25; }).Val((Int16)0).Ref(i, v26 => { i = v26; }).Val((Int16)0)));
                            SURegTime = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("SUINFO.REGISTRATIONTIME").Val((Int16)0).Val((Int16)0).Ref(i, v27 => { i = v27; }).Val((Int16)0)));
                            agent = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("SUINFO.EDITOR").Val((Int16)0).Val((Int16)0).Ref(i, v28 => { i = v28; }).Val((Int16)0)));
                            DiagnosisAll = _.CONCAT(DiagnosisAll, SUDiagnosisIntern, VBScriptConstants.vbNewLine, "<b>", i, ". SU (", agent, ") -> ", SUActivity, " [", SURegTime, "]:", "</b>", VBScriptConstants.vbNewLine, SUDiagnosis, VBScriptConstants.vbNewLine, _.STRING((Int16)80, "-"), VBScriptConstants.vbNewLine);
                        }
                        if (_.IF(_.OPN("NOTEQ", SUDiagnosisExt, "", "SUDiagnosisExt", null, "STR", null)))
                        {
                            //SUDiagnosisExt = Replace(SUDiagnosisExt, vbCrLf, "<br>")
                            SUActivity = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentSUAttribute.IncidentOperation").Ref(LangID, v29 => { LangID = v29; }).Val((Int16)0).Ref(i, v30 => { i = v30; }).Val((Int16)0)));
                            SURegTime = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("SUINFO.REGISTRATIONTIME").Val((Int16)0).Val((Int16)0).Ref(i, v31 => { i = v31; }).Val((Int16)0)));
                            agent = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("SUINFO.EDITOR").Val((Int16)0).Val((Int16)0).Ref(i, v32 => { i = v32; }).Val((Int16)0)));
                            DiagnosisAll = _.CONCAT(DiagnosisAll, SUDiagnosisExtern, VBScriptConstants.vbNewLine, "<b>", i, ". SU (", agent, ") -> ", SUActivity, " [", SURegTime, "]:", "</b>", VBScriptConstants.vbNewLine, SUDiagnosisExt, VBScriptConstants.vbNewLine, _.STRING((Int16)80, "-"), VBScriptConstants.vbNewLine);
                        }
                    }
                }
                else
                {
                    i = loopStart3;
                }
            }
            if (_.IF(_.OPN("NOTEQ", DiagnosisAll, "", "DiagnosisAll", null, "STR", null)))
            {
                DiagnosisAll = _.CONCAT(Diagnosistitle, DiagnosisAll);
            }
            ProblemAll = _.CONCAT(ProblemAll, DiagnosisAll, SolutionAll);
            //hlObj.SetValue "CaseGeneral.Overview",0,0,0,ProblemAll
            ProblemAll = _.REPLACE(ProblemAll, VBScriptConstants.vbCrLf, "<br>");
            _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("CaseGeneral.SummaryHTML.TEXTVALUE").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(ProblemAll, v33 => { ProblemAll = v33; }));

            //Button nach 1. Klick sperren
            //ButtonShowOverView.Disabled = True

        }
        public void ComboBoxEmailCaller_SelectionChanged()
        {
            _.CHECKABORT();
            object tempmail = null;
            object strIncStatus = null;
            object CaseCallers = null;
            object sendmail = null; /* Undeclared in source */
            object strSubject = null; /* Undeclared in source */
            object strEmail = null; /* Undeclared in source */
            object CallerCount = null; /* Undeclared in source */
            object Caller = null; /* Undeclared in source */
            object CallerType = null; /* Undeclared in source */
            object mailadr = null; /* Undeclared in source */
            sendmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailCaller", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            tempmail = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditEmailAddress, null), "text"));
            //Rote Titel-Beschriftung des Lösungstextfeldes bei Inc.-Status Gelöst/Geschlosssen.
            //Redcoloured title of the solutiontext-frame if Inc.-status Solved or Closed.
            strIncStatus = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strSubject = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseGeneral.Subject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            strEmail = "";
            CallerCount = (Int16)0;
            CallerCount = _.VAL(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "GetItemCount", (Int16)0, (Int16)130));

            if (_.IF(_.OPN("GT", CallerCount, (Int16)0, "CallerCount", null, "NUM", null)))
            {
                CaseCallers = VBScriptConstants.Nothing;
                CaseCallers = _.VAL(_.CALLm1v4(this, _.NnO(_env.hlObj, null), "GetItems", (Int16)0, _.SUBT((Int16)1), _.SUBT((Int16)1), (Int16)130));
                var enumerationContent4 = _.ENUMERABLE(CaseCallers).GetEnumerator();
                while (true)
                {
                    _.CHECKABORT();
                    if (!enumerationContent4.MoveNext())
                    {
                        Caller = null;
                        break;
                    }
                    Caller = enumerationContent4.Current;
                    CallerType = _.VAL(_.CALLm1v0(this, _.NnO(Caller, "Caller"), "GetType"));
                    if (_.IF(_.OPN("EQ", CallerType, "Employee", "CallerType", null, "STR", null)))
                    {
                        mailadr = "";
                        mailadr = _.VAL(_.CALLm1v5(this, _.NnO(Caller, "Caller"), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                        if (_.IF(_.OPN("NOTEQ", mailadr, "", "mailadr", null, "STR", null)))
                        {
                            strEmail = _.ADD(_.OPN("ADD", strEmail, mailadr, "strEmail", "mailadr", null, null), ";");
                        }
                    }
                }

            }
            else
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }

            if (_.IF(_.GT(_.NullableNUM(_.INSTR(strEmail, tempmail)), (Int16)0)))
            {
            }
            else
            {
                strEmail = _.OPN("ADD", _.OPN("ADD", tempmail, ";", "tempmail", null, null, null), strEmail, null, "strEmail", null, null);
            }

            if (_.IF(_.OPN("EQ", strEmail, "", "strEmail", null, "STR", null)))
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }
            if (_.IF(_.OPN("EQ", strEmail, "-", "strEmail", null, "STR", null)))
            {
                strEmail = "";
            }
            if (_.IF(_.OPN("EQ", sendmail, "EmailCallerYes", "sendmail", null, "STR", null)))
            {
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v34 => { strEmail = v34; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailSubject").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strSubject, v35 => { strSubject = v35; }));
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", true);
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", false);
            }
            else
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSearchName", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSearchResult", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailCC", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, "");
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "EmailSUAttribute.EmailBody.RAWTEXT", (Int16)0, (Int16)0, (Int16)0, "");
                _.SETm1a0(this, _.NnO(_env.GroupBoxEmail, null), "Disabled", true);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Required", false);
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailSubject, null), "Required", false);
            }

        }
        public void ButtonSearchMail_Click()
        {
            _.CHECKABORT();
            using var procedureFrame8 = _env.EnterProcedure();
            object ConString = null;
            object name = null; /* Undeclared in source */
            object cn2 = null; /* Undeclared in source */
            object rs2 = null; /* Undeclared in source */
            object Data = null; /* Undeclared in source */
            object i = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(ConString), () => ConString, __value => ConString = __value), Local(nameof(name), () => name, __value => name = __value), Local(nameof(cn2), () => cn2, __value => cn2 = __value), Local(nameof(rs2), () => rs2, __value => rs2 = __value), Local(nameof(Data), () => Data, __value => Data = __value), Local(nameof(i), () => i, __value => i = __value));
            //EMail-Adressen leeren
            _.SETm1a0(this, _.NnO(_env.ComboBoxEmailSearchResult, null), "Text", "");
            _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(_env.ComboBoxEmailSearchResult, null), "ResetContent");
            //Name als Suchparameter für Email-Adressen abfragen
            name = _.VAL(_.CALLm1v0(this, _.NnO(_env.TextBoxEmailSearchName, null), "Text"));

            //ConString = "Provider=SQLOLEDB.1;Password=helplinedata;Persist Security Info=True;User ID=helplinedata;Initial Catalog=helpline_data;Data Source=srv01itsm4t"
            ConString = "Provider=SQLOLEDB.1;Password=helplinedata;Persist Security Info=True;User ID=helplinedata;Initial Catalog=helpline_data;Data Source=srv01itsm1";

            //Dim i
            //i = 0

            if (_.IF(_.OPN("NOTEQ", name, "", "Name", null, "STR", null)))
            {
                //------------------------------------------------------------------------------------------------
                //Ermitteln der Email-Adressen auf Bases des eingegebenen Namens
                cn2 = _.CREATEOBJECT("ADODB.Connection");

                //Verbindung öffnen
                _.SETm1a0(this, _.NnO(cn2, "cn2"), "ConnectionString", _.VAL(ConString));
                _.SETm1a0(this, _.NnO(cn2, "cn2"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn2, "cn2"), "Open");

                //SELECT absetzen
                rs2 = _.CREATEOBJECT("ADODB.Recordset");
                rs2 = _.OBJ(_.CALLm1v1(this, _.NnO(cn2, "cn2"), "Execute", _.CONCAT("select email from _EMails where email LIKE '%", name, "%' ORDER BY email")));

                //Daten einlesen
                Data = "";
                while (_.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs2, "rs2"), "eof"))))
                {
                    _.CHECKABORT();
                    //In Variable schreiben
                    i = _.OPN("ADD", i, (Int16)1, "i", null, null, null);
                    _.CALLm1v1(_.STATEMENTCALL(this), _.NnO(_env.ComboBoxEmailSearchResult, null), "AddItem", _.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs2, "rs2"), "fields", (Int16)0), null), "value"));
                    if (_.IF(_.OPN("EQ", i, (Int16)1, "i", null, "NUM", null)))
                    {
                        _.SETm1a0(this, _.NnO(_env.ComboBoxEmailSearchResult, null), "Text", _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs2, "rs2"), "fields", (Int16)0), null), "value")));
                    }
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs2, "rs2"), "movenext");
                }
                //Verbindung schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs2, "rs2"), "close");
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn2, "cn2"), "close");

            }

        }
        public void ButtonTo_Click()
        {
            _.CHECKABORT();
            object email = null; /* Undeclared in source */
            object Recipient = null; /* Undeclared in source */
            object fullemailstring = null; /* Undeclared in source */
            object pos = null; /* Undeclared in source */
            object emailstring = null; /* Undeclared in source */
            email = _.VAL(_.CALLm1v0(this, _.NnO(_env.ComboBoxEmailSearchResult, null), "Text"));
            Recipient = _.VAL(_.CALLm1v0(this, _.NnO(_env.TextBoxEmailTo, null), "Text"));
            if (_.IF(_.OPN("EQ", email, "", "email", null, "STR", null)))
            {
                _.MSGBOX("Bitte eine Email-Adresse auswählen!");
            }
            else
            {
                fullemailstring = _.VAL(_.LEN(email));
                pos = _.VAL(_.INSTR((Int16)1, email, ":", (Int16)1));
                emailstring = _.SUBT(_.CLNG(fullemailstring), _.CLNG(pos));
                email = _.VAL(_.RIGHT(email, _.CLNG(emailstring)));
                if (_.IF(_.OPN("EQ", Recipient, "", "Recipient", null, "STR", null)))
                {
                    Recipient = _.VAL(email);
                }
                else
                {
                    if (_.IF(_.EQ(_.NullableSTR(_.RIGHT(Recipient, (Int16)1)), ";")))
                    {
                        Recipient = _.OPN("ADD", Recipient, email, "Recipient", "email", null, null);
                    }
                    else
                    {
                        Recipient = _.OPN("ADD", _.OPN("ADD", Recipient, ";", "Recipient", null, null, null), email, null, "email", null, null);
                    }
                }
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailTo, null), "Text", _.VAL(Recipient));
            }

        }
        public void ButtonCC_Click()
        {
            _.CHECKABORT();
            object email = null; /* Undeclared in source */
            object RecipientCC = null; /* Undeclared in source */
            object fullemailstring = null; /* Undeclared in source */
            object pos = null; /* Undeclared in source */
            object emailstring = null; /* Undeclared in source */
            email = _.VAL(_.CALLm1v0(this, _.NnO(_env.ComboBoxEmailSearchResult, null), "Text"));
            RecipientCC = _.VAL(_.CALLm1v0(this, _.NnO(_env.TextBoxEmailCC, null), "Text"));
            if (_.IF(_.OPN("EQ", email, "", "email", null, "STR", null)))
            {
                _.MSGBOX("Bitte eine Email-Adresse auswählen!");
            }
            else
            {
                fullemailstring = _.VAL(_.LEN(email));
                pos = _.VAL(_.INSTR((Int16)1, email, ":", (Int16)1));
                emailstring = _.SUBT(_.CLNG(fullemailstring), _.CLNG(pos));
                email = _.VAL(_.RIGHT(email, _.CLNG(emailstring)));
                if (_.IF(_.OPN("EQ", RecipientCC, "", "RecipientCC", null, "STR", null)))
                {
                    RecipientCC = _.VAL(email);
                }
                else
                {
                    if (_.IF(_.EQ(_.NullableSTR(_.RIGHT(RecipientCC, (Int16)1)), ";")))
                    {
                        RecipientCC = _.OPN("ADD", RecipientCC, email, "RecipientCC", "email", null, null);
                    }
                    else
                    {
                        RecipientCC = _.OPN("ADD", _.OPN("ADD", RecipientCC, ";", "RecipientCC", null, null, null), email, null, "email", null, null);
                    }
                }
                _.SETm1a0(this, _.NnO(_env.TextBoxEmailCC, null), "Text", _.VAL(RecipientCC));
            }

        }
        public void ButtonSetAgent1_Click()
        {
            _.CHECKABORT();
            using var procedureFrame9 = _env.EnterProcedure();
            object isreserved = null;
            object agent = null;
            object agentid = null;
            object internalname = null;
            object cn = null; /* Undeclared in source */
            object rs_kwo = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(agentid), () => agentid, __value => agentid = __value), Local(nameof(internalname), () => internalname, __value => internalname = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_kwo), () => rs_kwo, __value => rs_kwo = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Bitte zuerst das Ticket reservieren.");
            }
            else
            {

                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Datenbankverbindung zu helpline_data
                cn = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");

                //Teamname auslesen
                rs_kwo = _.CREATEOBJECT("ADODB.Recordset");
                rs_kwo = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Select name,internalname from vw_agent_to_first_keywordorga where agentid = ", _.CSTR(agent))));
                internalname = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_kwo, "rs_kwo"), "fields", "internalname"), null), "value"));

                //Wert in Schlagwort schreiben
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("Keywords.KeywordOrga").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(internalname, v36 => { internalname = v36; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.TreeKeywordOrga, null), "SelectTreeItem", _.ARGS.Ref(internalname, v37 => { internalname = v37; }));

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kwo, "rs_kwo"), "close");
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                cn = VBScriptConstants.Nothing;

            }

        }
        public void ButtonSetKW_Click()
        {
            _.CHECKABORT();
            using var procedureFrame10 = _env.EnterProcedure();
            object isreserved = null;
            object agent = null;
            object keywordid = null;
            object responsibility = null;
            object kw = null;
            object kwo = null;
            object cn1 = null; /* Undeclared in source */
            object rs_kw = null; /* Undeclared in source */
            object rs_resp = null; /* Undeclared in source */
            object rs_kwkwo = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(keywordid), () => keywordid, __value => keywordid = __value), Local(nameof(responsibility), () => responsibility, __value => responsibility = __value), Local(nameof(kw), () => kw, __value => kw = __value), Local(nameof(kwo), () => kwo, __value => kwo = __value), Local(nameof(cn1), () => cn1, __value => cn1 = __value), Local(nameof(rs_kw), () => rs_kw, __value => rs_kw = __value), Local(nameof(rs_resp), () => rs_resp, __value => rs_resp = __value), Local(nameof(rs_kwkwo), () => rs_kwkwo, __value => rs_kwkwo = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Bitte zuerst das Ticket reservieren.");
            }
            else
            {
                //Aktuellen Agent auslesen
                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Datenbankverbindung zu helpline_replication
                cn1 = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn1, "cn1"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn1, "cn1"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn1, "cn1"), "Open");

                //Teamname auslesen
                rs_kw = _.CREATEOBJECT("ADODB.Recordset");
                rs_kw = _.OBJ(_.CALLm1v1(this, _.NnO(cn1, "cn1"), "Execute", _.CONCAT("Select keywordid from vw_Agent_Emplkeyword where agentid = ", _.CSTR(agent))));
                keywordid = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_kw, "rs_kw"), "fields", "keywordid"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kw, "rs_kw"), "close");

                //Wert in Schlagwort schreiben
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("Keywords.Keyword").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(keywordid, v38 => { keywordid = v38; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.TreeKeyword, null), "SelectTreeItem", _.ARGS.Ref(keywordid, v39 => { keywordid = v39; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.TreeKeyword, null), "ExpandTreeItem", _.ARGS.Ref(keywordid, v40 => { keywordid = v40; }));

                //Responsibility - Ditzingen oder TG - einlesen
                rs_resp = _.CREATEOBJECT("ADODB.Recordset");
                rs_resp = _.OBJ(_.CALLm1v1(this, _.NnO(cn1, "cn1"), "Execute", _.CONCAT("Select responsibility from AgentID_responsibility where agentid = ", _.CSTR(agent))));
                responsibility = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_resp, "rs_resp"), "fields", "responsibility"), null), "value"));
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_resp, "rs_resp"), "close");

                //Keyword einlesen
                kw = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)1));
                if (_.IF(_.OPN("EQ", responsibility, 112545, "responsibility", null, "NUM", null)))
                {
                    //KeywordOrga Wert aus Vergleichstabelle einlesen
                    rs_kwkwo = _.CREATEOBJECT("ADODB.Recordset");
                    rs_kwkwo = _.OBJ(_.CALLm1v1(this, _.NnO(cn1, "cn1"), "Execute", _.CONCAT("Select keywordorga from kw_kwo_mapping where keywordid = ", _.CSTR(kw))));
                    while (_.IF(_.NOT(_.CALLm1v0(this, _.NnO(rs_kwkwo, "rs_kwkwo"), "EOF"))))
                    {
                        _.CHECKABORT();
                        kwo = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_kwkwo, "rs_kwkwo"), "fields", "keywordorga"), null), "value"));
                        _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kwkwo, "rs_kwkwo"), "MoveNext");
                    }
                    if (_.IF(_.NOT(_.OPN("EQ", kwo, "", "kwo", null, "STR", null))))
                    {
                        _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("Keywords.KeywordOrga").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(kwo, v41 => { kwo = v41; }));
                        _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.TreeKeywordOrga, null), "SelectTreeItem", _.ARGS.Ref(kwo, v42 => { kwo = v42; }));
                    }
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_kwkwo, "rs_kwkwo"), "close");
                }
                else
                {
                    //Wert für die TG setzen
                    //Dim tg
                    //tg = HIER TG Value einlesen
                    //hlObj.SetValue "Keywords.KeywordOrga",0,0,0,tg
                    //TreeKeywordOrga.SelectTreeItem tg
                }

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn1, "cn1"), "close");
                cn1 = VBScriptConstants.Nothing;
            }

        }
        public void ButtonResetTo_Click()
        {
            _.CHECKABORT();
            object CaseCallers = null;
            object tempmail = null;
            object CallerCount = null; /* Undeclared in source */
            object Caller = null; /* Undeclared in source */
            object CallerType = null; /* Undeclared in source */
            object mailadr = null; /* Undeclared in source */
            object strEmail = null; /* Undeclared in source */
            CallerCount = (Int16)0;
            CallerCount = _.VAL(_.CALLm1v2(this, _.NnO(_env.hlObj, null), "GetItemCount", (Int16)0, (Int16)130));
            if (_.IF(_.OPN("GT", CallerCount, (Int16)0, "CallerCount", null, "NUM", null)))
            {
                CaseCallers = VBScriptConstants.Nothing;
                CaseCallers = _.VAL(_.CALLm1v4(this, _.NnO(_env.hlObj, null), "GetItems", (Int16)0, _.SUBT((Int16)1), _.SUBT((Int16)1), (Int16)130));
                var enumerationContent5 = _.ENUMERABLE(CaseCallers).GetEnumerator();
                while (true)
                {
                    _.CHECKABORT();
                    if (!enumerationContent5.MoveNext())
                    {
                        Caller = null;
                        break;
                    }
                    Caller = enumerationContent5.Current;
                    CallerType = _.VAL(_.CALLm1v0(this, _.NnO(Caller, "Caller"), "GetType"));
                    if (_.IF(_.OPN("EQ", CallerType, "Employee", "CallerType", null, "STR", null)))
                    {
                        mailadr = "";
                        mailadr = _.VAL(_.CALLm1v5(this, _.NnO(Caller, "Caller"), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                        if (_.IF(_.OPN("NOTEQ", mailadr, "", "mailadr", null, "STR", null)))
                        {
                            strEmail = _.ADD(_.OPN("ADD", strEmail, mailadr, "strEmail", "mailadr", null, null), ";");
                        }
                    }
                }
            }
            else
            {
                strEmail = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonInformation.EmailAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            }

            tempmail = _.VAL(_.CALLm1v0(this, _.NnO(_env.EditEmailAddress, null), "text"));
            if (_.IF(_.GT(_.NullableNUM(_.INSTR(strEmail, tempmail)), (Int16)0)))
            {
            }
            else
            {
                strEmail = _.OPN("ADD", _.OPN("ADD", tempmail, ";", "tempmail", null, null, null), strEmail, null, "strEmail", null, null);
            }

            _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("EmailSUAttribute.EmailTo").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(strEmail, v43 => { strEmail = v43; }));

        }
        public void ButtonEmailPreview_Click()
        {
            _.CHECKABORT();
            const Int16 ForReading = (Int16)1;
            const Int16 ForWriting = (Int16)2;
            const Int16 ForAppending = (Int16)8;
            object OriginDescr = null;
            object Status = null; /* Undeclared in source */
            object HLinkToCase = null; /* Undeclared in source */
            object HTicketID = null; /* Undeclared in source */
            object SubjectCase = null; /* Undeclared in source */
            object LanguageDE = null; /* Undeclared in source */
            object MailTo = null; /* Undeclared in source */
            object z = null; /* Undeclared in source */
            object CounterEmpf = null; /* Undeclared in source */
            object surname = null; /* Undeclared in source */
            object letteraddress = null; /* Undeclared in source */
            object language = null; /* Undeclared in source */
            object editor = null; /* Undeclared in source */
            object MailBody = null; /* Undeclared in source */
            object TTicketID = null; /* Undeclared in source */
            object TStatus = null; /* Undeclared in source */
            object HStatus = null; /* Undeclared in source */
            object LastSUIdx = null; /* Undeclared in source */
            object TEditor = null; /* Undeclared in source */
            object TSubject = null; /* Undeclared in source */
            object Anrede = null; /* Undeclared in source */
            object TSolution = null; /* Undeclared in source */
            object TBeschr = null; /* Undeclared in source */
            object TComplimentary = null; /* Undeclared in source */
            object TSignature = null; /* Undeclared in source */
            object TNoticeTop = null; /* Undeclared in source */
            object Creationdate = null; /* Undeclared in source */
            object Datum = null; /* Undeclared in source */
            object subject = null; /* Undeclared in source */
            object TIntroduction = null; /* Undeclared in source */
            object fso = null; /* Undeclared in source */
            object f = null; /* Undeclared in source */
            object BodyText = null; /* Undeclared in source */
            object TNoticeBottom = null; /* Undeclared in source */
            object DiagnText = null; /* Undeclared in source */
            object TDiagnosis = null; /* Undeclared in source */
            object TResubTime = null; /* Undeclared in source */
            object ResubmissionTime = null; /* Undeclared in source */
            object ResubDatum = null; /* Undeclared in source */
            Status = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.IncidentStatus", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            HLinkToCase = "http://srv01itsm2/helpLinePortal";
            HTicketID = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.REFERENCENUMBER", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            SubjectCase = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailSubject", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            LanguageDE = (Int16)0;
            MailTo = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailTo", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            var loopEnd4 = _.NUM(_.LEN(MailTo));
            var loopStart4 = _.NUM((Int16)1, loopEnd4);
            if (_.StrictLTE(loopStart4, loopEnd4))
            {
                for (z = loopStart4; _.StrictLTE(z, loopEnd4); z = _.ADD(z, (Int16)1))
                {
                    _.CHECKABORT();
                    if (_.IF(_.EQ(_.NullableSTR(_.MID(MailTo, z, (Int16)1)), "@")))
                    {
                        CounterEmpf = _.OPN("ADD", CounterEmpf, (Int16)1, "CounterEmpf", null, null, null);
                    }
                }
            }
            else
            {
                z = loopStart4;
            }
            if (_.IF(_.EQ(_.ISOBJECT(_env.hlCaller), true)))
            {
                surname = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonGeneral.PersonSurname", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                letteraddress = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonGeneral.ShortLetterAddress", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                language = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlCaller, null), "GetValue", "PersonGeneral.Language", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                if (_.IF(_.OPN("NOTEQ", language, "LanguageGerman", "language", null, "STR", null)))
                {
                    LanguageDE = (Int16)(-1);
                }
                else
                {
                    LanguageDE = (Int16)1;
                }
            }
            else
            {
                surname = "Unbekannt/Unknown";
            }
            editor = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "SUINFO.EDITOR", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            //----------------------------------------------------------------------------------------------------------
            //M.Rettig, 14.05.2012 - SU-Email als HTML-Vorschau
            if (_.IF(_.OPN("EQ", Status, "IncidentStatusClosed", "status", null, "STR", null)))
            {

                OriginDescr = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CaseDescription.DescriptionText", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                MailBody = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                //Deutsche Werte
                if (_.IF(_.OPN("GT", LanguageDE, (Int16)0, "LanguageDE", null, "NUM", null)))
                {
                    if (_.IF(_.OPN("EQ", letteraddress, "", "letteraddress", null, "STR", null)))
                    {
                        letteraddress = "Herr/Frau";
                    }

                    //Konstante Werte deutsch setzen
                    TTicketID = "Ticketnummer";
                    TStatus = "Status";
                    HStatus = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentAttribute.IncidentStatus").Val((Int16)7).Val((Int16)0).Ref(LastSUIdx, v44 => { LastSUIdx = v44; }).Val((Int16)0)));
                    TEditor = "Bearbeiter";
                    TSubject = "Betreff:";
                    if (_.IF(_.OPN("GT", CounterEmpf, (Int16)1, "CounterEmpf", null, "NUM", null)))
                    {
                        Anrede = "Sehr geehrte ";
                        surname = "Damen und Herren";
                    }
                    else
                    {
                        Anrede = _.CONCAT("Sehr geehrte(r) ", _.CSTR(letteraddress));
                    }
                    TSolution = "Lösung:";
                    TBeschr = "Ticket-Beschreibung:";
                    TComplimentary = "Mit freundlichen Grüßen,";
                    TSignature = "Ihr Team IT + Prozesse";
                    TNoticeTop = "Bei Rückfragen antworten Sie bitte auf diese Email und verändern Sie den Betreff NICHT!";
                    Creationdate = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "HLOBJECTINFO.CREATIONTIME", (Int16)7, (Int16)0, (Int16)0, (Int16)0));
                    Datum = _.VAL(_.MID(Creationdate, (Int16)1, (Int16)10));
                    subject = _.CONCAT("Lösung zur IT Service Desk Anfrage ", " [#");
                    subject = _.CONCAT(subject, HTicketID, "]", " vom ", Datum);
                    TIntroduction = "Wir möchten Ihnen folgende Lösung übermitteln:";
                }
                else
                {
                    if (_.IF(_.OPN("EQ", letteraddress, "", "letteraddress", null, "STR", null)))
                    {
                        letteraddress = "Mrs./Ms./Mr.";
                    }

                    //Konstante Werte englisch setzen
                    TTicketID = "Ticket number";
                    TStatus = "Status";
                    HStatus = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentAttribute.IncidentStatus").Val((Int16)9).Val((Int16)0).Ref(LastSUIdx, v45 => { LastSUIdx = v45; }).Val((Int16)0)));
                    TEditor = "Editor";
                    TSubject = "Subject:";
                    if (_.IF(_.OPN("GT", CounterEmpf, (Int16)1, "CounterEmpf", null, "NUM", null)))
                    {
                        Anrede = "Dear ";
                        surname = "Sir or Madam";
                    }
                    else
                    {
                        Anrede = _.CONCAT("Dear ", _.CSTR(letteraddress));
                    }
                    TSolution = "Solution:";
                    TBeschr = "Ticket-Description:";
                    TComplimentary = "Best regards,";
                    TSignature = "Your support team IT + Processes";
                    TNoticeTop = "If you have a question or information regarding this ticket please reply to this email and do not change the subject!";
                    Creationdate = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "HLOBJECTINFO.CREATIONTIME", (Int16)9, (Int16)0, (Int16)0, (Int16)0));
                    Datum = _.VAL(_.MID(Creationdate, (Int16)1, (Int16)10));
                    subject = _.CONCAT("Your support request from ", Datum, " with the reference no. [#");
                    subject = _.CONCAT(subject, HTicketID, "]");
                    TIntroduction = "We deliver to you the following solution description:";
                }
                MailBody = _.REPLACE(MailBody, VBScriptConstants.vbCrLf, "<br>");
                OriginDescr = _.REPLACE(OriginDescr, VBScriptConstants.vbCrLf, "<br>");
                fso = _.CREATEOBJECT("Scripting.FileSystemObject");
                //Öffnet das File zum lesen
                f = _.OBJ(_.CALLm1v2(this, _.NnO(fso, "fso"), "OpenTextFile", "C:\\TRUMPF\\helpline\\Emailtemplate.html", ForReading));
                //Liest alle Daten in die Variable BodyText
                BodyText = _.VAL(_.CALLm1v0(this, _.NnO(f, "f"), "ReadAll"));
                BodyText = _.REPLACE(BodyText, "[$NoticeTop$]", TNoticeTop);
                BodyText = _.REPLACE(BodyText, "[$Ticket-ID_Titel$]", TTicketID);
                BodyText = _.REPLACE(BodyText, "[$TicketID$]", HTicketID);
                BodyText = _.REPLACE(BodyText, "[$Ticketstatus_Titel$]", TStatus);
                BodyText = _.REPLACE(BodyText, "[$Ticketstatus$]", HStatus);
                BodyText = _.REPLACE(BodyText, "[$Editor_Titel$]", TEditor);
                BodyText = _.REPLACE(BodyText, "[$Editor$]", editor);
                BodyText = _.REPLACE(BodyText, "[$CaseSubject_Titel$]", TSubject);
                BodyText = _.REPLACE(BodyText, "[$CaseSubject$]", SubjectCase);
                BodyText = _.REPLACE(BodyText, "[$LinktoCase_Titel$]", HLinkToCase);
                BodyText = _.REPLACE(BodyText, "[$Salutation$]", Anrede);
                BodyText = _.REPLACE(BodyText, "[$LastnameUser$]", _.CSTR(surname));
                BodyText = _.REPLACE(BodyText, "[$Introduction$]", TIntroduction);
                BodyText = _.REPLACE(BodyText, "[$CaseSolution_Titel$]", TSolution);
                BodyText = _.REPLACE(BodyText, "[$CaseSolution$]", MailBody);
                BodyText = _.REPLACE(BodyText, "[$CaseDescription_Titel$]", TBeschr);
                BodyText = _.REPLACE(BodyText, "[$CaseDescription$]", OriginDescr);
                BodyText = _.REPLACE(BodyText, "[$ComplimentaryClose$]", TComplimentary);
                BodyText = _.REPLACE(BodyText, "[$Signature$]", TSignature);
                BodyText = _.REPLACE(BodyText, "[$NoticeBottom$]", TNoticeBottom);
                //Schließt das File
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(f, "f"), "Close");
                f = VBScriptConstants.Nothing;
                fso = VBScriptConstants.Nothing;
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("CaseGeneral.SummaryHTML.RAWTEXT").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(BodyText, v46 => { BodyText = v46; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("CaseGeneral.SummaryHTML.TEXTVALUE").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(BodyText, v47 => { BodyText = v47; }));
            }
            else
            {
                DiagnText = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "EmailSUAttribute.EmailBody.TEXTVALUE", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                if (_.IF(_.OPN("EQ", LanguageDE, (Int16)1, "LanguageDE", null, "NUM", null)))
                {
                    if (_.IF(_.OPN("EQ", letteraddress, "", "letteraddress", null, "STR", null)))
                    {
                        letteraddress = "Herr/Frau";
                    }

                    //Konstante Werte deutsch setzen
                    TTicketID = "Ticketnummer";
                    TStatus = "Status";
                    HStatus = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentAttribute.IncidentStatus").Val((Int16)7).Val((Int16)0).Ref(LastSUIdx, v48 => { LastSUIdx = v48; }).Val((Int16)0)));
                    TEditor = "Bearbeiter";
                    TSubject = "Betreff:";
                    if (_.IF(_.OPN("GT", CounterEmpf, (Int16)1, "CounterEmpf", null, "NUM", null)))
                    {
                        Anrede = "Sehr geehrte ";
                        surname = "Damen und Herren";
                    }
                    else
                    {
                        Anrede = _.CONCAT("Sehr geehrte(r) ", _.CSTR(letteraddress));
                    }
                    TDiagnosis = "Zwischenbescheid";
                    TResubTime = "Wiedervorlagedatum:";
                    TComplimentary = "Mit freundlichen Grüßen,";
                    TSignature = "Ihr Team IT + Prozesse";
                    TNoticeTop = "Bei Rückfragen antworten Sie bitte auf diese Email und verändern Sie den Betreff NICHT!";

                    //Hier wird die Betreffzeile erstellt
                    //The subject field is entered here
                    Creationdate = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "HLOBJECTINFO.CREATIONTIME", (Int16)7, (Int16)0, (Int16)0, (Int16)0));
                    Datum = _.VAL(_.MID(Creationdate, (Int16)1, (Int16)10));
                    ResubmissionTime = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESUBMISSIONTIME", (Int16)7, (Int16)0, (Int16)0, (Int16)0));
                    if (_.IF(_.OPN("NOTEQ", ResubmissionTime, "", "ResubmissionTime", null, "STR", null)))
                    {
                        if (_.IF(_.GT(_.NullableNUM(_.DATEDIFF("d", _.NOW(), ResubmissionTime)), (Int16)0)))
                        {
                            //If ResubmissionTime > Now Then
                            ResubDatum = _.VAL(_.MID(ResubmissionTime, (Int16)1, (Int16)10));
                        }
                        else
                        {
                            ResubDatum = "";
                        }
                    }
                    subject = _.CONCAT("Zwischenbescheid zur IT Service Desk Anfrage ", " [#");
                    subject = _.CONCAT(subject, HTicketID, "]", " vom ", Datum);
                    TIntroduction = "Wir möchten Ihnen folgende Nachricht übermitteln:";
                }
                else
                {
                    if (_.IF(_.OPN("EQ", letteraddress, "", "letteraddress", null, "STR", null)))
                    {
                        letteraddress = "Mrs./Ms./Mr.";
                    }

                    //Konstante Werte englisch setzen
                    TTicketID = "Ticket number";
                    TStatus = "Status";
                    HStatus = _.VAL(_.CALLm1argp(this, _.NnO(_env.hlObj, null), "GetValue", _.ARGS.Val("IncidentAttribute.IncidentStatus").Val((Int16)9).Val((Int16)0).Ref(LastSUIdx, v49 => { LastSUIdx = v49; }).Val((Int16)0)));
                    TEditor = "Editor";
                    TSubject = "Subject:";
                    if (_.IF(_.OPN("GT", CounterEmpf, (Int16)1, "CounterEmpf", null, "NUM", null)))
                    {
                        Anrede = "Dear ";
                        surname = "Sir or Madam";
                    }
                    else
                    {
                        Anrede = _.CONCAT("Dear ", _.CSTR(letteraddress));
                    }

                    TDiagnosis = "Intermediate Reply";
                    TResubTime = "Resubmissiontime:";
                    TComplimentary = "Best regards,";
                    TSignature = "Your support team IT + Processes";
                    TNoticeTop = "If you have a question or information regarding this ticket please reply to this email and do not change the subject!";

                    //Hier wird die Betreffzeile erstellt
                    //The subject field is entered here
                    Creationdate = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "HLOBJECTINFO.CREATIONTIME", (Int16)9, (Int16)0, (Int16)0, (Int16)0));
                    Datum = _.VAL(_.MID(Creationdate, (Int16)1, (Int16)10));
                    ResubmissionTime = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESUBMISSIONTIME", (Int16)9, (Int16)0, (Int16)0, (Int16)0));
                    if (_.IF(_.OPN("NOTEQ", ResubmissionTime, "", "ResubmissionTime", null, "STR", null)))
                    {
                        if (_.IF(_.GT(_.NullableNUM(_.DATEDIFF("d", _.NOW(), ResubmissionTime)), (Int16)0)))
                        {
                            //If ResubmissionTime > Now Then
                            ResubDatum = _.VAL(_.MID(ResubmissionTime, (Int16)1, (Int16)10));
                        }
                        else
                        {
                            ResubDatum = "";
                        }
                    }
                    subject = _.CONCAT("Your support request from ", Datum, " with the reference no. [#");
                    subject = _.CONCAT(subject, HTicketID, "]");
                    TIntroduction = "We deliver to you the following processing description:";
                }

                //Const ForReading = 1, ForWriting = 2, ForAppending = 8
                fso = _.CREATEOBJECT("Scripting.FileSystemObject");
                //Öffnet das File zum lesen
                f = _.OBJ(_.CALLm1v2(this, _.NnO(fso, "fso"), "OpenTextFile", "C:\\TRUMPF\\helpLine\\IntermediateReply.html", ForReading));
                //Liest alle Daten in die Variable BodyText
                BodyText = _.VAL(_.CALLm1v0(this, _.NnO(f, "f"), "ReadAll"));
                BodyText = _.REPLACE(BodyText, "[$NoticeTop$]", TNoticeTop);
                BodyText = _.REPLACE(BodyText, "[$Ticket-ID_Titel$]", TTicketID);
                BodyText = _.REPLACE(BodyText, "[$TicketID$]", HTicketID);
                BodyText = _.REPLACE(BodyText, "[$Ticketstatus_Titel$]", TStatus);
                BodyText = _.REPLACE(BodyText, "[$Ticketstatus$]", HStatus);
                BodyText = _.REPLACE(BodyText, "[$Editor_Titel$]", TEditor);
                BodyText = _.REPLACE(BodyText, "[$Editor$]", editor);
                BodyText = _.REPLACE(BodyText, "[$CaseSubject_Titel$]", TSubject);
                BodyText = _.REPLACE(BodyText, "[$CaseSubject$]", SubjectCase);
                BodyText = _.REPLACE(BodyText, "[$LinktoCase_Titel$]", HLinkToCase);
                BodyText = _.REPLACE(BodyText, "[$Salutation$]", Anrede);
                BodyText = _.REPLACE(BodyText, "[$LastnameUser$]", _.CSTR(surname));
                BodyText = _.REPLACE(BodyText, "[$Introduction$]", TIntroduction);
                BodyText = _.REPLACE(BodyText, "[$CaseInformation_Titel$]", TDiagnosis);
                BodyText = _.REPLACE(BodyText, "[$CaseInformation$]", DiagnText);
                if (_.IF(_.OPN("NOTEQ", ResubDatum, "", "ResubDatum", null, "STR", null)))
                {
                    BodyText = _.REPLACE(BodyText, "[$ResubmissionTime_Titel$]", TResubTime);
                    BodyText = _.REPLACE(BodyText, "[$ResubmissionTime$]", ResubDatum);
                }
                else
                {
                    BodyText = _.REPLACE(BodyText, "[$ResubmissionTime_Titel$]", "");
                    BodyText = _.REPLACE(BodyText, "[$ResubmissionTime$]", "");
                }
                BodyText = _.REPLACE(BodyText, "[$ComplimentaryClose$]", TComplimentary);
                BodyText = _.REPLACE(BodyText, "[$Signature$]", TSignature);
                //Schließt das File
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(f, "f"), "Close");
                f = VBScriptConstants.Nothing;
                fso = VBScriptConstants.Nothing;
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("CaseGeneral.SummaryHTML.RAWTEXT").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(BodyText, v50 => { BodyText = v50; }));
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("CaseGeneral.SummaryHTML.TEXTVALUE").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(BodyText, v51 => { BodyText = v51; }));
            }

        }
        public void ButtonSaveKW_Click()
        {
            _.CHECKABORT();
            using var procedureFrame11 = _env.EnterProcedure();
            object isreserved = null;
            object agent = null;
            object personid = null;
            object keywordid = null;
            object cn1 = null; /* Undeclared in source */
            object rs_person = null; /* Undeclared in source */
            object cn = null; /* Undeclared in source */
            object rs_kw = null; /* Undeclared in source */
            using var _scope = CreateProcedureScope(Local(nameof(isreserved), () => isreserved, __value => isreserved = __value), Local(nameof(agent), () => agent, __value => agent = __value), Local(nameof(personid), () => personid, __value => personid = __value), Local(nameof(keywordid), () => keywordid, __value => keywordid = __value), Local(nameof(cn1), () => cn1, __value => cn1 = __value), Local(nameof(rs_person), () => rs_person, __value => rs_person = __value), Local(nameof(cn), () => cn, __value => cn = __value), Local(nameof(rs_kw), () => rs_kw, __value => rs_kw = __value));
            isreserved = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
            if (_.IF(_.OPN("EQ", isreserved, "", "isreserved", null, "STR", null)))
            {
                _.MSGBOX("Bitte zuerst das Ticket reservieren.");
            }
            else
            {

                agent = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "CASEINFO.RESERVEDBY", (Int16)0, (Int16)0, (Int16)0, (Int16)1));

                //Datenbankverbindung zu helpline_replication
                cn1 = _.CREATEOBJECT("ADODB.Connection");
                _.SETm1a0(this, _.NnO(cn1, "cn1"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinereplication;Persist Security Info=True;User ID=helplinereplication;Initial Catalog=helpline_replication;Data Source=srv01itsm2");
                _.SETm1a0(this, _.NnO(cn1, "cn1"), "ConnectionTimeout", (Int16)10);
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn1, "cn1"), "Open");

                //Keyword einlesen und in Datenbank ablegen
                keywordid = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)1));
                if (_.IF(_.GT(_.NullableNUM(_.CDBL(keywordid)), (Int16)0)))
                {
                    //Personid über AgentID ermitteln
                    rs_person = _.CREATEOBJECT("ADODB.Recordset");
                    rs_person = _.OBJ(_.CALLm1v1(this, _.NnO(cn1, "cn1"), "Execute", _.CONCAT("Select personid from vw_Agent_Emplkeyword where agentid = ", _.CSTR(agent))));
                    personid = _.VAL(_.CALLm1v0(this, _.NnO(_.CALLm1v1(this, _.NnO(rs_person, "rs_person"), "fields", "personid"), null), "value"));
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(rs_person, "rs_person"), "close");

                    //Datenbankverbindung zu helpline_data
                    cn = _.CREATEOBJECT("ADODB.Connection");
                    _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionString", "Provider=SQLOLEDB.1;Password=helplinedata;Persist Security Info=True;User ID=helplinedata;Initial Catalog=helpline_data;Data Source=srv01itsm2");
                    _.SETm1a0(this, _.NnO(cn, "cn"), "ConnectionTimeout", (Int16)10);
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "Open");
                    //Keyword schreiben
                    rs_kw = _.CREATEOBJECT("ADODB.Recordset");
                    rs_kw = _.OBJ(_.CALLm1v1(this, _.NnO(cn, "cn"), "Execute", _.CONCAT("Update dbo.emplkeywords set keyword = ", _.CDBL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "Keywords.Keyword", (Int16)0, (Int16)0, (Int16)0, (Int16)1)), " where personid = ", _.CSTR(personid))));
                    //Datenbank schließen
                    //rs_kw.close
                    _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn, "cn"), "close");
                    cn = VBScriptConstants.Nothing;
                }
                else
                {
                    _.MSGBOX("Please select a keyword first.");
                }

                //Datenbankverbindung zu helpline_replication schließen
                _.CALLm1v0(_.STATEMENTCALL(this), _.NnO(cn1, "cn1"), "close");
                cn1 = VBScriptConstants.Nothing;

            }

        }
        public void EditSubjectCase_ondatachange()
        {
            _.CHECKABORT();
            object Text = null;
            if (_.IF(_.INSTR((Int16)1, _.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text"), "Notfalltransport_SAP", VBScriptConstants.vbTextCompare)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }

            if (_.IF(_.INSTR((Int16)1, _.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text"), "Systemänderbarkeit_SAP", VBScriptConstants.vbTextCompare)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }

            if (_.IF(_.INSTR((Int16)1, _.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text"), "#Prio 1 Incident# ", VBScriptConstants.vbTextCompare)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }
            if (_.IF(_.INSTR((Int16)1, _.CALLm1v0(this, _.NnO(_env.EditSubjectCase, null), "Text"), "Debugg_Modus_SAP", VBScriptConstants.vbTextCompare)))
            {
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseProblem, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboBoxEmailCaller, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseDiagnosis, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.KeywordTree, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.Attachment, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.CaseAttributes, null), "Disabled", false);
                _.SETm1a0(this, _.NnO(_env.ComboIncidentStatus, null), "Disabled", false);
            }

        }
        public void ButtonActionItemsAdd_Click()
        {
            _.CHECKABORT();
            object textdata = null;
            object texttemp = null;
            if (_.IF(_.EQ(_.NullableSTR(_.CALLm1v0(this, _.NnO(_env.TextBoxActionItemsInput, null), "Text")), "")))
            {
                _.MSGBOX("Input value is missing.");
            }
            else
            {
                texttemp = _.VAL(_.CALLm1v0(this, _.NnO(_env.TextBoxActionItemsInput, null), "Text"));
                textdata = _.VAL(_.CALLm1v5(this, _.NnO(_env.hlObj, null), "GetValue", "IncidentAttribute.ActionItems", (Int16)0, (Int16)0, (Int16)0, (Int16)0));
                if (_.IF(_.NOT(_.OPN("EQ", textdata, "", "textdata", null, "STR", null))))
                {
                    textdata = _.CONCAT(textdata, _.CHR((Int16)10), texttemp);
                }
                else
                {
                    textdata = _.VAL(texttemp);
                }
                _.CALLm1argp(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", _.ARGS.Val("IncidentAttribute.ActionItems").Val((Int16)0).Val((Int16)0).Val((Int16)0).Ref(textdata, v52 => { textdata = v52; }));
            }

        }
        public void ButtonActionItemsDel_Click()
        {
            _.CHECKABORT();
            object delete = null;
            delete = _.VAL(_.MSGBOX("Delete all action items permanently?", (Int16)4, "Delete Action Items"));
            if (_.IF(_.OPN("EQ", delete, (Int16)6, "delete", null, "NUM", null)))
            {
                _.CALLm1v5(_.STATEMENTCALL(this), _.NnO(_env.hlObj, null), "SetValue", "IncidentAttribute.ActionItems", (Int16)0, (Int16)0, (Int16)0, "");
            }

        }
    }
    public sealed class EnvironmentReferences : EnvironmentReferencesBase
    {
        public object Asset { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object Attachment { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object AttachmentControlATTACHMENT { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object AttachmentControlATTACHMENT1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object AttachmentControlATTACHMENT2 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object b_template_change { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object b_template_delete { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object b_template_load { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object b_template_save { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonActionItemsAdd { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonActionItemsDel { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonCC { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonDiscovery { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonEmailPreview { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonResetTo { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonSaveKW { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonSCCMRemote { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonSearchMail { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonSetAgent { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonSetKW { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonShowOverView { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ButtonTo { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object CaseAttributes { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object CaseDiagnosis { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object CaseProblem { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object cb_template_load { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object CheckBoxPUBLISHED { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object CheckBoxStandby1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboBoxEmailCaller { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboBoxEmailSearchResult { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboFunctionalRange { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboImpact { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboIncidentStatus { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboLevel { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboPriority { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboProductionalRelevanz { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboRequestType { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComboVIPStatus { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComplexText1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComplexTextEmailBody { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object ComplexTextSummaryHTML { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object DateTimeControlFailureend1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object DateTimeControlFailurestart1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditAssetModel { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditCinumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditDiagnosis { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditEmailAddress { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditGivenName { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditHostname { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditIncStatus { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditOrganisation { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditPhoneNumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditProblem { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditResubmissionTime { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditSubjectCase { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object EditSurname { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object Formular1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object gb_Templater { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object gb_vorgaenge_background { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object gb_vorgaenge_background1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBox2 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBoxChanges1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBoxChangesTree { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBoxChangesTree1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBoxEmail { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object GroupBoxNotifications { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object hlCaller { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object hlObj { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object hlProduct { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object hlSession { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object InfoArea { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object InfoReferenceNumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object InfoRegistrationtime { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object KeywordTree { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object l_template { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object l_templateID { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelActionItems { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelAffectedArea { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelAssetModel { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelCinumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEDITOR { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailAddress { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailBody { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailCaller1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailCC { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailFrom { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailSearchName { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailSearchResult { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailSubject { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelEmailTo { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelFailureend1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelFailurestart1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelFunctionalRange { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelGivenName { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelHostname { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelImpact { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelInfoRegistrationtime { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelLevel { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelPhoneNumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelPriority { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelProductionalRelevanz { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelREFERENCENUMBER { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelRequestType { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelResubmissionTime { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelRoomNumber { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelSubjectCase { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelSurname { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object LabelVIPStatus { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object model { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object Person { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object SearchAsset { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object SearchCaller { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object SUNavigator1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object SUNavigator2 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabCombinedCases { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabCustomer { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableAssetCases { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableCaseFolder1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableControl1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableControl2 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableDelegatedCases1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableMainUser { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableParentCase1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableProduct { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TableRequesterCases { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabOverview { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabPageChanges { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabPageEmail { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabPageSolution { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TabRequesterCases { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object Tabs { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxActionItemsData { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxActionItemsInput { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxAffectedArea { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxCREATIONTIME { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEDITOR { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEmailCC { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEmailFrom { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEmailSearchName { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEmailSubject { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxEmailTo { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TextBoxSolutionText { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TreeKeyword { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TreeKeywordOrga { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TreeSelControlKeywordNotification { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
        public object TreeSelControlKeywordtask1 { get => GetExternalReferenceAsObject(); internal set => RestoreExternalReferenceAsObject(value); }
    }
}
