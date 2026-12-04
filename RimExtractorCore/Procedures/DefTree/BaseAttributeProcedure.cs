using System.Xml.Linq;
using RimExtractorCore.Procedures;
using RimExtractorCore.DefTreeSimulator;

namespace RimExtractorCore.DefTreeSimulator.Procedures;

/// <summary>림월드 어셈블리의 번역 태그 등록 상태를 보완하기 위한 프로시저입니다.</summary>
public class BaseAttributeProcedure : IDefTreeProcedure
{
    public string Name => "바닐라 보완 프로시저";

    /// <summary>어셈블리 정보 취합 직후에 실행됩니다.</summary>
    public void PostPrePile(XDocument Let)
    {
        // AbilityDef
        Let.BanDefProperty("AbilityDef","warmupMoteSocialSymbol");
        Let.BanDefProperty("AbilityDef","cachedTargets");
        Let.BanDefProperty("AbilityDef","cachedTooltip");
        Let.BanDefProperty("AbilityDef","psyfocusCostPercent");
        Let.BanDefProperty("AbilityDef","psyfocusCostPercentMax");
        
        Let.BanDefProperty("CultureDef","iconPath");
        
        Let.BanDefProperty("FactionDef","royalTitleTags");
        
        Let.BanDefProperty("HeadTypeDef","graphicPath");
        
        // HediffDef
        Let.BanDefProperty("HediffDef", "descriptionCached");
        Let.BanDefProperty("HediffDef", "tags");
        Let.BanDefProperty("HediffDef", "removeWithTags");
        
        // PreceptDef
        Let.BanDefProperty("PreceptDef", "iconPath");
        Let.BanDefProperty("PreceptDef", "roleTags");
        
        // RecipeDef
        Let.BanDefProperty("RecipeDef", "incompatibleWithHediffTags");
        
        // ThingDef
        Let.BanDefProperty("ThingDef", "extraInspectStringKey");
        Let.BanDefProperty("ThingDef", "ideoDesireDisallowedFactionCategoryTags");
        Let.BanDefProperty("ThingDef", "replaceTags");
        
        // ApparelProperties
        Let.BanTypeProperty("ApparelProperties","ideoDesireAllowedFactionCategoryTags");
        Let.BanTypeProperty("ApparelProperties","ideoDesireDisallowedFactionCategoryTags");
        
        Let.BanTypeProperty("BodyTypeGraphicData","texturePath");
        
        // CompProperties_Explosive
        Let.BanTypeProperty("CompProperties_Explosive","extraInspectStringKey");
        
        Let.BanTypeProperty("DeityPreset","iconPath");
        
        // SkyfallerProperties
        Let.BanTypeProperty("SkyfallerProperties","shadow");
        
        Let.BanTypeProperty("TagFilter","tags");
        
        Let.BanTypeProperty("VerbProperties","commandIcon");
        
        Let.BanTypeProperty("ScenPart_PlanetLayer","tag");
        
        Let.BanTypeProperty("CostListForDifficulty","difficultyVar");

    }
    
    /// <summary>가상 림월드 모델 생성 완료 후 실행됩니다.</summary>
    public void PostCreateTree(DefSnapshot Let)
    {
        Let.BanDef("SoundDef");
        Let.BanDef("AbilityGroupDef");
        Let.BanDef("FleckDef");
    }
}