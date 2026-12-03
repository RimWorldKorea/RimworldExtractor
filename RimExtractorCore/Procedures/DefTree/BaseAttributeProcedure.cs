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
        
        // HediffDef
        Let.BanDefProperty("HediffDef", "descriptionCached");
        Let.BanDefProperty("HediffDef", "tags");
        Let.BanDefProperty("HediffDef", "removeWithTags");
        
        // RecipeDef
        Let.BanDefProperty("RecipeDef", "incompatibleWithHediffTags");
        
        // ThingDef
        Let.BanDefProperty("ThingDef", "extraInspectStringKey");
        Let.BanDefProperty("ThingDef", "ideoDesireDisallowedFactionCategoryTags");
        
        // PreceptDef
        Let.BanDefProperty("PreceptDef", "iconPath");
        Let.BanDefProperty("PreceptDef", "roleTags");

        // ApparelProperties
        Let.BanTypeProperty("ApparelProperties","ideoDesireAllowedFactionCategoryTags");
        Let.BanTypeProperty("ApparelProperties","ideoDesireDisallowedFactionCategoryTags");
        
        // CompProperties_Explosive
        Let.BanTypeProperty("CompProperties_Explosive","extraInspectStringKey");
        
        // SkyfallerProperties
        Let.BanTypeProperty("SkyfallerProperties","shadow");
    }
    
    /// <summary>가상 림월드 모델 생성 완료 후 실행됩니다.</summary>
    public void PostCreateTree(DefSnapshot Let)
    {
        Let.BanDef("SoundDef");
        Let.BanDef("AbilityGroupDef");
        Let.BanDef("FleckDef");
    }
}