import { BrandModel } from "../../../models/BrandModel";
import { ConfigItem } from "../../../models/ConfigModel";
import { DepartmentModel } from "../../../models/DepartmentModel";
import { StandardModel } from "../../../models/StandardModel";

export interface IRotanaBrandStandardState {
    configItems: Array<ConfigItem>;
    brandListItems: Array<BrandModel>;
    departMentListItems: Array<DepartmentModel>;
    standardListItems: Array<StandardModel>;
    bannerTitle:string;
    bannerDescription:string;
    hotelsTitle:string;
    hotelsDescription:string;
    loading:boolean;
}