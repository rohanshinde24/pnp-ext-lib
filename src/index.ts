/* eslint-disable @typescript-eslint/explicit-function-return-type */
import {
  IExtensibilityLibrary,
  ISuggestionProviderDefinition,
} from "@pnp/modern-search-extensibility";
import { ServiceKey } from "@microsoft/sp-core-library";
import { SiteDocsSuggestionsProvider } from "./libraries/searchExtLib/providers/SiteDocsSuggestionsProvider";

export default class SearchExtLib implements IExtensibilityLibrary {
  public getCustomSuggestionProviders(): ISuggestionProviderDefinition[] {
    return [
      {
        name: "USC NLP Suggestions",
        key: "SiteDocsSuggestionsProvider",
        description:
          "Type-ahead suggestions for FAQs/Training/Reports/Glossary",
        serviceKey: ServiceKey.create(
          "USC:SiteDocsSuggestionsProvider",
          SiteDocsSuggestionsProvider
        ),
      },
    ];
  }
  public getCustomDataSources() {
    return [];
  }
  public getCustomLayouts() {
    return [];
  }
  public getCustomQueryModifiers() {
    return [];
  }
  public getCustomWebComponents() {
    return [];
  }
  public registerHandlebarsCustomizations() {
    /* no-op */
  }
  public invokeCardAction() {
    /* no-op */
  }
  public name(): string {
    return "SearchExtLib";
  }
}

// // export { SearchExtLibLibrary } from './libraries/searchExtLib/SearchExtLibLibrary';
// import {
//   IExtensibilityLibrary,
//   ISuggestionProviderDefinition,
// } from "@pnp/modern-search-extensibility";
// import { ServiceKey } from "@microsoft/sp-core-library";
// import { SiteDocsSuggestionsProvider } from "./libraries/searchExtLib/providers/SiteDocsSuggestionsProvider";

// export default class SearchExtLib implements IExtensibilityLibrary {
//   public getCustomSuggestionProviders(): ISuggestionProviderDefinition[] {
//     return [
//       {
//         name: "Site documents (type-ahead)",
//         key: "SiteDocsSuggestionsProvider",
//         description: "Suggests documents from the current site while typing",
//         serviceKey: ServiceKey.create(
//           "MyOrg:SiteDocsSuggestionsProvider",
//           SiteDocsSuggestionsProvider
//         ),
//       },
//     ];
//   }

//   // no other extensions for now
//   public getCustomDataSources() {
//     return [];
//   }
//   public getCustomLayouts() {
//     return [];
//   }
//   public getCustomQueryModifiers() {
//     return [];
//   }
//   public getCustomWebComponents() {
//     return [];
//   }
//   public registerHandlebarsCustomizations() {
//     /* no-op */
//   }
//   public invokeCardAction() {
//     /* no-op */
//   }
//   public name() {
//     return "SearchExtLib";
//   }
// }
