import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  resolveDisplayLanguage,
  type DisplayLanguageSetting,
  type SupportedDisplayLanguage,
} from "./display-language";

export type UiMessageKey =
  | "language.auto"
  | "language.english"
  | "language.french"
  | "language.englishUnitedStates"
  | "language.frenchFrance"
  | "settings.title"
  | "settings.dialogLabel"
  | "settings.close"
  | "settings.locale"
  | "settings.displayLanguage"
  | "settings.functionLanguage"
  | "settings.defaultCurrency"
  | "settings.dateOrder"
  | "settings.decimalSeparator"
  | "settings.thousandsSeparator"
  | "settings.separatorDefaultsHint"
  | "settings.cancel"
  | "settings.apply"
  | "toolbar.undo"
  | "toolbar.redo"
  | "toolbar.copy"
  | "toolbar.cut"
  | "toolbar.paste"
  | "toolbar.pasteUnavailableWhileEditing"
  | "toolbar.pasteSpecial"
  | "toolbar.pasteSpecialUnavailableWhileEditing"
  | "toolbar.pasteSpecialRequiresCopiedSelection"
  | "toolbar.pasteSpecialOptions"
  | "toolbar.pasteSpecial.values"
  | "toolbar.pasteSpecial.formats"
  | "toolbar.pasteSpecial.formulas"
  | "toolbar.pasteSpecial.columnWidths"
  | "toolbar.textColor"
  | "toolbar.textColorOptions"
  | "toolbar.useTextColor"
  | "toolbar.textColorMoreColors"
  | "toolbar.backgroundColor"
  | "toolbar.backgroundColorOptions"
  | "toolbar.useBackgroundColor"
  | "toolbar.backgroundColorMoreColors"
  | "toolbar.customColors"
  | "toolbar.moreColors"
  | "toolbar.reset"
  | "toolbar.clearFormatting"
  | "toolbar.settings"
  | "sheet.add"
  | "sheet.deleteConfirm"
  | "autocomplete.function"
  | "autocomplete.name"
  | "autocomplete.suggestions"
  | "contextMenu.cellActions"
  | "contextMenu.rowActions"
  | "contextMenu.columnActions"
  | "contextMenu.clearContent"
  | "contextMenu.createFilter"
  | "contextMenu.filterByCellValue"
  | "contextMenu.clearFilter"
  | "contextMenu.hideRows"
  | "contextMenu.showHiddenRows"
  | "contextMenu.insertRowsAbove"
  | "contextMenu.insertRowsBelow"
  | "contextMenu.deleteRows"
  | "contextMenu.hideColumns"
  | "contextMenu.showHiddenColumns"
  | "contextMenu.insertColumnsLeft"
  | "contextMenu.insertColumnsRight"
  | "contextMenu.deleteColumns"
  | "filterMenu.options"
  | "filterMenu.optionsForColumn"
  | "filterMenu.columnButton"
  | "filterMenu.blanks"
  | "filterMenu.noValues"
  | "filterMenu.searchLabel"
  | "filterMenu.searchPlaceholder"
  | "filterMenu.sortAscending"
  | "filterMenu.sortDescending"
  | "filterMenu.sortSection"
  | "filterMenu.filterSection"
  | "filterMenu.byColor"
  | "filterMenu.cellColor"
  | "filterMenu.textColor"
  | "filterMenu.sortColorChoices"
  | "filterMenu.filterColorChoices"
  | "filterMenu.cellColorChoices"
  | "filterMenu.textColorChoices"
  | "filterMenu.sortByColorOption"
  | "filterMenu.filterByColorOption"
  | "filterMenu.chooseOne"
  | "filterMenu.valuePlaceholder"
  | "filterMenu.and"
  | "filterMenu.or"
  | "filterMenu.autoApply"
  | "filterMenu.applyFilter"
  | "filterMenu.clearFilter"
  | "filterMenu.selectAllCheckbox"
  | "filterMenu.equals"
  | "filterMenu.doesNotEqual"
  | "filterMenu.greaterThan"
  | "filterMenu.greaterThanOrEqual"
  | "filterMenu.lessThan"
  | "filterMenu.lessThanOrEqual"
  | "filterMenu.blank"
  | "filterMenu.nonBlank"
  | "filterMenu.beginsWith"
  | "filterMenu.doesNotBeginWith"
  | "filterMenu.endsWith"
  | "filterMenu.doesNotEndWith"
  | "filterMenu.contains"
  | "filterMenu.doesNotContain"
  | "filterMenu.operatorLabel"
  | "filterMenu.valueLabel"
  | "filterMenu.autoApplyLabel"
  | "filterMenu.selectAll"
  | "filterMenu.clearSelection"
  | "filterMenu.cancel"
  | "filterMenu.apply"
  | "filterMenu.selectionSummary"
  | "filterMenu.allValuesShown"
  | "filterMenu.filteredSelectionReady"
  | "filterMenu.noMatches"
  | "common.autoCurrent"
  | "common.none"
  | "common.space";

type UiMessageValues = Record<string, string | number>;

const UI_MESSAGES: Record<SupportedDisplayLanguage, Record<UiMessageKey, string>> = {
  en: {
    "language.auto": "Auto",
    "language.english": "English",
    "language.french": "French",
    "language.englishUnitedStates": "English (United States)",
    "language.frenchFrance": "French (France)",
    "settings.title": "Settings",
    "settings.dialogLabel": "Global settings",
    "settings.close": "Close",
    "settings.locale": "Locale",
    "settings.displayLanguage": "Display language",
    "settings.functionLanguage": "Function language",
    "settings.defaultCurrency": "Default currency",
    "settings.dateOrder": "Date order",
    "settings.decimalSeparator": "Decimal separator",
    "settings.thousandsSeparator": "Thousands separator",
    "settings.separatorDefaultsHint": "Leave separator fields empty to follow the locale defaults.",
    "settings.cancel": "Cancel",
    "settings.apply": "Apply",
    "toolbar.undo": "Undo",
    "toolbar.redo": "Redo",
    "toolbar.copy": "Copy",
    "toolbar.cut": "Cut",
    "toolbar.paste": "Paste",
    "toolbar.pasteUnavailableWhileEditing": "Paste is unavailable while editing",
    "toolbar.pasteSpecial": "Paste special",
    "toolbar.pasteSpecialUnavailableWhileEditing": "Paste special is unavailable while editing",
    "toolbar.pasteSpecialRequiresCopiedSelection": "Paste special requires a copied selection",
    "toolbar.pasteSpecialOptions": "Paste special options",
    "toolbar.pasteSpecial.values": "Values",
    "toolbar.pasteSpecial.formats": "Formats",
    "toolbar.pasteSpecial.formulas": "Formulas",
    "toolbar.pasteSpecial.columnWidths": "Column widths",
    "toolbar.textColor": "Text color",
    "toolbar.textColorOptions": "Text color options",
    "toolbar.useTextColor": "Use text color {{color}}",
    "toolbar.textColorMoreColors": "Text color more colors",
    "toolbar.backgroundColor": "Background color",
    "toolbar.backgroundColorOptions": "Background color options",
    "toolbar.useBackgroundColor": "Use background color {{color}}",
    "toolbar.backgroundColorMoreColors": "Background color more colors",
    "toolbar.customColors": "Custom colors",
    "toolbar.moreColors": "More colors",
    "toolbar.reset": "Reset",
    "toolbar.clearFormatting": "Clear formatting",
    "toolbar.settings": "Settings",
    "sheet.add": "Add sheet",
    "sheet.deleteConfirm": "Delete \"{{name}}\"?",
    "autocomplete.function": "Function",
    "autocomplete.name": "Name",
    "autocomplete.suggestions": "Formula suggestions",
    "contextMenu.cellActions": "Cell actions",
    "contextMenu.rowActions": "Row actions",
    "contextMenu.columnActions": "Column actions",
    "contextMenu.clearContent": "Clear content",
    "contextMenu.createFilter": "Create filter",
    "contextMenu.filterByCellValue": "Filter by cell value",
    "contextMenu.clearFilter": "Clear filter",
    "contextMenu.hideRows": "Hide rows",
    "contextMenu.showHiddenRows": "Show hidden rows",
    "contextMenu.insertRowsAbove": "Insert rows above",
    "contextMenu.insertRowsBelow": "Insert rows below",
    "contextMenu.deleteRows": "Delete rows",
    "contextMenu.hideColumns": "Hide columns",
    "contextMenu.showHiddenColumns": "Show hidden columns",
    "contextMenu.insertColumnsLeft": "Insert columns left",
    "contextMenu.insertColumnsRight": "Insert columns right",
    "contextMenu.deleteColumns": "Delete columns",
    "filterMenu.options": "Filter options",
    "filterMenu.optionsForColumn": "Filter {{label}}",
    "filterMenu.columnButton": "Filter {{label}}",
    "filterMenu.blanks": "(Blanks)",
    "filterMenu.noValues": "No values",
    "filterMenu.searchLabel": "Search values for {{label}}",
    "filterMenu.searchPlaceholder": "Search values",
    "filterMenu.sortAscending": "Sort A-Z",
    "filterMenu.sortDescending": "Sort Z-A",
    "filterMenu.sortSection": "Sort",
    "filterMenu.filterSection": "Filter",
    "filterMenu.byColor": "By color:",
    "filterMenu.cellColor": "Cell Color",
    "filterMenu.textColor": "Text Color",
    "filterMenu.sortColorChoices": "Sort by color",
    "filterMenu.filterColorChoices": "Filter by color",
    "filterMenu.cellColorChoices": "Cell color choices",
    "filterMenu.textColorChoices": "Text color choices",
    "filterMenu.sortByColorOption": "Sort by {{kind}} {{color}}",
    "filterMenu.filterByColorOption": "Use {{kind}} {{color}}",
    "filterMenu.chooseOne": "Choose One",
    "filterMenu.valuePlaceholder": "Value",
    "filterMenu.and": "And",
    "filterMenu.or": "Or",
    "filterMenu.autoApply": "Auto Apply",
    "filterMenu.applyFilter": "Apply Filter",
    "filterMenu.clearFilter": "Clear Filter",
    "filterMenu.selectAllCheckbox": "(Select All)",
    "filterMenu.equals": "Equals",
    "filterMenu.doesNotEqual": "Does Not Equal",
    "filterMenu.greaterThan": "Greater Than",
    "filterMenu.greaterThanOrEqual": "Greater Than Or Equal",
    "filterMenu.lessThan": "Less Than",
    "filterMenu.lessThanOrEqual": "Less Than Or Equal",
    "filterMenu.blank": "Blanks",
    "filterMenu.nonBlank": "Non Blanks",
    "filterMenu.beginsWith": "Begins With",
    "filterMenu.doesNotBeginWith": "Does Not Begin With",
    "filterMenu.endsWith": "Ends With",
    "filterMenu.doesNotEndWith": "Does Not End With",
    "filterMenu.contains": "Contains",
    "filterMenu.doesNotContain": "Does Not Contain",
    "filterMenu.operatorLabel": "Filter operator for {{label}}",
    "filterMenu.valueLabel": "Filter value for {{label}}",
    "filterMenu.autoApplyLabel": "Auto apply filter changes for {{label}}",
    "filterMenu.selectAll": "Select all",
    "filterMenu.clearSelection": "Clear",
    "filterMenu.cancel": "Cancel",
    "filterMenu.apply": "Apply",
    "filterMenu.selectionSummary": "{{selected}} of {{total}} selected",
    "filterMenu.allValuesShown": "All values will remain visible.",
    "filterMenu.filteredSelectionReady": "Apply to update the visible rows.",
    "filterMenu.noMatches": "No matching values",
    "common.autoCurrent": "Auto (currently {{value}})",
    "common.none": "none",
    "common.space": "space",
  },
  fr: {
    "language.auto": "Auto",
    "language.english": "Anglais",
    "language.french": "Français",
    "language.englishUnitedStates": "Anglais (États-Unis)",
    "language.frenchFrance": "Français (France)",
    "settings.title": "Paramètres",
    "settings.dialogLabel": "Paramètres globaux",
    "settings.close": "Fermer",
    "settings.locale": "Paramètres régionaux",
    "settings.displayLanguage": "Langue d'affichage",
    "settings.functionLanguage": "Langue des fonctions",
    "settings.defaultCurrency": "Devise par défaut",
    "settings.dateOrder": "Ordre des dates",
    "settings.decimalSeparator": "Séparateur décimal",
    "settings.thousandsSeparator": "Séparateur des milliers",
    "settings.separatorDefaultsHint": "Laissez les séparateurs vides pour suivre les valeurs par défaut du paramètre régional.",
    "settings.cancel": "Annuler",
    "settings.apply": "Appliquer",
    "toolbar.undo": "Annuler",
    "toolbar.redo": "Rétablir",
    "toolbar.copy": "Copier",
    "toolbar.cut": "Couper",
    "toolbar.paste": "Coller",
    "toolbar.pasteUnavailableWhileEditing": "Le collage est indisponible pendant l'édition",
    "toolbar.pasteSpecial": "Collage spécial",
    "toolbar.pasteSpecialUnavailableWhileEditing": "Le collage spécial est indisponible pendant l'édition",
    "toolbar.pasteSpecialRequiresCopiedSelection": "Le collage spécial nécessite une sélection copiée",
    "toolbar.pasteSpecialOptions": "Options de collage spécial",
    "toolbar.pasteSpecial.values": "Valeurs",
    "toolbar.pasteSpecial.formats": "Formats",
    "toolbar.pasteSpecial.formulas": "Formules",
    "toolbar.pasteSpecial.columnWidths": "Largeurs de colonnes",
    "toolbar.textColor": "Couleur du texte",
    "toolbar.textColorOptions": "Options de couleur du texte",
    "toolbar.useTextColor": "Utiliser la couleur du texte {{color}}",
    "toolbar.textColorMoreColors": "Autres couleurs du texte",
    "toolbar.backgroundColor": "Couleur d'arrière-plan",
    "toolbar.backgroundColorOptions": "Options de couleur d'arrière-plan",
    "toolbar.useBackgroundColor": "Utiliser la couleur d'arrière-plan {{color}}",
    "toolbar.backgroundColorMoreColors": "Autres couleurs d'arrière-plan",
    "toolbar.customColors": "Couleurs personnalisées",
    "toolbar.moreColors": "Autres couleurs",
    "toolbar.reset": "Réinitialiser",
    "toolbar.clearFormatting": "Effacer la mise en forme",
    "toolbar.settings": "Paramètres",
    "sheet.add": "Ajouter une feuille",
    "sheet.deleteConfirm": "Supprimer \"{{name}}\" ?",
    "autocomplete.function": "Fonction",
    "autocomplete.name": "Nom",
    "autocomplete.suggestions": "Suggestions de formules",
    "contextMenu.cellActions": "Actions de cellule",
    "contextMenu.rowActions": "Actions de ligne",
    "contextMenu.columnActions": "Actions de colonne",
    "contextMenu.clearContent": "Effacer le contenu",
    "contextMenu.createFilter": "Créer un filtre",
    "contextMenu.filterByCellValue": "Filtrer par la valeur de la cellule",
    "contextMenu.clearFilter": "Effacer le filtre",
    "contextMenu.hideRows": "Masquer les lignes",
    "contextMenu.showHiddenRows": "Afficher les lignes masquées",
    "contextMenu.insertRowsAbove": "Insérer des lignes au-dessus",
    "contextMenu.insertRowsBelow": "Insérer des lignes en dessous",
    "contextMenu.deleteRows": "Supprimer les lignes",
    "contextMenu.hideColumns": "Masquer les colonnes",
    "contextMenu.showHiddenColumns": "Afficher les colonnes masquées",
    "contextMenu.insertColumnsLeft": "Insérer des colonnes à gauche",
    "contextMenu.insertColumnsRight": "Insérer des colonnes à droite",
    "contextMenu.deleteColumns": "Supprimer les colonnes",
    "filterMenu.options": "Options de filtre",
    "filterMenu.optionsForColumn": "Filtrer {{label}}",
    "filterMenu.columnButton": "Filtrer {{label}}",
    "filterMenu.blanks": "(Vides)",
    "filterMenu.noValues": "Aucune valeur",
    "filterMenu.searchLabel": "Rechercher des valeurs pour {{label}}",
    "filterMenu.searchPlaceholder": "Rechercher des valeurs",
    "filterMenu.sortAscending": "Trier de A a Z",
    "filterMenu.sortDescending": "Trier de Z a A",
    "filterMenu.sortSection": "Trier",
    "filterMenu.filterSection": "Filtrer",
    "filterMenu.byColor": "Par couleur :",
    "filterMenu.cellColor": "Couleur de cellule",
    "filterMenu.textColor": "Couleur du texte",
    "filterMenu.sortColorChoices": "Trier par couleur",
    "filterMenu.filterColorChoices": "Filtrer par couleur",
    "filterMenu.cellColorChoices": "Choix de couleur de cellule",
    "filterMenu.textColorChoices": "Choix de couleur du texte",
    "filterMenu.sortByColorOption": "Trier par {{kind}} {{color}}",
    "filterMenu.filterByColorOption": "Utiliser {{kind}} {{color}}",
    "filterMenu.chooseOne": "Choisir",
    "filterMenu.valuePlaceholder": "Valeur",
    "filterMenu.and": "Et",
    "filterMenu.or": "Ou",
    "filterMenu.autoApply": "Application auto",
    "filterMenu.applyFilter": "Appliquer le filtre",
    "filterMenu.clearFilter": "Effacer le filtre",
    "filterMenu.selectAllCheckbox": "(Tout sélectionner)",
    "filterMenu.equals": "Égale",
    "filterMenu.doesNotEqual": "Différente de",
    "filterMenu.greaterThan": "Supérieure à",
    "filterMenu.greaterThanOrEqual": "Supérieure ou égale à",
    "filterMenu.lessThan": "Inférieure à",
    "filterMenu.lessThanOrEqual": "Inférieure ou égale à",
    "filterMenu.blank": "Vides",
    "filterMenu.nonBlank": "Non vides",
    "filterMenu.beginsWith": "Commence par",
    "filterMenu.doesNotBeginWith": "Ne commence pas par",
    "filterMenu.endsWith": "Se termine par",
    "filterMenu.doesNotEndWith": "Ne se termine pas par",
    "filterMenu.contains": "Contient",
    "filterMenu.doesNotContain": "Ne contient pas",
    "filterMenu.operatorLabel": "Opérateur de filtre pour {{label}}",
    "filterMenu.valueLabel": "Valeur de filtre pour {{label}}",
    "filterMenu.autoApplyLabel": "Appliquer automatiquement les changements de filtre pour {{label}}",
    "filterMenu.selectAll": "Tout sélectionner",
    "filterMenu.clearSelection": "Effacer",
    "filterMenu.cancel": "Annuler",
    "filterMenu.apply": "Appliquer",
    "filterMenu.selectionSummary": "{{selected}} sur {{total}} sélectionné(s)",
    "filterMenu.allValuesShown": "Toutes les valeurs resteront visibles.",
    "filterMenu.filteredSelectionReady": "Appliquez pour mettre à jour les lignes visibles.",
    "filterMenu.noMatches": "Aucune valeur correspondante",
    "common.autoCurrent": "Auto (actuellement {{value}})",
    "common.none": "aucun",
    "common.space": "espace",
  },
};

export function getUiMessage(
  language: SupportedDisplayLanguage,
  key: UiMessageKey,
  values: UiMessageValues = {},
): string {
  const template = UI_MESSAGES[language][key];
  return template.replace(/\{\{(\w+)\}\}/g, (_match, name: string) => String(values[name] ?? ""));
}

export function useUiStrings() {
  const displayLanguage = useSpreadsheetStore((s) => s.displayLanguage);
  const language = resolveDisplayLanguage({ displayLanguage });
  const t = (key: UiMessageKey, values?: UiMessageValues) => getUiMessage(language, key, values);
  return {
    displayLanguage,
    language,
    t,
  };
}

export function getResolvedUiLanguageName(
  uiLanguage: SupportedDisplayLanguage,
  targetLanguage: SupportedDisplayLanguage,
): string {
  return getUiMessage(uiLanguage, targetLanguage === "fr" ? "language.french" : "language.english");
}

export function getResolvedUiLanguageLabel(
  uiLanguage: SupportedDisplayLanguage,
  displayLanguage: DisplayLanguageSetting,
): string {
  const resolvedLanguage = resolveDisplayLanguage({ displayLanguage });
  if (displayLanguage === "") {
    return getUiMessage(uiLanguage, "common.autoCurrent", {
      value: getResolvedUiLanguageName(uiLanguage, resolvedLanguage),
    });
  }
  return getResolvedUiLanguageName(uiLanguage, resolvedLanguage);
}
