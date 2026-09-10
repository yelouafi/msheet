import {StatusBarContent} from "./StatusBarContent";
import {useStatusBarModel} from "./use-status-bar-model";
import {useUiStrings} from "./ui-i18n";

export function StatusBar({onZoomChange, zoom}: {onZoomChange: (zoom: number) => void; zoom: number}) {
  const model = useStatusBarModel(), {t} = useUiStrings();
  return <StatusBarContent model={model} t={t} zoom={zoom} onZoomChange={onZoomChange} />;
}
