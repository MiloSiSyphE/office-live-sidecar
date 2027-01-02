import { tr } from "../i18n"
import { version } from '../../package.json'

export function AppInfo() {
  return <small className="app-info">
    <span className="app-version"><span>Excel CC Sidecar </span>v{version}</span>
    <span className="app-contact" translate="no">{tr("Contact：","Contact: ")}<strong>Milo Zhuang</strong></span>
  </small>
}
