#!/usr/bin/env python3
"""Erzeugt manifest.xml für Slidekit.

Aufruf:  python3 build_manifest.py https://DEIN-NAME.github.io/slidekit
"""
import sys
from xml.sax.saxutils import escape

BASE = (sys.argv[1] if len(sys.argv) > 1 else "https://DEIN-NAME.github.io/slidekit").rstrip("/")
ADDIN_ID = "6f1c2a7e-3b9d-4e51-9a0c-5d7e8f21b4c3"

GROUPS = [
    ("grpAlign", "Ausrichten", [
        ("alignLeft", "Links", "Links ausrichten", "Richtet alle markierten Formen an der linken Kante aus."),
        ("alignCenter", "Zentriert", "Horizontal zentrieren", "Richtet die Formen an ihrer gemeinsamen senkrechten Mitte aus."),
        ("alignRight", "Rechts", "Rechts ausrichten", "Richtet alle markierten Formen an der rechten Kante aus."),
        ("alignTop", "Oben", "Oben ausrichten", "Richtet alle markierten Formen an der oberen Kante aus."),
        ("alignMiddle", "Mittig", "Vertikal zentrieren", "Richtet die Formen an ihrer gemeinsamen waagerechten Mitte aus."),
        ("alignBottom", "Unten", "Unten ausrichten", "Richtet alle markierten Formen an der unteren Kante aus."),
    ]),
    ("grpDist", "Verteilen", [
        ("distH", "Horizontal", "Horizontal verteilen", "Gleiche Abstände zwischen den Formen, von links nach rechts (ab 3 Formen)."),
        ("distV", "Vertikal", "Vertikal verteilen", "Gleiche Abstände zwischen den Formen, von oben nach unten (ab 3 Formen)."),
        ("swap", "Tauschen", "Position tauschen", "Zwei markierte Formen tauschen ihre Position."),
    ]),
    ("grpSize", "Größe", [
        ("sameWidth", "Breite", "Gleiche Breite", "Alle Formen bekommen die Breite der zuerst markierten Form."),
        ("sameHeight", "Höhe", "Gleiche Höhe", "Alle Formen bekommen die Höhe der zuerst markierten Form."),
        ("sameSize", "Beides", "Gleiche Breite und Höhe", "Alle Formen bekommen Breite und Höhe der zuerst markierten Form."),
    ]),
    ("grpMargin", "Textabstand", [
        ("marginZero", "Rand 0", "Innenabstand 0", "Setzt den Text-Innenabstand aller markierten Formen an allen Rändern auf 0."),
        ("marginDefault", "Standard", "Innenabstand Standard", "Setzt den PowerPoint-Standard: links/rechts 0,25 cm, oben/unten 0,13 cm."),
        ("textMargin", "Einstellen…", "Innenabstand einstellen", "Öffnet den Seitenbereich: Abstand für alle Ränder oder links, rechts, oben, unten einzeln in cm."),
    ]),
    ("grpDock", "Andocken", [
        ("dockH", "Horizontal", "Horizontal andocken", "Reiht die Formen von links nach rechts lückenlos aneinander (Abstand im Seitenbereich einstellbar)."),
        ("dockV", "Vertikal", "Vertikal andocken", "Stapelt die Formen von oben nach unten lückenlos (Abstand im Seitenbereich einstellbar)."),
    ]),
]

images, strings_s, strings_l = [], [], []


def icon_res(name):
    for s in (16, 32, 80):
        if f'id="{name}.{s}"' in "".join(images):
            continue
        images.append(f'<bt:Image id="{name}.{s}" DefaultValue="{BASE}/assets/{name}-{s}.png"/>')
    return "\n".join(f'<bt:Image size="{s}" resid="{name}.{s}"/>' for s in (16, 32, 80))


def control(key, label, title, desc):
    strings_s.append(f'<bt:String id="{key}.Label" DefaultValue="{escape(label)}"/>')
    strings_s.append(f'<bt:String id="{key}.Title" DefaultValue="{escape(title)}"/>')
    strings_l.append(f'<bt:String id="{key}.Tip" DefaultValue="{escape(desc)}"/>')
    action = (f'<Action xsi:type="ExecuteFunction"><FunctionName>{key}</FunctionName></Action>' if key != "textMargin" else
              '<Action xsi:type="ShowTaskpane"><TaskpaneId>SlidekitPane</TaskpaneId><SourceLocation resid="Taskpane.Url"/></Action>')
    return f"""
              <Control xsi:type="Button" id="btn_{key}">
                <Label resid="{key}.Label"/>
                <Supertip><Title resid="{key}.Title"/><Description resid="{key}.Tip"/></Supertip>
                <Icon>
{icon_res(key)}
                </Icon>
                {action}
              </Control>"""


groups_xml = []
for gid, glabel, ctrls in GROUPS:
    strings_s.append(f'<bt:String id="{gid}.Label" DefaultValue="{escape(glabel)}"/>')
    body = "".join(control(*c) for c in ctrls)
    groups_xml.append(f"""
            <Group id="{gid}">
              <Label resid="{gid}.Label"/>
              <Icon>
<bt:Image size="16" resid="{ctrls[0][0]}.16"/>
<bt:Image size="32" resid="{ctrls[0][0]}.32"/>
<bt:Image size="80" resid="{ctrls[0][0]}.80"/>
              </Icon>{body}
            </Group>""")

# Bibliothek / Seitenbereich
strings_s += ['<bt:String id="grpLib.Label" DefaultValue="Bibliothek"/>',
              '<bt:String id="library.Label" DefaultValue="Folien &amp; Einstellungen"/>',
              '<bt:String id="library.Title" DefaultValue="Slidekit-Seitenbereich"/>',
              '<bt:String id="tab.Label" DefaultValue="Slidekit"/>']
strings_l.append('<bt:String id="library.Tip" DefaultValue="Standardfolien einfügen, Andock-Abstand einstellen, alle Werkzeuge."/>')
lib_icons = icon_res("library")
groups_xml.append(f"""
            <Group id="grpLib">
              <Label resid="grpLib.Label"/>
              <Icon>
{lib_icons}
              </Icon>
              <Control xsi:type="Button" id="btn_library">
                <Label resid="library.Label"/>
                <Supertip><Title resid="library.Title"/><Description resid="library.Tip"/></Supertip>
                <Icon>
{lib_icons}
                </Icon>
                <Action xsi:type="ShowTaskpane">
                  <TaskpaneId>SlidekitPane</TaskpaneId>
                  <SourceLocation resid="Taskpane.Url"/>
                </Action>
              </Control>
            </Group>""")
icon_res("logo")

manifest = f"""<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
  <Id>{ADDIN_ID}</Id>
  <Version>1.1.0.0</Version>
  <ProviderName>Slidekit</ProviderName>
  <DefaultLocale>de-DE</DefaultLocale>
  <DisplayName DefaultValue="Slidekit"/>
  <Description DefaultValue="Ausrichten, Verteilen, Größe angleichen, Andocken und Folien-Bibliothek für PowerPoint."/>
  <IconUrl DefaultValue="{BASE}/assets/logo-32.png"/>
  <HighResolutionIconUrl DefaultValue="{BASE}/assets/logo-64.png"/>
  <SupportUrl DefaultValue="{BASE}/"/>
  <AppDomains>
    <AppDomain>{BASE.split('/')[0]}//{BASE.split('/')[2]}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Presentation"/>
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="{BASE}/src/taskpane.html"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Presentation">
        <DesktopFormFactor>
          <FunctionFile resid="Commands.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <CustomTab id="SlidekitTab">{''.join(groups_xml)}
              <Label resid="tab.Label"/>
            </CustomTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        {chr(10).join('        ' + i for i in images)}
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Commands.Url" DefaultValue="{BASE}/src/commands.html"/>
        <bt:Url id="Taskpane.Url" DefaultValue="{BASE}/src/taskpane.html"/>
      </bt:Urls>
      <bt:ShortStrings>
        {chr(10).join('        ' + s for s in strings_s)}
      </bt:ShortStrings>
      <bt:LongStrings>
        {chr(10).join('        ' + s for s in strings_l)}
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
"""
open("manifest.xml", "w", encoding="utf-8").write(manifest)
print("manifest.xml geschrieben für", BASE)
