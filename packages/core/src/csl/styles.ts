import type { MendeleyCiteStyleDescriptor } from '../schema/index.js';

export type BuiltinCslStyleId =
  | 'apa'
  | 'harvard'
  | 'vancouver'
  | 'vancouver-ama'
  | 'ieee'
  | 'nature';

export interface RegisteredCslStyle {
  key: string;
  descriptor: MendeleyCiteStyleDescriptor;
  xml: string;
}

const APA_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="never">
  <info>
    <title>APA Style 7th edition</title>
    <id>https://www.zotero.org/styles/apa</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" and="symbol" sort-separator=", " initialize-with=". " delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="symbol" delimiter=", " initialize-with=". "/>
      <substitute><names variable="editor"/><text variable="title" form="short"/></substitute>
    </names>
  </macro>
  <macro name="year-bib">
    <choose>
      <if variable="issued"><date variable="issued"><date-part name="year"/></date></if>
      <else><text term="no date" form="short"/></else>
    </choose>
  </macro>
  <macro name="locator">
    <group delimiter=" ">
      <label variable="locator" form="short"/>
      <text variable="locator"/>
    </group>
  </macro>
  <macro name="doi-url">
    <choose>
      <if variable="DOI"><text variable="DOI" prefix="https://doi.org/"/></if>
      <else-if variable="URL"><text variable="URL"/></else-if>
    </choose>
  </macro>
  <citation et-al-min="3" et-al-use-first="1" disambiguate-add-year-suffix="true" collapse="year">
    <sort><key macro="author-short"/><key macro="year-bib"/></sort>
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=", ">
        <text macro="author-short"/>
        <text macro="year-bib"/>
        <text macro="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true" et-al-min="21" et-al-use-first="19" et-al-use-last="true">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text macro="year-bib" prefix="(" suffix=")"/>
        <text variable="title"/>
        <group delimiter=", ">
          <group>
            <text variable="container-title" font-style="italic"/>
            <text variable="volume" font-style="italic" prefix=", "/>
            <text variable="issue" prefix="(" suffix=")"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text macro="doi-url" prefix=" "/>
    </layout>
  </bibliography>
</style>`;

const HARVARD_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Harvard Cite Them Right</title>
    <id>https://www.zotero.org/styles/harvard-cite-them-right</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" and="text" sort-separator=", " initialize-with=". " delimiter=", " delimiter-precedes-last="never"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", " initialize-with=". "/>
      <et-al font-style="italic"/>
      <substitute><names variable="editor"/><text variable="title" form="short"/></substitute>
    </names>
  </macro>
  <macro name="year-bib">
    <choose>
      <if variable="issued"><date variable="issued"><date-part name="year"/></date></if>
      <else><text term="no date" form="short"/></else>
    </choose>
  </macro>
  <macro name="locator">
    <group delimiter=" ">
      <label variable="locator" form="short"/>
      <text variable="locator"/>
    </group>
  </macro>
  <citation et-al-min="4" et-al-use-first="1" disambiguate-add-year-suffix="true" collapse="year">
    <sort><key macro="author-short"/><key macro="year-bib"/></sort>
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=", ">
        <text macro="author-short"/>
        <text macro="year-bib"/>
        <text macro="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <group delimiter=" ">
          <text macro="author-bib"/>
          <text macro="year-bib" prefix="(" suffix=")"/>
        </group>
        <text variable="title"/>
        <group delimiter=", ">
          <text variable="container-title" font-style="italic"/>
          <group>
            <text variable="volume"/>
            <text variable="issue" prefix="(" suffix=")"/>
          </group>
          <text variable="page" prefix="pp. "/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const VANCOUVER_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Vancouver</title>
    <id>https://www.zotero.org/styles/vancouver</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=" " initialize-with="" delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="journal-title">
    <choose>
      <if variable="container-title-short"><text variable="container-title-short" strip-periods="true"/></if>
      <else><text variable="container-title"/></else>
    </choose>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout prefix="(" suffix=")" delimiter=",">
      <text variable="citation-number"/>
      <group prefix=" (" suffix=")">
        <label variable="locator" form="short" strip-periods="true"/>
        <text variable="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="7" et-al-use-first="6">
    <layout>
      <text variable="citation-number" suffix=". "/>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group>
          <text macro="journal-title" suffix=". "/>
          <date variable="issued"><date-part name="year"/></date>
          <text variable="volume" prefix=";"/>
          <text variable="issue" prefix="(" suffix=")"/>
          <text variable="page" prefix=":"/>
        </group>
      </group>
      <text variable="DOI" prefix=" doi:"/>
    </layout>
  </bibliography>
</style>`;

const VANCOUVER_AMA_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Vancouver - AMA</title>
    <id>https://www.zotero.org/styles/vancouver-ama</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=" " initialize-with="" delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="journal-title">
    <choose>
      <if variable="container-title-short"><text variable="container-title-short" strip-periods="true" font-style="italic"/></if>
      <else><text variable="container-title" font-style="italic"/></else>
    </choose>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout vertical-align="sup" delimiter=",">
      <text variable="citation-number"/>
      <group prefix="(" suffix=")">
        <label variable="locator" form="short" strip-periods="true"/>
        <text variable="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="7" et-al-use-first="3">
    <layout>
      <text variable="citation-number" suffix=". "/>
      <group delimiter=". ">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group>
          <text macro="journal-title" suffix=". "/>
          <date variable="issued"><date-part name="year"/></date>
          <text variable="volume" prefix=";"/>
          <text variable="issue" prefix="(" suffix=")"/>
          <text variable="page" prefix=":"/>
        </group>
      </group>
      <text variable="DOI" prefix=". doi:"/>
    </layout>
  </bibliography>
</style>`;

const IEEE_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>IEEE</title>
    <id>https://www.zotero.org/styles/ieee</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name and="text" initialize-with=". " delimiter=", "/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout delimiter=", ">
      <group prefix="[" suffix="]" delimiter=", ">
        <text variable="citation-number"/>
        <group delimiter=" ">
          <label variable="locator" form="short"/>
          <text variable="locator"/>
        </group>
      </group>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="7" et-al-use-first="6">
    <layout>
      <text variable="citation-number" prefix="[" suffix="] "/>
      <group delimiter=", " suffix=".">
        <text macro="author-bib"/>
        <text variable="title" quotes="true"/>
        <text variable="container-title" font-style="italic"/>
        <text variable="volume" prefix="vol. "/>
        <text variable="issue" prefix="no. "/>
        <text variable="page" prefix="pp. "/>
        <date variable="issued"><date-part name="year"/></date>
      </group>
      <text variable="DOI" prefix=" doi: "/>
    </layout>
  </bibliography>
</style>`;

const NATURE_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Nature</title>
    <id>https://www.zotero.org/styles/nature</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=", " initialize-with=". " delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout vertical-align="sup" delimiter=",">
      <text variable="citation-number"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="6" et-al-use-first="1">
    <layout>
      <text variable="citation-number" suffix=". "/>
      <group delimiter=" " suffix=".">
        <text macro="author-bib"/>
        <text variable="title" suffix="."/>
        <text variable="container-title" font-style="italic"/>
        <text variable="volume" font-weight="bold"/>
        <text variable="page" suffix=","/>
        <date variable="issued"><date-part name="year" prefix="(" suffix=")"/></date>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const STYLE_REGISTRY = new Map<string, RegisteredCslStyle>([
  [
    'apa',
    {
      key: 'apa',
      descriptor: {
        id: 'https://www.zotero.org/styles/apa',
        title: 'APA Style 7th edition',
        format: 'author-date',
        defaultLocale: null,
        isLocaleCodeValid: true,
      },
      xml: APA_XML,
    },
  ],
  [
    'harvard',
    {
      key: 'harvard',
      descriptor: {
        id: 'https://www.zotero.org/styles/harvard-cite-them-right',
        title: 'Harvard Cite Them Right',
        format: 'author-date',
        defaultLocale: 'en-GB',
        isLocaleCodeValid: true,
      },
      xml: HARVARD_XML,
    },
  ],
  [
    'vancouver',
    {
      key: 'vancouver',
      descriptor: {
        id: 'https://www.zotero.org/styles/vancouver',
        title: 'Vancouver',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: VANCOUVER_XML,
    },
  ],
  [
    'vancouver-ama',
    {
      key: 'vancouver-ama',
      descriptor: {
        id: 'https://www.zotero.org/styles/vancouver-ama',
        title: 'Vancouver - AMA',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: VANCOUVER_AMA_XML,
    },
  ],
  [
    'ieee',
    {
      key: 'ieee',
      descriptor: {
        id: 'https://www.zotero.org/styles/ieee',
        title: 'IEEE',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: IEEE_XML,
    },
  ],
  [
    'nature',
    {
      key: 'nature',
      descriptor: {
        id: 'https://www.zotero.org/styles/nature',
        title: 'Nature',
        format: 'numeric',
        defaultLocale: 'en-GB',
        isLocaleCodeValid: true,
      },
      xml: NATURE_XML,
    },
  ],
]);

function normalizeStyleKey(styleId: string): string {
  const trimmed = styleId.trim();
  if (STYLE_REGISTRY.has(trimmed)) return trimmed;
  const lower = trimmed.toLowerCase();
  if (STYLE_REGISTRY.has(lower)) return lower;
  for (const [key, entry] of STYLE_REGISTRY.entries()) {
    if (entry.descriptor.id.toLowerCase() === lower) {
      return key;
    }
  }
  return lower;
}

export function getCslStyleXml(styleId: string): string {
  const key = normalizeStyleKey(styleId);
  const found = STYLE_REGISTRY.get(key);
  if (!found) {
    throw new Error(`Unsupported CSL style "${styleId}". Supported styles: ${listSupportedCslStyles().map((s) => s.key).join(', ')}`);
  }
  return found.xml;
}

export function getCslStyleDescriptor(styleId: string): MendeleyCiteStyleDescriptor {
  const key = normalizeStyleKey(styleId);
  const found = STYLE_REGISTRY.get(key);
  if (!found) {
    throw new Error(`Unsupported CSL style "${styleId}".`);
  }
  return { ...found.descriptor };
}

export function listSupportedCslStyles(): RegisteredCslStyle[] {
  return Array.from(STYLE_REGISTRY.values()).map((entry) => ({
    ...entry,
    descriptor: { ...entry.descriptor },
  }));
}

export function registerCustomCslStyle(
  id: string,
  descriptor: MendeleyCiteStyleDescriptor,
  xml: string,
): void {
  STYLE_REGISTRY.set(id.toLowerCase(), {
    key: id.toLowerCase(),
    descriptor: { ...descriptor },
    xml,
  });
}
