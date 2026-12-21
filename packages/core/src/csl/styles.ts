import type { MendeleyCiteStyleDescriptor } from '../schema/index.js';

export type BuiltinCslStyleId =
  | 'apa'
  | 'harvard'
  | 'chicago-author-date'
  | 'mla'
  | 'cell'
  | 'elsevier-harvard'
  | 'springer-basic-author-date'
  | 'vancouver'
  | 'vancouver-ama'
  | 'ieee'
  | 'nature'
  | 'science'
  | 'acs'
  | 'plos'
  | 'the-lancet'
  | 'elsevier-with-titles';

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

const CHICAGO_AUTHOR_DATE_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="display-and-sort">
  <info>
    <title>Chicago 17th (Author-Date)</title>
    <id>https://www.zotero.org/styles/chicago-author-date</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="first" and="text" sort-separator=", " delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", "/>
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
    <choose>
      <if locator="page"><text variable="locator"/></if>
      <else>
        <group delimiter=" ">
          <label variable="locator" form="short"/>
          <text variable="locator"/>
        </group>
      </else>
    </choose>
  </macro>
  <citation et-al-min="4" et-al-use-first="1" disambiguate-add-year-suffix="true" collapse="year">
    <sort><key macro="author-short"/><key macro="year-bib"/></sort>
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=", ">
        <group delimiter=" ">
          <text macro="author-short"/>
          <text macro="year-bib"/>
        </group>
        <text macro="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true" et-al-min="11" et-al-use-first="7">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text macro="year-bib"/>
        <text variable="title" quotes="true"/>
        <group delimiter=": ">
          <group delimiter=" ">
            <text variable="container-title" font-style="italic"/>
            <text variable="volume"/>
            <text variable="issue" prefix="(" suffix=")"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const MLA_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="never">
  <info>
    <title>MLA 9th edition</title>
    <id>https://www.zotero.org/styles/modern-language-association</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="first" and="text" sort-separator=", " delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", "/>
      <substitute><names variable="editor"/><text variable="title" form="short" quotes="true"/></substitute>
    </names>
  </macro>
  <citation et-al-min="3" et-al-use-first="1">
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=" ">
        <text macro="author-short"/>
        <text variable="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true" et-al-min="3" et-al-use-first="1">
    <sort><key macro="author-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text variable="title" quotes="true"/>
        <group delimiter=", ">
          <text variable="container-title" font-style="italic"/>
          <text variable="volume" prefix="vol. "/>
          <text variable="issue" prefix="no. "/>
          <date variable="issued"><date-part name="year"/></date>
          <text variable="page" prefix="pp. "/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const CELL_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Cell</title>
    <id>https://www.zotero.org/styles/cell</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" and="text" sort-separator=", " initialize-with="." delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", "/>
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
  <citation et-al-min="3" et-al-use-first="1" disambiguate-add-year-suffix="true" collapse="year">
    <sort><key macro="year-bib"/><key macro="author-short"/></sort>
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=", ">
        <text macro="author-short"/>
        <text macro="year-bib"/>
        <text macro="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true" et-al-min="11" et-al-use-first="10">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <group delimiter=" ">
          <text macro="author-bib"/>
          <text macro="year-bib" prefix="(" suffix=")"/>
        </group>
        <text variable="title"/>
        <group delimiter=", ">
          <group delimiter=" ">
            <text variable="container-title"/>
            <text variable="volume" font-style="italic"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const ELSEVIER_HARVARD_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Elsevier - Harvard</title>
    <id>https://www.zotero.org/styles/elsevier-harvard</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=", " initialize-with="." delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", "/>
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
  <bibliography hanging-indent="true">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <group delimiter=", ">
          <text macro="author-bib"/>
          <text macro="year-bib"/>
        </group>
        <text variable="title"/>
        <group delimiter=", ">
          <group delimiter=" ">
            <text variable="container-title" font-style="italic"/>
            <text variable="volume"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const SPRINGER_AUTHOR_DATE_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Springer (Author-Date)</title>
    <id>https://www.zotero.org/styles/springer-basic-author-date</id>
    <category citation-format="author-date"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=" " initialize-with="" delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <macro name="author-short">
    <names variable="author">
      <name form="short" and="text" delimiter=", " initialize-with=". "/>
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
      <label variable="locator" form="short" strip-periods="true"/>
      <text variable="locator"/>
    </group>
  </macro>
  <citation et-al-min="3" et-al-use-first="1" disambiguate-add-year-suffix="true" collapse="year">
    <sort><key macro="author-short"/><key macro="year-bib"/></sort>
    <layout prefix="(" suffix=")" delimiter="; ">
      <group delimiter=", ">
        <group delimiter=" ">
          <text macro="author-short"/>
          <text macro="year-bib"/>
        </group>
        <text macro="locator"/>
      </group>
    </layout>
  </citation>
  <bibliography hanging-indent="true" et-al-min="5" et-al-use-first="3">
    <sort><key macro="author-bib"/><key macro="year-bib"/><key variable="title"/></sort>
    <layout>
      <group delimiter=". " suffix=".">
        <group delimiter=" ">
          <text macro="author-bib"/>
          <text macro="year-bib" prefix="(" suffix=")"/>
          <text variable="title"/>
        </group>
        <group delimiter=":">
          <group delimiter=" ">
            <text variable="container-title"/>
            <text variable="volume"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const SCIENCE_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Science</title>
    <id>https://www.zotero.org/styles/science</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name initialize-with=". " delimiter=", "/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout prefix="(" suffix=")" delimiter=", ">
      <text variable="citation-number" font-style="italic"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="6" et-al-use-first="1">
    <layout>
      <text variable="citation-number" suffix=". "/>
      <group delimiter=", " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group delimiter=" ">
          <text variable="container-title" font-style="italic"/>
          <text variable="volume" font-weight="bold"/>
        </group>
        <group delimiter=" ">
          <text variable="page"/>
          <date variable="issued"><date-part name="year" prefix="(" suffix=")"/></date>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const ACS_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>American Chemical Society (ACS)</title>
    <id>https://www.zotero.org/styles/american-chemical-society</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=", " initialize-with=". " delimiter="; "/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout vertical-align="sup" delimiter=",">
      <text variable="citation-number"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush">
    <layout>
      <text variable="citation-number" prefix="(" suffix=") "/>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group delimiter=", ">
          <group delimiter=" ">
            <text variable="container-title" font-style="italic"/>
            <date variable="issued"><date-part name="year" font-weight="bold"/></date>
          </group>
          <group>
            <text variable="volume" font-style="italic"/>
            <text variable="issue" prefix=" (" suffix=")"/>
          </group>
          <text variable="page"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const PLOS_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>PLOS</title>
    <id>https://www.zotero.org/styles/plos</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=" " initialize-with="" delimiter=", " delimiter-precedes-last="always"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout prefix="[" suffix="]" delimiter=",">
      <text variable="citation-number"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="7" et-al-use-first="6">
    <layout>
      <text variable="citation-number" suffix=". "/>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group>
          <text variable="container-title" suffix=". "/>
          <date variable="issued"><date-part name="year"/></date>
          <text variable="volume" prefix=";"/>
          <text variable="issue" prefix="(" suffix=")"/>
          <text variable="page" prefix=":"/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const THE_LANCET_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>The Lancet</title>
    <id>https://www.zotero.org/styles/the-lancet</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name name-as-sort-order="all" sort-separator=" " initialize-with="" delimiter=", " delimiter-precedes-last="always"/>
      <et-al font-style="italic"/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout vertical-align="sup" delimiter=",">
      <text variable="citation-number"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush" et-al-min="4" et-al-use-first="3">
    <layout>
      <text variable="citation-number" suffix=" "/>
      <group delimiter=". " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group>
          <text variable="container-title" font-style="italic" suffix=" "/>
          <date variable="issued"><date-part name="year"/></date>
          <text variable="volume" font-weight="bold" prefix="; "/>
          <text variable="page" prefix=": "/>
        </group>
      </group>
      <text variable="DOI" prefix=" https://doi.org/"/>
    </layout>
  </bibliography>
</style>`;

const ELSEVIER_NUMERIC_XML = `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" demote-non-dropping-particle="sort-only">
  <info>
    <title>Elsevier (Numbered)</title>
    <id>https://www.zotero.org/styles/elsevier-with-titles</id>
    <category citation-format="numeric"/>
    <updated>2024-01-01T00:00:00+00:00</updated>
  </info>
  <macro name="author-bib">
    <names variable="author">
      <name initialize-with="." delimiter=", "/>
      <substitute><names variable="editor"/><text variable="title"/></substitute>
    </names>
  </macro>
  <citation collapse="citation-number">
    <sort><key variable="citation-number"/></sort>
    <layout prefix="[" suffix="]" delimiter=", ">
      <text variable="citation-number"/>
    </layout>
  </citation>
  <bibliography second-field-align="flush">
    <layout>
      <text variable="citation-number" prefix="[" suffix="] "/>
      <group delimiter=", " suffix=".">
        <text macro="author-bib"/>
        <text variable="title"/>
        <group delimiter=" ">
          <text variable="container-title" font-style="italic"/>
          <text variable="volume"/>
          <date variable="issued"><date-part name="year" prefix="(" suffix=")"/></date>
          <text variable="page"/>
        </group>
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
    'chicago-author-date',
    {
      key: 'chicago-author-date',
      descriptor: {
        id: 'https://www.zotero.org/styles/chicago-author-date',
        title: 'Chicago 17th (Author-Date)',
        format: 'author-date',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: CHICAGO_AUTHOR_DATE_XML,
    },
  ],
  [
    'mla',
    {
      key: 'mla',
      descriptor: {
        id: 'https://www.zotero.org/styles/modern-language-association',
        title: 'MLA 9th edition',
        format: 'author-date',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: MLA_XML,
    },
  ],
  [
    'cell',
    {
      key: 'cell',
      descriptor: {
        id: 'https://www.zotero.org/styles/cell',
        title: 'Cell',
        format: 'author-date',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: CELL_XML,
    },
  ],
  [
    'elsevier-harvard',
    {
      key: 'elsevier-harvard',
      descriptor: {
        id: 'https://www.zotero.org/styles/elsevier-harvard',
        title: 'Elsevier - Harvard',
        format: 'author-date',
        defaultLocale: 'en-GB',
        isLocaleCodeValid: true,
      },
      xml: ELSEVIER_HARVARD_XML,
    },
  ],
  [
    'springer-basic-author-date',
    {
      key: 'springer-basic-author-date',
      descriptor: {
        id: 'https://www.zotero.org/styles/springer-basic-author-date',
        title: 'Springer (Author-Date)',
        format: 'author-date',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: SPRINGER_AUTHOR_DATE_XML,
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
  [
    'science',
    {
      key: 'science',
      descriptor: {
        id: 'https://www.zotero.org/styles/science',
        title: 'Science',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: SCIENCE_XML,
    },
  ],
  [
    'acs',
    {
      key: 'acs',
      descriptor: {
        id: 'https://www.zotero.org/styles/american-chemical-society',
        title: 'American Chemical Society (ACS)',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: ACS_XML,
    },
  ],
  [
    'plos',
    {
      key: 'plos',
      descriptor: {
        id: 'https://www.zotero.org/styles/plos',
        title: 'PLOS',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: PLOS_XML,
    },
  ],
  [
    'the-lancet',
    {
      key: 'the-lancet',
      descriptor: {
        id: 'https://www.zotero.org/styles/the-lancet',
        title: 'The Lancet',
        format: 'numeric',
        defaultLocale: 'en-GB',
        isLocaleCodeValid: true,
      },
      xml: THE_LANCET_XML,
    },
  ],
  [
    'elsevier-with-titles',
    {
      key: 'elsevier-with-titles',
      descriptor: {
        id: 'https://www.zotero.org/styles/elsevier-with-titles',
        title: 'Elsevier (Numbered)',
        format: 'numeric',
        defaultLocale: 'en-US',
        isLocaleCodeValid: true,
      },
      xml: ELSEVIER_NUMERIC_XML,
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
