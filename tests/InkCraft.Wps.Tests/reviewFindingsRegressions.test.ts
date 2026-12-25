import { describe, expect, it } from 'vitest';
import { readSelectionBatched, readSelectionMetadata, type WpsAppLike } from '../../src/InkCraft.Wps/src/wpsBatchAdapter';
import { removePublishXml, toWpsFileUrl, upsertPublishXml } from '../../src/InkCraft.Wps/tools/publishXml';
import { isRibbonControlVisible } from '../../src/InkCraft.Wps/src/ribbonVisibility';

describe('reviewFindingsRegressions', () => {
  // Finding #5a: Empty UsedRange intersection must return kind='None' and NOT read uncropped sel.Value2
  it('readSelectionBatched_ReturnsNone_WhenIntersectWithUsedRangeIsNull', () => {
    let value2Calls = 0;
    const hugeEmptyCol = {
      Address: '$Z:$Z',
      Rows: { Count: 1048576 },
      Columns: { Count: 1 },
      get Value2() {
        value2Calls++;
        return [];
      }
    };
    const app: WpsAppLike = {
      ActiveChart: null,
      Selection: hugeEmptyCol,
      ActiveSheet: { Name: 'Sheet1', UsedRange: { Address: '$A$1:$B$5', Rows: { Count: 5 }, Columns: { Count: 2 }, Value2: [] } },
      Intersect: () => null
    };

    const snap = readSelectionBatched(app);
    expect(snap.kind).toBe('None');
    expect(value2Calls).toBe(0);
  });

  // Finding #5b: TaskPane lightweight metadata sync must NOT call Value2 at all
  it('readSelectionMetadata_NeverReadsValue2', () => {
    let value2Calls = 0;
    const sel = {
      Address: '$A$1:$C$100',
      Rows: { Count: 100 },
      Columns: { Count: 3 },
      Worksheet: { Name: '数据表' },
      get Value2() {
        value2Calls++;
        return [];
      }
    };
    const app: WpsAppLike = {
      ActiveChart: null,
      Selection: sel,
      ActiveSheet: { Name: '数据表', UsedRange: sel },
      Intersect: () => sel
    };

    const meta = readSelectionMetadata(app);
    expect(meta.kind).toBe('Range');
    expect(meta.rows).toBe(100);
    expect(value2Calls).toBe(0);
  });

  // Finding #6 (TS): self-closing <jsplugins/>, non-self-closing <jsplugin>...</jsplugin>, single quotes, relative path
  it('publishXml_HandlesSelfClosingRootNonSelfClosingNodesAndRelativePath', () => {
    const upserted = upsertPublishXml('<?xml version="1.0" encoding="UTF-8"?><jsplugins/>', {
      name: 'InkCraft',
      type: 'et',
      url: 'file:///C:/a/',
      version: '0.1.0'
    });
    expect(upserted).toContain('name="InkCraft"');
    expect(upserted).toContain('</jsplugins>');

    const nonSelfClosing =
      '<?xml version="1.0" encoding="UTF-8"?><jsplugins><jsplugin name="Other" type="et" url="http://127.0.0.1:9000/" version="1.0"></jsplugin><jsplugin name=\'InkCraft\' type=\'et\' url=\'file:///C:/a/\' version=\'0.1.0\'></jsplugin></jsplugins>';
    const removed = removePublishXml(nonSelfClosing, 'InkCraft');
    expect(removed).toContain('Other');
    expect(removed).not.toContain('InkCraft');
    expect(removed).not.toContain('</jsplugin></jsplugin>');

    const url = toWpsFileUrl('dist');
    expect(url.startsWith('file:///')).toBe(true);
    expect(url).not.toContain('/./');
    expect(url.length).toBeGreaterThan(12);
  });

  // Finding #9 (TS): Unified milestone + excludedControlIds visibility evaluator
  it('isRibbonControlVisible_EnforcesMilestoneAndExclusions', () => {
    const cfg = {
      activeMilestone: 'M1',
      excludedControlIds: ['ic_btn_rose'],
      groups: [
        {
          id: 'ic_grp_stats',
          milestone: 'M1',
          controls: [
            { id: 'ic_btn_pareto', milestone: 'M1' },
            { id: 'ic_btn_rose', milestone: 'M1' }
          ]
        },
        {
          id: 'ic_grp_dynamic',
          milestone: 'M3',
          controls: [{ id: 'ic_btn_bind_table', milestone: 'M3' }]
        }
      ]
    };

    expect(isRibbonControlVisible(cfg, 'ic_grp_stats')).toBe(true);
    expect(isRibbonControlVisible(cfg, 'ic_btn_pareto')).toBe(true);
    expect(isRibbonControlVisible(cfg, 'ic_btn_rose')).toBe(false);
    expect(isRibbonControlVisible(cfg, 'ic_grp_dynamic')).toBe(false);
    expect(isRibbonControlVisible(cfg, 'ic_btn_bind_table')).toBe(false);
  });
});
