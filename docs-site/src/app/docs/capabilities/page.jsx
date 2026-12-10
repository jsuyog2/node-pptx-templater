'use client';

import React from 'react';
import Link from 'next/link';
import { CheckCircle2, Zap, ShieldCheck, Table, BarChart3, Image, Layers, FileText } from 'lucide-react';
import PowerPointSlideDeck from '../../../components/PowerPointSlideDeck';
import CodeBlock from '../../../components/CodeBlock';
import comparisonData from '../../../data/comparison.json';
import featuresData from '../../../data/features.json';

const CAPABILITY_SLIDES = [
  {
    id: 'cap-1',
    category: 'Core Advantages',
    title: 'Why node-pptx-templater?',
    subtitle: 'Architectural Differentiators vs. Alternatives',
    signature: 'Pure JS Runtime & Template-First Design',
    content: (
      <div className="space-y-6">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          node-pptx-templater is built on a fundamentally different architecture than alternatives.
          It operates as a <strong>template-first, in-memory OpenXML mutation engine</strong> written in 100% pure JavaScript.
        </p>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          {featuresData.map((feature, idx) => (
            <div key={idx} className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
              <h4 className="font-bold text-sm text-[var(--ppt-text-primary)] mb-2">{feature.title}</h4>
              <p className="text-xs text-[var(--ppt-text-secondary)] leading-relaxed">{feature.desc}</p>
            </div>
          ))}
        </div>
      </div>
    ),
  },
  {
    id: 'cap-2',
    category: 'Comparison Matrix',
    title: 'Feature Comparison vs. Alternatives',
    subtitle: 'node-pptx-templater vs. Headless LibreOffice vs. Apache POI vs. python-pptx',
    signature: 'Capability Matrix v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Comprehensive comparison across runtime architecture, design approach, ecosystem, dependencies, and chart/table support.
        </p>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-xs border-collapse">
            <thead>
              <tr className="border-b border-[var(--ppt-card-border)] text-[var(--ppt-text-secondary)]">
                <th className="py-2.5 px-3 font-semibold">Capability / Metric</th>
                <th className="py-2.5 px-3 font-bold text-[#D24726] bg-[#D24726]/10 rounded-t">node-pptx-templater</th>
                <th className="py-2.5 px-3 font-semibold">Headless LibreOffice</th>
                <th className="py-2.5 px-3 font-semibold">Apache POI (Java)</th>
                <th className="py-2.5 px-3 font-semibold">python-pptx</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[var(--ppt-card-border)]/50">
              {comparisonData.map((row, idx) => (
                <tr key={idx} className="hover:bg-black/5 dark:hover:bg-white/5 transition-colors">
                  <td className="py-2 px-3 font-medium text-[var(--ppt-text-primary)]">{row.feature}</td>
                  <td className="py-2 px-3 font-bold text-[#D24726] bg-[#D24726]/5">
                    <div className="flex items-center gap-1.5">
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 flex-shrink-0" />
                      <span>{row.pptxTemplater}</span>
                    </div>
                  </td>
                  <td className="py-2 px-3 text-[var(--ppt-text-secondary)]">{row.libreOffice}</td>
                  <td className="py-2 px-3 text-[var(--ppt-text-secondary)]">{row.poi}</td>
                  <td className="py-2 px-3 text-[var(--ppt-text-secondary)]">{row.pythonPptx}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    ),
  },
  {
    id: 'cap-3',
    category: 'Charts & Tables',
    title: 'Native Charts with Excel Dual-Sync',
    subtitle: 'All 17 PowerPoint Chart Types with Embedded Workbook Synchronization',
    signature: 'Chart Engine v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Updates both DrawingML XML (<code className="font-mono text-[var(--ppt-text-primary)]">&lt;c:chartSpace&gt;</code>) and embedded Excel binaries
          (<code className="font-mono text-[var(--ppt-text-primary)]">ppt/embeddings/*.xlsx</code>) simultaneously.
          Eliminates PowerPoint "Repair Mode" prompts completely.
        </p>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
          {[
            'Column', 'Line', 'Pie', 'Bar', 'Area', 'Scatter',
            'Map', 'Stock', 'Surface', 'Radar', 'Treemap', 'Sunburst',
            'Histogram', 'Box & Whisker', 'Waterfall', 'Funnel', 'Combo'
          ].map((chart, idx) => (
            <div key={idx} className="ppt-card-surface p-3 rounded-lg border border-[var(--ppt-card-border)] flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-emerald-500 flex-shrink-0" />
              <span className="text-xs font-medium text-[var(--ppt-text-primary)]">{chart}</span>
            </div>
          ))}
        </div>

        <CodeBlock
          code={`import { PPTXTemplater } from 'node-pptx-templater';

const ppt = await PPTXTemplater.load('./templates/dashboard.pptx');
ppt.useSlide(2);

// Updates both XML DrawingML and embedded Excel workbook
await ppt.updateChart('RevenueChart', {
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  series: [
    { name: 'Subscription', values: [24.5, 31.2, 39.8, 48.5] },
    { name: 'Services', values: [5.2, 6.1, 7.3, 8.0] }
  ]
});

await ppt.saveToFile('./output/updated.pptx');`}
          language="javascript"
          filename="chart-dual-sync.js"
        />
      </div>
    ),
  },
  {
    id: 'cap-4',
    category: 'Tables',
    title: 'Dynamic Tables with Auto-Pagination',
    subtitle: 'EMU-Based Row Height Calculation & Multi-Slide Overflow Handling',
    signature: 'Table Engine v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Automatically calculates row heights in EMUs and paginates overflowing tables across cloned slides
          with repeating headers and footer row anchoring.
        </p>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
            <div className="flex items-center gap-2 text-xs font-bold text-[#D24726] mb-2">
              <Table className="w-4 h-4" />
              <span>30 Table Methods</span>
            </div>
            <ul className="text-xs text-[var(--ppt-text-secondary)] space-y-1">
              <li>• addTable, updateTable, updateTableData, removeTable</li>
              <li>• addTableRow, addTableColumn, removeTableRow, removeTableColumn</li>
              <li>• mergeCells, splitCell, styleTable, styleColumn, styleRow, styleCell</li>
              <li>• getTableData, getColumnData, getRowData, getCellData</li>
              <li>• cloneTable, updateRowData, updateColumnData, updateTableCell</li>
            </ul>
          </div>
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
            <div className="flex items-center gap-2 text-xs font-bold text-[#D24726] mb-2">
              <BarChart3 className="w-4 h-4" />
              <span>Auto-Pagination Features</span>
            </div>
            <ul className="text-xs text-[var(--ppt-text-secondary)] space-y-1">
              <li>• EMU-based row height calculation</li>
              <li>• Automatic slide cloning on overflow</li>
              <li>• Repeating header rows on each page</li>
              <li>• Footer/summary row anchoring</li>
              <li>• Preserves cell formatting & merges</li>
            </ul>
          </div>
        </div>

        <CodeBlock
          code={`import { PPTXTemplater } from 'node-pptx-templater';

const ppt = await PPTXTemplater.load('./templates/invoice.pptx');
ppt.useSlide(3);

// Auto-paginate 100+ rows across multiple slides
await ppt.updateTable('TransactionsTable', {
  data: transactionRows,
  options: {
    paginate: true,
    maxSlideHeight: 4800000, // EMU boundary
    repeatHeader: true,
    preserveSummaryRow: true
  }
});

const buffer = await ppt.toBuffer();`}
          language="javascript"
          filename="table-auto-pagination.js"
        />
      </div>
    ),
  },
  {
    id: 'cap-5',
    category: 'Serverless & Edge',
    title: 'Serverless & Edge Runtime Support',
    subtitle: 'Zero-Disk I/O, Sub-15ms Cold Start, Stream Adapters',
    signature: 'Runtime Compatibility v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Designed for serverless and edge environments with zero temporary file writes and streaming exports.
        </p>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)] text-center">
            <Zap className="w-8 h-8 text-[#D24726] mx-auto mb-2" />
            <h4 className="font-bold text-sm text-[var(--ppt-text-primary)]">AWS Lambda</h4>
            <p className="text-xs text-[var(--ppt-text-secondary)] mt-1">In-memory VFS, Buffer/Stream export, no /tmp writes</p>
          </div>
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)] text-center">
            <ShieldCheck className="w-8 h-8 text-emerald-500 mx-auto mb-2" />
            <h4 className="font-bold text-sm text-[var(--ppt-text-primary)]">Cloudflare Workers</h4>
            <p className="text-xs text-[var(--ppt-text-secondary)] mt-1">ArrayBuffer I/O, V8 Isolates compatible, zero fs</p>
          </div>
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)] text-center">
            <Layers className="w-8 h-8 text-blue-500 mx-auto mb-2" />
            <h4 className="font-bold text-sm text-[var(--ppt-text-primary)]">Vercel Edge</h4>
            <p className="text-xs text-[var(--ppt-text-secondary)] mt-1">Web Response API, streaming, edge runtime native</p>
          </div>
        </div>

        <CodeBlock
          code={`// AWS Lambda Handler
import { PPTXTemplater } from 'node-pptx-templater';

export const handler = async (event) => {
  const ppt = await PPTXTemplater.load(templateBuffer);
  ppt.useSlide(1).replaceText(event.variables);
  return await ppt.toBuffer(); // S3 upload

// Cloudflare Workers
export default {
  async fetch(request) {
    const ppt = await PPTXTemplater.load(arrayBuffer);
    return new Response(await ppt.toArrayBuffer(), {
      headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }
    });
  }
};`}
          language="javascript"
          filename="serverless-handlers.js"
        />
      </div>
    ),
  },
  {
    id: 'cap-6',
    category: 'Security & Compliance',
    title: 'Hardened XML Security & Corporate Compliance',
    subtitle: 'XXE Prevention, Billion Laughs Defense, Zip-Slip Protection, Enterprise Classifiers',
    signature: 'Security v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Enterprise-grade security built into the XML parsing and package handling layer.
        </p>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
            <div className="flex items-center gap-2 text-xs font-bold text-[#D24726] mb-2">
              <ShieldCheck className="w-4 h-4" />
              <span>XML Security</span>
            </div>
            <ul className="text-xs text-[var(--ppt-text-secondary)] space-y-1">
              <li>• XXE entity resolution blocking</li>
              <li>• Billion Laughs recursion guards</li>
              <li>• Zip-Slip path traversal defense</li>
              <li>• DTD/DOCTYPE rejection</li>
              <li>• Custom entity expansion limits</li>
            </ul>
          </div>
          <div className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
            <div className="flex items-center gap-2 text-xs font-bold text-[#D24726] mb-2">
              <FileText className="w-4 h-4" />
              <span>Corporate Compliance</span>
            </div>
            <ul className="text-xs text-[var(--ppt-text-secondary)] space-y-1">
              <li>• Preserves slide master templates</li>
              <li>• Maintains custom XML metadata</li>
              <li>• Keeps enterprise sensitivity labels</li>
              <li>• Retains headers/footers</li>
              <li>• No schema-breaking alterations</li>
            </ul>
          </div>
        </div>
      </div>
    ),
  },
  {
    id: 'cap-7',
    category: '8 Canonical Categories',
    title: 'Strict 8 Standardized API Categories',
    subtitle: '130+ Methods Organized into Canonical Categories',
    signature: 'API Architecture v3.0.0',
    content: (
      <div className="space-y-4">
        <p className="text-sm text-[var(--ppt-text-secondary)] leading-relaxed">
          Every public API method is strictly categorized into one of 8 canonical categories with fixed method counts.
        </p>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          {[
            { name: 'Import/Export', count: 18, icon: <FileText className="w-4 h-4" />, desc: '7 Static, 8 Export, 3 Extraction' },
            { name: 'Slides', count: 24, icon: <Layers className="w-4 h-4" />, desc: 'Lifecycle, Sections, Visibility' },
            { name: 'Text & Placeholders', count: 10, icon: <FileText className="w-4 h-4" />, desc: 'AST Run Healing, Lists' },
            { name: 'Tables', count: 30, icon: <Table className="w-4 h-4" />, desc: 'Auto-Pagination, Merges, Styling' },
            { name: 'Charts', count: 11, icon: <BarChart3 className="w-4 h-4" />, desc: '17 Types, Excel Dual-Sync' },
            { name: 'Shapes', count: 11, icon: <Layers className="w-4 h-4" />, desc: 'Vector Shapes, Groups, Z-Order' },
            { name: 'Images & Media', count: 11, icon: <Image className="w-4 h-4" />, desc: 'PNG, WebP, SVG, Video, Audio' },
            { name: 'Elements', count: 15, icon: <Layers className="w-4 h-4" />, desc: 'Queries, Z-Order, Hyperlinks' },
          ].map((cat, idx) => (
            <div key={idx} className="ppt-card-surface p-4 rounded-xl border border-[var(--ppt-card-border)]">
              <div className="flex items-center gap-2 text-[#D24726] mb-2">
                <div className="w-8 h-8 rounded-lg bg-[#D24726]/10 flex items-center justify-center">
                  {cat.icon}
                </div>
                <div>
                  <div className="font-bold text-sm text-[var(--ppt-text-primary)]">{cat.name}</div>
                  <div className="text-[10px] text-[var(--ppt-text-secondary)]">{cat.count} methods</div>
                </div>
              </div>
              <p className="text-xs text-[var(--ppt-text-secondary)]">{cat.desc}</p>
            </div>
          ))}
        </div>
      </div>
    ),
  },
];

export default function CapabilitiesPage() {
  return (
    <PowerPointSlideDeck
      slides={CAPABILITY_SLIDES}
      activeOnfirst={true}
      categoryTitle="Capabilities"
    />
  );
}