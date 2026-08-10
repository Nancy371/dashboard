import { useEffect, useMemo, useState } from 'react';
import { Alert, Button, Card, Col, Descriptions, Drawer, Empty, Form, Input, Modal, Row, Select, Space, Spin, Statistic, Table, Tag, Typography, message } from 'antd';
import type { ColumnsType } from 'antd/es/table';
import * as echarts from 'echarts';
import { Download, FileText, RefreshCw } from 'lucide-react';
import { api, downloadExport } from './api/client';
import type { Filters, Summary } from './types/dashboard';
import { num, pct } from './utils/format';

const { Title, Text } = Typography;

const T = {
  title: '\u65b0\u54c1\u76d1\u63a7\u770b\u677f',
  stockNote: '\u5f53\u524d\u73b0\u8d27\u7387\u4ec5\u57fa\u4e8e\u5e93\u5b58\u6570\u636e\u6709\u6548\u7684\u7ecf\u8425\u533a\u57df\u8ba1\u7b97\uff0c\u5e7f\u5dde\u3001\u6df1\u5733\u5e93\u5b58\u6570\u636e\u6682\u7f3a\u3002',
};

function useChart(id: string, option: echarts.EChartsOption, deps: unknown[]) {
  useEffect(() => {
    const el = document.getElementById(id);
    if (!el) return;
    const chart = echarts.init(el);
    chart.setOption(option);
    const resize = () => chart.resize();
    window.addEventListener('resize', resize);
    return () => {
      window.removeEventListener('resize', resize);
      chart.dispose();
    };
  }, deps);
}

export default function App() {
  const [health, setHealth] = useState<any>();
  const [summary, setSummary] = useState<Summary>();
  const [regions, setRegions] = useState<any[]>([]);
  const [purchasers, setPurchasers] = useState<any[]>([]);
  const [products, setProducts] = useState<any>({ items: [], total: 0, page: 1, page_size: 20 });
  const [trend, setTrend] = useState<any>();
  const [filters, setFilters] = useState<Filters>({});
  const [loading, setLoading] = useState(true);
  const [drawerSku, setDrawerSku] = useState<string>();
  const [skuRegions, setSkuRegions] = useState<any[]>([]);
  const [formulaOpen, setFormulaOpen] = useState(false);

  async function load(extra: Record<string, any> = {}) {
    setLoading(true);
    try {
      const params = { ...filters, ...extra };
      const [h, s, r, p, prod, tr] = await Promise.all([
        api.get('/health'),
        api.get('/summary'),
        api.get('/regions'),
        api.get('/purchasers'),
        api.get('/products', { params: { ...params, page_size: 20 } }),
        api.get('/sales-trend', { params }),
      ]);
      setHealth(h.data);
      setSummary(s.data);
      setRegions(r.data);
      setPurchasers(p.data);
      setProducts(prod.data);
      setTrend(tr.data);
    } catch (err) {
      message.error('\u6570\u636e\u52a0\u8f7d\u5931\u8d25\uff0c\u8bf7\u786e\u8ba4\u540e\u7aef\u5df2\u542f\u52a8');
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    load();
  }, []);

  const regionOption = useMemo<echarts.EChartsOption>(() => ({
    grid: { left: 96, right: 40, top: 20, bottom: 20 },
    xAxis: { type: 'value', max: 1, axisLabel: { formatter: (v: number) => `${Math.round(v * 100)}%` } },
    yAxis: { type: 'category', data: regions.map((r) => r.region_standard) },
    tooltip: { formatter: (p: any) => {
      const r = regions[p.dataIndex];
      return `${r.region_standard}<br/>${r.inventory_data_status}<br/>${pct(r.store_in_stock_rate)}<br/>启用 ${num(r.enabled_store_count)} / 有库存 ${num(r.in_stock_store_count)}`;
    }},
    series: [{ type: 'bar', data: regions.map((r) => r.store_in_stock_rate ?? 0), itemStyle: { color: '#1677ff' }, label: { show: true, formatter: (p: any) => regions[p.dataIndex].store_in_stock_rate == null ? '数据暂缺' : pct(regions[p.dataIndex].store_in_stock_rate) } }],
  }), [regions]);
  useChart('regionChart', regionOption, [regionOption]);

  const trendOption = useMemo<echarts.EChartsOption>(() => ({
    tooltip: {},
    xAxis: { type: 'category', data: trend?.labels ?? [] },
    yAxis: { type: 'value' },
    series: [{ type: 'line', smooth: true, data: trend?.values ?? [], color: '#1677ff', areaStyle: { opacity: 0.12 } }],
  }), [trend]);
  useChart('trendChart', trendOption, [trendOption]);

  const issueOption = useMemo<echarts.EChartsOption>(() => ({
    tooltip: {},
    xAxis: { type: 'category', data: ['现货率为0', '0<现货率<50%', '有库存5月无销售', '库存待补充'] },
    yAxis: { type: 'value' },
    series: [{ type: 'bar', data: [summary?.zero_stock_rate_sku_count ?? 0, summary?.positive_low_stock_rate_sku_count ?? 0, summary?.has_stock_no_recent_sales_sku_count ?? 0, summary?.gz_sz_inventory_pending_sku_count ?? 0], color: '#ef4444' }],
  }), [summary]);
  useChart('issueChart', issueOption, [issueOption]);

  const columns: ColumnsType<any> = [
    { title: '等级', dataIndex: 'overall_issue_level', fixed: 'left', width: 80 },
    { title: 'SKU编码', dataIndex: 'sku_code', fixed: 'left', width: 140, render: (v) => <Button type="link" onClick={async () => { setDrawerSku(v); const res = await api.get(`/products/${v}/regions`); setSkuRegions(res.data); }}>{v}</Button> },
    { title: '商品名称', dataIndex: 'product_name', width: 220 },
    { title: '区域', dataIndex: 'region_standard', width: 90 },
    { title: '采购类型', dataIndex: 'procurement_type_standard', width: 90 },
    { title: '提报采购', dataIndex: 'purchaser', width: 110 },
    { title: '现货率', dataIndex: 'store_in_stock_rate', width: 110, render: pct },
    { title: '启用门店', dataIndex: 'enabled_store_count', width: 100, render: num },
    { title: '有库存门店', dataIndex: 'in_stock_store_count', width: 110, render: num },
    { title: '5月销量', dataIndex: 'may_qty', width: 100, render: num },
    { title: '6月截至17日', dataIndex: 'jun_until_17_qty', width: 120, render: num },
    { title: '业务问题', dataIndex: 'business_issue_tags', width: 220 },
  ];

  async function recalc() {
    setLoading(true);
    const res = await api.post('/recalculate');
    if (res.data.success) {
      message.success('\u91cd\u65b0\u8ba1\u7b97\u5b8c\u6210');
      await load();
    } else {
      message.warning(res.data.message);
    }
    setLoading(false);
  }

  return (
    <div className="app">
      <header className="topbar">
        <div>
          <Title level={3}>{T.title}</Title>
          <Text type="secondary">{T.stockNote}</Text>
        </div>
        <Space>
          <Button icon={<RefreshCw size={16} />} onClick={recalc}>重新计算</Button>
          <Button icon={<Download size={16} />} onClick={() => downloadExport('products')}>导出数据</Button>
          <Button icon={<FileText size={16} />} onClick={() => setFormulaOpen(true)}>查看数据口径</Button>
        </Space>
      </header>

      {loading && <Spin fullscreen />}
      {!health && !loading && <Alert type="error" message="后端未连接或数据加载失败" />}
      {health && (
        <Descriptions className="meta" size="small" bordered column={4}>
          <Descriptions.Item label="数据更新时间">{health.loaded_at}</Descriptions.Item>
          <Descriptions.Item label="最近完整销售月">{health.recent_full_month}</Descriptions.Item>
          <Descriptions.Item label="销售数据截至">{health.latest_sales_end_date}</Descriptions.Item>
          <Descriptions.Item label="版本">{health.data_version_label || health.data_version}</Descriptions.Item>
        </Descriptions>
      )}

      <Card className="filters">
        <Form layout="inline" onValuesChange={(_, values) => setFilters(values)}>
          <Form.Item name="procurement_type" label="采购类型"><Select allowClear style={{ width: 110 }} options={[{ value: '集采' }, { value: '地采' }]} /></Form.Item>
          <Form.Item name="region" label="经营区域"><Select allowClear style={{ width: 120 }} options={regions.map((r) => ({ value: r.region_standard }))} /></Form.Item>
          <Form.Item name="purchaser" label="提报采购"><Select allowClear showSearch style={{ width: 150 }} options={purchasers.map((p) => ({ value: p.purchaser || '-' }))} /></Form.Item>
          <Form.Item name="issue_type" label="问题类型"><Select allowClear style={{ width: 180 }} options={[{ value: 'low_rate', label: '低现货率' }, { value: 'rate_zero', label: '现货率为0' }, { value: 'stock_no_sales', label: '有库存5月无销售' }, { value: 'inventory_pending', label: '库存待补充' }]} /></Form.Item>
          <Form.Item name="keyword" label="搜索"><Input placeholder="SKU/商品名称" allowClear /></Form.Item>
          <Button type="primary" onClick={() => load()}>应用筛选</Button>
          <Button onClick={() => { setFilters({}); load({}); }}>重置筛选</Button>
        </Form>
      </Card>

      <Row gutter={[16, 16]}>
        {[
          ['新品SKU数', summary?.sku_count],
          ['有效现货率SKU', summary?.valid_stock_rate_sku_count],
          ['总体加权现货率', pct(summary?.weighted_stock_rate)],
          ['低现货率SKU总数', summary?.low_stock_rate_total_sku_count],
          ['现货率为0', summary?.zero_stock_rate_sku_count],
          ['0<现货率<50%', summary?.positive_low_stock_rate_sku_count],
          ['有库存5月无销售', summary?.has_stock_no_recent_sales_sku_count],
          ['库存待补充SKU', summary?.gz_sz_inventory_pending_sku_count],
        ].map(([label, value]) => (
          <Col xs={24} sm={12} lg={6} key={label as string}>
            <Card><Statistic title={label as string} value={value as any ?? '-'} /></Card>
          </Col>
        ))}
      </Row>

      <Row gutter={[16, 16]} className="charts">
        <Col xs={24} lg={12}><Card title="各经营区域当前现货率"><div id="regionChart" className="chart" /></Card></Col>
        <Col xs={24} lg={12}><Card title="1—6月新品销量趋势"><div id="trendChart" className="chart" /></Card></Col>
        <Col xs={24}><Card title="问题商品分布"><div id="issueChart" className="chart small" /></Card></Col>
      </Row>

      <Card title="SKU明细" className="table-card">
        {products.items.length ? (
          <Table rowKey={(r) => `${r.sku_code}-${r.region_standard}`} columns={columns} dataSource={products.items} scroll={{ x: 1700 }} pagination={{ total: products.total, pageSize: products.page_size, onChange: (page) => load({ page }) }} />
        ) : <Empty description="筛选结果为空" />}
      </Card>

      <Drawer title={`SKU区域明细 ${drawerSku ?? ''}`} open={!!drawerSku} onClose={() => setDrawerSku(undefined)} width={900}>
        <Table rowKey="region_standard" size="small" dataSource={skuRegions} pagination={false} columns={[
          { title: '区域', dataIndex: 'region_standard' },
          { title: '库存状态', dataIndex: 'inventory_data_status' },
          { title: '现货率', dataIndex: 'store_in_stock_rate', render: pct },
          { title: '1月', dataIndex: 'jan_qty', render: num },
          { title: '5月', dataIndex: 'may_qty', render: num },
          { title: '6月截至17日', dataIndex: 'jun_until_17_qty', render: num },
          { title: '问题标签', dataIndex: 'business_issue_tags' },
        ]} />
      </Drawer>

      <Modal title="数据口径" open={formulaOpen} onCancel={() => setFormulaOpen(false)} footer={null}>
        <p>有库存门店数 = 启用门店数 - 缺货门店数。</p>
        <p>现货率 = 有库存门店数 ÷ 启用门店数；汇总现货率使用加权计算，超过100%时按100%展示。</p>
        <p>现货率低于50%包含现货率为0；广州、深圳库存数据暂缺，不参与分子和分母。</p>
        <p>销售默认使用总销量_剔除一盘货，6月数据截至2026年6月17日。</p>
        <p>不计算任何动销率，不制作历史现货率趋势。</p>
      </Modal>
    </div>
  );
}
