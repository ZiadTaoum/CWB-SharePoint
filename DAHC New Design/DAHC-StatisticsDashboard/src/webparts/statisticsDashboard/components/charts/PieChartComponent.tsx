import * as React from 'react';
import { Chart as ChartJS, ArcElement, Tooltip, Legend } from 'chart.js';
import { Pie, Doughnut } from 'react-chartjs-2';

ChartJS.register(ArcElement, Tooltip, Legend);

export interface IPieChartProps {
  data: { [key: string]: number };
  title?: string;
  colors?: string[];
  type?: 'pie' | 'doughnut';
  legend?: {
    display?: boolean;
    position?: 'top' | 'bottom' | 'left' | 'right';
    align?: 'start' | 'center' | 'end';
    labels?: {
      boxWidth?: number;
      boxHeight?: number;
      padding?: number;
      fontSize?: number;
      usePointStyle?: boolean;
      pointStyle?: 'circle' | 'rect' | 'rectRounded' | 'triangle';
    };
  };
}

const DEFAULT_COLORS = [
  '#0078D4', '#107C10', '#D83B01', '#FFB900', '#E81123',
  '#5C2D91', '#008272', '#00B7C3', '#68768A', '#CA5010'
];

export const PieChartComponent: React.FC<IPieChartProps> = ({ data, title, colors, type = 'pie', legend }) => {
  const labels = Object.keys(data);
  const values = Object.values(data);

  const statusColorMap: Record<string, string> = {
    open: '#003C71',
    closed: '#FF8F8A'
  };

  const basePalette = Array.isArray(colors) && colors.length > 0 ? colors : DEFAULT_COLORS;
  const bgColors = labels.map((l, i) => {
    const k = String(l || '').trim().toLowerCase();
    if (statusColorMap[k]) return statusColorMap[k];
    return basePalette[i % basePalette.length];
  });

  const chartData = {
    labels,
    datasets: [
      {
        data: values,
        backgroundColor: bgColors,
        borderColor: 'rgba(255,255,255,0.9)',
        borderWidth: 1,
      },
    ],
  };

  const options: any = {
    responsive: true,
    maintainAspectRatio: true,
    cutout: type === 'doughnut' ? '68%' : undefined,
    layout: {
      padding: {
        top: 4,
        bottom: 4
      }
    },
    plugins: {
      legend: {
        display: false,
        position: (legend?.position || 'top') as ('top' | 'bottom' | 'left' | 'right'),
        align: (legend?.align || 'center') as ('start' | 'center' | 'end'),
        labels: {
          boxWidth: legend?.labels?.boxWidth ?? 10,
          boxHeight: legend?.labels?.boxHeight ?? 10,
          usePointStyle: legend?.labels?.usePointStyle ?? true,
          pointStyle: (legend?.labels?.pointStyle || 'circle') as ('circle' | 'rect' | 'rectRounded' | 'triangle'),
          padding: legend?.labels?.padding ?? 8,
          font: {
            size: legend?.labels?.fontSize ?? 12,
            weight: '400' as const
          },
          color: (ctx: any) => {
            const chart = ctx?.chart;
            const idx = Number(ctx?.dataIndex);
            const bg = chart?.data?.datasets?.[0]?.backgroundColor;
            if (Array.isArray(bg)) return String(bg[idx] || bg[0] || '#003C71');
            return String(bg || '#003C71');
          },
          generateLabels: (chart: any) => {
            const ds = chart?.data?.datasets?.[0];
            const bg = ds?.backgroundColor;
            const chartLabels: string[] = Array.isArray(chart?.data?.labels) ? chart.data.labels : [];

            return chartLabels.map((text, i) => {
              const fillStyle = Array.isArray(bg) ? (bg[i] || bg[0]) : bg;
              return {
                text: String(text),
                fillStyle,
                strokeStyle: fillStyle,
                lineWidth: 0,
                hidden: false,
                datasetIndex: 0,
                index: i,
                pointStyle: (legend?.labels?.pointStyle || 'circle')
              };
            });
          }
        }
      },
      title: {
        display: false,
        text: title || '',
        font: {
          size: 16,
          weight: 'bold' as const
        },
        padding: {
          top: 10,
          bottom: 20
        }
      },
      tooltip: {
        backgroundColor: 'rgba(0, 47, 112, 0.92)',
        titleColor: '#fff',
        bodyColor: '#fff',
        padding: 10,
        cornerRadius: 10,
        callbacks: {
          label: function(context: any) {
            const label = context.label || '';
            const value = context.parsed || 0;
            const total = context.dataset.data.reduce((a: number, b: number) => a + b, 0);
            const percentage = ((value / total) * 100).toFixed(1);
            return `${label}: ${value} (${percentage}%)`;
          }
        }
      }
    },
  };

  const ChartComponent = type === 'doughnut' ? Doughnut : Pie;

  const showLegend = legend?.display !== undefined ? Boolean(legend.display) : true;

  return (
    <div className="statisticsdashboard__chart statisticsdashboard__chart--pie" style={{ maxWidth: '420px', margin: '0 auto' }}>
      <ChartComponent data={chartData} options={options} />
      {showLegend && labels.length > 0 && (
        <div className="statisticsdashboard__legend statisticsdashboard__legend--pie" aria-label="Chart legend">
          {labels.map((label, i) => (
            <div key={`${label}-${i}`} className="statisticsdashboard__legend-item statisticsdashboard__legend-item--pie">
              <span
                className="statisticsdashboard__legend-dot"
                style={{ backgroundColor: bgColors[i], borderColor: bgColors[i] }}
              />
              <span
                className="statisticsdashboard__legend-text"
                style={{ color: bgColors[i] }}
              >
                {label}
              </span>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
