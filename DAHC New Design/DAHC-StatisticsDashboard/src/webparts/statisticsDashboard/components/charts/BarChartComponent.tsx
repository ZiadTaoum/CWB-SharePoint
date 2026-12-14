import * as React from 'react';
import {
  Chart as ChartJS,
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend,
} from 'chart.js';
import { Bar } from 'react-chartjs-2';

ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  Title,
  Tooltip,
  Legend
);

export interface IBarChartProps {
  data: { [key: string]: number };
  title?: string;
  colors?: string[];
  horizontal?: boolean;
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

const DEFAULT_COLOR = '#0078D4';

export const BarChartComponent: React.FC<IBarChartProps> = ({ 
  data, 
  title, 
  colors, 
  horizontal = false,
  legend
}) => {
  const labels = Object.keys(data);
  const values = Object.values(data);

  const palette = ((): string[] => {
    if (Array.isArray(colors) && colors.length > 0) return colors;
    return [DEFAULT_COLOR];
  })();

  const perBarColors = labels.map((_, i) => palette[i % palette.length]);

  const chartData = {
    labels,
    datasets: [
      {
        label: title || 'Count',
        data: values,
        backgroundColor: perBarColors,
        borderColor: perBarColors,
        borderWidth: 1,
      },
    ],
  };

  const options: any = {
    indexAxis: horizontal ? ('y' as const) : ('x' as const),
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: {
        display: false,
        position: (legend?.position || 'bottom') as ('top' | 'bottom' | 'left' | 'right'),
        align: (legend?.align || 'center') as ('start' | 'center' | 'end'),
        labels: {
          boxWidth: legend?.labels?.boxWidth ?? 10,
          boxHeight: legend?.labels?.boxHeight ?? 10,
          usePointStyle: legend?.labels?.usePointStyle ?? true,
          pointStyle: (legend?.labels?.pointStyle || 'circle') as ('circle' | 'rect' | 'rectRounded' | 'triangle'),
          padding: legend?.labels?.padding ?? 10,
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
            const v = (context?.parsed?.y !== undefined && context?.parsed?.y !== null)
              ? context.parsed.y
              : context?.parsed?.x;
            return `${v}`;
          }
        }
      }
    },
    scales: {
      y: {
        beginAtZero: true,
        grid: {
          color: 'rgba(229, 235, 240, 1)'
        },
        ticks: {
           display: false, //this is for the number on the left side of the bar
          precision: 0,
          color: '#4E7095'
        }
      },
      x: {
        grid: {
          display: false
        },
        ticks: {
          display: false,
          color: '#4E7095'
        }
      }
    },
    datasets: {
      bar: {
        borderRadius: 10,
        barThickness: 55,
        maxBarThickness: 60
      }
    },
            datalabels: {
            display: false,
        }
  };

  return (
    <div className="statisticsdashboard__chart statisticsdashboard__chart--bar" style={{ maxWidth: '680px', margin: '0 auto', minHeight: 320 }}>
      <Bar data={chartData} options={options} />
      {(legend?.display !== undefined ? Boolean(legend.display) : false) && labels.length > 0 && (
        <div className="statisticsdashboard__legend statisticsdashboard__legend--bar" aria-label="Chart legend">
          {labels.map((label, i) => (
            <div key={`${label}-${i}`} className="statisticsdashboard__legend-item statisticsdashboard__legend-item--bar">
              <span
                className="statisticsdashboard__legend-dot"
                style={{ backgroundColor: perBarColors[i], borderColor: perBarColors[i] }}
              />
              <span
                className="statisticsdashboard__legend-text"
                style={{ color: perBarColors[i] }}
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
