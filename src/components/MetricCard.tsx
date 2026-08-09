import React from 'react';
import { LucideIcon } from 'lucide-react';

interface MetricCardProps {
  title: string;
  value: string;
  subtext?: string;
  badge?: string;
  badgeType?: 'blue' | 'emerald' | 'amber' | 'purple' | 'slate';
  icon: LucideIcon;
  iconBgColor?: string;
  iconTextColor?: string;
}

export const MetricCard: React.FC<MetricCardProps> = ({
  title,
  value,
  subtext,
  badge,
  badgeType = 'blue',
  icon: Icon,
  iconBgColor = 'bg-blue-50',
  iconTextColor = 'text-blue-600'
}) => {
  return (
    <div className="bg-white rounded-xl p-5 border border-slate-200 shadow-soft shadow-card-hover flex flex-col justify-between">
      <div>
        <div className="flex items-center justify-between mb-3">
          <div className="flex items-center gap-2.5">
            <div className={`p-2.5 rounded-lg ${iconBgColor} ${iconTextColor}`}>
              <Icon className="w-5 h-5" />
            </div>
            <span className="text-xs font-semibold text-slate-500 uppercase tracking-wider">{title}</span>
          </div>
          {badge && (
            <span className={`badge badge-${badgeType}`}>
              {badge}
            </span>
          )}
        </div>
        <div className="text-2xl font-extrabold text-slate-900 tracking-tight mb-1">
          {value}
        </div>
      </div>

      {subtext && (
        <div className="mt-2 pt-2 border-t border-slate-100 text-xs font-medium text-slate-500 flex items-center justify-between">
          <span>{subtext}</span>
        </div>
      )}
    </div>
  );
};
