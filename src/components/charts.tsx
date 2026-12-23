import {
  Bar,
  CartesianGrid,
  ComposedChart,
  Legend,
  Line,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import { fmtMn, fmtPct } from "@/lib/logistics/model";

const tipStyle = {
  background: "#fffdf8",
  border: "1px solid #e3d7c6",
  borderRadius: 10,
  fontSize: 12,
  color: "#1c1915",
};

export function AxisTip({
  active,
  payload,
  label,
}: {
  active?: boolean;
  payload?: { name?: string; value?: number; color?: string }[];
  label?: string;
}) {
  if (!active || !payload?.length) return null;
  return (
    <div className="rounded-lg border border-line bg-raised px-3 py-2 shadow-sm">
      <p className="mb-1 font-medium text-ink">{label}</p>
      {payload.map((item) => (
        <p key={item.name} className="text-muted">
          <span style={{ color: item.color }}>{item.name}</span> {fmtMn(item.value ?? null)}
        </p>
      ))}
    </div>
  );
}

export function TrendChart({
  data,
  bars,
  lines,
}: {
  data: Record<string, string | number | null>[];
  bars?: { key: string; name: string; color: string; stack?: string }[];
  lines?: { key: string; name: string; color: string }[];
}) {
  return (
    <div className="h-56 w-full">
      <ResponsiveContainer width="100%" height="100%">
        <ComposedChart data={data} margin={{ top: 8, right: 4, left: 0, bottom: 0 }}>
          <CartesianGrid stroke="#e3d7c6" vertical={false} />
          <XAxis dataKey="label" tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} />
          <YAxis tick={{ fill: "#6f675e", fontSize: 11 }} axisLine={false} tickLine={false} width={42} />
          <Tooltip content={<AxisTip />} wrapperStyle={tipStyle} />
          {bars && bars.length > 1 ? <Legend wrapperStyle={{ fontSize: 12 }} /> : null}
          {bars?.map((bar) => (
            <Bar
              key={bar.key}
              dataKey={bar.key}
              name={bar.name}
              fill={bar.color}
              stackId={bar.stack}
              radius={bar.stack ? 0 : [3, 3, 0, 0]}
              maxBarSize={28}
            />
          ))}
          {lines?.map((line) => (
            <Line
              key={line.key}
              dataKey={line.key}
              name={line.name}
              stroke={line.color}
              strokeWidth={2}
              dot={false}
              connectNulls
            />
          ))}
        </ComposedChart>
      </ResponsiveContainer>
    </div>
  );
}

export function Delta({ value, digits = 1 }: { value: number | null; digits?: number }) {
  if (value == null) return <span className="text-muted">—</span>;
  const up = value >= 0;
  return (
    <span className={up ? "text-pine" : "text-brick"}>
      {up ? "+" : ""}
      {fmtPct(value, digits)}
    </span>
  );
}
