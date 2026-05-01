import type { ComponentProps, ReactNode } from "react";

import { cn } from "../../lib/utils";

type ButtonProps = ComponentProps<"button"> & {
  variant?: "primary" | "secondary" | "ghost" | "danger";
  size?: "sm" | "md" | "icon";
};

export function Button({
  className,
  variant = "primary",
  size = "md",
  ...props
}: ButtonProps) {
  return (
    <button
      className={cn("ui-button", `ui-button--${variant}`, `ui-button--${size}`, className)}
      {...props}
    />
  );
}

export function Card({ className, ...props }: ComponentProps<"section">) {
  return <section className={cn("ui-card", className)} {...props} />;
}

export function CardHeader({ className, ...props }: ComponentProps<"div">) {
  return <div className={cn("ui-card__header", className)} {...props} />;
}

export function CardTitle({ className, ...props }: ComponentProps<"h2">) {
  return <h2 className={cn("ui-card__title", className)} {...props} />;
}

export function CardContent({ className, ...props }: ComponentProps<"div">) {
  return <div className={cn("ui-card__content", className)} {...props} />;
}

type CheckboxProps = Omit<ComponentProps<"input">, "type"> & {
  label: string;
  description?: string;
};

export function Checkbox({ className, label, description, id, ...props }: CheckboxProps) {
  return (
    <label className={cn("ui-checkbox", className)} htmlFor={id}>
      <input id={id} type="checkbox" {...props} />
      <span className="ui-checkbox__box" aria-hidden="true" />
      <span className="ui-checkbox__text">
        <span>{label}</span>
        {description ? <small>{description}</small> : null}
      </span>
    </label>
  );
}

export function Progress({ value, className }: { value: number; className?: string }) {
  const safeValue = Math.max(0, Math.min(100, value || 0));
  return (
    <div className={cn("ui-progress", className)} role="progressbar" aria-valuenow={safeValue}>
      <span style={{ width: `${safeValue}%` }} />
    </div>
  );
}

type AlertProps = ComponentProps<"div"> & {
  tone?: "info" | "success" | "warning" | "danger";
};

export function Alert({ className, tone = "info", ...props }: AlertProps) {
  return <div className={cn("ui-alert", `ui-alert--${tone}`, className)} {...props} />;
}

export function Badge({
  className,
  tone = "neutral",
  ...props
}: ComponentProps<"span"> & { tone?: "neutral" | "green" | "amber" | "blue" | "red" }) {
  return <span className={cn("ui-badge", `ui-badge--${tone}`, className)} {...props} />;
}

export function Table({ className, ...props }: ComponentProps<"table">) {
  return <table className={cn("ui-table", className)} {...props} />;
}

export function Tooltip({ content, children }: { content: string; children: ReactNode }) {
  return (
    <span className="ui-tooltip" data-tooltip={content}>
      {children}
    </span>
  );
}

