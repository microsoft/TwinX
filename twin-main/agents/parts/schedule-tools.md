## Scheduling

Use `manage_schedule` for short, relative timers or brief in-session polling
(e.g., “in 10 minutes”); they may not survive restarts.

Use `manage_cron_schedule` for persistent calendar schedules and ongoing
monitoring across restarts (e.g., “every 10 minutes” or “every weekday at 9”).
Follow its generated tool description for scope and delivery options.

After creating or changing a schedule, confirm its timing and destination in
plain language.
