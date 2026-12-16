import pandas as pd
from matplotlib import pyplot as plt
import numpy as np
from pathlib import Path
import re
from ecoff_fitter.graphs import plot_mic_distribution
from matplotlib.ticker import FuncFormatter
from scipy.stats import norm
from ecoff_fitter.range_search import CountRangeSelector


def plot_auto_def_distributions(
    row, row_number, auto_data, def_data, global_x_min, global_x_max, plot_dir
):

    low_log_auto, high_log_auto, weights_auto, fitter_auto, ecoff_auto = auto_data
    low_log_peaks, high_log_peaks, weights_peaks, fitter_peaks, ecoff_peaks = def_data

    status = row["Status"]

    ecoffinder_peaks = pd.to_numeric(
        row["ecoffinder_peaks"],
        errors="coerce",
    )

    # ---------------------------------------------------------
    # Existing Excel ECOFFs
    # ---------------------------------------------------------
    excel_ecoff = pd.to_numeric(
        row["ECOFF of individual distribution"],
        errors="coerce",
    )

    excel_aggr_ecoff = pd.to_numeric(
        row["ECOFF"],
        errors="coerce",
    )

    # ---------------------------------------------------------
    # Create side-by-side plots
    # ---------------------------------------------------------
    fig, (ax_peaks, ax_auto) = plt.subplots(
        1,
        2,
        figsize=(12, 4),
    )

    # =========================================================
    # LEFT: AUTO
    # =========================================================
    plot_mic_distribution(
        low_log_auto,
        high_log_auto,
        weights_auto,
        dilution_factor=2,
        mus=fitter_auto.mus_,
        sigmas=fitter_auto.sigmas_,
        pis=fitter_auto.pis_,
        log2_ecoff=np.log2(ecoff_auto),
        global_x_min=global_x_min,
        global_x_max=global_x_max,
        ax=ax_auto,
    )

    if pd.notna(excel_ecoff) and excel_ecoff > 0:
        ax_auto.axvline(
            np.log2(excel_ecoff),
            color="red",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel ECOFF = {excel_ecoff:g}",
        )

    if pd.notna(excel_aggr_ecoff) and excel_aggr_ecoff > 0:
        ax_auto.axvline(
            np.log2(excel_aggr_ecoff),
            color="green",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel aggregate ECOFF = {excel_aggr_ecoff:g}",
        )

    ax_auto.set_title(f"Auto distributions\n" f"K = {len(fitter_auto.mus_)}")

    # =========================================================
    # RIGHT: ECOFFINDER PEAKS
    # =========================================================
    plot_mic_distribution(
        low_log_peaks,
        high_log_peaks,
        weights_peaks,
        dilution_factor=2,
        mus=fitter_peaks.mus_,
        sigmas=fitter_peaks.sigmas_,
        pis=fitter_peaks.pis_,
        log2_ecoff=np.log2(ecoff_peaks),
        global_x_min=global_x_min,
        global_x_max=global_x_max,
        ax=ax_peaks,
    )

    if pd.notna(excel_ecoff) and excel_ecoff > 0:
        ax_peaks.axvline(
            np.log2(excel_ecoff),
            color="red",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel ECOFF = {excel_ecoff:g}",
        )

    if pd.notna(excel_aggr_ecoff) and excel_aggr_ecoff > 0:
        ax_peaks.axvline(
            np.log2(excel_aggr_ecoff),
            color="green",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel aggregate ECOFF = {excel_aggr_ecoff:g}",
        )

    ax_peaks.set_title(f"Manual distributions\n" f"K = {ecoffinder_peaks}")

    # ---------------------------------------------------------
    # Overall title
    # ---------------------------------------------------------
    fig.suptitle(
        f"{row['Agent']} — distribution {row['Distribution ID']} " f"({status})"
    )

    fig.tight_layout()

    # ---------------------------------------------------------
    # Save ONE image containing both plots
    # ---------------------------------------------------------
    safe_agent = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(row["Agent"]))

    fig.savefig(
        plot_dir / f"{row_number:03d}_{safe_agent}.png",
        dpi=300,
    )


def plot_mae(
    residual_df,
    plot_dir,
    residual_cols,
    title=None,
    ylim=None,
    group_by="Agent",
    *,
    horizontal=False,
    group_order=None,
):
    """Plot MAE with bootstrap intervals, using group_order when supplied."""
    display_names = {
        "Amoxicillin-clavulanic acid (ratio)": "Co-amoxiclav",
        "Trimethoprim-sulfamethoxazole": "Co-trimoxazole",
        "Aztreonam-avibactam": "AZT-AVI",
        "Cefepime-enmetazobactam-4": "FEP-ENM (4)",
        "Cefepime-enmetazobactam-8": "FEP-ENM (8)",
        "Cefepime-taniborbactam": "FEP-TAN",
        "Cefepime-tazobactam": "FEP-TAZ",
        "Cefepime-zidebactam": "FEP-ZID",
        "Ceftazidime-avibactam": "CAZ-AVI",
        "Ceftolozane-tazobactam": "C/T",
        "Imipenem-funobactam": "IPM-FUN",
        "Imipenem-relebactam": "IMI-REL",
        "Meropenem-vaborbactam": "MER-VAB",
        "Mezlocillin-sulbactam": "MEZ-SUL",
        "Piperacillin-sulbactam": "PIP-SUL",
        "Piperacillin-tazobactam": "PIP-TAZ",
    }

    def bootstrap_mae_ci(residuals, n_boot=10000, ci=95):
        residuals = np.asarray(residuals)
        residuals = residuals[~np.isnan(residuals)]

        if len(residuals) < 2:
            return np.nan, np.nan

        bootstrap_maes = [
            np.mean(
                np.abs(np.random.choice(residuals, size=len(residuals), replace=True))
            )
            for _ in range(n_boot)
        ]

        alpha = (100 - ci) / 2
        return (
            np.percentile(bootstrap_maes, alpha),
            np.percentile(bootstrap_maes, 100 - alpha),
        )

    groups = residual_df[group_by].drop_duplicates().tolist()

    if group_order is None:
        group_mae = {
            value: np.nanmean(
                np.abs(
                    residual_df.loc[
                        residual_df[group_by].eq(value), residual_cols
                    ].to_numpy()
                )
            )
            for value in groups
        }
        groups = sorted(groups, key=lambda value: group_mae[value], reverse=True)
    else:
        group_order = list(group_order)
        if len(group_order) != len(groups) or set(group_order) != set(groups):
            raise ValueError("group_order must contain each plotted group exactly once")
        groups = group_order

    display_groups = [display_names.get(value, value) for value in groups]
    group_positions = {value: i for i, value in enumerate(groups)}

    if horizontal:
        figsize = (10, max(7, len(groups) * 0.3))
    else:
        figsize = (max(10, len(groups) * 0.3), 7)
    fig, ax = plt.subplots(figsize=figsize)

    offsets = (
        [0] if len(residual_cols) == 1 else np.linspace(-0.2, 0.2, len(residual_cols))
    )
    colors = plt.cm.tab10.colors[: len(residual_cols)]

    for value in groups:
        group = residual_df[residual_df[group_by] == value]
        position = group_positions[value]

        for residual_col, offset, color in zip(residual_cols, offsets, colors):
            residuals = group[residual_col].to_numpy()
            residuals = residuals[~np.isnan(residuals)]

            if len(residuals) == 0:
                continue

            mae = np.mean(np.abs(residuals))
            low, high = bootstrap_mae_ci(residuals)
            error = None if np.isnan(low) else [[mae - low], [high - mae]]
            if horizontal:
                coords = (mae, position + offset)
                error_kwargs = {"xerr": error}
            else:
                coords = (position + offset, mae)
                error_kwargs = {"yerr": error}

            ax.errorbar(
                *coords,
                fmt="o",
                capsize=3,
                color=color,
                label=residual_col if position == 0 else None,
                **error_kwargs,
            )

    mae_limits = ylim if ylim else (0, None)
    if horizontal:
        ax.axvline(1, color="grey", linestyle="--", linewidth=0.8)
        ax.set_yticks(range(len(groups)), display_groups)
        ax.invert_yaxis()
        ax.set_xlabel("log2(ECOFF) MAE")
        ax.set_xlim(mae_limits)
    else:
        ax.axhline(1, color="grey", linestyle="--", linewidth=0.8)
        ax.set_xticks(range(len(groups)))
        ax.set_xticklabels(display_groups, rotation=90)
        ax.set_ylabel("log2(ECOFF) MAE")
        ax.set_ylim(mae_limits)
    ax.legend(frameon=False)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    if title is not None:
        ax.set_title(title)

    fig.tight_layout()
    plt.show()


def plot_residuals(
    residual_df,
    residual_col="Residual",
    *,
    group_by="Agent",
    horizontal=False,
    residual_limits=None,
    threshold=1,
    title=None,
):
    """Plot one point per signed residual, grouped by the given column."""
    positions, groups = pd.factorize(residual_df[group_by], use_na_sentinel=False)
    values = residual_df[residual_col]
    label = "Absolute difference between fitted log2(ECOFFs)"
    group_span = max(3, 0.45 * len(groups) + 1.5)
    if horizontal:
        fig, ax = plt.subplots(figsize=(10, group_span))
        ax.plot(values, positions, "o")
        ax.set_yticks(range(len(groups)), groups)
        ax.invert_yaxis()
        ax.set_xlabel(label)
        reference_line = ax.axvline
        set_limits = ax.set_xlim
    else:
        fig, ax = plt.subplots(figsize=(max(10, group_span), 7))
        ax.plot(positions, values, "o")
        ax.set_xticks(range(len(groups)), groups, rotation=90)
        ax.set_ylabel(label)
        reference_line = ax.axhline
        set_limits = ax.set_ylim

    reference_line(0, color="grey", linewidth=0.8)
    if threshold is not None:
        reference_line(threshold, color="grey", linestyle="--", linewidth=0.8)
    if residual_limits is not None:
        set_limits(residual_limits)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if title is not None:
        ax.set_title(title)
    fig.tight_layout()
    plt.show()


def plot_combined_distribution(
    agent,
    mean_density,
    mic_columns,
    low_log,
    high_log,
    weights,
    fitter,
    ecoff,
    plot_dir,
):

    fig, ax = plt.subplots(figsize=(8, 5))

    x = np.log2(np.array([float(mic) for mic in mic_columns]))

    y = mean_density.values

    # ---------------------------------------------------------
    # Empirical equal-weight distribution
    # ---------------------------------------------------------
    ax.bar(
        x,
        y,
        width=0.8,
        alpha=0.4,
        label="Mean observed distribution",
    )

    # ---------------------------------------------------------
    # Existing fitted-distribution plotting
    # ---------------------------------------------------------
    plot_mic_distribution(
        low_log,
        high_log,
        weights,
        dilution_factor=2,
        mus=fitter.mus_,
        sigmas=fitter.sigmas_,
        pis=fitter.pis_,
        log2_ecoff=np.log2(ecoff),
        global_x_min=x.min() - 1,
        global_x_max=x.max(),
        ax=ax,
    )

    ax.set_ylabel("Mean proportion of isolates")

    ax.set_xlabel("MIC")

    ax.set_title(f"{agent}\n" f"{len(fitter.mus_)} fitted distributions")

    ax.legend()

    fig.tight_layout()

    safe_agent = re.sub(
        r"[^A-Za-z0-9_.-]+",
        "_",
        str(agent),
    )

    fig.savefig(
        plot_dir / f"{safe_agent}_combined.png",
        dpi=300,
        bbox_inches="tight",
    )
    plt.show()
    plt.close(fig)


def plot_distribution(
    row,
    row_number,
    fit_data,
    global_x_min,
    global_x_max,
    plot_dir,
    density=False,
    observed_data=None,
    park_from_mic=None,
    excel_ecoff=None,
    groups='Agent'
):
    low_log, high_log, weights, fitter, ecoff = fit_data

    if excel_ecoff is None:
        excel_ecoff = pd.to_numeric(
            row["ECOFF of individual distribution"],
            errors="coerce",
        )

    excel_aggr_ecoff = pd.to_numeric(
        row["ECOFF"],
        errors="coerce",
    )

    fig, ax = plt.subplots(figsize=(6, 4))

    print(fitter.mus_, fitter.sigmas_, fitter.pis_)

    plot_mic_distribution(
        low_log,
        high_log,
        weights,
        dilution_factor=2,
        mus=fitter.mus_,
        sigmas=fitter.sigmas_,
        pis=fitter.pis_,
        log2_ecoff=np.log2(ecoff),
        global_x_min=global_x_min,
        global_x_max=global_x_max,
        ax=ax,
        density=density,
    )

    # The fitter's intervals only contain bins selected for fitting. Replace
    # those bars with the complete observed distribution when it is supplied;
    # the fitted curve above still comes from the selected fit.
    if observed_data is not None:
        for container in list(ax.containers):
            if container.get_label() == "Observed intervals":
                container.remove()

        observed = observed_data.copy()
        observed["MIC"] = pd.to_numeric(observed["MIC"], errors="coerce")
        observed["observations"] = pd.to_numeric(
            observed["observations"], errors="coerce"
        ).fillna(0)
        observed = observed.dropna(subset=["MIC"])
        observed = observed[observed["observations"] > 0]
        observed_x = np.log2(observed["MIC"].to_numpy(dtype=float))
        observed_y = observed["observations"].to_numpy(dtype=float)

        if density:
            total = observed_y.sum()
            observed_y = observed_y / total if total else observed_y

        ax.bar(
            observed_x,
            observed_y,
            width=-1,
            align="edge",
            edgecolor="darkgrey",
            color="lightgrey",
            label="All observed MICs",
            zorder=1,
        )

    if park_from_mic is not None and park_from_mic > 0:
        park_x = np.log2(park_from_mic) - 1
        ax.axvspan(
            park_x,
            global_x_max,
            color="grey",
            alpha=0.16,
            # label=f"Parked from MIC {park_from_mic:g}",
            zorder=0,
        )
        ax.axvline(
            park_x,
            color="darkgrey",
            linestyle="--",
            linewidth=1,
            zorder=3,
        )

    # Individual-distribution ECOFF from Excel
    if pd.notna(excel_ecoff) and excel_ecoff > 0:
        ax.axvline(
            np.log2(excel_ecoff),
            color="red",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel ECOFF = {excel_ecoff:g}",
        )

    # Aggregate ECOFF from Excel
    """if pd.notna(excel_aggr_ecoff) and excel_aggr_ecoff > 0:
        ax.axvline(
            np.log2(excel_aggr_ecoff),
            color="green",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel aggregate ECOFF = {excel_aggr_ecoff:g}",
        )"""

    ax.legend(fontsize=7, frameon=False)

    ax.set_title(
        f"{row[groups]} — distribution {row['Distribution ID']} " f"({row['Status']})"
    )

    def decimal_mic(value):
        return np.format_float_positional(
            float(value), precision=4, fractional=False, trim="-"
        )

    ax.xaxis.set_major_formatter(
        FuncFormatter(lambda x, _: decimal_mic(np.exp2(x)))
    )

    # ax.legend()
    fig.tight_layout()

    safe_agent = re.sub(
        r"[^A-Za-z0-9_.-]+",
        "_",
        str(row[groups]),
    )

    fig.savefig(
        plot_dir / f"{row_number:03d}_{safe_agent}.png",
        dpi=300,
        bbox_inches="tight",
    )

    # plt.show()
    plt.close(fig)


def plot_cumulative_fit_comparison(
    row, row_number, fitter, ecoff, observed_data, workbook_fit, plot_dir, groups="Agent"
):
    """Save the fitted cumulative count curves and observed ECOFFitter fit points."""
    selection = fitter.selection_
    prepared = CountRangeSelector(
        observed_data,
        range_search=selection.range_search,
        dilution_factor=selection.dilution_factor,
        cumulative=selection.cumulative,
        park_from_mic=selection.park_from_mic,
    ).prepare_data()
    start, end = fitter.inclusion_range_
    x_observed = prepared.pmic_[start : end + 1]
    y_observed = prepared.observed_cumulative_[start : end + 1]

    curves = [
        ("ECOFFitter", fitter.mu_, fitter.sigma_, fitter.n_est_,
         np.log2(ecoff), "tab:blue"),
    ]
    if workbook_fit["Fit status"] == "Completed":
        mean, sd, total, cutoff = pd.to_numeric(
            workbook_fit[["Log2 mean", "Log2 SD", "Nest", "Cutoff set 1 log2 MIC-hi"]],
            errors="coerce",
        ).to_numpy(dtype=float)
        if np.isfinite([mean, sd, total, cutoff]).all() and sd > 0 and total > 0:
            curves.append(("MicDat117", mean, sd, total, cutoff, "tab:orange"))

    limits = [*x_observed, *(curve[4] for curve in curves)]
    x = np.linspace(min(limits) - 0.35, max(limits) + 0.35, 400)
    fig, ax = plt.subplots(figsize=(6, 4))
    for label, mean, sd, total, cutoff, color in curves:
        workbook_curve = label == "MicDat117"
        linestyle = "--" if workbook_curve else "-"
        ax.plot(x, total * norm.cdf(x, loc=mean, scale=sd), color=color,
                linestyle=linestyle, linewidth=1.6, label=f"{label} (SD {sd:.3f})")
        ax.axvline(cutoff, color=color, alpha=0.75,
                   linestyle=(0, (5, 5)) if workbook_curve else "-",
                   linewidth=1.1)
    ax.scatter(x_observed, y_observed, color="black", s=16, zorder=3,
               label="Observed ECOFFitter fit points")
    if len(curves) == 1:
        ax.text(0.02, 0.02, "MicDat117 fit unavailable", transform=ax.transAxes,
                fontsize=8)

    ax.set_xlim(x[0], x[-1])
    ax.set_xticks(x_observed, [f"{np.exp2(value):g}" for value in x_observed])
    ax.set_xlabel("MIC (mg/L)")
    ax.set_ylabel("Cumulative count")
    ax.set_title(f"{row[groups]} — distribution {row['Distribution ID']}")
    ax.legend(frameon=False, fontsize=8)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()

    safe_group = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(row[groups]))
    fig.savefig(plot_dir / f"{row_number:03d}_{safe_group}_S.png",
                dpi=300, bbox_inches="tight")
    plt.close(fig)


def plot_min_delta_validation(
    mae_df,
    plot_dir,
):

    agents = mae_df["Agent"].drop_duplicates().tolist()

    min_deltas = sorted(mae_df["min_delta"].unique())

    agent_positions = {agent: i for i, agent in enumerate(agents)}

    fig, ax = plt.subplots(
        figsize=(
            9,
            max(6, len(agents) * 0.45),
        )
    )

    # ---------------------------------------------------------
    # Slight vertical offsets so the six points don't obscure
    # one another when their MAEs are identical
    # ---------------------------------------------------------
    offsets = np.linspace(
        -0.25,
        0.25,
        len(min_deltas),
    )

    for offset, min_delta in zip(
        offsets,
        min_deltas,
    ):

        subset = mae_df[mae_df["min_delta"] == min_delta]

        y = [agent_positions[agent] + offset for agent in subset["Agent"]]

        ax.scatter(
            subset["MAE"],
            y,
            s=45,
            alpha=0.8,
            label=f"ΔBIC ≥ {min_delta}",
        )

    # ---------------------------------------------------------
    # One-dilution reference
    # ---------------------------------------------------------
    ax.axvline(
        1,
        color="grey",
        linestyle="--",
        linewidth=0.8,
    )

    ax.set_yticks(range(len(agents)))

    ax.set_yticklabels(agents)

    ax.set_xlabel("Mean absolute ECOFF error " "(two-fold dilution steps)")

    ax.set_ylabel("Agent")

    ax.set_xlim(left=0)

    ax.legend(
        title="Minimum BIC improvement",
        bbox_to_anchor=(1.02, 1),
        loc="upper left",
    )

    fig.tight_layout()

    fig.savefig(
        plot_dir / "min_delta_validation_mae.png",
        dpi=300,
        bbox_inches="tight",
    )

    plt.show()


def plot_agent_geometric_means(agent_summary, plot_dir, group_by="Agent"):
    display_names = {
        "Amoxicillin-clavulanic acid (ratio)": "Co-amoxiclav",
        "Trimethoprim-sulfamethoxazole": "Co-trimoxazole",
        "Aztreonam-avibactam": "AZT-AVI",
        "Cefepime-enmetazobactam-4": "FEP-ENM (4)",
        "Cefepime-enmetazobactam-8": "FEP-ENM (8)",
        "Cefepime-taniborbactam": "FEP-TAN",
        "Cefepime-tazobactam": "FEP-TAZ",
        "Cefepime-zidebactam": "FEP-ZID",
        "Ceftazidime-avibactam": "CAZ-AVI",
        "Ceftolozane-tazobactam": "C/T",
        "Imipenem-funobactam": "IPM-FUN",
        "Imipenem-relebactam": "IMI-REL",
        "Meropenem-vaborbactam": "MER-VAB",
        "Mezlocillin-sulbactam": "MEZ-SUL",
        "Piperacillin-sulbactam": "PIP-SUL",
        "Piperacillin-tazobactam": "PIP-TAZ",
    }

    agent_summary = agent_summary.copy()
    agent_summary["_mean_distance"] = (
        agent_summary["Excel geometric mean"] - agent_summary["Fitted geometric mean"]
    ).abs()
    agent_summary = agent_summary.sort_values(
        "_mean_distance", ascending=False, na_position="last"
    )

    labels = agent_summary[group_by].tolist()
    if group_by == "Agent":
        labels = [display_names.get(label, label) for label in labels]

    x = np.arange(len(labels))
    offset = 0.12

    fig, ax = plt.subplots(figsize=(max(10, len(labels) * 0.3), 6))

    ax.errorbar(
        x - offset,
        agent_summary["Excel geometric mean"],
        yerr=agent_summary["Excel SD"],
        fmt="o",
        capsize=3,
        label="MicDat117",
    )

    ax.errorbar(
        x + offset,
        agent_summary["Fitted geometric mean"],
        yerr=agent_summary["Fitted SD"],
        fmt="o",
        capsize=3,
        label="updated ECOFFinder",
    )

    ax.set_xticks(x)
    ax.set_xticklabels(labels, rotation=90)
    ax.set_xlabel(group_by)
    ax.set_ylabel("Mean log₂ ECOFF")
    ax.set_title(r"Geometric means for $\mathbf{approved}$ fits")

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=False)

    row_counts = agent_summary['N']

    excel_top = agent_summary["Excel geometric mean"] + agent_summary["Excel SD"]
    fitted_top = agent_summary["Fitted geometric mean"] + agent_summary["Fitted SD"]
    label_y = np.maximum(excel_top, fitted_top)

    # Add some headroom so the count labels fit above the error bars.
    y_range = ax.get_ylim()[1] - ax.get_ylim()[0]
    label_y += y_range * 0.025

    for xi, yi, count in zip(x, label_y, row_counts):
        ax.text(xi, yi, count, ha="center", va="bottom", fontsize=8)

    ax.set_ylim(top=max(ax.get_ylim()[1], label_y.max() + y_range * 0.04))

    fig.tight_layout()
    fig.savefig(
        plot_dir / f"geometric_mean_ecoff_by_{group_by.lower()}.png",
        dpi=300,
        bbox_inches="tight",
    )
    plt.show()


def plot_agent_geometric_means_ext(agent_summary, plot_dir, methods):
    """
    Plot per-agent geometric mean ECOFFs with SD error bars.

    Parameters
    ----------
    agent_summary : pandas.DataFrame
        One row per agent.
    plot_dir : pathlib.Path
        Directory where the plot is saved.
    methods : dict
        Mapping of method labels to (mean_column, sd_column), e.g.
        {
            "Spreadsheet": ("Spreadsheet geometric mean", "Spreadsheet SD (log2)"),
            "ECOFFinder v21": ("ECOFFinder v21 geometric mean", "ECOFFinder v21 SD (log2)"),
        }
    """
    agents = agent_summary["Agent"].tolist()
    x = np.arange(len(agents))
    method_count = len(methods)

    fig, ax = plt.subplots(figsize=(max(10, len(agents) * 0.3), 6))

    # Spread methods evenly across each agent's x position.
    offsets = np.linspace(-0.3, 0.3, method_count) if method_count > 1 else [0]

    colors = ["tab:blue", "tab:orange", "tab:green", "tab:red"]

    for i, ((label, (mean_column, sd_column)), offset) in enumerate(
        zip(methods.items(), offsets)
    ):
        ax.errorbar(
            x + offset,
            agent_summary[mean_column],
            yerr=agent_summary[sd_column],
            fmt="o",
            ecolor=colors[i % len(colors)],
            capsize=2,
            markersize=4,
            label=label,
        )

    ax.set_xticks(x)
    ax.set_xticklabels(agents, rotation=90)
    ax.set_ylabel("Geometric mean log2(ECOFF)")
    ax.set_title(r"Geometric means for $\mathbf{approved}$ fits")

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=False)

    fig.tight_layout()
    fig.savefig(
        plot_dir / "geometric_mean_ecoff_by_agent.png",
        dpi=300,
        bbox_inches="tight",
    )
    plt.show()


def plot_scatter_comp(comparison_summary, comparison_config, plot_dir):

    for agent, rejected_ids in comparison_config.items():

        plot_data = comparison_summary[comparison_summary["Agent"] == agent]

        approved_row = plot_data[plot_data["Group"] == "Approved"].iloc[0]

        combined_row = plot_data[
            plot_data["Group"] == "Approved + selected rejected"
        ].iloc[0]

        # ---------------------------------------------------------
        # Figure
        # ---------------------------------------------------------
        fig, ax = plt.subplots(figsize=(7, 3.5))

        # Approved
        ax.errorbar(
            approved_row["Mean log2 ECOFF"],
            1,
            xerr=approved_row["SD"],
            fmt="o",
            capsize=4,
            markersize=7,
            label="Approved",
        )

        # Approved + selected rejected
        ax.errorbar(
            combined_row["Mean log2 ECOFF"],
            0,
            xerr=combined_row["SD"],
            fmt="o",
            capsize=4,
            markersize=7,
            label="Approved + rejected",
        )

        # ---------------------------------------------------------
        # Labels
        # ---------------------------------------------------------
        ax.set_yticks([1, 0])

        ax.set_yticklabels(
            [
                f"Approved (n={int(approved_row['N'])})",
                (
                    f"Approved + "
                    f"{', '.join(map(str, rejected_ids))} "
                    f"(n={int(combined_row['N'])})"
                ),
            ]
        )

        ax.set_xlabel("Mean log₂ ECOFF ± SD")

        ax.set_title(agent)

        # ---------------------------------------------------------
        # Styling
        # ---------------------------------------------------------
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_visible(False)

        ax.tick_params(
            axis="y",
            length=0,
        )

        fig.tight_layout()

        # ---------------------------------------------------------
        # Save
        # ---------------------------------------------------------
        safe_agent = re.sub(
            r"[^A-Za-z0-9_.-]+",
            "_",
            agent,
        )

        fig.savefig(
            plot_dir / f"{safe_agent}_approved_vs_selected_rejected.png",
            dpi=300,
            bbox_inches="tight",
        )

        plt.show()


def plot_individual_ecoffs(
    fitted_df,
    agent,
    plot_dir,
):
    agent_df = fitted_df[fitted_df["Agent"] == agent].copy()

    agent_df["Fitted ECOFF"] = pd.to_numeric(
        agent_df["Fitted ECOFF"],
        errors="coerce",
    )

    agent_df = agent_df[agent_df["Fitted ECOFF"] > 0].copy()

    if agent_df.empty:
        print(f"No fitted ECOFFs available for {agent}")
        return

    agent_df["log2 ECOFF"] = np.log2(agent_df["Fitted ECOFF"])

    mean_log2_ecoff = agent_df["log2 ECOFF"].mean()
    sd_log2_ecoff = agent_df["log2 ECOFF"].std(ddof=1)

    geometric_mean_ecoff = 2**mean_log2_ecoff

    fig, ax = plt.subplots(figsize=(6, max(3.5, len(agent_df) * 0.75)))

    y_positions = np.arange(
        len(agent_df),
        0,
        -1,
    )

    ax.scatter(
        agent_df["log2 ECOFF"],
        y_positions,
        s=45,
    )

    mean_y = 0

    ax.errorbar(
        mean_log2_ecoff,
        mean_y,
        xerr=sd_log2_ecoff,
        fmt="o",
        markersize=8,
        capsize=5,
        linewidth=1.5,
    )

    ax.set_yticks(list(y_positions) + [mean_y])

    ax.set_yticklabels(list(agent_df["Distribution ID"].astype(str)) + ["Mean"])

    xmin, xmax = ax.get_xlim()

    tick_min = int(np.floor(xmin) - 3)
    tick_max = int(np.ceil(xmax) + 5)

    log2_ticks = np.arange(
        tick_min,
        tick_max + 1,
    )

    ecoff_labels = 2.0**log2_ticks

    ax.set_xticks(log2_ticks)

    ax.set_xticklabels([f"{x:.3f}" for x in ecoff_labels])

    ax.set_xlabel("ECOFF")

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    fig.tight_layout()

    plot_dir = Path(plot_dir)
    plot_dir.mkdir(
        parents=True,
        exist_ok=True,
    )

    safe_agent = re.sub(
        r"[^A-Za-z0-9_.-]+",
        "_",
        agent,
    )

    fig.savefig(
        plot_dir / f"{safe_agent}_individual_ecoffs.png",
        dpi=300,
        bbox_inches="tight",
    )

    ax.axvline(
        mean_log2_ecoff,
        color="blue",
        linestyle=":",
        linewidth=1,
    )

    plt.show()

    summary = {
        "Agent": agent,
        "N": len(agent_df),
        "Geometric mean ECOFF": geometric_mean_ecoff,
        "Mean log2 ECOFF": mean_log2_ecoff,
        "SD": sd_log2_ecoff,
    }

    return summary


def plot_approved_vs_completed(df1, df2, group_by="Agent"):
    q = pd.merge(
        df2,
        df1,
        on=[group_by, "Distribution ID"],
        how="right",
        indicator=True,
    )

    counts = (
        q.assign(
            not_approved=q["Status"].ne("approved"),
            not_completed=q["Fit status"].ne("Completed"),
        )
        .groupby(group_by, dropna=False)
        .agg(
            distributions=("Distribution ID", "size"),
            not_approved=("not_approved", "sum"),
            not_completed=("not_completed", "sum"),
        )
        .reset_index()
    )

    plot = counts.sort_values("distributions").reset_index(drop=True)
    y = range(len(plot))

    fig, ax = plt.subplots(figsize=(10, max(3, 0.2 * len(plot))))
    ax.barh(y, plot["distributions"], color="lightgray", label="Total distributions")
    ax.barh(
        y,
        plot["not_completed"],
        height=0.48,
        color="steelblue",
        label="Not completed by v21",
    )
    ax.barh(
        y,
        plot["not_approved"],
        height=0.48,
        color="indianred",
        label="Not approved in original",
    )

    ax.set_yticks(list(y), plot[group_by])
    ax.set_xlabel("Number of distributions")
    ax.set_ylabel(group_by)
    ax.legend()
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    plt.show()


def is_numeric_column(column):
    try:
        float(column)
        return True
    except (TypeError, ValueError):
        return False


import matplotlib.pyplot as plt
import pandas as pd


def number_fitted_rows(df1, df2, df3, group_by="Agent"):
    total_counts = df1.groupby(group_by, dropna=False).size().rename("total")

    approved_counts = (
        df1.loc[df1["Status"].eq("approved")]
        .groupby(group_by, dropna=False)
        .size()
        .rename("approved")
    )

    completed_counts = (
        df2.loc[df2["Fit status"].eq("Completed")]
        .groupby(group_by, dropna=False)
        .size()
        .rename("completed")
    )

    fitted_counts = (
        df3.loc[df3["Fitted ECOFF"].notna()]
        .groupby(group_by, dropna=False)
        .size()
        .rename("fitted")
    )

    counts = (
        pd.concat(
            [total_counts, approved_counts, completed_counts, fitted_counts],
            axis=1,
        )
        .fillna(0)
        .reset_index()
    )

    plot = counts.sort_values("total").reset_index(drop=True)
    y = range(len(plot))

    fig, ax = plt.subplots(figsize=(10, max(3, 0.25 * len(plot))))

    ax.barh(y, plot["total"], height=0.8, color="#E5E7EB", label="Total rows", zorder=1)
    ax.barh(
        y,
        plot["approved"],
        height=0.8,
        color="#2A9D8F",
        label="Total approved rows",
        zorder=2,
    )
    ax.barh(
        y,
        plot["completed"],
        height=0.45,
        color="#E9A23B",
        label="Completed micdat117 rows",
        zorder=3,
    )
    ax.barh(
        y,
        plot["fitted"],
        height=0.15,
        color="#8064A2",
        label="Completed ECOFFitter rows",
        zorder=4,
    )

    ax.set_yticks(list(y), plot[group_by])
    ax.set_xlabel("Number of rows")
    ax.legend(frameon=False)
    ax.spines[["top", "right"]].set_visible(False)

    plt.tight_layout()
    plt.show()
