
import pandas as pd
from matplotlib import pyplot as plt
import numpy as np
from pathlib import Path
import re
from ecoff_fitter.graphs import plot_mic_distribution



def plot_auto_def_distributions(row, row_number, auto_data, def_data, global_x_min, global_x_max, plot_dir):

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

    ax_auto.set_title(
        f"Auto distributions\n"
        f"K = {len(fitter_auto.mus_)}"
    )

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

    ax_peaks.set_title(
        f"Manual distributions\n"
        f"K = {ecoffinder_peaks}"
    )

    # ---------------------------------------------------------
    # Overall title
    # ---------------------------------------------------------
    fig.suptitle(
        f"{row['Agent']} — distribution {row['Distribution ID']} "
        f"({status})"
    )

    fig.tight_layout()

    # ---------------------------------------------------------
    # Save ONE image containing both plots
    # ---------------------------------------------------------
    safe_agent = re.sub(
        r"[^A-Za-z0-9_.-]+",
        "_",
        str(row["Agent"])
    )

    fig.savefig(
        plot_dir / f"{row_number:03d}_{safe_agent}.png",
        dpi=300,
    )


def plot_mae(residual_df, plot_dir, residual_cols, title=None):

    def bootstrap_mae_ci(residuals, n_boot=10000, ci=95):
        residuals = np.asarray(residuals)
        residuals = residuals[~np.isnan(residuals)]

        if len(residuals) < 2:
            return np.nan, np.nan

        bootstrap_maes = []

        for _ in range(n_boot):
            sample = np.random.choice(
                residuals,
                size=len(residuals),
                replace=True,
            )

            mae = np.mean(np.abs(sample))
            bootstrap_maes.append(mae)

        alpha = (100 - ci) / 2

        lower = np.percentile(bootstrap_maes, alpha)
        upper = np.percentile(bootstrap_maes, 100 - alpha)

        return lower, upper

    agents = residual_df["Agent"].drop_duplicates().tolist()

    agent_positions = {
        agent: i
        for i, agent in enumerate(agents)
    }

    fig, ax = plt.subplots(
        figsize=(max(10, len(agents) * 0.3), 7)
    )

    # Automatically centre comparator points around each agent
    if len(residual_cols) == 1:
        offsets = [0]
    else:
        offsets = np.linspace(-0.2, 0.2, len(residual_cols))

    # One fixed color per comparator
    colors = plt.cm.tab10.colors[:len(residual_cols)]

    for agent in agents:

        group = residual_df[
            residual_df["Agent"] == agent
        ]

        x = agent_positions[agent]

        for residual_col, offset, color in zip(
            residual_cols, offsets, colors
        ):

            residuals = group[residual_col].to_numpy()
            residuals = residuals[~np.isnan(residuals)]

            if len(residuals) == 0:
                continue

            mae = np.mean(np.abs(residuals))

            low, high = bootstrap_mae_ci(residuals)

            if np.isnan(low):
                yerr = None
            else:
                yerr = [
                    [mae - low],
                    [high - mae],
                ]

            ax.errorbar(
                x + offset,
                mae,
                yerr=yerr,
                fmt="o",
                capsize=3,
                color=color,
                label=residual_col if x == 0 else None,
            )

    # One dilution reference
    ax.axhline(
        1,
        color="grey",
        linestyle="--",
        linewidth=0.8,
    )

    ax.set_xticks(range(len(agents)))

    ax.set_xticklabels(
        agents,
        rotation=90,
    )

    ax.set_ylabel(
        "log2(ECOFF) MAE "
    )

    ax.set_ylim(bottom=0)

    ax.legend(frameon=False)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    if title is not None:
        ax.set_title(title)

    fig.tight_layout()

    fig.savefig(
        plot_dir / "ecoff_mae_by_agent.png",
        dpi=300,
        bbox_inches="tight",
    )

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

    fig, ax = plt.subplots(
        figsize=(8, 5)
    )

    x = np.log2(
        np.array(
            [float(mic) for mic in mic_columns]
        )
    )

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

    ax.set_ylabel(
        "Mean proportion of isolates"
    )

    ax.set_xlabel(
        "MIC"
    )

    ax.set_title(
        f"{agent}\n"
        f"{len(fitter.mus_)} fitted distributions"
    )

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
    density=False
):
    low_log, high_log, weights, fitter, ecoff = fit_data

    excel_ecoff = pd.to_numeric(
        row["ECOFF of individual distribution"],
        errors="coerce",
    )

    excel_aggr_ecoff = pd.to_numeric(
        row["ECOFF"],
        errors="coerce",
    )

    fig, ax = plt.subplots(figsize=(6, 4))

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
        density=density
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
    if pd.notna(excel_aggr_ecoff) and excel_aggr_ecoff > 0:
        ax.axvline(
            np.log2(excel_aggr_ecoff),
            color="green",
            linestyle=":",
            linewidth=1.5,
            label=f"Excel aggregate ECOFF = {excel_aggr_ecoff:g}",
        )

    ax.set_title(
        f"{row['Agent']} — distribution {row['Distribution ID']} "
        f"({row['Status']})"
    )

    #ax.legend()
    fig.tight_layout()

    safe_agent = re.sub(
        r"[^A-Za-z0-9_.-]+",
        "_",
        str(row["Agent"]),
    )

    fig.savefig(
        plot_dir / f"{row_number:03d}_{safe_agent}.png",
        dpi=300,
        bbox_inches="tight",
    )


    plt.show()
    plt.close(fig)


def plot_min_delta_validation(
    mae_df,
    plot_dir,
):

    agents = (
        mae_df["Agent"]
        .drop_duplicates()
        .tolist()
    )

    min_deltas = sorted(
        mae_df["min_delta"].unique()
    )

    agent_positions = {
        agent: i
        for i, agent in enumerate(agents)
    }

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

        subset = mae_df[
            mae_df["min_delta"] == min_delta
        ]

        y = [
            agent_positions[agent] + offset
            for agent in subset["Agent"]
        ]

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

    ax.set_yticks(
        range(len(agents))
    )

    ax.set_yticklabels(
        agents
    )

    ax.set_xlabel(
        "Mean absolute ECOFF error "
        "(two-fold dilution steps)"
    )

    ax.set_ylabel(
        "Agent"
    )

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


def plot_agent_geometric_means(agent_summary, plot_dir):

    agents = agent_summary["Agent"].tolist()
    x = np.arange(len(agents))

    offset = 0.12

    fig, ax = plt.subplots(
        figsize=(max(10, len(agents) * 0.4), 5)
    )

    # -----------------------------------------------------
    # Fitted
    # -----------------------------------------------------

    ax.errorbar(
        x - offset,
        agent_summary["Excel geometric mean"],
        yerr=agent_summary["Excel SD"],
        fmt="o",
        capsize=3,
        label="ECOFFinder",
    )

    ax.errorbar(
        x + offset,
        agent_summary["Fitted geometric mean"],
        yerr=agent_summary["Fitted SD"],
        fmt="o",
        capsize=3,
        label="ECOFFitter",
    )



    ax.set_xticks(x)

    ax.set_xticklabels(
        agents,
        rotation=90,
    )

    ax.set_ylabel("Mean log₂ ECOFF")

    ax.set_title(
        r"Geometric means for $\mathbf{approved}$ fits"
    )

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

        plot_data = comparison_summary[
            comparison_summary["Agent"] == agent
        ]

        approved_row = plot_data[
            plot_data["Group"] == "Approved"
        ].iloc[0]

        combined_row = plot_data[
            plot_data["Group"]
            == "Approved + selected rejected"
        ].iloc[0]

        # ---------------------------------------------------------
        # Figure
        # ---------------------------------------------------------
        fig, ax = plt.subplots(
            figsize=(7, 3.5)
        )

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
        ax.set_yticks(
            [1, 0]
        )

        ax.set_yticklabels([
            f"Approved (n={int(approved_row['N'])})",
            (
                f"Approved + "
                f"{', '.join(map(str, rejected_ids))} "
                f"(n={int(combined_row['N'])})"
            ),
        ])

        ax.set_xlabel(
            "Mean log₂ ECOFF ± SD"
        )

        ax.set_title(
            agent
        )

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
            plot_dir
            / f"{safe_agent}_approved_vs_selected_rejected.png",
            dpi=300,
            bbox_inches="tight",
        )

        plt.show()


def plot_individual_ecoffs(
    fitted_df,
    agent,
    plot_dir,
):
    agent_df = fitted_df[
        fitted_df["Agent"] == agent
    ].copy()

    agent_df["Fitted ECOFF"] = pd.to_numeric(
        agent_df["Fitted ECOFF"],
        errors="coerce",
    )

    agent_df = agent_df[
        agent_df["Fitted ECOFF"] > 0
    ].copy()

    if agent_df.empty:
        print(f"No fitted ECOFFs available for {agent}")
        return

    agent_df["log2 ECOFF"] = np.log2(
        agent_df["Fitted ECOFF"]
    )

    mean_log2_ecoff = agent_df["log2 ECOFF"].mean()
    sd_log2_ecoff = agent_df["log2 ECOFF"].std(ddof=1)

    geometric_mean_ecoff = 2 ** mean_log2_ecoff

    fig, ax = plt.subplots(
        figsize=(6, max(3.5, len(agent_df) * 0.75))
    )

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

    ax.set_yticks(
        list(y_positions) + [mean_y]
    )

    ax.set_yticklabels(
        list(agent_df["Distribution ID"].astype(str))
        + ["Mean"]
    )

    xmin, xmax = ax.get_xlim()

    tick_min = int(np.floor(xmin)-3)
    tick_max = int(np.ceil(xmax)+5)

    log2_ticks = np.arange(
        tick_min,
        tick_max + 1,
    )

    ecoff_labels = 2.0 ** log2_ticks

    ax.set_xticks(log2_ticks)

    ax.set_xticklabels([
        f"{x:.3f}"
        for x in ecoff_labels
    ])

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