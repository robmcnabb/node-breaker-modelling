import traceback

import pandas as pd
import numpy as np
import pypowsybl as pp
import scipy.io as sio

import math
from pathlib import Path
from collections.abc import Sequence

import tkinter as tk
from tkinter import filedialog, messagebox

def get_user_input():
    selected_mat_path = ""
    selected_output_path = ""

    user_input = [None] * 8

    def set_path(entry_field):
        global selected_mat_path
        mat_path = filedialog.askopenfilename(filetypes=[("MAT Files", "*.mat")])
        if not mat_path:
            return

        selected_mat_path = mat_path
        ##print(mat_path)
        user_input[0] = mat_path
        entry_field.delete(0, tk.END)
        entry_field.insert(0, selected_mat_path)

    def set_output(entry_field):
        global selected_output_path
        out_path = filedialog.askdirectory()
        if not out_path:
            return

        selected_output_path = out_path
        ##print(out_path)
        user_input[1] = out_path
        entry_field.delete(0, tk.END)
        entry_field.insert(0, selected_output_path)


    root = tk.Tk()
    root.title("IEEE MAT POWER BUS BRANCH TO pyPowSybl NODE BREAKER CONVERTER")


    #### GET MAT FILE
    mat_header = tk.Label(root, text="SELECT A .mat IEEE FILE")
    mat_header.pack()

    mat_input = tk.Entry(root, width=200)
    mat_input.pack()

    btn_mat_input = tk.Button(root, text="SELECT .mat FILE", command=lambda: set_path(mat_input))
    btn_mat_input.pack()

    #### SELECT OUTPUT FOLDER
    output_header = tk.Label(root, text="SELECT AN OUTPUT FOLDER")
    output_header.pack()

    output_input = tk.Entry(root, width=200)
    output_input.pack()

    btn_output_input = tk.Button(root, text="SELECT FOLDER", command=lambda: set_output(output_input))
    btn_output_input.pack()


    #### CONVERTER OPTIONS
    options_header = tk.Label(root, text="CONVERTER OPTIONS")
    options_header.pack()

    options_frame = tk.Frame(root)
    options_frame.pack()

    #### RUN LOAD FLOW?
    export_lf = tk.IntVar()
    tk.Checkbutton(options_frame, text="RUN LOAD FLOW", variable=export_lf).grid(row=0, sticky=tk.W)

    #### DEFINE SLACK GENERATOR
    tk.Label(options_frame, text="SELECT SLACK GENERATOR").grid(row=1, sticky=tk.W)
    export_slack = tk.Entry(options_frame)
    export_slack.grid(row=1, column=1, sticky=tk.W)

    #### EXPORT RESULTS?
    export_param = tk.IntVar()
    tk.Checkbutton(options_frame, text="EXPORT LOAD FLOW RESULTS", variable=export_param).grid(row=2, sticky=tk.W)

    #### CREATE NETWORK AREA DRAWING?
    export_area = tk.IntVar()
    tk.Checkbutton(options_frame, text="CREATE NETWORK AREA DRAWING", variable=export_area).grid(row=3, sticky=tk.W)


    #### CREATE SUBSTATION DRAWINGS?
    export_substation = tk.IntVar()
    tk.Checkbutton(options_frame, text="CREATE SUBSTATION DRAWINGS", variable=export_substation).grid(row=4, sticky=tk.W)

    #### DEFINE 1.5 NODE BREAKER BUSES
    tk.Label(options_frame, text="1.5 Node Breaker Buses").grid(row=5, sticky=tk.W)
    node_and_a_half_buses = tk.Entry(options_frame)
    node_and_a_half_buses.grid(row=5, column=1, sticky=tk.W)

    #### SUBMIT SELECTION
    def submit_selection():
        try:
            slack_generator_number = int(export_slack.get())
            if slack_generator_number < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Invalid slack generator",
                "Enter a generator row number of 1 or greater.",
            )
            export_slack.focus_set()
            return

        user_input[2:] = [
            export_param.get(),
            export_lf.get(),
            export_area.get(),
            export_substation.get(),
            slack_generator_number,
            node_and_a_half_buses.get().strip(),
        ]
        root.destroy()


    btn_enter = tk.Button(root, text="ENTER", width=25, command=submit_selection)
    btn_enter.pack()

    root.mainloop()
    return user_input

def get_equipment_parameters(
    network: pp.network.Network,
) -> dict[str, pd.DataFrame]:
    element_types = {
        "Buses": pp.network.ElementType.BUS,
        "Lines": pp.network.ElementType.LINE,
        "2-winding transformers": pp.network.ElementType.TWO_WINDINGS_TRANSFORMER,
        "3-winding transformers": pp.network.ElementType.THREE_WINDINGS_TRANSFORMER,
        "Generators": pp.network.ElementType.GENERATOR,
        "Loads": pp.network.ElementType.LOAD,
        "Batteries": pp.network.ElementType.BATTERY,
        "Shunt compensators": pp.network.ElementType.SHUNT_COMPENSATOR,
        "Static var compensators": pp.network.ElementType.STATIC_VAR_COMPENSATOR,
        "VSC converter stations": pp.network.ElementType.VSC_CONVERTER_STATION,
        "LCC converter stations": pp.network.ElementType.LCC_CONVERTER_STATION,
        "Branches": pp.network.ElementType.BRANCH,
    }
    return {
        name: network.get_elements(element_type, all_attributes=True)
        for name, element_type in element_types.items()
    }

def run_export(output_path, network):
    equipment_parameters = get_equipment_parameters(network)
    result_sheet_names = {
        "Buses": "nb_voltage_results",
        "Lines": "nb_line_results",
        "2-winding transformers": "nb_2w_transformer_results",
        "3-winding transformers": "nb_3w_transformer_results",
        "Generators": "nb_generator_results",
        "Loads": "nb_load_results",
        "Batteries": "nb_battery_results",
        "Shunt compensators": "nb_shunt_comp_results",
        "Static var compensators": "nb_svc_results",
        "VSC converter stations": "nb_vsc_converter_results",
        "LCC converter stations": "nb_lcc_converter_results",
        "Branches": "nb_branch_results",
    }

    output_folder = Path(output_path) / "LOAD FLOW RESULT"
    output_folder.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_folder / "LOAD_FLOW_RESULTS.xlsx") as writer:
        for name, parameters in equipment_parameters.items():
            sheet_name = result_sheet_names.get(
                name,
                f"nb_{name.lower().replace(' ', '_').replace('-', '_')}",
            )
            parameters.to_excel(writer, sheet_name=sheet_name[:31], index=True)

def run_lf(output_path, network, slack_bus_id, slack_generator_id):

    params = pp.loadflow.Parameters(
    voltage_init_mode=pp.loadflow.VoltageInitMode.UNIFORM_VALUES,
    transformer_voltage_control_on=False,
    phase_shifter_regulation_on=False,
    shunt_compensator_voltage_control_on=False,
    use_reactive_limits=False,
    distributed_slack=False,
    read_slack_bus=False,
    write_slack_bus=False,
    twt_split_shunt_admittance=False,
    provider_parameters={"slackBusSelectionMode": "NAME",
                         "slackBusesIds" : slack_bus_id,
                         "newtonRaphsonConvEpsPerEq": "1e-10", "maxNewtonRaphsonIterations": "10"},
    )


    run = lambda: pp.loadflow.run_ac(network, parameters=params)

    results1 = run()

    g = network.get_generators(
        attributes=["target_p", "target_q", "p", "q", "bus_breaker_bus_id"]
    )

    active_power_mismatch = results1[0].slack_bus_results[0].active_power_mismatch

    current_target_p = g.loc[slack_generator_id, "target_p"]

    network.update_generators(
        id=slack_generator_id,
        target_p=current_target_p + (active_power_mismatch)
    )
    results2 = run()
    results_folder = Path(output_path) / "LOAD FLOW RESULT"
    results_folder.mkdir(parents=True, exist_ok=True)
    with (results_folder / "LOADFLOW.txt").open("w", encoding="utf-8") as results_file:
        print(results2, file=results_file)

def create_network_drawing(output_path, network):
    output_folder = Path(output_path) / "NETWORK DRAWING"
    output_folder.mkdir(parents=True, exist_ok=True)
    network.write_network_area_diagram(
        str(output_folder / "IEEE_NW.svg")
    )

def create_sub_drawing(output_path, network, total_substations):
    sld_param = pp.network.SldParameters(topological_coloring=True, tooltip_enabled = True)
    output_folder = Path(output_path) / "SUBSTATION DRAWINGS"
    output_folder.mkdir(parents=True, exist_ok=True)

    diagrams = []
    for i in range(total_substations):
        substation_id = f"S{i + 1}"
        diagram_path = output_folder / f"IEEE_SUBSTATION_{substation_id}.svg"
        network.write_single_line_diagram_svg(
            substation_id,
            str(diagram_path),
            parameters=sld_param,
        )
        diagrams.append((substation_id, diagram_path))

    html_page = """<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>Substation Diagrams</title>
    <style>
        body { margin: 0; padding: 24px; font-family: sans-serif; overflow-y: auto; }
        main { max-width: 1400px; margin: 0 auto; }
        section { margin: 0 0 32px; padding: 16px; border-bottom: 1px solid #ccc; }
        svg { display: block; width: 100%; height: auto; }
    </style>
</head>
<body>
    <main>
        <h1>Substation Diagrams</h1>
"""

    for title, diagram_path in diagrams:
        svg_text = diagram_path.read_text(encoding="utf-8")
        svg_markup = svg_text[svg_text.index("<svg"):]
        html_page += f"        <section><h2>{title}</h2>{svg_markup}</section>\n"

    html_path = output_folder / "IEEE_SUBSTATION_COMBINED_DIAGRAMS.html"
    html_path.write_text(
        html_page + "    </main>\n</body>\n</html>\n",
        encoding="utf-8",
    )

def create_ieee_node_breaker_network(
    input_parameters: Sequence[str | int | Path | None],
) -> pp.network.Network:
    mat_file, output_path = input_parameters[:2]
    node_and_a_half_buses = {
        int(bus.strip())
        for bus in input_parameters[7].split(",")
        if bus.strip()
    }
    mat_contents = sio.loadmat(mat_file, spmatrix=False)
    base_mva = float(mat_contents["mpc"][0, 0]["baseMVA"].item())

    headers_bus = [
        'bus_i', 'type', 'Pd',	
        'Qd',	'Gs',	'Bs',   
        'area',	'Vm',	'Va',	
        'baseKV', 'zone', 'Vmax',	
        'Vmin'
    ]

    headers_gen = [
        'bus',	'Pg',	'Qg',	'Qmax',
        'Qmin',	'Vg',	'mBase',	
        'status',	'Pmax',	'Pmin'
    ]

    headers_branch = [
        'fbus', 'tbus', 'r', 'x', 'b',
        'rateA', 'rateB', 'rateC',
        'ratio', 'angle', 'status',
        'angmin', 'angmax'
    ]


    mat_bus = pd.DataFrame(np.vstack(mat_contents['mpc']['bus'][0,0]), columns=headers_bus)
    mat_gen = pd.DataFrame(np.vstack(mat_contents['mpc']['gen'][0,0]), columns=headers_gen)
    mat_branch = pd.DataFrame(np.vstack(mat_contents['mpc']['branch'][0,0]), columns=headers_branch)

    mat_line = pd.DataFrame(columns=headers_branch)
    mat_txf = pd.DataFrame(columns=headers_branch)

    headers_svl_bus = [
        'svl', 'bus'
    ]

    df_svl_bus = pd.DataFrame(columns=headers_svl_bus).set_index("bus") ## DATA FRAME THAT MAPS EACH BUS TO A CORRESPONDING S-VL

    def update_bus_groupings(existing_groupings, bus_a, bus_b, keep_together=False):
        
        ### KEEP TOGETHER IS FALSE, TREAT EACH BUS AS A SEPARATE SUBSTATION.
        if not keep_together:
            for bus in (bus_a, bus_b):
                if not any(bus in items for items in existing_groupings):
                    existing_groupings.append([bus])
            return existing_groupings

        ### KEEP TOGETHER IS TRUE, THE BUS IS PART OF A MULTI-BUS SUBSTATION
        ### SEARCH FOR BUS A IN THE EXISTING LIST OF BUS GROUPINGS
        bus_a_found = next((items for items in existing_groupings if bus_a in items), None)
        
        ### SEARCH FOR BUS B IN THE EXISTING LIST OF BUS GROUPINGS
        bus_b_found = next((items for items in existing_groupings if bus_b in items), None)

        ### CASE 1, BOTH BUSES HAVE BEEN PREVIOUSLY IDENTIFIED
        if bus_a_found is not None and bus_b_found is not None:
            ### IF THE BUSES ARE PART OF DIFFERENT GROUPINGS, THEN MERGE TO CREATE ONE UNIQUE GROUPING
            if bus_a_found is not bus_b_found:
                bus_a_found.extend(bus_b_found)
                existing_groupings[:] = [items for items in existing_groupings if items is not bus_b_found]
            return existing_groupings

        ### CASE 2, BUS A HAS BEEN PREVIOUSLY IDENTIFIED, BUS B HAS NOT    
        if bus_a_found is not None:
            if bus_b not in bus_a_found:
                ### ADD BUS B TO BUS A GROUPING
                bus_a_found.append(bus_b)
            return existing_groupings

        ### CASE 3, BUS B HAS BEEN PREVIOUSLY IDENTIFIED, BUS A HAS NOT    
        if bus_b_found is not None:
            if bus_a not in bus_b_found:
                ### ADD BUS A TO BUS B GROUPING
                bus_b_found.append(bus_a)
            return existing_groupings

        ### CASE 4, NEITHER A NOR B HAVE BEEN INDENTIFIED PREVIOUSLY
        ### A AND B ARE AT SEPARATE SUBSTAIONS
        existing_groupings.append([bus_a, bus_b])
        return existing_groupings
    ############################################################################
    def create_bus_groupings(total_branches):
        existing_groupings = []
        nonlocal mat_line, mat_txf


        ### ALL BRANCHES ARE CHECKED
        for i in range(total_branches):
            fbus = int(mat_branch.iloc[i]['fbus'])
            tbus = int(mat_branch.iloc[i]['tbus'])

            kv_fbus = mat_bus.loc[mat_bus['bus_i'] == fbus, 'baseKV'].iloc[0]
            kv_tbus = mat_bus.loc[mat_bus['bus_i'] == tbus, 'baseKV'].iloc[0]

            if kv_fbus == kv_tbus:
                keep_together = False
                ## CREATE A BRANCH
                row = mat_branch.iloc[[i]]
                ### APPEND THE RELEVANT ROW TO MAT_LINE
                mat_line = pd.concat([mat_line, row], ignore_index=True)
            else:
                keep_together = True
                row = mat_branch.iloc[[i]].copy()
                row['rated_u1'] = kv_fbus
                row['rated_u2'] = kv_tbus
                ### APPEND THE RELEVANT ROW TO MAT_TXF
                mat_txf = pd.concat([mat_txf, row], ignore_index=True)

            existing_groupings = update_bus_groupings(
                existing_groupings, fbus, tbus, keep_together
            )


        return existing_groupings
    ############################################################################

    def create_substation_voltages(count, substation):
        for bus_number in substation: ## TAKES EACH BUS INTEGER ID FROM THE SUBSTATION PASSED INTO THE FUNCTION

            substation_number = count+1
            
            nominal_voltage = float(mat_bus.loc[mat_bus['bus_i'] == bus_number, 'baseKV'].iloc[0]) ## IDENTIFY FROM THE MATLAB DATA, THE CORRESPONDING kV FOR THE GIVEN BUS
            voltage_level_id = f"S{substation_number}VL{bus_number}" ## VOLTAGE LEVEL ID IS A COMBINATION OF SUBSTATION AND BUS NUMBER

            kv_fbus_hi = nominal_voltage * float(
                mat_bus.loc[mat_bus['bus_i'] == bus_number, 'Vmax'].iloc[0] ## IT WAS NOTED THAT PYPOWSYBL CHECKS AGAINST NOMINAL VMAX MIN, PU VALUES ARE SCALED
            )
            
            kv_fbus_lo = nominal_voltage * float(
                mat_bus.loc[mat_bus['bus_i'] == bus_number, 'Vmin'].iloc[0]
            )

            df_svl_bus.loc[int(bus_number)] = [voltage_level_id]

            
            network.create_voltage_levels(
                id=voltage_level_id,
                substation_id= f"S{substation_number}",
                topology_kind='NODE_BREAKER',
                nominal_v= nominal_voltage,
                high_voltage_limit = kv_fbus_hi,
                low_voltage_limit = kv_fbus_lo
            )
    #################################################################################

    network = pp.network.create_empty()

    total_branches = len(mat_branch.axes[0]) ## COUNTS THE TOTAL NUMBER OF SYSTEM LINKAGES

    groups_substations = create_bus_groupings(total_branches) ## CREATES THE GROUPINGS OF BUSES WITHIN SUBSTATIONS

    total_substations = len(groups_substations) ## COUNTS THE TOTAL NUMBER OF SUBSTATIONS

    df_substation = pd.DataFrame(
        index=pd.Index(
            [f"S{i + 1}" for i in range(total_substations)], ## GENERATES THE IDS S1 TO SN FOR THE TOTAL NUMBER OF SUBSTATIONS
            name="id", ## INDEX IS GIVEN NAME 'ID'
        )
    )
    df_substation['TSO'] = 'EG'
    df_substation['country'] = 'IE' 
    network.create_substations(df=df_substation) ## ALL SUBSTATIONS ARE CREATED AS PER THE DATA FRAME


    for i in range(total_substations): ## REPEATS FOR THE TOTAL NUMBER OF SUBSTATIONS IN THE SYSTEM
        create_substation_voltages(i, groups_substations[i]) ## PASSES SUBSTATION  'I' AND THE GROUPING OF BUSES WITHIN SUBSTATION 'I' AS AN ARGUMENT

    df_svl_bus.index = df_svl_bus.index.astype(int)

    groups_substations_svl = [
        [df_svl_bus.loc[bus, "svl"] for bus in substation] ## LOOKS UP THE S-VL ID OF EACH INTEGER BUS IN GROUPS_SUBSTATIONS[I]
        for substation in groups_substations ## THIS LOOKUP OF EACH S-VL OF EACH BUS IS LOOPED TO COVER EVERY SUBSTATION IN THE NETWORK
    ] ## THE RESULTANT LIST IS THE SAME AS GROUPS_SUBSTATIONS, HOWEVER INSTEAD OF INTEGER BUS VALUES, S-VL IDS ARE USED.

    #######################################
    mat_line_svl = mat_line.copy()
    mat_line_svl["fbus"] = (
        mat_line_svl["fbus"].astype(int).map(df_svl_bus["svl"]) ## THE INTEGER BUS VALUES ARE REPLACED WITH THEIR CORRESPONDING S-VL IDS IN A COPY OF THE MATLAB LINE TABLES
    )
    mat_line_svl["tbus"] = (
        mat_line_svl["tbus"].astype(int).map(df_svl_bus["svl"])
    )

    mat_line_svl = mat_line_svl.rename(columns={"fbus": "f_svl", "tbus": "t_svl"})

    mat_txf_svl = mat_txf.copy()
    mat_txf_svl["fbus"] = (
        mat_txf_svl["fbus"].astype(int).map(df_svl_bus["svl"])
    )
    mat_txf_svl["tbus"] = (
        mat_txf_svl["tbus"].astype(int).map(df_svl_bus["svl"])
    )
    mat_txf_svl = mat_txf_svl.rename(columns={"fbus": "f_svl", "tbus": "t_svl"})
    #######################################

    branch_from_svls = mat_branch["fbus"].astype(int).map(df_svl_bus["svl"]) ## TAKING THE MATLAB BRANCH DATA, MAP THE INTEGER BUS VALUE TO ITS CORRESPONDING S-VL ID
    branch_to_svls = mat_branch["tbus"].astype(int).map(df_svl_bus["svl"])
    bus_inc_count = [] ## CREATE A COUNT OF ALL INCOMERS TO EACH S-VL ID, THIS EXCLUDES CONNECTED LOADS OR GENERATORS


    for target in df_svl_bus["svl"]: ## THIS LOOP CONSIDERS EVERY S-VL ID IN THE DATA FRAME
        count = (
            branch_from_svls.value_counts().get(target, 0) ## COUNT EVERY INSTANCE THAT THE S-VL APPEARS IN THE 'FROM' COLUMN
            + branch_to_svls.value_counts().get(target, 0) ## COUNT EVERY INSTANCE THAT THE S-VL APPEARS IN THE 'TO' COLUMN
        )
        bus_inc_count.append([target, int(count)]) ## ENTER THE RESULTING COUNT OF INCOMERS, ALONGSIDE THE RELEVANT S-VL ID INTO A LIST

    bus_inc_count = pd.DataFrame(bus_inc_count, columns=['svl', 'inc_count'])


    ##########################################################################

    node_count_by_svl = dict.fromkeys(df_svl_bus["svl"].unique(), 0)

    def allocate_nodes(svl, count):
        first_node = node_count_by_svl[svl]
        node_count_by_svl[svl] += count
        return list(range(first_node, first_node + count))

    busbar_nodes = [
        node
        for svl in df_svl_bus["svl"]
        for node in allocate_nodes(svl, 2)
    ]

    busbar_ids = [ ## CREATES A LIST OF BUS BAR IDS
        f"BB-{int(bus)}-{bar}" ## FOR EVERY BUS IN THE DATA FRAME DF_SVL_BUS, TWO BUS BARS ARE CREATED, BAR TOGGLES BETWEEN 1 AND 2
        for bus in df_svl_bus.index
        for bar in (1, 2)
    ]

    busbar_voltage_levels = [ ## CREATES A LIST OF BUS BAR CORRESPONDING S-VL IDS
        svl
        for svl in df_svl_bus["svl"]
        for busbar in (1, 2) ## EACH BUS HAS TWO BUSBARS, THE S-VL IS PRINTED TO THE LIST TWICE
    ]

    network.create_busbar_sections( ## TWO BUS BARS ARE CREATED PER BUS
        id=busbar_ids,
        voltage_level_id=busbar_voltage_levels,
        node=busbar_nodes,
    )

    df_busbar_node = pd.DataFrame({ ## A DATA FRAME OF BUSBAR IDS WITH THE CORRESPONDING S-VL ID AND SYSTEM NODE STORED 
        "busbar_id": busbar_ids,
        "svl": busbar_voltage_levels,
        "node": busbar_nodes,
    })

    busbar_node_by_id = df_busbar_node.set_index("busbar_id")["node"] ## FILTER THE DATA FRAME FOR JUST THE BUS BAR ID AND NODES


    ##############################################
    switch_rows = [] ## CREATE A LIST OF SWITCHES IN THE NETWORK

    for bus, svl in df_svl_bus["svl"].items(): ## LOOP ITERATES FOR EACH ROW OF DF_SVL_BUS, PASSING THE BUS INTEGER AND S-VL ID AS ARGUMENTS TO THE LOOP
        bus = int(bus)
        bb1_node = int(busbar_node_by_id[f"BB-{bus}-1"]) ## FIND THE BUS BAR NODE FOR THE START CONNECTION POINT OF THE COUPLER
        bb2_node = int(busbar_node_by_id[f"BB-{bus}-2"]) ## FIND THE BUS BAR NODE FOR THE END CONNECTION POINT OF THE COUPLER

        coupler_node1, coupler_node2 = allocate_nodes(svl, 2)

        switch_rows.extend([
            {
                "id": f"DS-{bus}-COUPLER-BB1",
                "voltage_level_id": svl,
                "kind": "DISCONNECTOR",
                "node1": bb1_node,
                "node2": coupler_node1,
                "open": False,
            },
            {
                "id": f"CB-{bus}-COUPLER",
                "voltage_level_id": svl,
                "kind": "BREAKER",
                "node1": coupler_node1,
                "node2": coupler_node2,
                "open": False,
            },
            {
                "id": f"DS-{bus}-COUPLER-BB2",
                "voltage_level_id": svl,
                "kind": "DISCONNECTOR",
                "node1": coupler_node2,
                "node2": bb2_node,
                "open": False,
            },
        ])

    unconnected_feeder_nodes = [] ## CREATE A LIST OF ALL UNCONNECTED FEEDER NODES IN THE SYSTEM

    def create_node_and_a_half(bus, svl):
        bb1_node = int(busbar_node_by_id[f"BB-{bus}-1"]) ## FIND THE CORRESPONDING NODE OF THE BUS BAR 1
        bb2_node = int(busbar_node_by_id[f"BB-{bus}-2"]) ## FIND THE CORRESPONDING NODE OF THE BUS BAR 2
        
        counted_incomers = int(
            bus_inc_count.loc[bus_inc_count["svl"] == svl, "inc_count"].iloc[0] ## AS COMPUTED PREVIOUSLY, THE TOTAL NUMBER OF INCOMERS TO THE BUS IS KNOWN
        )

        node_and_a_half_count = math.ceil(counted_incomers/2)


        for feeder_number in range(node_and_a_half_count): 
            mid_node_1, feeder_node_1, feeder_node_2, mid_node_2 = allocate_nodes(svl, 4)

            switch_rows.extend([
                {
                    "id": f"DS-{bus}-F{feeder_number}-BB1",
                    "voltage_level_id": svl,
                    "kind": "DISCONNECTOR",
                    "node1": bb1_node,
                    "node2": mid_node_1,
                    "open": True,
                },
                {
                    "id": f"CB-{bus}-F{feeder_number}-MN1-F1",
                    "voltage_level_id": svl,
                    "kind": "BREAKER",
                    "node1": mid_node_1,
                    "node2": feeder_node_1,
                    "open": False,
                },
                {
                    "id": f"CB-{bus}-F{feeder_number}-F1-F2",
                    "voltage_level_id": svl,
                    "kind": "BREAKER",
                    "node1": feeder_node_1,
                    "node2": feeder_node_2,
                    "open": False,
                },
                {
                    "id": f"CB-{bus}-F{feeder_number}-F2-MN2",
                    "voltage_level_id": svl,
                    "kind": "BREAKER",
                    "node1": feeder_node_2,
                    "node2": mid_node_2,
                    "open": False,
                },
                {
                    "id": f"DS-{bus}-F{feeder_number}-BB2",
                    "voltage_level_id": svl,
                    "kind": "DISCONNECTOR",
                    "node1": mid_node_2,
                    "node2": bb2_node,
                    "open": False,
                },
            ])
            unconnected_feeder_nodes.append([svl, int(feeder_node_1)]) ## LOG THE S-VL ID AND THE CORRESPONDING UNCONNECTED LINE NODE FOR ALL CASES.
            unconnected_feeder_nodes.append([svl, int(feeder_node_2)]) ## LOG THE S-VL ID AND THE CORRESPONDING UNCONNECTED LINE NODE FOR ALL CASES.
          

    for svl_group in groups_substations_svl: ## LOOPS FOR EVERY GROUPING OF SUBSTATIONS IN THE NETWORK
        for svl in svl_group: ## LOOPS FOR EVERY BUS IN THE SUBSTATION

            bus = int(df_svl_bus.index[df_svl_bus["svl"] == svl][0]) ## FIND THE CORRESPONDING INTEGER BUS VALUE
            if bus in node_and_a_half_buses:
                create_node_and_a_half(bus, svl)
            else:    
                bb1_node = int(busbar_node_by_id[f"BB-{bus}-1"]) ## FIND THE CORRESPONDING NODE OF THE BUS BAR 1
                bb2_node = int(busbar_node_by_id[f"BB-{bus}-2"]) ## FIND THE CORRESPONDING NODE OF THE BUS BAR 2
                
                counted_incomers = int(
                    bus_inc_count.loc[bus_inc_count["svl"] == svl, "inc_count"].iloc[0] ## AS COMPUTED PREVIOUSLY, THE TOTAL NUMBER OF INCOMERS TO THE BUS IS KNOWN
                )

                for feeder_number in range(1, counted_incomers + 1): ## LOOP ITERATES FOR EACH COUNTED INCOMER TO THE BUS
                    feeder_node, feeder_end = allocate_nodes(svl, 2)

                    switch_rows.extend([
                        {
                            "id": f"DS-{bus}-F{feeder_number}-BB1",
                            "voltage_level_id": svl,
                            "kind": "DISCONNECTOR",
                            "node1": bb1_node,
                            "node2": feeder_node,
                            "open": True,
                        },
                        {
                            "id": f"DS-{bus}-F{feeder_number}-BB2",
                            "voltage_level_id": svl,
                            "kind": "DISCONNECTOR",
                            "node1": bb2_node,
                            "node2": feeder_node,
                            "open": False,
                        },
                        {
                            "id": f"CB-{bus}-F{feeder_number}",
                            "voltage_level_id": svl,
                            "kind": "BREAKER",
                            "node1": feeder_node,
                            "node2": feeder_end,
                            "open": False,
                        },
                    ])
                    unconnected_feeder_nodes.append([svl, int(feeder_end)]) ## LOG THE S-VL ID AND THE CORRESPONDING UNCONNECTED LINE NODE FOR ALL CASES.

    df_unconnected_feeders = pd.DataFrame( ## CONVERT UNCONNECTED FEEDER NODE LIST TO A DATA FRAME
        unconnected_feeder_nodes,
        columns=["svl", "end_node"],
    ).astype({"svl": "string", "end_node": "int64"})

    df_switches = pd.DataFrame(switch_rows) ## CONVERT SWITCH ROWS LIST INTO A DATA FRAME, PASSED AS AN ARGUMENT TO CREATE_SWITCHES

    network.create_switches(
        id=df_switches["id"].tolist(),
        voltage_level_id=df_switches["voltage_level_id"].tolist(),
        kind=df_switches["kind"].tolist(),
        node1=df_switches["node1"].tolist(),
        node2=df_switches["node2"].tolist(),
        open=df_switches["open"].tolist(),
    )

    for line_number, line in mat_line_svl.iterrows(): ## LOOP OVER MATLAB LINE TABLE, RETURN THE INDEX AND THE ROW
        
        from_svl = line["f_svl"] ## IDENTIFY THE S-VL OF THE LINE FROM BUS
        to_svl = line["t_svl"] ## IDENTIFY THE S-VL OF THE LINE TO BUS

        from_index = df_unconnected_feeders.index[
            df_unconnected_feeders["svl"] == from_svl ## INDENTIFY THE INDEX OF THE FIRST AVAILABLE UNCONNECTED NODE AT THE FROM BUS
        ][0]

        to_index = df_unconnected_feeders.index[
            df_unconnected_feeders["svl"] == to_svl ## INDENTIFY THE INDEX OF THE FIRST AVAILABLE UNCONNECTED NODE AT THE FROM BUS
        ][0]

        line_base_kv = float(
            network.get_voltage_levels().loc[from_svl, "nominal_v"]
        )
        network.create_lines(
            id=f"LINE-{from_svl}-{to_svl}-{line_number}",
            voltage_level1_id=from_svl,
            node1=int(df_unconnected_feeders.at[from_index, "end_node"]), ## FIND THE INTEGER VALUE OF THE NODE FROM THE INDEX
            voltage_level2_id=to_svl,
            node2=int(df_unconnected_feeders.at[to_index, "end_node"]),
            r=float(line["r"]) * line_base_kv**2 / base_mva,
            x=float(line["x"]) * line_base_kv**2 / base_mva,
            g1=0,
            b1=float(line["b"]) * base_mva / (2 * line_base_kv**2),
            g2=0,
            b2=float(line["b"]) * base_mva / (2 * line_base_kv**2),
        )

        from_bus_nom_kv = float(
            network.get_voltage_levels().loc[from_svl, "nominal_v"]
        )
        to_bus_nom_kv = float(
            network.get_voltage_levels().loc[to_svl, "nominal_v"]
        )

        rate_mva = float(line["rateA"])

        current_limit_a = (rate_mva * 1e6) / (math.sqrt(3) * from_bus_nom_kv * 1e3)
        current_limit_b = (rate_mva * 1e6) / (math.sqrt(3) * to_bus_nom_kv * 1e3)

        network.create_loading_limits(
            element_id=f"LINE-{from_svl}-{to_svl}-{line_number}",
            side="ONE",
            type="CURRENT",
            value=current_limit_a,
            acceptable_duration=-1,
        )

        network.create_loading_limits(
            element_id=f"LINE-{from_svl}-{to_svl}-{line_number}",
            side="TWO",
            type="CURRENT",
            value=current_limit_b,
            acceptable_duration=-1,
        )
       

        df_unconnected_feeders = df_unconnected_feeders.drop(
            index=[from_index, to_index] ## NEWLY CONNECTED NODES ARE REMOVED FROM THE UNCONNECTED LIST
        ).reset_index(drop=True)


    for transformer_number, transformer in mat_txf_svl.iterrows():

        from_svl = transformer["f_svl"]
        to_svl = transformer["t_svl"]

        from_index = df_unconnected_feeders.index[
            df_unconnected_feeders["svl"] == from_svl
        ].tolist()[0]

        to_index = df_unconnected_feeders.index[
            df_unconnected_feeders["svl"] == to_svl
        ].tolist()[0]

        tap_ratio = float(transformer["ratio"]) or 1.0
        network.create_2_windings_transformers(
            id=f"TXF-{transformer_number}-{from_svl}-{to_svl}",
            voltage_level1_id=from_svl,
            node1=int(df_unconnected_feeders.at[from_index, "end_node"]),
            voltage_level2_id=to_svl,
            node2=int(df_unconnected_feeders.at[to_index, "end_node"]),
            r=float(transformer["r"]) * float(transformer["rated_u2"])**2 / base_mva,
            x=float(transformer["x"]) * float(transformer["rated_u2"])**2 / base_mva,
            g=0,
            b=float(transformer["b"]),
            rated_u1=float(transformer["rated_u1"]) * tap_ratio,
            rated_u2=float(transformer["rated_u2"]),
        )

        df_unconnected_feeders = df_unconnected_feeders.drop(
            index=[from_index, to_index]
        ).reset_index(drop=True)

    for i, generator in mat_gen.loc[mat_gen["status"] != 0].iterrows(): ## SELECT ALL GENERATORS THAT ARE ONLINE

        bus = int(generator["bus"]) ## INTEGER OF GENERATOR CONNECTED BUS
        svl = df_svl_bus.loc[bus, "svl"] ## S-VL ID OF THE CONNECTED BUS
        generator_id = f"G{bus}"
        generator_node, breaker_node = allocate_nodes(svl, 2)

        base_kv = float(
            mat_bus.loc[mat_bus["bus_i"].astype(int) == bus, "baseKV"].iloc[0] ## IDENTIFY THE BASE kV OF THE CONNECTED BUS
        )

        network.create_switches(
            id=[f"CB-{generator_id}-{i}", f"DS-{generator_id}-BB1-{i}", f"DS-{generator_id}-BB2-{i}"],
            voltage_level_id=[svl] * 3, ## S-VL ID IS IDENTICAL FOR THE COMPONENTS
            kind=["BREAKER", "DISCONNECTOR", "DISCONNECTOR"],
            node1=[
                generator_node,
                breaker_node,
                breaker_node,
            ],
            node2=[
                breaker_node,
                int(busbar_node_by_id[f"BB-{bus}-1"]),
                int(busbar_node_by_id[f"BB-{bus}-2"]),
            ],
            open=[False, True, False],
        )
        network.create_generators(
            id=f"{generator_id}-{i+1}",
            voltage_level_id=svl,
            node=generator_node,
            energy_source="OTHER",
            rated_s=float(generator["mBase"]),
            max_p=float(generator["Pmax"]),
            min_p=float(generator["Pmin"]),
            target_p=float(generator["Pg"]),
            target_q=float(generator["Qg"]),
            target_v=float(generator["Vg"]) * base_kv,
            voltage_regulator_on=True,
        )
        network.update_generators(
            id=f"{generator_id}-{i+1}",
            min_q=float(generator["Qmin"]),
            max_q=float(generator["Qmax"]),
        )

    for i, load in mat_bus.loc[(mat_bus["Pd"] != 0) | (mat_bus["Qd"] != 0)].iterrows():
        bus = int(load["bus_i"])
        svl = df_svl_bus.loc[bus, "svl"]
        load_id = f"L{bus}"
        load_node, breaker_node = allocate_nodes(svl, 2)

        network.create_switches(
            id=[f"CB-{load_id}", f"DS-{load_id}-BB1", f"DS-{load_id}-BB2"],
            voltage_level_id=[svl] * 3,
            kind=["BREAKER", "DISCONNECTOR", "DISCONNECTOR"],
            node1=[load_node, breaker_node, breaker_node],
            node2=[
                breaker_node,
                int(busbar_node_by_id[f"BB-{bus}-1"]),
                int(busbar_node_by_id[f"BB-{bus}-2"]),
            ],
            open=[False, True, False],
        )
        network.create_loads(
            id=load_id,
            voltage_level_id=svl,
            node=load_node,
            type="UNDEFINED",
            p0=float(load["Pd"]),
            q0=float(load["Qd"]),
        )

    ##### USER DEFINED OPTIONS
    user_export, user_lf, user_nw, user_sub = input_parameters[2:6]


    if user_lf == 1:
        slack_generator_number = input_parameters[6]
        if not isinstance(slack_generator_number, int) or not (
            1 <= slack_generator_number <= len(mat_gen)
        ):
            raise ValueError(
                f"Slack generator number {slack_generator_number} is invalid. "
                f"Enter a number from 1 to {len(mat_gen)}."
            )

        slack_generator_row_index = slack_generator_number - 1
        slack_generator = mat_gen.iloc[slack_generator_row_index]
        if slack_generator["status"] == 0:
            raise ValueError(
                f"Generator {slack_generator_number} is offline. "
                "Choose an online generator."
            )

        slack_generator_bus = int(slack_generator["bus"])
        slack_generator_id = (
            f"G{slack_generator_bus}-{slack_generator_row_index + 1}"
        )
        generators = network.get_generators(attributes=["bus_id"])
        if slack_generator_id not in generators.index:
            raise ValueError(
                f"Could not find the generated network element "
                f"{slack_generator_id} for generator {slack_generator_number}."
            )
        slack_bus_id = generators.loc[slack_generator_id, "bus_id"]
        if not isinstance(slack_bus_id, str) or not slack_bus_id:
            raise ValueError(
                f"Could not determine the connected bus for generator "
                f"{slack_generator_number}."
            )

        run_lf(output_path, network, slack_bus_id, slack_generator_id)

    if user_nw == 1:
        create_network_drawing(output_path, network)

    if user_sub == 1:
        create_sub_drawing(output_path, network, total_substations)

    if user_export == 1:
        run_export(output_path, network)


    ########################

    return

def main():
    user_input = get_user_input()
    print(user_input)
    try:
        create_ieee_node_breaker_network(user_input)
    except Exception:
        results_folder = Path(user_input[1]) / "LOAD FLOW RESULT"
        results_folder.mkdir(parents=True, exist_ok=True)
        log_path = results_folder / "error.log"
        with log_path.open("a", encoding="utf-8") as log_file:
            log_file.write(traceback.format_exc())
            log_file.write("\n")
        print(f"An error occurred. Full traceback saved to: {log_path}")
        raise


if __name__ == "__main__":
	main()
