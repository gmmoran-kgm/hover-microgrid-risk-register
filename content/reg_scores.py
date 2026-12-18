# Regulatory and permitting consequence score (1-5) for each risk, in register order.
# Scale:
#   1 No regulatory or permitting consequence.
#   2 Additional evidence or documentation required, or a minor permit condition.
#   3 Permit delay, a permit condition that changes the design, or a reportable non-compliance.
#   4 Permit refusal at a site, loss of certification or listing eligibility, or enforcement action.
#   5 Loss of the ability to install or operate in a market, or withdrawal of an approval,
#     listing or interconnection agreement.

REG_SCORES = [
    # --- Part A: VAWT (35) ---
    2,  # 001 Augmented Cp unverified
    2,  # 002 Diverter augmentation unmeasured
    2,  # 003 CFD and tunnel disagree
    2,  # 004 Scale-up unvalidated
    1,  # 005 Separation bubble siting
    2,  # 006 Double counting speed-up and Cp
    1,  # 007 Array spacing
    2,  # 008 Design TSR not settled
    2,  # 009 Gross or net Cp unrecorded
    1,  # 010 Self-starting unproven
    2,  # 011 Generic wind resource
    2,  # 012 Turbulence model conflict
    5,  # 013 No independent over-speed protection
    4,  # 014 Free-running speed exceeds rotor limit
    3,  # 015 Converter rating binding limit
    2,  # 016 Alxion peak torque unpublished
    3,  # 017 Braking authority above 400 rpm
    2,  # 018 Uncontrolled rectification
    3,  # 019 Stall-side equilibrium and speed control
    5,  # 020 Blade liberation and containment
    4,  # 021 Extreme wind survival load case
    4,  # 022 Blade fatigue life
    3,  # 023 Chordwise split joint
    3,  # 024 Resonance with the building
    2,  # 025 Diverter roof shaft assumption
    2,  # 026 Main bearing life
    4,  # 027 Ice accretion and ice throw
    3,  # 028 Lightning protection
    4,  # 029 Seismic qualification
    2,  # 030 Gearbox setpoints undefined
    2,  # 031 Direct-drive versus geared
    2,  # 032 Service access on a rooftop
    4,  # 033 Acoustic emission and vibration
    3,  # 034 Blade manufacturing quality control
    3,  # 035 Prototype-to-production change control

    # --- Part B: PV, BESS, genset, switchgear (34) ---
    2,  # 036 SMA inverter obsolescence
    4,  # 037 DC arc fault and rapid shutdown
    1,  # 038 Mutual shading and wake
    2,  # 039 Roof penetration, ballast, waterproofing
    1,  # 040 Soiling and cleaning access
    1,  # 041 PV fault code decomposition
    1,  # 042 PV warranty alignment
    4,  # 043 Array complicates fire service operations
    5,  # 044 Battery thermal runaway
    5,  # 045 Rooftop battery siting not permittable
    2,  # 046 Island depends on the PCS grid-forming source
    1,  # 047 Black start minimum state of charge
    3,  # 048 Battery mass against roof capacity
    1,  # 049 Battery degradation and warranty
    2,  # 050 BMS to MMS authority and arbitration
    3,  # 051 Insurer declines rooftop battery
    4,  # 052 Off-gas detection and deflagration venting
    2,  # 053 Battery supplier not fixed
    2,  # 054 Battery thermal management
    5,  # 055 Genset air permit and emissions
    4,  # 056 Genset fuel storage and supply
    2,  # 057 Genset start reliability and load acceptance
    4,  # 058 Genset exhaust and carbon monoxide
    1,  # 059 Fuel degradation
    4,  # 060 Genset noise
    5,  # 061 IEEE 1547 compliance and utility acceptance
    5,  # 062 Unintentional islanding and anti-islanding
    4,  # 063 Protection coordination across configurations
    5,  # 064 Non-export verification
    2,  # 065 Seamless transfer
    4,  # 066 Interconnection study duration
    4,  # 067 Grid code revision
    1,  # 068 Switchgear and transformer lead times

    # --- Part C: MMS, site, permitting, delivery (58) ---
    2,  # 069 Scenario logic largely not developed
    2,  # 070 Supervisory platform decision
    2,  # 071 Vendor dependency
    4,  # 072 Cybersecurity architecture
    3,  # 073 Remote access and vendor connections
    2,  # 074 Communications loss
    2,  # 075 Signal update rates undefined
    2,  # 076 Configuration lists diverge
    2,  # 077 Wrong-template content 559 to 593
    2,  # 078 Excel export stale
    1,  # 079 Destructive toolkit command
    2,  # 080 Alarm volume and operator overload
    3,  # 081 FAT and SAT scope
    2,  # 082 Turbine controller naming
    1,  # 083 Fault code nomenclature
    2,  # 084 Time synchronization
    2,  # 085 Firmware and version control
    3,  # 086 MMS 2.0 and agentic artificial intelligence scope
    2,  # 087 Building management system interface and load shed
    2,  # 088 Battery-free configuration coverage
    3,  # 089 Roof structural capacity
    4,  # 090 Wind uplift and support interaction
    2,  # 091 Roof warranty voided
    4,  # 092 Roof access and fall protection
    4,  # 093 Lockout and tagout, multi-source
    3,  # 094 Snow drift loading
    2,  # 095 Building owner and tenant acceptance
    5,  # 096 No permitting precedent for rooftop VAWT
    5,  # 097 Zoning height limits
    4,  # 098 FAA notice requirements
    3,  # 099 Avian and bat objections
    5,  # 100 Fire marshal acceptance
    4,  # 101 Crane and rigging over an occupied building
    1,  # 102 Weather window
    2,  # 103 No trained installation base
    2,  # 104 Commissioning sequence dependency
    3,  # 105 Turbine commissioning depends on wind
    1,  # 106 Spare parts availability
    1,  # 107 Operating cost model unvalidated
    2,  # 108 Remote monitoring capability
    1,  # 109 Single-source generator
    4,  # 110 Tariff and trade policy
    2,  # 111 Component obsolescence
    5,  # 112 Certification route not established
    5,  # 113 Electrical product safety listing
    3,  # 114 Standards crosswalk prose scope rows
    4,  # 115 Standards coverage gap analysis
    4,  # 116 Functional safety basis
    4,  # 117 Machinery safety hazard assessment
    1,  # 118 Hail damage
    1,  # 119 Temperature extremes
    2,  # 120 Extreme weather event
    1,  # 121 Prototype schedule depends on CPP
    1,  # 122 Installed cost per kilowatt
    4,  # 123 Incentive and tax credit deadlines
    1,  # 124 Key person dependency
    4,  # 125 Intellectual property and freedom to operate
    4,  # 126 Performance claims ahead of measurement
    2,  # 127 Digital Twin superseded assumptions

    # --- Part D: added at v1.2 from the Samson Bienstock review (10) ---
    2,  # 128 Building speed-up multiplier overstated
    1,  # 129 Spoiler contribution unquantified
    2,  # 130 Bare rotor Cp at or near 0.206
    1,  # 131 Controller cannot hold optimal tip speed ratio
    4,  # 132 Protection does not recognise a runaway
    4,  # 133 Structural analysis incomplete or incorrect
    2,  # 134 Drivetrain cannot deliver usable DC across the range
    4,  # 135 ALM cannot deliver compliant AC onto the common bus
    2,  # 136 Gearbox cannot be physically integrated
    1,  # 137 Gearbox does not achieve the required ratio or torque
]
