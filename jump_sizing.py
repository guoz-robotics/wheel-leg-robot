"""First-pass symmetric five-bar jump sizing; SI units, standard library only.

Point-mass body; massless links; vertical symmetric motion; no pitch torque.
Active design: target 1.3 kg, 35/100/60 mm, 4310 joints, 2808 wheels, 50 mm tires.
Budget estimate 1.3446 kg is also screened. Jump height here is COM rise;
tire clearance requires the airborne configuration, and is not predicted.
Torque margins are engineering assumptions, not a dynamic simulation.
Run: python jump_sizing.py
"""
import json
import math
from pathlib import Path

G = 9.81


def geometry(a, b, d, length):
    radius = math.hypot(d / 2, length)
    cosine = (a*a + radius*radius - b*b) / (2*a*radius)
    if abs(cosine) >= 1:
        raise ValueError('Unreachable or singular geometry')
    q = math.atan2(length, -d / 2) - math.acos(cosine)
    # Along the symmetric path dL/dq = 2 * |partial L/partial q_i|.
    dL_dq = a * (d / 2 * math.sin(q) + length * math.cos(q)) / (length - a * math.sin(q))
    j = abs(dL_dq / 2)
    elbow_x = d / 2 + a * math.cos(q)
    elbow_y = a * math.sin(q)
    closure_error = abs(math.hypot(elbow_x, length-elbow_y)-b)
    return q, j, closure_error


def forward_symmetric(a, b, d, q):
    bx = d / 2 + a * math.cos(q)
    by = a * math.sin(q)
    return by + math.sqrt(b*b - bx*bx)


def evaluate(name, mm, limits_mm, mass=1.3, height=0.01):
    a, b, d = [x / 1000 for x in mm]
    lo, hi = [x / 1000 for x in limits_mm]
    stroke = hi - lo
    if mass <= 0 or height < 0 or stroke <= 0:
        raise ValueError('Mass and stroke must be positive; height nonnegative')
    takeoff = math.sqrt(2 * G * height)
    accel = G * height / stroke
    force = mass * (G + accel) / 2  # Mechanical force per leg, not electrical energy.
    samples = []
    derivative_error = 0
    for i in range(2001):
        length = lo + stroke*i/2000
        q, j, closure_error = geometry(a, b, d, length)
        eps = 1e-6
        numerical = abs((forward_symmetric(a,b,d,q+eps)-forward_symmetric(a,b,d,q-eps))/(2*eps))/2
        derivative_error = max(derivative_error, abs(numerical-j))
        assert closure_error < 1e-10
        speed = math.sqrt(2*accel*(length-lo))
        omega = speed / (2*j)
        torque = force*j
        samples.append((length, j, omega, torque, torque*omega))
    assert derivative_error < 1e-7
    max_j = max(x[1] for x in samples)
    nominal_torque = force*max_j
    return dict(name=name, geometry_mm=mm, length_limits_mm=limits_mm,
                mass_kg=mass, height_m=height, stroke_m=stroke,
                per_leg_force_N=force, max_J_m_per_rad=max_j,
                per_motor_point_mass_peak_Nm=nominal_torque,
                per_motor_1p3_force_1p2_margin_Nm=nominal_torque*1.3*1.2,
                per_motor_static_max_Nm=mass*G/2*max_j,
                per_motor_peak_rpm=max(x[2] for x in samples)*60/(2*math.pi),
                per_motor_peak_mechanical_W=max(x[4] for x in samples),
                ideal_push_time_s=takeoff/accel if accel else None,
                mechanical_energy_J=mass*G*(stroke+height),
                derivative_check_max_error=derivative_error)


def wheel_case(accel, slope_deg, mass=1.3, radius=0.025, crr=0.02,
               rotating_inertia_per_wheel=0.0):
    """Translation + rolling + slope + wheel/rotor inertia, per wheel.

    Inertia zero is an explicitly incomplete lower-bound screen. This is
    not the coupled wheel-leg-body balance model or a stability proof.
    """
    angle = math.radians(slope_deg)
    force = mass*(accel + G*math.sin(angle) + crr*G*math.cos(angle))
    torque = force*radius/2 + rotating_inertia_per_wheel*accel/radius
    return dict(acceleration_mps2=accel, slope_deg=slope_deg, mass_kg=mass, radius_m=radius,
                torque_Nm_per_wheel=torque,
                torque_with_1p5_margin_Nm=1.5*torque)


if __name__ == '__main__':
    results = dict(
        assumptions='Point mass, symmetric vertical motion, massless links; no validated motor curve',
        active_design=dict(mass_kg=1.3, geometry_mm=[35,100,60],
                           length_limits_mm=[75,120], joint_motor='4310 60T 32KV',
                           wheel_diameter_mm=50, wheel_motor='2808 125KV 85g',
                           wheel_stall_torque_Nm=0.1, continuous_torque_verified=False,
                           jump_acceptance='minimum clearance of both tires above ground',
                           calculated_jump_height='COM rise after takeoff',
                           rolling_coefficient_assumed=0.02),
        jumps=[evaluate('active_4310', [35,100,60], [75,120], 1.3, h)
               for h in [0,.01,.02,.03,.05]],
        geometry=[dict(length_mm=L, right_angle_deg=math.degrees(geometry(.035,.1,.06,L/1000)[0]),
                       J_m_per_rad=geometry(.035,.1,.06,L/1000)[1])
                  for L in [75,80,90,100,110,120]],
        wheel_cases=[wheel_case(a,deg) for a,deg in
                     [(0,0),(.5,0),(1,0),(2,0),(.5*G,0),(0,5),(0,10),(1,5),(2,10)]],
        budget_mass_jumps=[evaluate('budget_1344p6g', [35,100,60], [75,120], 1.3446, h)
                          for h in [.01,.02,.03,.05]],
        budget_mass_wheel_cases=[wheel_case(a,deg,mass=1.3446) for a,deg in
                               [(0,0),(.5,0),(1,0),(2,0),(.5*G,0),(0,5),(0,10),(1,5),(2,10)]],
        wheel_rotor_inertia_kg_m2=9043e-9,
        wheel_rpm=[dict(speed_mps=v, rpm=v/.025*60/(2*math.pi))
                   for v in [.5,1,1.5,2.5]],
        mass_budget_g=dict(joints=447.6,wheel_motors=170,drivers_encoders=72,
                           control_imu=40,battery=200,structure=190,wheels=60,
                           bearings_fasteners=70,wires_power=45,misc=50),
        budget_subtotal_g=1344.6,
        budget_reserve_g=-44.6)
    Path(__file__).with_name('jump_sizing_results.json').write_text(
        json.dumps(results, indent=2, ensure_ascii=False), encoding='utf-8')
    print(json.dumps(results, indent=2, ensure_ascii=False))
