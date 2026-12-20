# main.py
# 启动：python3 main.py  或  uvicorn main:app --host 0.0.0.0 --port 8000
# 完整报表版：1~15 原报表 + 16-数据调整建议 + 完整 Web/AI/导出
# 完善：AI 注入完整圆整配方构成 + 禁止表格 + 总磷/磷酸氢钙联动校验 + 微小百分比称量步长提示
# 修正：建议值与称量步长对齐、总磷上限/磷酸氢钙联动动态计算、去除硬编码0.702、常量可env覆盖
# 修正：AI弹窗最小化恢复不丢内容、reAnalyze() 补全、圆整成本感知、空表头保留、DCP名称模式化、ROUND_STEP独立
# 修正：前端空建议残留显示清理、强制原料/贴边/营养素接近上限副作用识别与AI强规则约束
# 修正：强制原料注入灵敏度允许范围（下限允许减少/增加、上限允许减少/增加），AI 不得用 RC×完整下限线性外推

from fastapi import FastAPI, UploadFile, File, Response
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
import pandas as pd
import numpy as np
import cplex
from cplex import infinity as CPLEX_INF
import os
import glob
import io
import re
import json
import time
import math
import codecs
import asyncio
import httpx
import socket
import http.client
from urllib.parse import urlparse
from typing import Optional
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

pd.set_option('display.max_columns', None)
pd.set_option('display.width', None)
pd.set_option('display.unicode.east_asian_width', True)
pd.set_option('display.max_rows', None)

# =====================================================================
# 【核心网络与缓存区】
# =====================================================================
DEFAULT_DEEPSEEK_KEY = ""
DEEPSEEK_API_URL = os.environ.get("DEEPSEEK_API_URL", "https://api.deepseek.com/chat/completions")
DEFAULT_DEEPSEEK_MODEL = os.environ.get("DEEPSEEK_MODEL", "deepseek-chat")
DEFAULT_MAX_TOKENS = int(os.environ.get("DEEPSEEK_MAX_TOKENS", "8192"))

_LAST_SOLVE_CACHE = {"key": None, "result": None}
_CACHED_DEEPSEEK_IPS = []
_PREFERRED_DEEPSEEK_IP = None
ADJUST_TARGET_MARGIN = float(os.environ.get("ADJUST_TARGET_MARGIN", "0.001"))

os.environ.pop('http_proxy', None)
os.environ.pop('https_proxy', None)
os.environ.pop('all_proxy', None)

_original_connect = http.client.HTTPSConnection.connect
_original_getaddrinfo = socket.getaddrinfo


def _get_deepseek_hosts():
    hosts = {'api.deepseek.com'}
    try:
        u = urlparse(DEEPSEEK_API_URL)
        if u.hostname:
            hosts.add(u.hostname.lower())
    except Exception:
        pass
    return hosts


def _is_deepseek_host(host):
    if not host:
        return False
    if isinstance(host, bytes):
        try:
            host = host.decode('utf-8', errors='ignore')
        except Exception:
            pass
    host_s = str(host).lower()
    return host_s in _get_deepseek_hosts() or 'api.deepseek.com' in host_s


def _get_static_ip_candidates():
    env_ips = os.environ.get("DEEPSEEK_IP", "")
    if env_ips:
        return [ip.strip() for ip in env_ips.split(",") if ip.strip()]
    return ["14.29.51.120"]


async def _resolve_deepseek_ips_doh():
    urls = [
        "https://1.1.1.1/dns-query?name=api.deepseek.com&type=A",
        "https://223.5.5.5/resolve?name=api.deepseek.com&type=1",
        "https://8.8.8.8/resolve?name=api.deepseek.com&type=A",
    ]
    ips = []
    headers = {"Accept": "application/dns-json"}
    timeout = httpx.Timeout(connect=4.0, read=6.0, write=4.0, pool=4.0)
    for url in urls:
        try:
            async with httpx.AsyncClient(timeout=timeout, verify=False, http2=False) as client:
                r = await client.get(url, headers=headers)
                if r.status_code == 200:
                    for ans in (r.json().get("Answer", []) or []):
                        if ans.get("type") in (1, 5):
                            val = str(ans.get("data", "")).strip()
                            if re.match(r'^\d+\.\d+\.\d+\.\d+$', val) and val not in ips:
                                ips.append(val)
                    if ips:
                        return ips
        except Exception:
            continue
    return ips


async def _pick_deepseek_ip():
    if _PREFERRED_DEEPSEEK_IP:
        return _PREFERRED_DEEPSEEK_IP
    if _CACHED_DEEPSEEK_IPS:
        return _CACHED_DEEPSEEK_IPS[0]
    doh_ips = await _resolve_deepseek_ips_doh()
    if doh_ips:
        _CACHED_DEEPSEEK_IPS.clear()
        _CACHED_DEEPSEEK_IPS.extend(doh_ips)
        return doh_ips[0]
    static_ips = _get_static_ip_candidates()
    return static_ips[0] if static_ips else None


def _patched_getaddrinfo(host, port, family=0, type=0, proto=0, flags=0):
    if _is_deepseek_host(host):
        forced = _PREFERRED_DEEPSEEK_IP
        if forced:
            return _original_getaddrinfo(forced, port, family, type, proto, flags)
        try:
            return _original_getaddrinfo(host, port, family, type, proto, flags)
        except socket.gaierror:
            for ip in list(_CACHED_DEEPSEEK_IPS) + _get_static_ip_candidates():
                try:
                    return _original_getaddrinfo(ip, port, family, type, proto, flags)
                except Exception:
                    continue
            raise
    return _original_getaddrinfo(host, port, family, type, proto, flags)


def _patched_connect(self):
    host_str = self.host if isinstance(self.host, str) else str(self.host, 'utf-8')
    if _is_deepseek_host(host_str):
        forced = _PREFERRED_DEEPSEEK_IP
        cands = [forced] if forced else (list(_CACHED_DEEPSEEK_IPS) + _get_static_ip_candidates())
        target_ip = cands[0] if cands else host_str
        self.sock = socket.create_connection((target_ip, self.port), self.timeout)
        self.sock = self._context.wrap_socket(self.sock, server_hostname=host_str)
    else:
        _original_connect(self)


socket.getaddrinfo = _patched_getaddrinfo
http.client.HTTPSConnection.connect = _patched_connect

try:
    from httpcore._backends.anyio import AnyIOBackend
    _orig_anyio_connect_tcp = AnyIOBackend.connect_tcp

    async def _patched_anyio_connect_tcp(self, host, port, timeout=None, local_address=None, socket_options=None):
        if _is_deepseek_host(host):
            forced = _PREFERRED_DEEPSEEK_IP
            if forced:
                return await _orig_anyio_connect_tcp(
                    self, forced, port, timeout=timeout, local_address=local_address, socket_options=socket_options
                )
            try:
                return await _orig_anyio_connect_tcp(
                    self, host, port, timeout=timeout, local_address=local_address, socket_options=socket_options
                )
            except Exception:
                ip = await _pick_deepseek_ip()
                if ip and ip != host:
                    return await _orig_anyio_connect_tcp(
                        self, ip, port, timeout=timeout, local_address=local_address, socket_options=socket_options
                    )
                raise
        return await _orig_anyio_connect_tcp(
            self, host, port, timeout=timeout, local_address=local_address, socket_options=socket_options
        )

    AnyIOBackend.connect_tcp = _patched_anyio_connect_tcp
except Exception:
    pass


# =====================================================================
# 【CPLEX 兼容层】
# =====================================================================
class GRB:
    MINIMIZE = 1
    OPTIMAL = 1
    INFEASIBLE = 3
    INF_OR_UNBD = 4


class CplexVar:
    def __init__(self, model, idx, name, lb, ub):
        self._model = model
        self.idx = idx
        self.VarName = name
        self._lb = float(lb)
        self._ub = float(ub)

    @property
    def LB(self): return self._lb
    @property
    def UB(self): return self._ub
    @property
    def X(self): return self._model._vals[self.idx]
    @property
    def RC(self): return self._model._rcs[self.idx]
    @property
    def SAObjLow(self): return self._model._obj_low[self.idx]
    @property
    def SAObjUp(self): return self._model._obj_up[self.idx]
    @property
    def SALBLow(self): return self._model._lb_low[self.idx]
    @property
    def SALBUp(self): return self._model._lb_up[self.idx]
    @property
    def SAUBLow(self): return self._model._ub_low[self.idx]
    @property
    def SAUBUp(self): return self._model._ub_up[self.idx]
    @property
    def IISLB(self): return self._model._iis_lb.get(self.idx, False)
    @property
    def IISUB(self): return self._model._iis_ub.get(self.idx, False)

    def __mul__(self, o): return LinExpr({self: float(o)})
    def __rmul__(self, o): return LinExpr({self: float(o)})
    def __truediv__(self, o): return LinExpr({self: 1.0 / float(o)})
    def __add__(self, o): return LinExpr({self: 1.0}) + o
    def __radd__(self, o): return LinExpr({self: 1.0}) + o
    def __sub__(self, o): return LinExpr({self: 1.0}) - o
    def __rsub__(self, o): return LinExpr({self: -1.0}) + o


class LinExpr:
    def __init__(self, terms=None, const=0.0):
        self.terms = {}
        if terms:
            for k, v in terms.items():
                self.terms[k] = self.terms.get(k, 0.0) + float(v)
        self.const = float(const)

    def _add_term(self, var, coef):
        self.terms[var] = self.terms.get(var, 0.0) + float(coef)

    def __add__(self, other):
        res = LinExpr(self.terms, self.const)
        if isinstance(other, (int, float, np.number)):
            res.const += float(other)
        elif isinstance(other, CplexVar):
            res._add_term(other, 1.0)
        elif isinstance(other, LinExpr):
            for k, v in other.terms.items():
                res._add_term(k, v)
            res.const += other.const
        else:
            raise TypeError()
        return res

    def __radd__(self, other): return self.__add__(other)

    def __sub__(self, other):
        if isinstance(other, (int, float, np.number)):
            return self.__add__(-float(other))
        return self.__add__(other * -1.0)

    def __rsub__(self, other): return (LinExpr() + other) - self

    def __mul__(self, s):
        res = LinExpr(const=self.const * float(s))
        for k, v in self.terms.items():
            res._add_term(k, v * float(s))
        return res

    def __rmul__(self, s): return self.__mul__(s)
    def __truediv__(self, s): return self.__mul__(1.0 / float(s))
    def __neg__(self): return self.__mul__(-1.0)
    def __ge__(self, o): return TempConstr(self, 'G', o)
    def __le__(self, o): return TempConstr(self, 'L', o)
    def __eq__(self, o): return TempConstr(self, 'E', o)


class TempConstr:
    def __init__(self, lhs, sense, rhs):
        self.lhs = lhs
        self.sense = sense
        self.rhs = rhs


class CplexConstr:
    def __init__(self, model, idx, name, sense, rhs):
        self._model = model
        self.idx = idx
        self.ConstrName = name
        self.Sense = sense
        self._rhs = float(rhs)

    @property
    def RHS(self): return self._rhs
    @property
    def Pi(self): return self._model._duals[self.idx]
    @property
    def SARHSLow(self): return self._model._rhs_low[self.idx]
    @property
    def SARHSUp(self): return self._model._rhs_up[self.idx]
    @property
    def IISConstr(self): return self.idx in self._model._iis_constrs


class CplexModel:
    def __init__(self, name="CPLEX_Model"):
        self.name = name
        self.cpx = cplex.Cplex()
        self.cpx.set_results_stream(None)
        self.cpx.set_log_stream(None)
        self.cpx.set_warning_stream(None)
        try:
            self.cpx.parameters.threads.set(1)
        except Exception:
            pass

        self._vars = []
        self._var_by_name = {}
        self._constrs = []
        self._constr_by_name = {}
        self._constr_rows = []
        self._obj_coeffs = []
        self._var_lbs = []
        self._var_ubs = []

        self.status = None
        self.ObjVal = None
        self._vals = []
        self._rcs = []
        self._duals = []

        self._obj_low = []
        self._obj_up = []
        self._rhs_low = []
        self._rhs_up = []
        self._lb_low = []
        self._lb_up = []
        self._ub_low = []
        self._ub_up = []

        self._iis_constrs = set()
        self._iis_lb = {}
        self._iis_ub = {}

    @staticmethod
    def _status_to_int(x):
        try:
            from cplex.constants import basis_status as B
            if x == B.basic: return 1
            if x == B.at_lower: return 0
            if x == B.at_upper: return 2
        except Exception:
            pass
        if isinstance(x, (int, np.integer)): return int(x)
        s = str(x).lower()
        if "basic" in s: return 1
        if "lower" in s: return 0
        if "upper" in s: return 2
        return 3

    @classmethod
    def _extract_basis_array(cls, ret, n):
        if ret is None: return None
        if isinstance(ret, tuple) and len(ret) == 2:
            try:
                idxs = list(ret[0]); vals = list(ret[1])
                if len(idxs) == len(vals) and len(idxs) > 0:
                    arr = [None] * n
                    for i, v in zip(idxs, vals):
                        ii = int(i)
                        if 0 <= ii < n: arr[ii] = cls._status_to_int(v)
                    if all(v is not None for v in arr): return arr
            except Exception: pass
        try:
            vals = [cls._status_to_int(v) for v in ret]
            if len(vals) == n: return vals
            if len(vals) > n: return vals[:n]
        except Exception: pass
        return None

    def _get_basis_arrays(self, n_vars, n_constrs):
        col_ret = row_ret = None
        b = getattr(self.cpx.solution, "basis", None)
        if b is not None:
            try: col_ret = b.get_col_basis()
            except Exception: pass
            try: row_ret = b.get_row_basis()
            except Exception: pass
        if col_ret is None:
            try: col_ret = self.cpx.solution.get_col_basis()
            except Exception: pass
        if row_ret is None:
            try: row_ret = self.cpx.solution.get_row_basis()
            except Exception: pass
        return (
            self._extract_basis_array(col_ret, n_vars),
            self._extract_basis_array(row_ret, n_constrs),
        )

    def setParam(self, param, val):
        if param == 'OutputFlag':
            if val == 0:
                self.cpx.set_results_stream(None)
                self.cpx.set_log_stream(None)
                self.cpx.set_warning_stream(None)
            return
        if param == 'Method':
            try: self.cpx.parameters.lpmethod.set(2 if val == 1 else 1)
            except Exception: pass
        elif param == 'Presolve':
            try: self.cpx.parameters.preprocessing.presolve.set(1 if val in (1, 2) else 0)
            except Exception: pass
        elif param == 'DualReductions':
            try:
                if val == 0: self.cpx.parameters.preprocessing.presolve.set(0)
            except Exception: pass
        elif param == 'FeasibilityTol':
            try: self.cpx.parameters.simplex.tolerances.feasibility.set(float(val))
            except Exception: pass
        elif param == 'OptimalityTol':
            try: self.cpx.parameters.simplex.tolerances.optimality.set(float(val))
            except Exception: pass
        elif param == 'IISMethod':
            try:
                v = int(val)
                if v == 1: self.cpx.parameters.conflict.algorithm.set(4)
                elif v in (0, 2): self.cpx.parameters.conflict.algorithm.set(v)
                else: self.cpx.parameters.conflict.algorithm.set(4)
            except Exception: pass

    def addVar(self, lb=0.0, ub=CPLEX_INF, name=""):
        lb = float(lb)
        ub = float(ub) if ub is not None else float(CPLEX_INF)
        idx = self.cpx.variables.add(lb=[lb], ub=[ub], names=[name])[0]
        var = CplexVar(self, idx, name, lb, ub)
        self._vars.append(var)
        self._var_by_name[name] = var
        self._var_lbs.append(lb)
        self._var_ubs.append(ub)
        self._obj_coeffs.append(0.0)
        return var

    def addConstr(self, temp_constr, name=""):
        lhs = temp_constr.lhs if isinstance(temp_constr.lhs, LinExpr) else (LinExpr() + temp_constr.lhs)
        rhs = temp_constr.rhs if isinstance(temp_constr.rhs, LinExpr) else (LinExpr() + temp_constr.rhs)
        diff = lhs - rhs
        ind, val = [], []
        for var, coef in diff.terms.items():
            if abs(coef) > 1e-15:
                ind.append(var.idx)
                val.append(float(coef))
        rhs_val = -diff.const
        idx = self.cpx.linear_constraints.add(
            lin_expr=[cplex.SparsePair(ind=ind, val=val)],
            senses=[temp_constr.sense],
            rhs=[rhs_val],
            names=[name]
        )[0]
        constr = CplexConstr(self, idx, name, temp_constr.sense, rhs_val)
        self._constrs.append(constr)
        self._constr_by_name[name] = constr
        self._constr_rows.append({"ind": list(ind), "val": list(val), "sense": temp_constr.sense, "rhs": rhs_val})
        return constr

    def getConstrByName(self, name): return self._constr_by_name.get(name)
    def getConstrs(self): return self._constrs
    def getVars(self): return self._vars

    def setObjective(self, expr, sense=GRB.MINIMIZE):
        expr = expr if isinstance(expr, LinExpr) else (LinExpr() + expr)
        terms = [(var.idx, float(coef)) for var, coef in expr.terms.items() if abs(coef) > 1e-15]
        if terms:
            self.cpx.objective.set_linear(terms)
            for var, coef in expr.terms.items():
                if var.idx < len(self._obj_coeffs):
                    self._obj_coeffs[var.idx] = float(coef)
        if sense == GRB.MINIMIZE:
            self.cpx.objective.set_sense(self.cpx.objective.sense.minimize)
        else:
            self.cpx.objective.set_sense(self.cpx.objective.sense.maximize)

    def _compute_manual_sensitivities(self):
        n_vars = len(self._vars)
        n_constrs = len(self._constr_rows)
        INF = float(CPLEX_INF)
        THRESH = INF / 2.0
        obj_low = [-INF] * n_vars
        obj_up = [INF] * n_vars
        rhs_low = [-INF] * n_constrs
        rhs_up = [INF] * n_constrs
        lb_low = [-INF] * n_vars
        lb_up = [INF] * n_vars
        ub_low = [-INF] * n_vars
        ub_up = [INF] * n_vars
        if n_constrs == 0:
            self._obj_low, self._obj_up = obj_low, obj_up
            self._rhs_low, self._rhs_up = rhs_low, rhs_up
            self._lb_low, self._lb_up = lb_low, lb_up
            self._ub_low, self._ub_up = ub_low, ub_up
            return

        x_vec = np.array(self._vals, float)
        b = np.array([r["rhs"] for r in self._constr_rows], float)
        lbs = np.array(self._var_lbs, float)
        ubs = np.array(self._var_ubs, float)
        A = np.zeros((n_constrs, n_vars), float)
        for i, r in enumerate(self._constr_rows):
            for j, v in zip(r["ind"], r["val"]):
                A[i, j] = v
        slack_vals = np.zeros(n_constrs, float)
        for i, r in enumerate(self._constr_rows):
            act = float(A[i] @ x_vec)
            if r["sense"] == "L": slack_vals[i] = max(0.0, r["rhs"] - act)
            elif r["sense"] == "G": slack_vals[i] = max(0.0, act - r["rhs"])
            else: slack_vals[i] = 0.0

        full_cols = [A[:, j].copy() for j in range(n_vars)]
        slack_col_idx = {}
        for i, r in enumerate(self._constr_rows):
            if r["sense"] == "E": continue
            vec = np.zeros(n_constrs, float)
            vec[i] = 1.0 if r["sense"] == "L" else -1.0
            slack_col_idx[i] = len(full_cols)
            full_cols.append(vec)
        A_full = np.column_stack(full_cols) if full_cols else np.zeros((n_constrs, 0))

        col_basis, row_basis = self._get_basis_arrays(n_vars, n_constrs)
        basis_cols = []
        basis_meta = []
        used_cols = set()
        Q = np.zeros((n_constrs, 0))

        def try_add_col(col_idx, kind, idx):
            nonlocal Q
            if col_idx in used_cols or len(basis_meta) >= n_constrs:
                return False
            vec = A_full[:, col_idx].copy()
            if Q.shape[1] > 0:
                vec = vec - Q @ (Q.T @ vec)
            norm = np.linalg.norm(vec)
            if norm > 1e-7:
                used_cols.add(col_idx)
                basis_cols.append(A_full[:, col_idx].copy())
                basis_meta.append((kind, idx))
                Q = np.column_stack([Q, vec / norm])
                return True
            return False

        if col_basis is not None:
            for j in range(n_vars):
                if abs(ubs[j] - lbs[j]) < 1e-9: continue
                if col_basis[j] == 1: try_add_col(j, "var", j)
        if row_basis is not None:
            for i in slack_col_idx:
                if row_basis[i] == 1: try_add_col(slack_col_idx[i], "slack", i)
        if len(basis_meta) < n_constrs:
            cands = []
            for j in range(n_vars):
                if abs(ubs[j] - lbs[j]) < 1e-9 or j in used_cols: continue
                cands.append((abs(self._rcs[j]), 0, j))
            for i in slack_col_idx:
                if slack_col_idx[i] in used_cols: continue
                cands.append((abs(self._duals[i]), 1, i))
            cands.sort(key=lambda x: x[0])
            for _, typ, idx in cands:
                if len(basis_meta) >= n_constrs: break
                if typ == 0: try_add_col(idx, "var", idx)
                else: try_add_col(slack_col_idx[idx], "slack", idx)
        if len(basis_meta) != n_constrs:
            raise RuntimeError(f"无法构造满秩基：{len(basis_meta)}/{n_constrs}")

        B = np.column_stack(basis_cols)
        B_inv = np.linalg.inv(B)
        B_val, B_lb, B_ub = [], [], []
        for kind, idx in basis_meta:
            if kind == "var":
                B_val.append(x_vec[idx]); B_lb.append(lbs[idx]); B_ub.append(ubs[idx])
            else:
                B_val.append(max(0.0, slack_vals[idx])); B_lb.append(0.0); B_ub.append(INF)
        B_val = np.array(B_val, float); B_lb = np.array(B_lb, float); B_ub = np.array(B_ub, float)

        basis_var_set = {idx for kind, idx in basis_meta if kind == "var"}
        b_eff = b.copy()
        for j in range(n_vars):
            if j not in basis_var_set: b_eff -= A[:, j] * x_vec[j]
        D_full = B_inv @ A_full
        basis_var_pos = {idx: pos for pos, (kind, idx) in enumerate(basis_meta) if kind == "var"}
        basis_slack_set = {idx for kind, idx in basis_meta if kind == "slack"}
        c_B = np.array([self._obj_coeffs[idx] if kind == "var" else 0.0 for kind, idx in basis_meta], float)
        y = c_B @ B_inv if n_constrs > 0 else np.zeros(0)

        var_pos = {}
        for j in range(n_vars):
            if abs(ubs[j] - lbs[j]) < 1e-9: var_pos[j] = "fixed"
            elif j in basis_var_pos: var_pos[j] = "basis"
            elif abs(x_vec[j] - lbs[j]) <= 1e-5: var_pos[j] = "lower"
            elif abs(x_vec[j] - ubs[j]) <= 1e-5: var_pos[j] = "upper"
            else: var_pos[j] = "lower" if abs(x_vec[j] - lbs[j]) <= abs(x_vec[j] - ubs[j]) else "upper"

        for j in range(n_vars):
            lb, ub = lbs[j], ubs[j]
            min_phys_lb = 0.0 if lb >= -1e-9 else -INF
            if var_pos[j] == "fixed":
                lb_low[j] = lb_up[j] = ub_low[j] = ub_up[j] = lb
                continue
            if var_pos[j] == "basis":
                xj = max(lb, min(ub, x_vec[j]))
                lb_low[j] = min_phys_lb; lb_up[j] = xj; ub_low[j] = xj; ub_up[j] = INF
            elif var_pos[j] == "lower":
                d = D_full[:, j]; max_dec = INF
                for k in range(n_constrs):
                    if d[k] > 1e-9:
                        if B_ub[k] < THRESH:
                            max_dec = min(max_dec, max(0.0, B_ub[k] - B_val[k]) / d[k])
                    elif d[k] < -1e-9:
                        max_dec = min(max_dec, max(0.0, B_val[k] - B_lb[k]) / (-d[k]))
                max_dec = min(max_dec, max(0.0, lb - min_phys_lb))
                lb_low[j] = lb - max_dec; lb_up[j] = lb; ub_low[j] = lb; ub_up[j] = INF
            else:
                d = D_full[:, j]; max_dec = INF; max_inc = INF
                for k in range(n_constrs):
                    room_ub = max(0.0, B_ub[k] - B_val[k]) if B_ub[k] < THRESH else INF
                    room_lb = max(0.0, B_val[k] - B_lb[k])
                    if d[k] > 1e-9:
                        if room_ub < THRESH: max_dec = min(max_dec, room_ub / d[k])
                        max_inc = min(max_inc, room_lb / d[k])
                    elif d[k] < -1e-9:
                        max_dec = min(max_dec, room_lb / (-d[k]))
                        if room_ub < THRESH: max_inc = min(max_inc, room_ub / (-d[k]))
                max_dec = min(max_dec, max(0.0, ub - lb))
                lb_low[j] = min_phys_lb; lb_up[j] = ub; ub_low[j] = ub - max_dec
                ub_up[j] = ub + max_inc if max_inc < THRESH else INF

        for i in range(n_constrs):
            rhs = b[i]; d = B_inv[:, i]; lower_delta = -INF; upper_delta = INF
            for k in range(n_constrs):
                dk = d[k]
                if dk > 1e-12:
                    if B_ub[k] < THRESH:
                        upper_delta = min(upper_delta, max(0.0, B_ub[k] - B_val[k]) / dk)
                    lower_delta = max(lower_delta, -max(0.0, B_val[k] - B_lb[k]) / dk)
                elif dk < -1e-12:
                    upper_delta = min(upper_delta, max(0.0, B_val[k] - B_lb[k]) / (-dk))
                    if B_ub[k] < THRESH:
                        lower_delta = max(lower_delta, -max(0.0, B_ub[k] - B_val[k]) / (-dk))
            rhs_low[i] = -INF if lower_delta <= -THRESH else rhs + lower_delta
            rhs_up[i] = INF if upper_delta >= THRESH else rhs + upper_delta

        for j in range(n_vars):
            c_j = self._obj_coeffs[j]
            if var_pos[j] == "fixed":
                obj_low[j] = obj_up[j] = c_j
                continue
            if var_pos[j] == "lower":
                rc = self._rcs[j] if abs(self._rcs[j]) > 1e-8 else 0.0
                obj_low[j] = c_j - rc; obj_up[j] = INF
                continue
            if var_pos[j] == "upper":
                rc = self._rcs[j] if abs(self._rcs[j]) > 1e-8 else 0.0
                obj_low[j] = -INF; obj_up[j] = c_j - rc
                continue
            p = basis_var_pos[j]; lower = -INF; upper = INF
            for k in range(n_vars):
                if var_pos[k] in ("basis", "fixed"): continue
                rc = self._rcs[k] if abs(self._rcs[k]) > 1e-8 else 0.0
                d = D_full[p, k]
                if abs(d) < 1e-12: continue
                if var_pos[k] == "lower":
                    if d > 0: upper = min(upper, rc / d)
                    else: lower = max(lower, rc / d)
                elif var_pos[k] == "upper":
                    if d > 0: lower = max(lower, rc / d)
                    else: upper = min(upper, rc / d)
            for i, row in enumerate(self._constr_rows):
                if row["sense"] == "E" or i in basis_slack_set: continue
                d = D_full[p, slack_col_idx[i]]
                if abs(d) < 1e-12: continue
                rc_s = (-y[i]) if row["sense"] == "L" else y[i]
                if abs(rc_s) < 1e-8: rc_s = 0.0
                if d > 0: upper = min(upper, rc_s / d)
                else: lower = max(lower, rc_s / d)
            obj_low[j] = c_j + lower if lower > -THRESH else -INF
            obj_up[j] = c_j + upper if upper < THRESH else INF

        self._obj_low, self._obj_up = obj_low, obj_up
        self._rhs_low, self._rhs_up = rhs_low, rhs_up
        self._lb_low, self._lb_up = lb_low, lb_up
        self._ub_low, self._ub_up = ub_low, ub_up

    def optimize(self):
        self.cpx.solve()
        n_vars = len(self._vars)
        n_constrs = len(self._constr_rows)
        INF = float(CPLEX_INF)
        if self.cpx.solution.is_primal_feasible():
            self.status = GRB.OPTIMAL
            self._vals = [float(x) for x in self.cpx.solution.get_values()]
            self._rcs = [float(x) for x in self.cpx.solution.get_reduced_costs()]
            self._duals = [float(x) for x in self.cpx.solution.get_dual_values()]
            self.ObjVal = float(self.cpx.solution.get_objective_value())
            try:
                self._compute_manual_sensitivities()
            except Exception as e:
                print(f"[警告] 灵敏度计算失败: {e}")
                self._obj_low = [-INF] * n_vars; self._obj_up = [INF] * n_vars
                self._rhs_low = [-INF] * n_constrs; self._rhs_up = [INF] * n_constrs
                self._lb_low = [-INF] * n_vars; self._lb_up = [INF] * n_vars
                self._ub_low = [-INF] * n_vars; self._ub_up = [INF] * n_vars
        else:
            self.status = GRB.INFEASIBLE
            self._vals = [0.0] * n_vars; self._rcs = [0.0] * n_vars; self._duals = [0.0] * n_constrs
            self.ObjVal = None
            self._obj_low = [-INF] * n_vars; self._obj_up = [INF] * n_vars
            self._rhs_low = [-INF] * n_constrs; self._rhs_up = [INF] * n_constrs
            self._lb_low = [-INF] * n_vars; self._lb_up = [INF] * n_vars
            self._ub_low = [-INF] * n_vars; self._ub_up = [INF] * n_vars

    def computeIIS(self):
        self._iis_constrs = set()
        self._iis_lb = {}
        self._iis_ub = {}
        try:
            self.cpx.parameters.preprocessing.presolve.set(0)
            self.cpx.parameters.conflict.algorithm.set(4)
            self.cpx.conflict.refine(self.cpx.conflict.all_constraints())
            sts = self.cpx.conflict.get()
            if sts:
                for i, st in enumerate(sts[:len(self._constrs)]):
                    if st == 1:
                        self._iis_constrs.add(i)
            try:
                vs = self.cpx.conflict.get_var_status()
                for j, item in enumerate(vs):
                    if isinstance(item, tuple) and len(item) >= 2:
                        if item[0] == 1: self._iis_lb[j] = True
                        if item[1] == 1: self._iis_ub[j] = True
            except Exception:
                pass
        except Exception:
            pass


def quicksum(iterable):
    expr = LinExpr()
    for item in iterable:
        expr = expr + item
    return expr


class GPCompat:
    Model = CplexModel
    quicksum = staticmethod(quicksum)


gp = GPCompat()


def clean_name(s):
    return re.sub(r'\s+', '', str(s))


PLANT_PATTERNS = [clean_name(n) for n in os.environ.get(
    "PLANT_PATTERNS",
    "大豆粕,花生粕,高筋面粉,玉米,大米,小麦粉,小麦麸,棉籽粕,菜籽粕"
).split(",") if n.strip()]


def is_plant_ingredient(name):
    nm = clean_name(name)
    if "玉米蛋白粉" in nm:
        return False
    return any(p in nm for p in PLANT_PATTERNS)


PLANT_CONSTRAINT_MODE = os.environ.get("PLANT_CONSTRAINT_MODE", "usage")
PLANT_LIMIT = float(os.environ.get("PLANT_LIMIT", "100"))
AUX_INGREDIENTS = [clean_name(n) for n in os.environ.get(
    "AUX_INGREDIENTS",
    "虾用预混料,石粉,盐,氯化胆碱,磷酸二氢钙,牛磺酸,蛋鸭预混料,磷酸氢钙"
).split(",") if n.strip()]
AUX_OVER_TOL = float(os.environ.get("AUX_OVER_TOL", "0.02"))
SPECIAL_NUTRIENTS = [clean_name("钙磷比")]
ROBUST_N_SCENARIOS = int(os.environ.get("ROBUST_N_SCENARIOS", "50"))
ROBUST_SEED = int(os.environ.get("ROBUST_SEED", "42"))
BATCH_SIZE_KG = float(os.environ.get("BATCH_SIZE_KG", "1000.0"))
ROUND_DECIMALS = int(os.environ.get("ROUND_DECIMALS", "2"))
ROUND_STEP = float(os.environ.get("ROUND_STEP", str(10 ** (-ROUND_DECIMALS))))
SOLVER_SAFETY_BUFFER = float(os.environ.get("SOLVER_SAFETY_BUFFER", "0.006"))
PRICE_INSENSITIVE_RATIO = float(os.environ.get("PRICE_INSENSITIVE_RATIO", "1.0"))
PRICE_SENSITIVE_RATIO = float(os.environ.get("PRICE_SENSITIVE_RATIO", "0.10"))
VERIFY_TOL = float(os.environ.get("VERIFY_TOL", "1e-3"))
STRICT_TOL = float(os.environ.get("STRICT_TOL", "1e-6"))
TIGHT_MARGIN = float(os.environ.get("TIGHT_MARGIN", "0.002"))
ROUND_LOSS_WARN = float(os.environ.get("ROUND_LOSS_WARN", "20.0"))

DCP_PATTERNS = [clean_name(n) for n in os.environ.get(
    "DCP_PATTERNS",
    "磷酸氢钙,磷酸二钙,磷酸二氢钙,磷酸一二钙"
).split(",") if n.strip()]

ADJUST_COLUMNS = [
    "营养素", "阻断方向", "当前原值", "建议原值", "建议修改字段",
    "当前悲观富余", "目标余量", "替代方案", "原料联动建议", "联动提醒",
]

FORCED_RC_THRESHOLD = 5.0
NUTRIENT_NEAR_UB_RATIO = 0.90


def _round_up_to_step(v, step):
    if v is None or step <= 0:
        return 0.0
    if v <= 0:
        return 0.0
    return math.ceil(v / step - 1e-12) * step


def _round_up_to_dec(v, dec=4):
    if v is None:
        return 0.0
    if v <= 0:
        return 0.0
    scale = 10 ** dec
    return math.ceil(v * scale - 1e-12) / scale


def config_snapshot():
    return {
        "ROUND_DECIMALS": ROUND_DECIMALS,
        "ROUND_STEP": ROUND_STEP,
        "SOLVER_SAFETY_BUFFER": SOLVER_SAFETY_BUFFER,
        "ROBUST_N_SCENARIOS": ROBUST_N_SCENARIOS,
        "ROBUST_SEED": ROBUST_SEED,
        "BATCH_SIZE_KG": BATCH_SIZE_KG,
        "PLANT_PATTERNS": PLANT_PATTERNS,
        "PLANT_CONSTRAINT_MODE": PLANT_CONSTRAINT_MODE,
        "PLANT_LIMIT": PLANT_LIMIT,
        "AUX_INGREDIENTS": AUX_INGREDIENTS,
        "DCP_PATTERNS": DCP_PATTERNS,
        "ADJUST_TARGET_MARGIN": ADJUST_TARGET_MARGIN,
        "VERIFY_TOL": VERIFY_TOL,
        "STRICT_TOL": STRICT_TOL,
        "TIGHT_MARGIN": TIGHT_MARGIN,
        "ROUND_LOSS_WARN": ROUND_LOSS_WARN,
        "FORCED_RC_THRESHOLD": FORCED_RC_THRESHOLD,
        "NUTRIENT_NEAR_UB_RATIO": NUTRIENT_NEAR_UB_RATIO,
    }


def fmt(val, decimals=4):
    if isinstance(val, (int, float, np.number)):
        if not np.isfinite(val):
            return "-"
        if abs(val) < 1e-6:
            return 0.0
        if val >= 1e15:
            return "∞"
        if val <= -1e15:
            return "-∞"
        return round(float(val), decimals)
    return val


def get_var_status(var):
    lb, ub, val = var.LB, var.UB, var.X
    if abs(lb - ub) < 1e-6: return "固定"
    if val <= lb + 1e-5: return "在下界"
    if val >= ub - 1e-5: return "在上界"
    return "基"


def state_of(actual, lb, ub, tol=1e-5):
    return "达标" if lb - tol <= actual <= ub + tol else "不达标"


def base_state_of(actual, lb, ub):
    if abs(actual - lb) < 1e-4: return "紧下界"
    if abs(actual - ub) < 1e-4: return "紧上界"
    return "松弛"


def _all_strict(df_verify):
    return (not df_verify.empty) and bool((df_verify["达标"] == "✅").all())


def _all_tol(df_verify):
    return (not df_verify.empty) and bool(df_verify["达标"].isin(["✅", "⚠️（容差内）"]).all())


def get_margin(df_nut, nut):
    if "安全边际" in df_nut.columns:
        row = df_nut[df_nut["营养素"] == nut]
        if not row.empty:
            v = row["安全边际"].values[0]
            if pd.notna(v):
                return float(v)
    return 0.0


def effective_lb(df_nut, nut):
    lb = float(df_nut.loc[df_nut["营养素"] == nut, "下限"].values[0])
    return lb + get_margin(df_nut, nut)


def solver_lb(df_nut, nut):
    lb = effective_lb(df_nut, nut)
    return lb * (1 + SOLVER_SAFETY_BUFFER) if lb > 1e-9 else lb


def solver_ub(df_nut, nut):
    ub = float(df_nut.loc[df_nut["营养素"] == nut, "上限"].values[0])
    return ub * (1 - SOLVER_SAFETY_BUFFER) if ub > 1e-9 else ub


def price_sensitivity_label(var, current_price):
    if abs(var.LB - var.UB) < 1e-6:
        return "固定"
    status = get_var_status(var)
    low = var.SAObjLow * 100 if var.SAObjLow > -1e15 else None
    up = var.SAObjUp * 100 if var.SAObjUp < 1e15 else None
    if status == "在上界":
        if up is not None and up <= current_price * (1 + PRICE_SENSITIVE_RATIO):
            return "卡上界-近临界"
        return "卡上界-想多用"
    if status == "在下界":
        if var.LB <= 1e-6:
            return "卡下界-不想用（下限0）"
        if low is not None and low >= current_price * (1 - PRICE_SENSITIVE_RATIO):
            return "卡下界-近临界"
        return "卡下界-被迫用"
    widths = [abs(current_price - x) for x in (low, up) if x is not None]
    if not widths:
        return "基-不敏感（双无界）"
    min_w = min(widths)
    if min_w <= current_price * PRICE_SENSITIVE_RATIO:
        return "基-敏感"
    if min_w >= current_price * PRICE_INSENSITIVE_RATIO:
        return "基-不敏感"
    return "基-中"


def format_price_range(var):
    low = var.SAObjLow * 100 if var.SAObjLow > -1e15 else None
    up = var.SAObjUp * 100 if var.SAObjUp < 1e15 else None
    return (f"{low:.0f}" if low is not None else "-∞",
            f"{up:.0f}" if up is not None else "∞")


def perturbation_bounds(nut):
    if nut in ("粗蛋白", "赖氨酸", "蛋氨酸", "蛋+胱氨酸"):
        return (-0.03, 0.01)
    if "代谢能" in nut:
        return (-0.01, 0.03)
    if nut in ("粗脂肪", "粗纤维"):
        return (-0.01, 0.03)
    if nut == "水分":
        return (-0.02, 0.02)
    return (-0.03, 0.03)


def pessimistic_factor(nut, side):
    lo, hi = perturbation_bounds(nut)
    return 1.0 + (lo if side == "low" else hi)


def pessimistic_feasibility_check(df_nut, regular_nutrients):
    bad = []
    for nut in regular_nutrients:
        if nut not in df_nut["营养素"].values:
            continue
        lb = effective_lb(df_nut, nut)
        ub = float(df_nut.loc[df_nut["营养素"] == nut, "上限"].values[0])
        f_lo = pessimistic_factor(nut, "low")
        f_hi = pessimistic_factor(nut, "high")
        if lb <= 1e-9:
            continue
        if lb / f_lo > ub / f_hi + 1e-6:
            bad.append((nut, lb, ub, f_lo, f_hi, lb / f_lo, ub / f_hi))
    return (len(bad) == 0), bad


def corner_diagnosis(x, verbose=True):
    rows = []
    for name, var in x.items():
        status = get_var_status(var)
        if status == "固定":
            continue
        rc = var.RC
        if status == "在上界" and rc < -1e-6:
            suggestion = f"上限每放宽 1 个百分点可省 {-rc:.4f} 元/吨"
        elif status == "在下界" and rc > 1e-6:
            if var.LB > 1e-6:
                suggestion = f"放宽下限每 1 个百分点可省 {rc:.4f} 元/吨（多为营养/工艺必需）"
            else:
                suggestion = "下限已为0，不可再降；当前不想用"
        elif status == "在上界":
            suggestion = "已到上限，无递减成本"
        elif status == "在下界":
            suggestion = "已到下限，无递减成本"
        else:
            suggestion = ""
        rows.append({
            "原料名称": name, "基状态": status,
            "配方比例(%)": round(var.X, 4),
            "递减成本": round(rc, 4), "建议": suggestion,
        })
    return pd.DataFrame(rows)


def robustness_test(df_ing, df_nut, recipe, verbose=True):
    np.random.seed(ROBUST_SEED)
    nutrient_cols = [c for c in df_ing.columns if c in df_nut["营养素"].values]
    regular_nutrients = [j for j in df_nut["营养素"].tolist() if j not in SPECIAL_NUTRIENTS]
    all_results = {nut: [] for nut in regular_nutrients}
    if "钙磷比" in df_nut["营养素"].values:
        all_results["钙磷比"] = []
    names = df_ing["原料名称"].tolist()
    recipe_vals = np.array([recipe.get(n, 0) for n in names])
    for _ in range(ROBUST_N_SCENARIOS):
        pert_vals = {}
        for col in nutrient_cols:
            lo, hi = perturbation_bounds(col)
            factors = np.random.uniform(1 + lo, 1 + hi, len(df_ing))
            pert_vals[col] = df_ing[col].values * factors
        for nut in regular_nutrients:
            if nut not in nutrient_cols: continue
            actual = float(np.sum(recipe_vals * pert_vals[nut] / 100.0))
            lb = effective_lb(df_nut, nut)
            ub = float(df_nut.loc[df_nut["营养素"] == nut, "上限"].values[0])
            all_results[nut].append(lb - 1e-5 <= actual <= ub + 1e-5)
        if "钙磷比" in all_results and "钙" in pert_vals and "总磷" in pert_vals:
            ca = float(np.sum(recipe_vals * pert_vals["钙"] / 100.0))
            tp = float(np.sum(recipe_vals * pert_vals["总磷"] / 100.0))
            ratio = ca / tp if tp > 1e-9 else 0
            row = df_nut[df_nut["营养素"] == "钙磷比"]
            lb = float(row["下限"].values[0]); ub = float(row["上限"].values[0])
            all_results["钙磷比"].append(lb - 1e-5 <= ratio <= ub + 1e-5)
    rows = []
    for nut, results in all_results.items():
        if not results: continue
        rate = sum(results) / len(results)
        rows.append({
            "营养素": nut,
            "达标场景数": sum(results),
            "总场景数": len(results),
            "达标率": round(rate, 4),
            "评价": "✅ 鲁棒" if rate >= 0.95 else ("⚠️ 边缘" if rate >= 0.80 else "❌ 脆弱"),
        })
    return pd.DataFrame(rows).sort_values("达标率")


def shadow_price_top5(df_dual, verbose=True):
    df = df_dual.copy()
    df["绝对值"] = df["影子价格"].apply(lambda v: abs(v) if isinstance(v, (int, float)) else 0)
    top = df.sort_values("绝对值", ascending=False).head(5)
    return top[["营养素名称", "影子价格", "求解下限(缩放后)", "求解上限(缩放后)"]].reset_index(drop=True)


def verify_recipe(recipe, df_ing, df_nut, pessimistic_mode=False,
                  plant_limit=None, plant_mode="usage", plant_ingredients=None):
    rows = []
    for _, r in df_nut.iterrows():
        nut = r["营养素"]
        lb_raw = float(r["下限"])
        ub_raw = float(r["上限"])
        lb_eff = effective_lb(df_nut, nut)
        lb_check = solver_lb(df_nut, nut) if pessimistic_mode else lb_eff
        ub_check = solver_ub(df_nut, nut) if pessimistic_mode else ub_raw
        if nut == "钙磷比":
            ca = sum(recipe.get(n, 0) * float(df_ing.loc[df_ing["原料名称"] == n, "钙"].values[0]) / 100 for n in recipe)
            tp = sum(recipe.get(n, 0) * float(df_ing.loc[df_ing["原料名称"] == n, "总磷"].values[0]) / 100 for n in recipe)
            actual = ca / tp if tp > 1e-9 else 0
            actual_lo = actual_hi = actual
        else:
            if nut not in df_ing.columns:
                continue
            actual = sum(recipe.get(n, 0) * float(df_ing.loc[df_ing["原料名称"] == n, nut].values[0]) / 100 for n in recipe)
            f_lo = pessimistic_factor(nut, "low") if pessimistic_mode else 1.0
            f_hi = pessimistic_factor(nut, "high") if pessimistic_mode else 1.0
            actual_lo = actual * f_lo
            actual_hi = actual * f_hi
        strict_ok = (actual_lo >= lb_check - STRICT_TOL and actual_hi <= ub_check + STRICT_TOL)
        tol_check = max(VERIFY_TOL, abs(lb_check) * 1e-4, abs(ub_check) * 1e-4)
        tol_ok = (actual_lo >= lb_check - tol_check and actual_hi <= ub_check + tol_check)
        flag = "✅" if strict_ok else ("⚠️（容差内）" if tol_ok else "❌")
        if pessimistic_mode:
            m_low = actual_lo - lb_check; m_high = ub_check - actual_hi
        else:
            m_low = actual - lb_eff; m_high = ub_raw - actual
        min_margin = min(m_low, m_high)
        tight_flag = "是" if (strict_ok and round(min_margin, 4) <= TIGHT_MARGIN) else "否"
        rows.append({
            "营养素": nut,
            "原始下限": lb_raw,
            "安全边际": round(lb_eff - lb_raw, 4),
            "有效下限": round(lb_eff, 4),
            "悲观下限要求": round(lb_check, 6) if pessimistic_mode else "-",
            "悲观上限要求": round(ub_check, 6) if pessimistic_mode else "-",
            "圆整后实际值": round(actual, 4),
            "悲观下限实际": round(actual_lo, 4) if pessimistic_mode else "-",
            "悲观上限实际": round(actual_hi, 4) if pessimistic_mode else "-",
            "上限": ub_raw,
            "向下富余(实际-有效下限)": round(actual - lb_eff, 4),
            "向上富余(上限-实际)": round(ub_raw - actual, 4),
            "悲观向下富余": round(actual_lo - lb_check, 4) if pessimistic_mode else "-",
            "悲观向上富余": round(ub_check - actual_hi, 4) if pessimistic_mode else "-",
            "达标": flag,
            "贴边": tight_flag,
            "备注": "",
        })
    if plant_limit is not None and plant_ingredients:
        if plant_mode == "usage":
            plant_val = sum(recipe.get(n, 0) for n in plant_ingredients)
        else:
            plant_protein = sum(recipe.get(n, 0) * float(df_ing.loc[df_ing["原料名称"] == n, "粗蛋白"].values[0]) / 100 for n in plant_ingredients)
            total_protein = sum(recipe.get(n, 0) * float(df_ing.loc[df_ing["原料名称"] == n, "粗蛋白"].values[0]) / 100 for n in recipe)
            plant_val = plant_protein / total_protein * 100 if total_protein > 1e-9 else 0
        strict_ok = (0.0 - STRICT_TOL <= plant_val <= float(plant_limit) + STRICT_TOL)
        tol_ok = (0.0 - VERIFY_TOL <= plant_val <= float(plant_limit) + VERIFY_TOL)
        flag = "✅" if strict_ok else ("⚠️（容差内）" if tol_ok else "❌")
        tight_flag = "是" if (strict_ok and min(plant_val, float(plant_limit) - plant_val) <= TIGHT_MARGIN + 1e-12) else "否"
        label = "植物蛋白占比(%)" if plant_mode == "protein_ratio" else "植物性原料用量(%)"
        plant_note = ("当前植物性原料口径：" + "+".join(plant_ingredients)) if plant_mode == "usage" else ""
        rows.append({
            "营养素": label, "原始下限": 0.0, "安全边际": 0.0, "有效下限": 0.0,
            "悲观下限要求": 0.0, "悲观上限要求": round(float(plant_limit), 6),
            "圆整后实际值": round(plant_val, 4),
            "悲观下限实际": round(plant_val, 4), "悲观上限实际": round(plant_val, 4),
            "上限": float(plant_limit),
            "向下富余(实际-有效下限)": round(plant_val, 4),
            "向上富余(上限-实际)": round(float(plant_limit) - plant_val, 4),
            "悲观向下富余": round(plant_val, 4),
            "悲观向上富余": round(float(plant_limit) - plant_val, 4),
            "达标": flag, "贴边": tight_flag, "备注": plant_note,
        })
    return pd.DataFrame(rows)


def _verify_violation(df_verify):
    v = 0.0
    for _, r in df_verify.iterrows():
        if r.get("达标") == "✅":
            continue
        for col in ("悲观向下富余", "悲观向上富余"):
            val = r.get(col, "-")
            if isinstance(val, (int, float)):
                v += max(0.0, -float(val))
        for col in ("向下富余(实际-有效下限)", "向上富余(上限-实际)"):
            val = r.get(col, "-")
            if isinstance(val, (int, float)):
                v += max(0.0, -float(val))
    return v


def _verify_score(df_verify, recipe, price_map):
    strict = _all_strict(df_verify)
    non_strict_cnt = 0 if strict else int((df_verify["达标"] != "✅").sum())
    viol = _verify_violation(df_verify)
    cost = sum(recipe.get(n, 0.0) * price_map.get(n, 0.0) / 100.0 for n in recipe)
    return (non_strict_cnt, round(viol, 9), round(cost, 6))


def quantize_recipe_safe(recipe, df_ing, df_nut, decimals=ROUND_DECIMALS,
                         pessimistic_mode=False, max_iter=300,
                         plant_limit=None, plant_mode="usage", plant_ingredients=None):
    scale = 10 ** decimals
    names = list(recipe.keys())
    price_map = {r["原料名称"]: float(r["价格"]) for _, r in df_ing.iterrows()}
    lb_map = {n: float(df_ing.loc[df_ing["原料名称"] == n, "用量下限%"].values[0]) for n in names}
    ub_map = {n: float(df_ing.loc[df_ing["原料名称"] == n, "用量上限%"].values[0]) for n in names}
    ids = {n: int(round(recipe.get(n, 0.0) * scale)) for n in names}
    diff = 100 * scale - sum(ids.values())
    if diff != 0:
        if diff > 0:
            order = sorted(names, key=lambda n: (ids[n] <= 0, price_map.get(n, 0.0), -ids[n]))
        else:
            order = sorted(names, key=lambda n: (ids[n] <= 0, -price_map.get(n, 0.0), -ids[n]))
        for n in order:
            if diff == 0: break
            lb = int(round(lb_map[n] * scale))
            ub = int(round(ub_map[n] * scale))
            if diff > 0:
                room = ub - ids[n]
                if room <= 0: continue
                step = min(diff, room); ids[n] += step; diff -= step
            else:
                room = ids[n] - lb
                if room <= 0: continue
                step = min(-diff, room); ids[n] -= step; diff += step

    q = {n: ids[n] / scale for n in names}
    verify = verify_recipe(q, df_ing, df_nut, pessimistic_mode, plant_limit, plant_mode, plant_ingredients)
    if _all_strict(verify):
        return q, verify

    best_q = q
    best_vdf = verify
    best_score = _verify_score(verify, best_q, price_map)
    step = 1.0 / scale

    for _ in range(max_iter):
        best_cand = None
        best_cand_vdf = None
        best_cand_score = best_score
        improved = False
        for i in names:
            if best_q[i] + step > ub_map[i] + 1e-9:
                continue
            for j in names:
                if i == j:
                    continue
                if best_q[j] - step < lb_map[j] - 1e-9:
                    continue
                cand = dict(best_q)
                cand[i] = round(cand[i] + step, decimals)
                cand[j] = round(cand[j] - step, decimals)
                vdf = verify_recipe(cand, df_ing, df_nut, pessimistic_mode, plant_limit, plant_mode, plant_ingredients)
                sc = _verify_score(vdf, cand, price_map)
                if sc < best_cand_score:
                    best_cand, best_cand_vdf, best_cand_score = cand, vdf, sc
                    improved = True
        if best_cand is not None and improved:
            best_q, best_vdf, best_score = best_cand, best_cand_vdf, best_cand_score
            if best_score[0] == 0:
                return best_q, best_vdf
        else:
            break
    return best_q, best_vdf


def round_recipe_with_repair(recipe, df_ing, df_nut, decimals=ROUND_DECIMALS,
                             pessimistic_mode=False, plant_limit=None,
                             plant_mode="usage", plant_ingredients=None):
    rounded, verify = quantize_recipe_safe(
        recipe, df_ing, df_nut, decimals, pessimistic_mode,
        plant_limit=plant_limit, plant_mode=plant_mode, plant_ingredients=plant_ingredients
    )
    if _all_strict(verify):
        return rounded, verify

    m = gp.Model("RoundRepair")
    m.setParam('OutputFlag', 0); m.setParam('Method', 1); m.setParam('Presolve', 0)
    delta = {}
    for _, r in df_ing.iterrows():
        name = r["原料名称"]
        base = rounded.get(name, 0.0)
        lb_raw = float(r["用量下限%"]); ub_raw = float(r["用量上限%"])
        lb = max(lb_raw - base, -0.5); ub = min(ub_raw - base, 0.5)
        if lb > ub:
            if base >= ub_raw - 1e-6: lb, ub = -0.5, 0.0
            elif base <= lb_raw + 1e-6: lb, ub = 0.0, 0.5
            else: lb, ub = -0.1, 0.1
        delta[name] = m.addVar(lb=lb, ub=ub, name=f"d_{name}")
    m.addConstr(gp.quicksum(delta.values()) == 0, name="SumFix")

    slack_vars = []
    for _, r in df_nut.iterrows():
        nut = r["营养素"]
        if nut == "钙磷比" or nut not in df_ing.columns:
            continue
        s_lo = m.addVar(lb=0, name=f"s_lo_{nut}")
        s_hi = m.addVar(lb=0, name=f"s_hi_{nut}")
        slack_vars.extend([s_lo, s_hi])
        if pessimistic_mode:
            f_lo = pessimistic_factor(nut, "low"); f_hi = pessimistic_factor(nut, "high")
            lb_req = solver_lb(df_nut, nut); ub_req = solver_ub(df_nut, nut)
            expr_lo = gp.quicksum((rounded.get(row["原料名称"], 0) + delta[row["原料名称"]]) * (float(row[nut]) * f_lo / 100) for _, row in df_ing.iterrows())
            expr_hi = gp.quicksum((rounded.get(row["原料名称"], 0) + delta[row["原料名称"]]) * (float(row[nut]) * f_hi / 100) for _, row in df_ing.iterrows())
            m.addConstr(expr_lo + s_lo >= lb_req, name=f"{nut}_min")
            m.addConstr(expr_hi - s_hi <= ub_req, name=f"{nut}_max")
        else:
            lb_eff = effective_lb(df_nut, nut); ub = float(r["上限"])
            expr = gp.quicksum((rounded.get(row["原料名称"], 0) + delta[row["原料名称"]]) * (float(row[nut]) / 100) for _, row in df_ing.iterrows())
            m.addConstr(expr + s_lo >= lb_eff, name=f"{nut}_min")
            m.addConstr(expr - s_hi <= ub, name=f"{nut}_max")

    if (df_nut["营养素"] == "钙磷比").any():
        cp = df_nut[df_nut["营养素"] == "钙磷比"].iloc[0]
        ca_lin = gp.quicksum((rounded.get(row["原料名称"], 0) + delta[row["原料名称"]]) * (float(row["钙"]) / 100) for _, row in df_ing.iterrows())
        tp_lin = gp.quicksum((rounded.get(row["原料名称"], 0) + delta[row["原料名称"]]) * (float(row["总磷"]) / 100) for _, row in df_ing.iterrows())
        m.addConstr(ca_lin >= float(cp["下限"]) * tp_lin, name="CaP_min")
        m.addConstr(ca_lin <= float(cp["上限"]) * tp_lin, name="CaP_max")

    if plant_limit is not None and plant_ingredients:
        if plant_mode == "usage":
            m.addConstr(gp.quicksum(rounded.get(n, 0) + delta[n] for n in plant_ingredients) <= float(plant_limit), name="植物性原料用量_max")
        else:
            plant_protein_expr = gp.quicksum((rounded.get(n, 0) + delta[n]) * (float(df_ing.loc[df_ing["原料名称"] == n, "粗蛋白"].values[0]) / 100.0) for n in plant_ingredients)
            total_protein_expr = gp.quicksum((rounded.get(n, 0) + delta[n]) * (float(df_ing.loc[df_ing["原料名称"] == n, "粗蛋白"].values[0]) / 100.0) for n in df_ing["原料名称"])
            m.addConstr(plant_protein_expr * 100.0 <= float(plant_limit) * total_protein_expr, name="植物蛋白占比_max")

    m.setObjective(
        gp.quicksum(delta[r["原料名称"]] * (float(r["价格"]) / 100) for _, r in df_ing.iterrows())
        + 100000 * gp.quicksum(slack_vars),
        GRB.MINIMIZE,
    )
    m.optimize()
    if m.status != GRB.OPTIMAL:
        return rounded, verify
    repaired_raw = {n: max(rounded.get(n, 0.0) + delta[n].X, 0.0) for n in delta}
    return quantize_recipe_safe(
        repaired_raw, df_ing, df_nut, decimals, pessimistic_mode,
        plant_limit=plant_limit, plant_mode=plant_mode, plant_ingredients=plant_ingredients
    )


def build_batch_table(recipe, df_ing, batch_kg=BATCH_SIZE_KG):
    rows = []
    total_kg = 0.0; subtotal = 0.0
    for _, r in df_ing.iterrows():
        name = r["原料名称"]; pct = recipe.get(name, 0.0)
        if pct <= 1e-6: continue
        kg = round(pct * batch_kg / 100.0, 2)
        money = round(kg / 1000 * float(r["价格"]), 2)
        total_kg += kg; subtotal += money
        rows.append({
            "原料名称": name, "配方比例(%)": round(pct, ROUND_DECIMALS),
            f"称料量(kg/{int(batch_kg)}kg)": kg, "单价(元/吨)": float(r["价格"]), "小计(元)": money,
        })
    rows.append({
        "原料名称": "—合计—", "配方比例(%)": round(sum(recipe.values()), ROUND_DECIMALS),
        f"称料量(kg/{int(batch_kg)}kg)": round(total_kg, 2), "单价(元/吨)": "", "小计(元)": round(subtotal, 2),
    })
    return pd.DataFrame(rows)


def _to_float_safe(v):
    if isinstance(v, (int, float, np.number)):
        return float(v)
    if v is None or v == "-":
        return None
    try:
        return float(str(v).strip())
    except Exception:
        return None


def _dcp_linkage_info(df_ing, rounded_recipe, margin):
    info = {
        "name": None, "cur": 0.0, "ub": 0.0, "tp": 0.0, "ap": 0.0,
        "step_pct": 0.0, "tp_delta": 0.0, "can_inc": False,
    }
    if df_ing is None or df_ing.empty:
        return info
    mask = df_ing["原料名称"].astype(str).apply(lambda x: any(p in clean_name(x) for p in DCP_PATTERNS))
    rows = df_ing[mask]
    if rows.empty:
        return info
    row = rows.iloc[0]
    name = row["原料名称"]
    info["name"] = name
    info["cur"] = float(rounded_recipe.get(name, 0.0))
    info["ub"] = float(row["用量上限%"]) if "用量上限%" in df_ing.columns else 100.0
    info["tp"] = float(row["总磷"]) if "总磷" in df_ing.columns and pd.notna(row["总磷"]) else 0.0
    info["ap"] = float(row["可利用磷"]) if "可利用磷" in df_ing.columns and pd.notna(row["可利用磷"]) else 0.0
    if info["ap"] > 0:
        need_pct = margin / (info["ap"] / 100.0)
        info["step_pct"] = _round_up_to_step(need_pct, ROUND_STEP)
        info["tp_delta"] = info["step_pct"] * info["tp"] / 100.0
        info["can_inc"] = info["cur"] + info["step_pct"] <= info["ub"] + 1e-6
    return info


def compute_adjust_suggestions(df_ing, df_nut, df_verify, rounded_recipe,
                               pessimistic_mode=True, margin=ADJUST_TARGET_MARGIN):
    if df_verify is None or len(df_verify) == 0 or _all_strict(df_verify):
        return pd.DataFrame(columns=ADJUST_COLUMNS)

    rows = []
    dcp_info = _dcp_linkage_info(df_ing, rounded_recipe, margin)
    tp_row_verify = df_verify[df_verify["营养素"] == "总磷"]
    tp_act_hi_cur = _to_float_safe(tp_row_verify["悲观上限实际"].values[0]) if not tp_row_verify.empty else None
    tp_f_hi = pessimistic_factor("总磷", "high")
    tp_ub_linked = None
    if tp_act_hi_cur is not None and dcp_info["can_inc"] and dcp_info["tp_delta"] > 0:
        act_hi_linked = tp_act_hi_cur + dcp_info["tp_delta"] * tp_f_hi
        tp_ub_linked = _round_up_to_dec((act_hi_linked + margin) / (1.0 - SOLVER_SAFETY_BUFFER), 4)

    for _, vr in df_verify.iterrows():
        if vr.get("达标") == "✅":
            continue
        nut = vr["营养素"]
        if nut.startswith("植物性") or nut.startswith("植物蛋白"):
            raw_limit = float(vr.get("上限", 100))
            rows.append({
                "营养素": nut, "阻断方向": "上限侧", "当前原值": raw_limit,
                "建议原值": "调高植物性原料上限或降低植物性原料用量",
                "建议修改字段": "植物性原料上限/配方", "当前悲观富余": 0.0,
                "目标余量": margin, "替代方案": "微调植物性原料用量或提高植物性原料上限",
                "原料联动建议": "—", "联动提醒": "修改后需重解并复验全部营养指标"
            })
            continue

        nrow = df_nut[df_nut["营养素"] == nut]
        if nrow.empty:
            continue
        raw_lb = float(nrow["下限"].values[0])
        raw_ub = float(nrow["上限"].values[0])
        safety = float(nrow["安全边际"].values[0]) if ("安全边际" in nrow.columns and pd.notna(nrow["安全边际"].values[0])) else 0.0

        if pessimistic_mode:
            low_sur = _to_float_safe(vr.get("悲观向下富余", "-"))
            high_sur = _to_float_safe(vr.get("悲观向上富余", "-"))
            act_lo = _to_float_safe(vr.get("悲观下限实际", "-"))
            act_hi = _to_float_safe(vr.get("悲观上限实际", "-"))
            lb_req = _to_float_safe(vr.get("悲观下限要求", "-"))
            ub_req = _to_float_safe(vr.get("悲观上限要求", "-"))
        else:
            low_sur = _to_float_safe(vr.get("向下富余(实际-有效下限)", "-"))
            high_sur = _to_float_safe(vr.get("向上富余(上限-实际)", "-"))
            act_lo = _to_float_safe(vr.get("圆整后实际值", "-"))
            act_hi = act_lo
            lb_req = _to_float_safe(vr.get("有效下限", "-"))
            ub_req = _to_float_safe(vr.get("上限", "-"))

        cur_nom = _to_float_safe(vr.get("圆整后实际值", "-"))
        f_lo = pessimistic_factor(nut, "low") if pessimistic_mode else 1.0
        f_hi = pessimistic_factor(nut, "high") if pessimistic_mode else 1.0

        def ingredient_hint(direction, needed_delta_nom):
            if needed_delta_nom is None or abs(needed_delta_nom) < 1e-9:
                return "", "", 0.0
            if nut not in df_ing.columns:
                return "", "", 0.0
            cands = []
            for _, ir in df_ing.iterrows():
                name = ir["原料名称"]
                val = float(ir[nut]) if pd.notna(ir[nut]) else 0.0
                if val <= 1e-9:
                    continue
                cur_pct = rounded_recipe.get(name, 0.0)
                lb_i = float(ir["用量下限%"])
                ub_i = float(ir["用量上限%"])
                if direction == "increase":
                    room = ub_i - cur_pct
                    if room > 1e-6:
                        need_pct = needed_delta_nom / (val / 100.0)
                        if need_pct > 0:
                            cands.append((need_pct, name, val, cur_pct, ub_i, "increase"))
                else:
                    room = cur_pct - lb_i
                    if room > 1e-6:
                        need_pct = abs(needed_delta_nom) / (val / 100.0)
                        if need_pct > 0:
                            cands.append((need_pct, name, val, cur_pct, lb_i, "decrease"))
            if not cands:
                return "", "", 0.0
            cands.sort(key=lambda x: (-x[2], x[0]))
            for need_pct, name, val, cur_pct, bound, d in cands:
                actual_pct = _round_up_to_step(need_pct, ROUND_STEP)
                if d == "increase":
                    room = bound - cur_pct
                    if actual_pct <= room + 1e-9:
                        new_pct = cur_pct + actual_pct
                        hint = (f"可增加{name} {actual_pct:.4f} 个百分点"
                                f"（当前{cur_pct:.2f}%→{new_pct:.2f}%，上限{bound:.2f}%；"
                                f"称量步长{ROUND_STEP:.2f}%）")
                        warn = (f"按{ROUND_STEP:.2f}%称量步长，实际至少调整{actual_pct:.2f}个百分点"
                                if need_pct < actual_pct - 1e-9 else "")
                        return hint, warn, actual_pct
                else:
                    room = cur_pct - bound
                    if actual_pct <= room + 1e-9:
                        new_pct = cur_pct - actual_pct
                        hint = (f"可减少{name} {actual_pct:.4f} 个百分点"
                                f"（当前{cur_pct:.2f}%→{new_pct:.2f}%，下限{bound:.2f}%；"
                                f"称量步长{ROUND_STEP:.2f}%）")
                        warn = (f"按{ROUND_STEP:.2f}%称量步长，实际至少调整{actual_pct:.2f}个百分点"
                                if need_pct < actual_pct - 1e-9 else "")
                        return hint, warn, actual_pct
            need_pct, name, val, cur_pct, bound, d = cands[0]
            if d == "increase":
                hint = (f"{name}可增约 {max(0.0, bound-cur_pct):.4f} 个百分点"
                        f"（当前{cur_pct:.2f}%→{bound:.2f}%），不足部分需配合其他原料或营养上限")
            else:
                hint = (f"{name}可减约 {max(0.0, cur_pct-bound):.4f} 个百分点"
                        f"（当前{cur_pct:.2f}%→{bound:.2f}%），不足部分需配合其他原料或营养下限")
            return hint, "", 0.0

        if low_sur is not None and low_sur <= 1e-6 and act_lo is not None:
            new_lb_check = act_lo - margin
            new_eff_lb = new_lb_check / (1.0 + SOLVER_SAFETY_BUFFER) if new_lb_check > 0 else new_lb_check
            new_raw_lb = max(0.0, new_eff_lb - safety)
            new_raw_lb = _round_up_to_dec(new_raw_lb, 4)
            need_nom_lo = (lb_req + margin) / f_lo if lb_req is not None else None
            delta_nom = (need_nom_lo - cur_nom) if (need_nom_lo is not None and cur_nom is not None) else None
            hint, warn, actual_pct = ingredient_hint("increase", delta_nom)
            alt = f"或微调配方提高{nut}圆整实际值" + (f"约 {delta_nom:.4f}（当前{cur_nom:.4f}→目标≥{need_nom_lo:.4f}）" if delta_nom is not None else "")
            link_parts = []
            if nut == "可利用磷":
                link_parts.append("石粉不含磷，不能提高可利用磷")
                if dcp_info["name"] and dcp_info["can_inc"] and dcp_info["tp_delta"] > 0:
                    link_parts.append(
                        f"如按建议增加{dcp_info['name']} {dcp_info['step_pct']:.2f} 个百分点"
                        f"（可使可利用磷满足目标余量），则总磷将增加约 {dcp_info['tp_delta']:.4f} 个百分点"
                    )
                    if tp_ub_linked is not None:
                        link_parts.append(f"须同步把总磷上限抬至≥{tp_ub_linked:.4f}，否则改降高磷原料或换其他磷源")
                    else:
                        link_parts.append("须同步核对总磷上限，否则改降高磷原料或换其他磷源")
                else:
                    link_parts.append(f"若{dcp_info['name']}无法再加，需改用其他磷源或降低高磷原料")
            elif nut == "赖氨酸":
                link_parts.append("可直接微增赖氨酸(Lys)，对总磷/钙影响较小")
            else:
                link_parts.append("修改后需重解并复验全部营养指标")
            rows.append({
                "营养素": nut, "阻断方向": "下限侧", "当前原值": raw_lb,
                "建议原值": round(new_raw_lb, 4), "建议修改字段": "下限",
                "当前悲观富余": round(low_sur, 6), "目标余量": margin,
                "替代方案": alt, "原料联动建议": hint if hint else "—",
                "联动提醒": (warn + "；" if warn else "") + "；".join(link_parts),
            })

        if high_sur is not None and high_sur <= 1e-6 and act_hi is not None:
            new_ub_check = act_hi + margin
            new_eff_ub = new_ub_check / (1.0 - SOLVER_SAFETY_BUFFER) if new_ub_check > 0 else new_ub_check
            new_raw_ub = max(0.0, new_eff_ub)
            new_raw_ub = _round_up_to_dec(new_raw_ub, 4)
            need_nom_hi = (ub_req - margin) / f_hi if ub_req is not None else None
            delta_nom = (cur_nom - need_nom_hi) if (need_nom_hi is not None and cur_nom is not None) else None
            hint, warn, actual_pct = ingredient_hint("decrease", delta_nom)
            alt = f"或微调配方降低{nut}圆整实际值" + (f"约 {delta_nom:.4f}（当前{cur_nom:.4f}→目标≤{need_nom_hi:.4f}）" if delta_nom is not None else "")
            link_parts = []
            if nut == "总磷":
                link_parts.append("总磷已贴上限：不可单独上调磷酸氢钙")
                if dcp_info["name"] and dcp_info["can_inc"] and dcp_info["tp_delta"] > 0 and tp_ub_linked is not None:
                    link_parts.append(
                        f"如同时把{dcp_info['name']} +{dcp_info['step_pct']:.2f} 个百分点，"
                        f"总磷上限至少需 ≥ {tp_ub_linked:.4f}（因为总磷约增加 {dcp_info['tp_delta']:.4f} 个百分点，"
                        f"且需覆盖悲观hi与目标余量），否则应降高磷原料或降{dcp_info['name']}"
                    )
                elif dcp_info["name"]:
                    link_parts.append("如磷酸氢钙需上调，必须同步抬高总磷上限或降低高磷原料")
                else:
                    link_parts.append("或降低高磷原料")
                link_parts.append("石粉不含磷，禁止用石粉提高可利用磷")
            else:
                link_parts.append("修改后需重解并复验全部营养指标")
            rows.append({
                "营养素": nut, "阻断方向": "上限侧", "当前原值": raw_ub,
                "建议原值": round(new_raw_ub, 4), "建议修改字段": "上限",
                "当前悲观富余": round(high_sur, 6), "目标余量": margin,
                "替代方案": alt, "原料联动建议": hint if hint else "—",
                "联动提醒": (warn + "；" if warn else "") + "；".join(link_parts),
            })
    return pd.DataFrame(rows, columns=ADJUST_COLUMNS) if rows else pd.DataFrame(columns=ADJUST_COLUMNS)


def _collect_forced_bound_ingredients(df_recipe, df_ing, df_var_bound=None):
    """收集被强制在下界（下限>0 且 RC>阈值）的原料，并注入灵敏度允许范围，避免 AI 用 RC×完整下限线性外推。"""
    out = []
    if df_recipe is None or df_recipe.empty:
        return out
    for _, row in df_recipe.iterrows():
        if row.get("基状态") != "在下界":
            continue
        rc = row.get("递减成本")
        if not isinstance(rc, (int, float)):
            continue
        if rc <= FORCED_RC_THRESHOLD:
            continue
        name = row["原料名称"]
        hit = df_ing[df_ing["原料名称"] == name]
        if hit.empty:
            continue
        lb_i = float(hit["用量下限%"].values[0])
        if lb_i <= 1e-9:
            continue
        ub_i = float(hit["用量上限%"].values[0])
        pct_now = row.get("配方比例(%)")
        pct_now_f = float(pct_now) if isinstance(pct_now, (int, float)) else 0.0

        lb_dec_allow = "-"
        lb_inc_allow = "-"
        ub_dec_allow = "-"
        ub_inc_allow = "-"
        if df_var_bound is not None and not df_var_bound.empty:
            vb = df_var_bound[df_var_bound["原料名称"] == name]
            if not vb.empty:
                vrow = vb.iloc[0]
                lb_dec_allow = vrow.get("下限允许减少", "-")
                lb_inc_allow = vrow.get("下限允许增加", "-")
                ub_dec_allow = vrow.get("上限允许减少", "-")
                ub_inc_allow = vrow.get("上限允许增加", "-")

        allow_saving = None
        if isinstance(lb_dec_allow, (int, float)) and lb_dec_allow > 1e-9:
            allow_saving = rc * float(lb_dec_allow)

        desc = (
            f"该原料被强制在下限 {lb_i:.4f}%（上限 {ub_i:.2f}%），每多强制 1 个百分点成本增加约 {rc:.2f} 元/吨；"
            f"保持当前基不变的灵敏度范围：下限允许减少={lb_dec_allow}、下限允许增加={lb_inc_allow}、"
            f"上限允许减少={ub_dec_allow}、上限允许增加={ub_inc_allow}；"
            f"禁止用 RC×完整下限值线性外推降本，只能按“下限允许减少×RC”估算当前基不变时的理论降本"
            + (f"（本原料该值为约 {allow_saving:.2f} 元/吨）" if allow_saving is not None else "")
            + "；如要大幅下调必须先放宽下限并重解复验"
        )
        out.append({
            "原料名称": name,
            "下限%": lb_i,
            "上限%": ub_i,
            "当前配方%": pct_now_f,
            "递减成本": float(rc),
            "下限允许减少": lb_dec_allow,
            "下限允许增加": lb_inc_allow,
            "上限允许减少": ub_dec_allow,
            "上限允许增加": ub_inc_allow,
            "当前基不变理论降本": round(allow_saving, 2) if allow_saving is not None else "-",
            "说明": desc,
        })
    return out


def _collect_nutrient_near_ub(df_verify):
    """收集实际值/上限≥比例阈值的营养素（含贴边项），提示副作用风险。"""
    out = []
    if df_verify is None or df_verify.empty:
        return out
    for _, row in df_verify.iterrows():
        ub = row.get("上限")
        act = row.get("圆整后实际值")
        if not (isinstance(ub, (int, float)) and isinstance(act, (int, float)) and ub > 1e-9):
            continue
        ratio = act / ub
        if ratio >= NUTRIENT_NEAR_UB_RATIO:
            out.append({
                "营养素": row["营养素"],
                "圆整后实际值": round(float(act), 4),
                "上限": round(float(ub), 4),
                "实际/上限": round(float(ratio), 4),
                "悲观向上富余": row.get("悲观向上富余", "-"),
                "贴边": row.get("贴边", "否"),
                "达标": row.get("达标", "-"),
            })
    return out


def generate_recommendations(df_dual, df_var_bound, df_robust, df_nut,
                             pessimistic_mode, can_produce, tight_items=None,
                             round_loss=None, adjust_suggestions=None,
                             forced_bound_ingredients=None, nutrient_near_ub=None):
    tight_items = tight_items or []
    forced_bound_ingredients = forced_bound_ingredients or []
    nutrient_near_ub = nutrient_near_ub or []

    loss_rec = None
    if round_loss is not None and round_loss > ROUND_LOSS_WARN:
        loss_rec = {
            "类别": "⚠️ 圆整损失提示", "对象": "圆整方案",
            "当前": f"圆整损失={round_loss:.2f} 元/吨",
            "建议": f"圆整损失较大（>{ROUND_LOSS_WARN:.0f} 元/吨），建议复核圆整修复/称量精度或接受成本增加",
        }

    forced_rec = None
    if forced_bound_ingredients:
        objs = "、".join(f"{f['原料名称']}(下限{f['下限%']:.2f}%,RC={f['递减成本']:.2f},下限允许减少={f.get('下限允许减少','-')})" for f in forced_bound_ingredients)
        forced_rec = {
            "类别": "⚠️ 强制原料副作用",
            "对象": objs,
            "当前": "以下原料被强制在下界（下限>0 且 RC>阈值），会额外抬升成本：" + "；".join(f["说明"] for f in forced_bound_ingredients),
            "建议": "若业务允许，可先放宽对应原料的用量下限（或下调其下限），重算看是否仍能严格通过且总成本更低；不可在该原料仍被强制下限时直接下调其配方比例；理论降本只能按“下限允许减少×RC”估算，不能用RC×完整下限线性外推",
        }

    near_ub_rec = None
    if nutrient_near_ub:
        objs = "；".join(
            f"{n['营养素']}(圆整后实际={n['圆整后实际值']},上限={n['上限']},圆整后实际/上限={n['实际/上限']},贴边={n['贴边']})"
            for n in nutrient_near_ub
        )
        near_ub_rec = {
            "类别": "⚠️ 营养素接近上限",
            "对象": objs,
            "当前": "以下营养素圆整后实际值已达上限的 90% 以上，可能引发适口性/工艺/检测超限风险：" + objs,
            "建议": "复核称量/检测误差，必要时预留更多余量（提高上限或调整配方）；尤其关注盐等调节性营养素是否触发适口性/饮水管理问题",
        }

    if can_produce:
        if tight_items:
            suggestion = f"严格达标但存在贴边项（{'、'.join(tight_items)}）；建议复核称量/检测误差后投产，保存本表作为标准配方文档"
            current = f"悲观鲁棒 + 严格圆整验证通过（贴边项需复核），最差鲁棒率={df_robust['达标率'].min()*100:.0f}%"
        else:
            suggestion = "可直接按'14-称料表'投产；保存本表作为标准配方文档"
            current = f"悲观鲁棒 + 严格圆整验证通过，最差鲁棒率={df_robust['达标率'].min()*100:.0f}%"
        recs = [{"类别": "✅ 投产方案", "对象": "本方案", "当前": current, "建议": suggestion}]
        for _, row in df_var_bound.iterrows():
            rc = row["递减成本"]
            if not isinstance(rc, (int, float)):
                continue
            status = row["基状态"]
            if status == "在上界" and rc < -5:
                allow_inc = row["上限允许增加"]
                if isinstance(allow_inc, (int, float)) and allow_inc > 1e-6:
                    real_saving = -rc * allow_inc
                    recs.append({
                        "类别": "优化（可选）", "对象": row["原料名称"],
                        "当前": f"在上界，RC={rc:.2f} 元/吨/百分点，上限允许再增 {allow_inc:.4f}%",
                        "建议": f"上限再放 {allow_inc:.3f}%，可省约 {real_saving:.1f} 元/吨（需重算鲁棒性）",
                    })
                elif allow_inc == "∞":
                    recs.append({
                        "类别": "优化（可选）", "对象": row["原料名称"],
                        "当前": f"在上界，RC={rc:.2f} 元/吨/百分点",
                        "建议": "上限允许无限放宽，需评估工艺/适口性后再优化",
                    })
            elif status == "在下界" and rc > 5:
                allow_dec = row["下限允许减少"]
                if isinstance(allow_dec, (int, float)) and allow_dec > 1e-6:
                    real_saving = rc * allow_dec
                    recs.append({
                        "类别": "优化（可选）", "对象": row["原料名称"],
                        "当前": f"在下界，RC={rc:.2f} 元/吨/百分点，下限允许再降 {allow_dec:.4f}%",
                        "建议": f"下限再降 {allow_dec:.3f}%，可省约 {real_saving:.1f} 元/吨（需工艺/营养评估）",
                    })
        if forced_rec:
            recs.append(forced_rec)
        if near_ub_rec:
            recs.append(near_ub_rec)
        if loss_rec:
            recs.append(loss_rec)
        return pd.DataFrame(recs)

    recs = [{
        "类别": "❌ 不可投产", "对象": "本方案",
        "当前": f"模式={'悲观鲁棒' if pessimistic_mode else '名义'}, 最差鲁棒率={df_robust['达标率'].min()*100:.0f}%",
        "建议": "本方案未通过严格圆整验收或悲观鲁棒判据；请提高求解安全缓冲、放宽约束或调整原料上下限后重算",
    }]
    if adjust_suggestions is not None and len(adjust_suggestions) > 0:
        recs.append({
            "类别": "🎯 精确数据调整建议",
            "对象": "；".join(adjust_suggestions["营养素"].tolist()),
            "当前": "圆整验收未严格通过",
            "建议": "详见'16-数据调整建议'；优先按建议原值修改营养CSV并重解复验",
        })
    if df_robust is not None:
        for _, row in df_robust.iterrows():
            if row["评价"] in ("❌ 脆弱", "⚠️ 边缘"):
                nut = row["营养素"]
                recs.append({
                    "类别": "鲁棒性", "对象": nut,
                    "当前": f"安全边际={get_margin(df_nut, nut):.4f}, 达标率={row['达标率']*100:.0f}%",
                    "建议": "名义解贴边不可投产，改用悲观模式（R_鲁棒悲观）",
                })
    if forced_rec:
        recs.append(forced_rec)
    if near_ub_rec:
        recs.append(near_ub_rec)
    if loss_rec:
        recs.append(loss_rec)
    return pd.DataFrame(recs)


def parse_numeric(value, default=0.0):
    if value is None: return default
    try:
        if pd.isna(value): return default
    except Exception: pass
    if isinstance(value, str):
        s = value.strip()
        if s == '' or s.lower() in ('∞', 'inf', 'infinity', 'none', '-', 'nan'):
            return default
        try: return float(s)
        except ValueError: return default
    try: return float(value)
    except Exception: return default


def read_csv_with_fallback(content_bytes):
    last_err = None
    for enc in ('utf-8-sig', 'gbk', 'gb18030', 'utf-8'):
        try:
            df = pd.read_csv(io.BytesIO(content_bytes), encoding=enc)
            df.columns = df.columns.astype(str).str.strip()
            return df
        except Exception as e:
            last_err = e
    raise ValueError(f"无法解析 CSV 文件。错误：{last_err}")


def prepare_for_cple2(ing_data, req_data):
    df_ing = pd.DataFrame(ing_data).copy()
    df_req = pd.DataFrame(req_data).copy()
    df_ing.columns = [clean_name(c) for c in df_ing.columns]
    df_req.columns = [clean_name(c) for c in df_req.columns]
    if "原料名称" in df_ing.columns:
        df_ing["原料名称"] = df_ing["原料名称"].astype(str).map(clean_name)
    if "营养素" in df_req.columns:
        df_req["营养素"] = df_req["营养素"].astype(str).map(clean_name)
    for col in ["价格", "用量下限%", "用量上限%"]:
        if col in df_ing.columns:
            df_ing[col] = df_ing[col].apply(lambda v: parse_numeric(v, 0))
    for col in ["下限", "上限"]:
        if col in df_req.columns:
            df_req[col] = df_req[col].apply(lambda v: parse_numeric(v, 0))
    for col in ["粗蛋白", "钙", "总磷"]:
        if col not in df_ing.columns: df_ing[col] = 0.0
    for nut in [n for n in df_req["营养素"].tolist() if n not in SPECIAL_NUTRIENTS]:
        if nut in df_ing.columns:
            df_ing[nut] = df_ing[nut].apply(lambda v: parse_numeric(v, 0))
    return df_ing, df_req


def solve_and_report(df_ing, df_nut, scenario_name="基线", print_full=True,
                     plant_limit=None, plant_mode=None, pessimistic_mode=False):
    mode = plant_mode if plant_mode is not None else PLANT_CONSTRAINT_MODE
    limit = float(plant_limit) if plant_limit is not None else float(PLANT_LIMIT)
    ingredients = df_ing["原料名称"].tolist()
    nutrients = df_nut["营养素"].tolist()
    regular_nutrients = [j for j in nutrients if j not in SPECIAL_NUTRIENTS]
    price_dict = dict(zip(df_ing["原料名称"], df_ing["价格"]))
    protein_dict = dict(zip(df_ing["原料名称"], df_ing["粗蛋白"]))
    lb_dict = dict(zip(df_ing["原料名称"], df_ing["用量下限%"]))
    ub_dict = dict(zip(df_ing["原料名称"], df_ing["用量上限%"]))
    ca_p_row = df_nut[df_nut["营养素"] == "钙磷比"]
    HAS_CA_P = not ca_p_row.empty
    CA_P_MIN = float(ca_p_row["下限"].values[0]) if HAS_CA_P else 0.0
    CA_P_MAX = float(ca_p_row["上限"].values[0]) if HAS_CA_P else 0.0
    PLANT_LABEL = "植物蛋白占比(%)" if mode == "protein_ratio" else "植物性原料用量(%)"
    valid_plant = [n for n in ingredients if is_plant_ingredient(n)]

    if pessimistic_mode:
        feasible, bad = pessimistic_feasibility_check(df_nut, regular_nutrients)
        if not feasible:
            return {"name": scenario_name, "status": "INFEASIBLE", "cost": None,
                    "plant_label": PLANT_LABEL, "iis": "悲观预检查失败",
                    "pessimistic_mode": pessimistic_mode}

    m = gp.Model(f"FeedFormulation_{scenario_name}")
    m.setParam('OutputFlag', 0); m.setParam('Method', 1); m.setParam('Presolve', 0)
    m.setParam('FeasibilityTol', 1e-8); m.setParam('OptimalityTol', 1e-9)

    x = {row["原料名称"]: m.addVar(lb=float(row["用量下限%"]), ub=float(row["用量上限%"]), name=row["原料名称"])
         for _, row in df_ing.iterrows()}
    m.addConstr(gp.quicksum(x[n] for n in ingredients) == 100, name="Total_Percentage")

    for j in regular_nutrients:
        if j not in df_ing.columns: continue
        lb_solve = solver_lb(df_nut, j); ub_solve = solver_ub(df_nut, j)
        if pessimistic_mode:
            f_lo = pessimistic_factor(j, "low"); f_hi = pessimistic_factor(j, "high")
            expr_lo = gp.quicksum(x[row["原料名称"]] * (float(row[j]) * f_lo / 100) for _, row in df_ing.iterrows())
            expr_hi = gp.quicksum(x[row["原料名称"]] * (float(row[j]) * f_hi / 100) for _, row in df_ing.iterrows())
            m.addConstr(expr_lo >= lb_solve, name=f"{j}_min")
            m.addConstr(expr_hi <= ub_solve, name=f"{j}_max")
        else:
            expr = gp.quicksum(x[row["原料名称"]] * (float(row[j]) / 100) for _, row in df_ing.iterrows())
            m.addConstr(expr >= lb_solve, name=f"{j}_min")
            m.addConstr(expr <= ub_solve, name=f"{j}_max")

    if HAS_CA_P:
        ca_expr = gp.quicksum(x[row["原料名称"]] * (float(row["钙"]) / 100) for _, row in df_ing.iterrows())
        tp_expr = gp.quicksum(x[row["原料名称"]] * (float(row["总磷"]) / 100) for _, row in df_ing.iterrows())
        m.addConstr(ca_expr >= CA_P_MIN * tp_expr, name="钙磷比_min")
        m.addConstr(ca_expr <= CA_P_MAX * tp_expr, name="钙磷比_max")

    if valid_plant:
        if mode == "usage":
            m.addConstr(gp.quicksum(x[n] for n in valid_plant) <= limit, name="植物性原料用量_max")
        else:
            plant_protein_expr = gp.quicksum(x[n] * (protein_dict[n] / 100.0) for n in valid_plant)
            total_protein_expr = gp.quicksum(x[n] * (protein_dict[n] / 100.0) for n in x.keys())
            m.addConstr(plant_protein_expr * 100.0 <= limit * total_protein_expr, name="植物蛋白占比_max")

    m.setObjective(gp.quicksum(x[row["原料名称"]] * (float(row["价格"]) / 100) for _, row in df_ing.iterrows()), GRB.MINIMIZE)
    m.optimize()

    if m.status != GRB.OPTIMAL:
        iis_lines = ["=== 冲突约束 ==="]
        if m.status in (GRB.INFEASIBLE, GRB.INF_OR_UNBD):
            m.setParam('IISMethod', 1)
            m.computeIIS()
            for c in m.getConstrs():
                if c.IISConstr:
                    iis_lines.append(f"  - {c.ConstrName}  RHS={c.RHS:.4f}  Sense={c.Sense}")
            if len(iis_lines) == 1:
                for c in m.getConstrs():
                    iis_lines.append(f"  - {c.ConstrName}  RHS={c.RHS:.4f}  Sense={c.Sense}")
        return {"name": scenario_name, "status": "INFEASIBLE", "cost": None,
                "plant_label": PLANT_LABEL, "iis": "\n".join(iis_lines),
                "pessimistic_mode": pessimistic_mode}

    cost = m.ObjVal
    result = {
        "name": scenario_name, "status": "OPTIMAL", "cost": round(cost, 2),
        "recipe": {n: round(x[n].X, 4) for n in ingredients},
        "nutri_actual": {}, "nutri_pi": {},
        "ing_rc": {n: round(x[n].RC, 4) for n in ingredients},
        "plant_label": PLANT_LABEL, "plant_mode": mode, "plant_limit": limit,
        "pessimistic_mode": pessimistic_mode,
    }

    recipe_rows = []
    for name in ingredients:
        var = x[name]; status = get_var_status(var); cur_price = float(price_dict.get(name, 0))
        if status == "固定":
            rc_display, lower, upper, sens = "-", "-", "-", "固定"
        else:
            rc_display = fmt(var.RC, 4)
            lower, upper = format_price_range(var)
            sens = price_sensitivity_label(var, cur_price)
        recipe_rows.append({
            "原料名称": name, "配方比例(%)": fmt(var.X, 4), "基状态": status,
            "当前价格": fmt(cur_price, 2), "价格下限": lower, "价格上限": upper,
            "价格敏感度": sens, "递减成本": rc_display,
        })
    df_2_recipe = pd.DataFrame(recipe_rows)

    nutri_rows = []
    for j in regular_nutrients:
        if j not in df_ing.columns: continue
        c_min = m.getConstrByName(f"{j}_min"); c_max = m.getConstrByName(f"{j}_max")
        actual_val = sum(x[row["原料名称"]].X * (float(row[j]) / 100) for _, row in df_ing.iterrows())
        lb_raw = float(df_nut.loc[df_nut["营养素"] == j, "下限"].values[0])
        lb_eff = effective_lb(df_nut, j)
        ub = float(df_nut.loc[df_nut["营养素"] == j, "上限"].values[0])
        lb_solve = solver_lb(df_nut, j); ub_solve = solver_ub(df_nut, j)
        if pessimistic_mode:
            f_lo = pessimistic_factor(j, "low"); f_hi = pessimistic_factor(j, "high")
            expr_lo_val = sum(x[row["原料名称"]].X * (float(row[j]) * f_lo / 100) for _, row in df_ing.iterrows())
            expr_hi_val = sum(x[row["原料名称"]].X * (float(row[j]) * f_hi / 100) for _, row in df_ing.iterrows())
        else:
            expr_lo_val = actual_val; expr_hi_val = actual_val
        solve_ok = (expr_lo_val >= lb_solve - 1e-5) and (expr_hi_val <= ub_solve + 1e-5)
        if abs(expr_lo_val - lb_solve) <= 1e-4: solve_base_state = "紧下界"
        elif abs(expr_hi_val - ub_solve) <= 1e-4: solve_base_state = "紧上界"
        else: solve_base_state = "松弛"
        pi_min = c_min.Pi if abs(c_min.Pi) > 1e-6 else 0
        pi_max = c_max.Pi if abs(c_max.Pi) > 1e-6 else 0
        result["nutri_actual"][j] = round(actual_val, 4)
        result["nutri_pi"][j] = round(pi_min if abs(pi_min) > 1e-6 else pi_max, 4)
        nutri_rows.append({
            "营养素名称": j, "实际达成值": fmt(actual_val, 4), "原始下限": fmt(lb_raw, 4),
            "安全边际": fmt(lb_eff - lb_raw, 4), "有效下限": fmt(lb_eff, 4), "上限": fmt(ub, 4),
            "求解下限(缩放后)": fmt(lb_solve, 4), "求解上限(缩放后)": fmt(ub_solve, 4),
            "向下富余(实际-有效下限)": fmt(actual_val - lb_eff, 4),
            "向上富余(上限-实际)": fmt(ub - actual_val, 4),
            "名义状态": state_of(actual_val, lb_eff, ub),
            "名义基状态(有效边界)": base_state_of(actual_val, lb_eff, ub),
            "求解状态": "达标" if solve_ok else "不达标",
            "求解基状态(缩放边界)": solve_base_state,
            "下界影子价格": fmt(pi_min, 4), "上界影子价格": fmt(pi_max, 4),
            "备注": "名义=有效下限/原始上限；求解=缩放后约束",
        })

    if HAS_CA_P:
        ca_val = sum(x[row["原料名称"]].X * (float(row["钙"]) / 100) for _, row in df_ing.iterrows())
        tp_val = sum(x[row["原料名称"]].X * (float(row["总磷"]) / 100) for _, row in df_ing.iterrows())
        ratio_val = ca_val / tp_val if tp_val > 1e-9 else float('nan')
        c_ca_min = m.getConstrByName("钙磷比_min"); c_ca_max = m.getConstrByName("钙磷比_max")
        pi_min = c_ca_min.Pi if abs(c_ca_min.Pi) > 1e-6 else 0
        pi_max = c_ca_max.Pi if abs(c_ca_max.Pi) > 1e-6 else 0
        result["nutri_actual"]["钙磷比"] = round(ratio_val, 4)
        result["nutri_pi"]["钙磷比"] = round(pi_min if abs(pi_min) > 1e-6 else pi_max, 4)
        nutri_rows.append({
            "营养素名称": "钙磷比", "实际达成值": fmt(ratio_val, 4), "原始下限": fmt(CA_P_MIN, 4),
            "安全边际": 0.0, "有效下限": fmt(CA_P_MIN, 4), "上限": fmt(CA_P_MAX, 4),
            "求解下限(缩放后)": "-", "求解上限(缩放后)": "-",
            "向下富余(实际-有效下限)": fmt(ratio_val - CA_P_MIN, 4),
            "向上富余(上限-实际)": fmt(CA_P_MAX - ratio_val, 4),
            "名义状态": state_of(ratio_val, CA_P_MIN, CA_P_MAX),
            "名义基状态(有效边界)": base_state_of(ratio_val, CA_P_MIN, CA_P_MAX),
            "求解状态": state_of(ratio_val, CA_P_MIN, CA_P_MAX),
            "求解基状态(缩放边界)": base_state_of(ratio_val, CA_P_MIN, CA_P_MAX),
            "下界影子价格": fmt(pi_min, 4), "上界影子价格": fmt(pi_max, 4),
            "备注": "钙磷比无缩放约束",
        })

    c_plant = None
    if valid_plant:
        if mode == "usage":
            plant_val = sum(x[n].X for n in valid_plant)
            c_plant = m.getConstrByName("植物性原料用量_max")
        else:
            plant_protein_val = sum(x[n].X * protein_dict[n] / 100.0 for n in valid_plant)
            total_protein_val = sum(x[n].X * protein_dict[n] / 100.0 for n in x.keys())
            plant_val = plant_protein_val / total_protein_val * 100.0 if total_protein_val > 1e-9 else 0.0
            c_plant = m.getConstrByName("植物蛋白占比_max")
        pi_plant = c_plant.Pi if abs(c_plant.Pi) > 1e-6 else 0
        result["nutri_actual"][PLANT_LABEL] = round(plant_val, 4)
        result["nutri_pi"][PLANT_LABEL] = round(pi_plant, 4)
        plant_note = ("当前植物性原料口径：" + "+".join(valid_plant)) if mode == "usage" else ""
        nutri_rows.append({
            "营养素名称": PLANT_LABEL, "实际达成值": fmt(plant_val, 4),
            "原始下限": 0.0, "安全边际": 0.0, "有效下限": 0.0, "上限": fmt(limit, 4),
            "求解下限(缩放后)": 0.0, "求解上限(缩放后)": fmt(limit, 4),
            "向下富余(实际-有效下限)": fmt(plant_val, 4),
            "向上富余(上限-实际)": fmt(limit - plant_val, 4),
            "名义状态": state_of(plant_val, 0, limit),
            "名义基状态(有效边界)": base_state_of(plant_val, 0, limit),
            "求解状态": state_of(plant_val, 0, limit),
            "求解基状态(缩放边界)": base_state_of(plant_val, 0, limit),
            "下界影子价格": 0, "上界影子价格": fmt(pi_plant, 4),
            "备注": plant_note,
        })
    df_3_nutri_actual = pd.DataFrame(nutri_rows)

    obj_rows = []
    for name in ingredients:
        var = x[name]
        if abs(var.LB - var.UB) < 1e-6:
            lower, upper, sens = "-", "-", "固定"
        else:
            lower, upper = format_price_range(var)
            sens = price_sensitivity_label(var, float(price_dict.get(name, 0)))
        obj_rows.append({
            "原料名称": name, "当前价格": fmt(price_dict.get(name, 0), 2),
            "价格下限": lower, "价格上限": upper, "价格敏感度": sens,
            "备注": "数学允许范围，非经济合理区间；生产建议截断至非负/合理区间",
        })
    df_4_obj_sens = pd.DataFrame(obj_rows)

    dual_rows = []
    for j in regular_nutrients:
        if j not in df_ing.columns: continue
        c_min = m.getConstrByName(f"{j}_min"); c_max = m.getConstrByName(f"{j}_max")
        pi = c_min.Pi if abs(c_min.Pi) > 1e-6 else c_max.Pi
        dual_rows.append({
            "营养素名称": j, "影子价格": fmt(pi, 4),
            "求解下限(缩放后)": fmt(solver_lb(df_nut, j), 4),
            "求解上限(缩放后)": fmt(solver_ub(df_nut, j), 4),
        })
    if HAS_CA_P:
        c_ca_min = m.getConstrByName("钙磷比_min"); c_ca_max = m.getConstrByName("钙磷比_max")
        pi = c_ca_min.Pi if abs(c_ca_min.Pi) > 1e-6 else c_ca_max.Pi
        dual_rows.append({
            "营养素名称": "钙磷比", "影子价格": fmt(pi, 4),
            "求解下限(缩放后)": fmt(CA_P_MIN, 4), "求解上限(缩放后)": fmt(CA_P_MAX, 4),
        })
    if valid_plant:
        pi = c_plant.Pi if abs(c_plant.Pi) > 1e-6 else 0
        dual_rows.append({
            "营养素名称": PLANT_LABEL, "影子价格": fmt(pi, 4),
            "求解下限(缩放后)": 0, "求解上限(缩放后)": fmt(limit, 4),
        })
    df_5_dual = pd.DataFrame(dual_rows)

    var_bound_rows = []
    for name in ingredients:
        var = x[name]; lb, ub = var.LB, var.UB; status = get_var_status(var)
        if status == "固定":
            allow_inc_lb = allow_dec_lb = allow_inc_ub = allow_dec_ub = "-"
            lb_pi = ub_pi = rc = "-"
        else:
            lb_pi = fmt(var.RC, 4) if status == "在下界" else 0
            ub_pi = fmt(var.RC, 4) if status == "在上界" else 0
            rc = fmt(var.RC, 4)
            allow_dec_lb = fmt(lb - var.SALBLow, 4) if var.SALBLow > -1e15 else "∞"
            allow_inc_lb = fmt(var.SALBUp - lb, 4) if var.SALBUp < 1e15 else "∞"
            allow_dec_ub = fmt(ub - var.SAUBLow, 4) if var.SAUBLow > -1e15 else "∞"
            allow_inc_ub = fmt(var.SAUBUp - ub, 4) if var.SAUBUp < 1e15 else "∞"
        var_bound_rows.append({
            "原料名称": name, "基状态": status, "递减成本": rc,
            "下限影子价格": lb_pi, "下限允许增加": allow_inc_lb, "下限允许减少": allow_dec_lb,
            "上限影子价格": ub_pi, "上限允许增加": allow_inc_ub, "上限允许减少": allow_dec_ub,
        })
    df_6_var_bound = pd.DataFrame(var_bound_rows)

    constr_bound_rows = []
    for j in regular_nutrients:
        if j not in df_ing.columns: continue
        c_min = m.getConstrByName(f"{j}_min"); c_max = m.getConstrByName(f"{j}_max")
        lb, ub = c_min.RHS, c_max.RHS
        constr_bound_rows.append({
            "营养素名称": j, "求解下限": fmt(lb, 4), "求解上限": fmt(ub, 4),
            "下限允许增加": fmt(c_min.SARHSUp - lb, 4) if c_min.SARHSUp < 1e15 else "∞",
            "下限允许减少": fmt(lb - c_min.SARHSLow, 4) if c_min.SARHSLow > -1e15 else "∞",
            "上限允许增加": fmt(c_max.SARHSUp - ub, 4) if c_max.SARHSUp < 1e15 else "∞",
            "上限允许减少": fmt(ub - c_max.SARHSLow, 4) if c_max.SARHSLow > -1e15 else "∞",
        })
    if HAS_CA_P:
        constr_bound_rows.append({
            "营养素名称": "钙磷比", "求解下限": fmt(CA_P_MIN, 4), "求解上限": fmt(CA_P_MAX, 4),
            "下限允许增加": "-", "下限允许减少": "-", "上限允许增加": "-", "上限允许减少": "-",
        })
    if valid_plant:
        sarhsup = c_plant.SARHSUp; sarhslow = c_plant.SARHSLow
        inc_up = fmt(sarhsup - limit, 4) if sarhsup < 1e15 else "∞"
        dec_up = fmt(limit - sarhslow, 4) if sarhslow > -1e15 else "∞"
        constr_bound_rows.append({
            "营养素名称": PLANT_LABEL, "求解下限": 0, "求解上限": fmt(limit, 4),
            "下限允许增加": "-", "下限允许减少": "-", "上限允许增加": inc_up, "上限允许减少": dec_up,
        })
    df_7_constr_bound = pd.DataFrame(constr_bound_rows)

    aux_notes = []
    for name in AUX_INGREDIENTS:
        if name in x:
            lb_i = lb_dict.get(name, 0)
            over = x[name].X - lb_i
            if over > AUX_OVER_TOL:
                status = get_var_status(x[name])
                rc = x[name].RC
                if status == "在上界" and rc < -1e-6:
                    aux_notes.append(f"{name}达上限（上限每放宽 1 个百分点可省 {-rc:.2f} 元/吨）")
                elif status == "基":
                    aux_notes.append(f"{name}为基变量，由营养/工艺约束决定")
                elif lb_i > 1e-6:
                    aux_notes.append(f"{name}高出下限{over:.4f}%（营养约束所需，正常）")
                else:
                    aux_notes.append(f"{name}用量{over:.4f}%（无下限约束，自由取值）")
    result["aux_flags"] = "；".join(aux_notes) if aux_notes else "无"

    rounded_recipe, df_13_verify = round_recipe_with_repair(
        {n: x[n].X for n in ingredients}, df_ing, df_nut,
        pessimistic_mode=pessimistic_mode, plant_limit=limit,
        plant_mode=mode, plant_ingredients=valid_plant,
    )
    df_14_batch = build_batch_table(rounded_recipe, df_ing)
    result["rounded_recipe"] = rounded_recipe
    round_verified_ok = _all_strict(df_13_verify)
    round_verified_tol_ok = _all_tol(df_13_verify)
    result["round_verified_ok"] = round_verified_ok
    result["round_verified_tol_ok"] = round_verified_tol_ok
    result["round_max_violation"] = _verify_violation(df_13_verify)

    tight_items = []
    if "贴边" in df_13_verify.columns:
        tight_items = df_13_verify.loc[df_13_verify["贴边"] == "是", "营养素"].tolist()
    result["tight_items"] = tight_items

    rounded_cost_raw = sum(rounded_recipe.get(name, 0) * price_dict[name] / 100.0 for name in ingredients)
    lp_cost_disp = round(cost, 2)
    rounded_cost_disp = round(rounded_cost_raw, 2)
    round_loss_disp = round(rounded_cost_disp - lp_cost_disp, 2)
    result["rounded_cost"] = rounded_cost_disp
    result["round_loss"] = round_loss_disp

    df_1_cost = pd.DataFrame({
        "项目": ["LP 最优总成本", "圆整后实际成本", "圆整损失"],
        "数值": [fmt(lp_cost_disp, 2), fmt(rounded_cost_disp, 2), fmt(round_loss_disp, 2)],
        "单位": ["元/吨", "元/吨", "元/吨"],
    })

    df_11_robust = robustness_test(df_ing, df_nut, rounded_recipe, verbose=print_full)
    result["robustness_worst"] = float(df_11_robust["达标率"].min()) if len(df_11_robust) > 0 else 1.0
    result["robustness_table"] = df_11_robust
    if len(df_11_robust) > 0:
        result["robustness_min_scenes"] = int(df_11_robust["达标场景数"].min())
        result["robustness_total_scenes"] = int(df_11_robust["总场景数"].iloc[0])
    else:
        result["robustness_min_scenes"] = 0
        result["robustness_total_scenes"] = 0

    can_produce = (
        pessimistic_mode
        and result["round_verified_ok"]
        and result["robustness_worst"] >= 0.95
    )
    result["can_produce"] = can_produce

    df_16_adjust = compute_adjust_suggestions(
        df_ing, df_nut, df_13_verify, rounded_recipe,
        pessimistic_mode=pessimistic_mode, margin=ADJUST_TARGET_MARGIN
    )
    result["adjust_suggestions"] = df_16_adjust.to_dict(orient="records") if len(df_16_adjust) > 0 else []

    # 副作用识别（供 15-生产建议、前端 AI 上下文共用）
    forced_bound_ingredients = _collect_forced_bound_ingredients(df_2_recipe, df_ing, df_6_var_bound)
    nutrient_near_ub = _collect_nutrient_near_ub(df_13_verify)
    result["forced_bound_ingredients"] = forced_bound_ingredients
    result["nutrient_near_ub"] = nutrient_near_ub

    df_15_rec = generate_recommendations(
        df_5_dual, df_6_var_bound, df_11_robust, df_nut,
        pessimistic_mode, can_produce, tight_items=tight_items,
        round_loss=round_loss_disp, adjust_suggestions=df_16_adjust,
        forced_bound_ingredients=forced_bound_ingredients,
        nutrient_near_ub=nutrient_near_ub,
    )
    df_10_corner = corner_diagnosis(x, verbose=print_full)
    df_12_top5 = shadow_price_top5(df_5_dual, verbose=print_full)

    result["sheets"] = {
        "1-最优总成本": df_1_cost,
        "2-配方及递减成本": df_2_recipe,
        "3-营养指标实际值": df_3_nutri_actual,
        "4-目标系数灵敏度": df_4_obj_sens,
        "5-约束影子价格": df_5_dual,
        "6-变量边界灵敏度": df_6_var_bound,
        "7-约束边界灵敏度": df_7_constr_bound,
        "10-角点诊断": df_10_corner,
        "11-鲁棒性测试": df_11_robust,
        "12-影子价格Top5": df_12_top5,
        "13-圆整后验收": df_13_verify,
        "14-称料表": df_14_batch,
        "15-生产建议": df_15_rec,
        "16-数据调整建议": df_16_adjust,
    }
    return result


# ================== 序列化与Web求解 ==================
def _to_float(v, default=0.0):
    if v is None or v == "-": return default
    try:
        if isinstance(v, str) and v in ("∞", "Infinity", "-∞", "-≈∞"): return None
        return float(v)
    except Exception: return default


def _to_float_or_str(v):
    if v is None or v == "-": return "-"
    if isinstance(v, str) and v in ("∞", "-∞", "Infinity"): return v
    try: return float(v)
    except Exception: return v


def _serialize_result(result, df_ing, df_req):
    recipes = []
    for _, row in result["sheets"]["2-配方及递减成本"].iterrows():
        name = row["原料名称"]
        rounded_pct = result.get("rounded_recipe", {}).get(name, 0)
        recipes.append({
            "原料名称": name, "当前价格": _to_float(row["当前价格"]),
            "配方比例%": _to_float(row["配方比例(%)"]), "圆整后%": round(float(rounded_pct), 4),
            "基状态": row["基状态"], "递减成本": _to_float(row["递减成本"]),
            "价格下限": _to_float_or_str(row["价格下限"]),
            "价格上限": _to_float_or_str(row["价格上限"]),
            "价格敏感度": row["价格敏感度"],
        })
    nutrients = []
    for _, row in result["sheets"]["3-营养指标实际值"].iterrows():
        nutrients.append({
            "营养素": row["营养素名称"], "实际值": _to_float(row["实际达成值"]),
            "下限": _to_float(row["原始下限"]), "有效下限": _to_float(row["有效下限"]),
            "上限": _to_float(row["上限"]), "求解下限": _to_float(row["求解下限(缩放后)"]),
            "求解上限": _to_float(row["求解上限(缩放后)"]),
            "向下富余": _to_float(row["向下富余(实际-有效下限)"]),
            "向上富余": _to_float(row["向上富余(上限-实际)"]),
            "下界影子价格": _to_float(row["下界影子价格"]),
            "上界影子价格": _to_float(row["上界影子价格"]),
            "名义状态": row["名义状态"], "名义基状态": row["名义基状态(有效边界)"],
        })
    round_verify = []
    if "13-圆整后验收" in result["sheets"]:
        for _, row in result["sheets"]["13-圆整后验收"].iterrows():
            round_verify.append({
                "营养素": row["营养素"], "实际值": _to_float(row["圆整后实际值"]),
                "下限": _to_float(row["有效下限"]), "上限": _to_float(row["上限"]),
                "悲观下限要求": _to_float_or_str(row["悲观下限要求"]),
                "悲观上限要求": _to_float_or_str(row["悲观上限要求"]),
                "悲观下限实际": _to_float_or_str(row["悲观下限实际"]),
                "悲观上限实际": _to_float_or_str(row["悲观上限实际"]),
                "悲观向下富余": _to_float_or_str(row["悲观向下富余"]),
                "悲观向上富余": _to_float_or_str(row["悲观向上富余"]),
                "达标": row["达标"], "贴边": row["贴边"],
                "向下富余": _to_float(row["向下富余(实际-有效下限)"]),
                "向上富余": _to_float(row["向上富余(上限-实际)"]),
            })
    robustness = []
    if "11-鲁棒性测试" in result["sheets"]:
        for _, row in result["sheets"]["11-鲁棒性测试"].iterrows():
            robustness.append({
                "营养素": row["营养素"], "达标场景数": int(row["达标场景数"]),
                "总场景数": int(row["总场景数"]), "达标率": float(row["达标率"]), "评价": row["评价"],
            })
    constr_bound = []
    if "7-约束边界灵敏度" in result["sheets"]:
        for _, row in result["sheets"]["7-约束边界灵敏度"].iterrows():
            constr_bound.append({
                "营养素": row["营养素名称"], "求解下限": _to_float(row["求解下限"]),
                "求解上限": _to_float(row["求解上限"]),
                "下限允许增加": _to_float_or_str(row["下限允许增加"]),
                "下限允许减少": _to_float_or_str(row["下限允许减少"]),
                "上限允许增加": _to_float_or_str(row["上限允许增加"]),
                "上限允许减少": _to_float_or_str(row["上限允许减少"]),
            })
    var_bound = []
    if "6-变量边界灵敏度" in result["sheets"]:
        for _, row in result["sheets"]["6-变量边界灵敏度"].iterrows():
            var_bound.append({
                "原料名称": row["原料名称"], "基状态": row["基状态"],
                "递减成本": _to_float(row["递减成本"]),
                "下限允许增加": _to_float_or_str(row["下限允许增加"]),
                "下限允许减少": _to_float_or_str(row["下限允许减少"]),
                "上限允许增加": _to_float_or_str(row["上限允许增加"]),
                "上限允许减少": _to_float_or_str(row["上限允许减少"]),
            })
    adjust = result.get("adjust_suggestions", [])
    forced = result.get("forced_bound_ingredients", []) or []
    near_ub = result.get("nutrient_near_ub", []) or []
    return {
        "status": "success",
        "pessimistic_mode": bool(result.get("pessimistic_mode", False)),
        "total_cost": result["cost"],
        "rounded_cost": result.get("rounded_cost"),
        "round_loss": result.get("round_loss"),
        "can_produce": result.get("can_produce", False),
        "round_verified_ok": result.get("round_verified_ok", False),
        "round_verified_tol_ok": result.get("round_verified_tol_ok", False),
        "round_max_violation": result.get("round_max_violation", 0),
        "robustness_worst": result.get("robustness_worst", 0),
        "robustness_min_scenes": result.get("robustness_min_scenes", 0),
        "robustness_total_scenes": result.get("robustness_total_scenes", 0),
        "tight_items": result.get("tight_items", []),
        "aux_flags": result.get("aux_flags", "无"),
        "recipe": recipes,
        "nutrients": nutrients,
        "round_verify": round_verify,
        "robustness": robustness,
        "constr_bound": constr_bound,
        "var_bound": var_bound,
        "adjust_suggestions": adjust,
        "forced_bound_ingredients": forced,
        "nutrient_near_ub": near_ub,
        "config_snapshot": config_snapshot(),
    }


def _make_solve_key(ing_data, req_data, pessimistic_mode):
    try:
        return json.dumps({"ing": ing_data, "req": req_data, "pessimistic_mode": bool(pessimistic_mode)},
                          sort_keys=True, ensure_ascii=False, default=str)
    except Exception:
        return None


def run_web_solve(ing_data, req_data, pessimistic_mode=False):
    cache_key = _make_solve_key(ing_data, req_data, pessimistic_mode)
    try:
        df_ing, df_req = prepare_for_cple2(ing_data, req_data)
    except Exception as e:
        return {"status": "error", "message": f"数据校验失败：{e}"}
    try:
        result = solve_and_report(df_ing, df_req, scenario_name="Web求解", print_full=False,
                                  pessimistic_mode=pessimistic_mode)
    except Exception as e:
        return {"status": "error", "message": f"求解失败：{e}"}
    if result["status"] != "OPTIMAL":
        return {"status": "error", "message": f"求解失败: {result['status']}",
                "iis": result.get("iis", ""), "infeasible_info": {"iis": result.get("iis", "")}}
    if cache_key:
        _LAST_SOLVE_CACHE["key"] = cache_key
        _LAST_SOLVE_CACHE["result"] = result
    return _serialize_result(result, df_ing, df_req)


# =====================================================================
# 【FastAPI 服务层】
# =====================================================================
app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class SolveRequest(BaseModel):
    ingredients: list
    requirements: list
    pessimistic_mode: Optional[bool] = False


class LoadRequest(BaseModel):
    recipe_name: str


class AIChatRequest(BaseModel):
    messages: list
    api_key: Optional[str] = None
    model: Optional[str] = None
    temperature: Optional[float] = 0.1
    max_tokens: Optional[int] = DEFAULT_MAX_TOKENS


@app.get("/")
def read_index():
    return HTMLResponse(content=HTML_CONTENT)


@app.get("/api/files")
def get_available_files():
    files = glob.glob('*_ingredients.csv')
    recipes = sorted(f.replace('_ingredients.csv', '') for f in files)
    return {"recipes": recipes}


@app.post("/api/load")
def load_recipe_data(req: LoadRequest):
    recipe_name = req.recipe_name or ""
    if not re.match(r'^[\w\u4e00-\u9fa5\-]+$', recipe_name):
        return {"status": "error", "message": "非法的配方名称"}
    ing_file = f"{recipe_name}_ingredients.csv"
    nut_file = f"{recipe_name}_nutrition.csv"
    if not os.path.exists(ing_file) or not os.path.exists(nut_file):
        return {"status": "error", "message": "找不到配方文件"}
    try:
        with open(ing_file, 'rb') as f:
            df_ing = read_csv_with_fallback(f.read())
        with open(nut_file, 'rb') as f:
            df_nut = read_csv_with_fallback(f.read())
        return {
            "status": "success",
            "ingredients": df_ing.where(pd.notnull(df_ing), None).to_dict(orient='records'),
            "requirements": df_nut.where(pd.notnull(df_nut), None).to_dict(orient='records'),
        }
    except Exception as e:
        return {"status": "error", "message": f"文件解析失败: {str(e)}"}


@app.post("/api/upload")
async def upload_csv(ing_file: UploadFile = File(...), nut_file: UploadFile = File(...)):
    try:
        content_ing = await ing_file.read()
        content_nut = await nut_file.read()
        if len(content_ing) > 10 * 1024 * 1024 or len(content_nut) > 10 * 1024 * 1024:
            return {"status": "error", "message": "文件过大（最大 10MB）"}
        df_ing = read_csv_with_fallback(content_ing)
        df_nut = read_csv_with_fallback(content_nut)
        return {
            "status": "success",
            "ingredients": df_ing.where(pd.notnull(df_ing), None).to_dict(orient='records'),
            "requirements": df_nut.where(pd.notnull(df_nut), None).to_dict(orient='records'),
        }
    except Exception as e:
        return {"status": "error", "message": f"文件解析失败: {str(e)}"}


@app.post("/api/solve")
def solve_formula(req: SolveRequest):
    try:
        return run_web_solve(req.ingredients, req.requirements, pessimistic_mode=bool(req.pessimistic_mode))
    except Exception as e:
        import traceback
        traceback.print_exc()
        return {"status": "error", "message": f"服务器错误: {str(e)}"}


async def _deepseek_request_stream(messages, api_key, model, temperature, max_tokens_val, attempt_ip):
    global _PREFERRED_DEEPSEEK_IP
    payload = {
        "model": model or DEFAULT_DEEPSEEK_MODEL,
        "messages": messages,
        "temperature": 0.1 if temperature is None else float(temperature),
        "max_tokens": int(max_tokens_val),
        "stream": True,
    }
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "Accept": "text/event-stream",
    }
    timeout_config = httpx.Timeout(connect=10.0, read=120.0, write=10.0, pool=10.0)
    HEARTBEAT_INTERVAL = 10.0
    prev_pref = _PREFERRED_DEEPSEEK_IP
    _PREFERRED_DEEPSEEK_IP = attempt_ip
    round_content = ""
    finish_reason = None
    prod_task = None
    try:
        limits = httpx.Limits(max_keepalive_connections=5, max_connections=10)
        async with httpx.AsyncClient(timeout=timeout_config, follow_redirects=True, http2=False, limits=limits) as client:
            async with client.stream("POST", DEEPSEEK_API_URL, json=payload, headers=headers) as response:
                if response.status_code != 200:
                    body = ""
                    try:
                        await response.aread()
                        body = response.text[:500]
                    except Exception:
                        pass
                    yield ("error", (round_content, finish_reason, RuntimeError(f"HTTP {response.status_code}: {body}")))
                    return

                queue = asyncio.Queue()

                async def _producer():
                    got_chunk = False
                    try:
                        async for chunk in response.aiter_bytes():
                            if chunk:
                                got_chunk = True
                                await queue.put(("chunk", chunk))
                        await queue.put(("done", None))
                    except asyncio.CancelledError:
                        raise
                    except Exception as ex:
                        if got_chunk:
                            await queue.put(("done", "read_error"))
                        else:
                            await queue.put(("error", ex))

                prod_task = asyncio.create_task(_producer())
                decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
                buffer = ""
                stream_finished = False
                try:
                    while True:
                        try:
                            item_type, item_val = await asyncio.wait_for(queue.get(), timeout=HEARTBEAT_INTERVAL)
                        except asyncio.TimeoutError:
                            yield ("heartbeat", None)
                            continue
                        if item_type == "done":
                            buffer += decoder.decode(b"", final=True)
                            while "\n" in buffer:
                                raw_line, buffer = buffer.split("\n", 1)
                                line_s = raw_line.strip()
                                if line_s.startswith("data:"):
                                    ds = line_s[5:].strip()
                                    if ds == "[DONE]":
                                        stream_finished = True
                                        break
                                    try:
                                        data = json.loads(ds)
                                    except Exception:
                                        continue
                                    if isinstance(data, dict) and "error" in data:
                                        eobj = data["error"]
                                        emsg = eobj.get("message") if isinstance(eobj, dict) else str(eobj)
                                        yield ("error", (round_content, finish_reason, RuntimeError(emsg or "上游错误")))
                                        return
                                    choices = data.get("choices") or []
                                    if choices:
                                        ch = choices[0]
                                        fr = ch.get("finish_reason")
                                        if fr:
                                            finish_reason = fr
                                        delta = ch.get("delta") or {}
                                        content = delta.get("content") or ""
                                        if content:
                                            round_content += content
                                            yield ("content", content)
                            if finish_reason is None and item_val == "read_error":
                                finish_reason = "read_error"
                            stream_finished = True
                            break
                        if item_type == "error":
                            yield ("error", (round_content, finish_reason, item_val))
                            return
                        if item_type == "chunk":
                            buffer += decoder.decode(item_val, final=False)
                            while "\n" in buffer:
                                raw_line, buffer = buffer.split("\n", 1)
                                line_s = raw_line.strip()
                                if not line_s or line_s.startswith(":"):
                                    continue
                                if not line_s.startswith("data:"):
                                    continue
                                ds = line_s[5:].strip()
                                if not ds:
                                    continue
                                if ds == "[DONE]":
                                    stream_finished = True
                                    break
                                try:
                                    data = json.loads(ds)
                                except Exception:
                                    continue
                                if isinstance(data, dict) and "error" in data:
                                    eobj = data["error"]
                                    emsg = eobj.get("message") if isinstance(eobj, dict) else str(eobj)
                                    yield ("error", (round_content, finish_reason, RuntimeError(emsg or "上游错误")))
                                    return
                                choices = data.get("choices") or []
                                if choices:
                                    ch = choices[0]
                                    fr = ch.get("finish_reason")
                                    if fr:
                                        finish_reason = fr
                                    delta = ch.get("delta") or {}
                                    content = delta.get("content") or ""
                                    if content:
                                        round_content += content
                                        yield ("content", content)
                            if stream_finished:
                                break
                finally:
                    if prod_task is not None and not prod_task.done():
                        prod_task.cancel()
                    if prod_task is not None:
                        try:
                            await prod_task
                        except BaseException:
                            pass
                yield ("done", (round_content, finish_reason))
                return
    except asyncio.CancelledError:
        return
    except GeneratorExit:
        return
    except Exception as e:
        try:
            yield ("error", (round_content, finish_reason, e))
        except BaseException:
            pass
    finally:
        _PREFERRED_DEEPSEEK_IP = prev_pref


async def call_deepseek_stream(messages, api_key, model, temperature, max_tokens):
    if not api_key:
        yield "data: {\"error\": \"未配置 API Key，请先在对话框下方输入您的 DeepSeek API Key。\"}\n\n"
        return
    yield ": connected\n\n"
    req_max_tokens = int(max_tokens) if max_tokens else DEFAULT_MAX_TOKENS
    if req_max_tokens <= 0:
        req_max_tokens = 8192
    accumulated_content = ""
    current_messages = list(messages)
    MAX_CONTINUE_ROUNDS = 4
    last_err = None

    try:
        for round_idx in range(MAX_CONTINUE_ROUNDS + 1):
            env_ips = _get_static_ip_candidates()
            candidates = [None] + env_ips
            for ip in list(_CACHED_DEEPSEEK_IPS):
                if ip not in candidates:
                    candidates.append(ip)
            need_continue = False
            round_had_output = False
            tried_doh = False
            cand_idx = 0
            success_finish = False
            while cand_idx < len(candidates):
                attempt_ip = candidates[cand_idx]
                cand_idx += 1
                token_max = req_max_tokens
                got_content_this_try = False
                success_finish = False
                async for ev_type, ev_val in _deepseek_request_stream(
                    current_messages, api_key, model, temperature, token_max, attempt_ip
                ):
                    if ev_type == "heartbeat":
                        yield ": heartbeat\n\n"
                    elif ev_type == "content":
                        got_content_this_try = True
                        round_had_output = True
                        accumulated_content += ev_val
                        yield f"data: {json.dumps({'content': ev_val}, ensure_ascii=False)}\n\n"
                    elif ev_type == "done":
                        r_content, finish_reason = ev_val
                        if finish_reason != "stop":
                            need_continue = True
                        success_finish = True
                        break
                    elif ev_type == "error":
                        r_content, finish_reason, ex = ev_val
                        last_err = ex
                        err_s = str(ex)
                        if "HTTP 400" in err_s and req_max_tokens > 4096 and not got_content_this_try:
                            req_max_tokens = 4096
                            candidates.insert(cand_idx, attempt_ip)
                            break
                        if got_content_this_try or round_had_output:
                            need_continue = True
                            break
                        if (not tried_doh) and attempt_ip is None and (
                            "name resolution" in err_s or "gaierror" in err_s or "Errno -3" in err_s
                        ):
                            tried_doh = True
                            doh_ips = await _resolve_deepseek_ips_doh()
                            if doh_ips:
                                _CACHED_DEEPSEEK_IPS.clear()
                                _CACHED_DEEPSEEK_IPS.extend(doh_ips)
                                for ip in doh_ips:
                                    if ip not in candidates:
                                        candidates.append(ip)
                        break
                if success_finish or need_continue:
                    break

            if success_finish and not need_continue:
                yield "data: [DONE]\n\n"
                return

            if need_continue and accumulated_content.strip():
                if round_idx >= MAX_CONTINUE_ROUNDS:
                    break
                current_messages = list(messages) + [
                    {"role": "assistant", "content": accumulated_content},
                    {
                        "role": "user",
                        "content": "请紧接上文最后一个字符继续完整输出剩余内容。严禁重复已输出的任何文字，严禁输出“继续”、“续写”、“接上文”等前缀说明，直接输出后续正文。"
                    },
                ]
                continue

            if accumulated_content.strip() and round_idx < MAX_CONTINUE_ROUNDS:
                current_messages = list(messages) + [
                    {"role": "assistant", "content": accumulated_content},
                    {
                        "role": "user",
                        "content": "请紧接上文最后一个字符继续完整输出剩余内容。严禁重复已输出的任何文字，严禁输出“继续”、“续写”、“接上文”等前缀说明，直接输出后续正文。"
                    },
                ]
                continue

            if not accumulated_content.strip():
                err_s = str(last_err) if last_err else "未知网络错误"
                hint = ""
                if last_err and ("name resolution" in err_s or "gaierror" in err_s or "Errno -3" in err_s):
                    hint = "（DNS解析失败且备用IP不可达；请检查出站网络或设置环境变量 DEEPSEEK_IP=可用IP）"
                elif last_err and ("timeout" in err_s.lower() or "timed out" in err_s.lower()):
                    hint = "（连接/读取超时；请检查网络或稍后重试）"
                yield f"data: {json.dumps({'error': f'请求失败: {err_s}{hint}'}, ensure_ascii=False)}\n\n"
                return

        if not accumulated_content.strip():
            err_s = str(last_err) if last_err else "未知网络错误"
            yield f"data: {json.dumps({'error': f'请求失败: {err_s}'}, ensure_ascii=False)}\n\n"
        else:
            yield f"data: {json.dumps({'error': f'已达到最大自动续写轮次，输出可能未完全结束: {last_err}'}, ensure_ascii=False)}\n\n"
        yield "data: [DONE]\n\n"
    except asyncio.CancelledError:
        return
    except GeneratorExit:
        return
    except Exception as e:
        try:
            yield f"data: {json.dumps({'error': f'流式服务异常: {e}'}, ensure_ascii=False)}\n\n"
        except BaseException:
            pass


SSE_HEADERS = {
    "Cache-Control": "no-cache, no-transform",
    "X-Accel-Buffering": "no",
    "Connection": "keep-alive",
    "Pragma": "no-cache",
}


@app.post("/api/ai-chat-stream")
async def ai_chat_stream(req: AIChatRequest):
    api_key = (req.api_key or DEFAULT_DEEPSEEK_KEY or "").strip()
    if not api_key:
        return StreamingResponse(
            iter(["data: {\"error\": \"未配置 API Key，请先在 AI 弹窗底部输入您的 Key。\"}\n\n"]),
            media_type="text/event-stream; charset=utf-8",
            headers=SSE_HEADERS,
        )
    return StreamingResponse(
        call_deepseek_stream(req.messages, api_key, req.model, req.temperature, req.max_tokens),
        media_type="text/event-stream; charset=utf-8",
        headers=SSE_HEADERS,
    )


@app.post("/api/export")
def export_excel(req: SolveRequest):
    pessimistic_mode = bool(getattr(req, "pessimistic_mode", False))
    cache_key = _make_solve_key(req.ingredients, req.requirements, pessimistic_mode)
    result = None
    if cache_key and _LAST_SOLVE_CACHE.get("key") == cache_key:
        result = _LAST_SOLVE_CACHE.get("result")
    if result is None:
        try:
            df_ing, df_req = prepare_for_cple2(req.ingredients, req.requirements)
        except Exception as e:
            return Response(content=f"数据校验失败: {e}", media_type="text/plain", status_code=400)
        try:
            result = solve_and_report(df_ing, df_req, scenario_name="Web导出", print_full=False,
                                      pessimistic_mode=pessimistic_mode)
        except Exception as e:
            return Response(content=f"求解错误: {e}", media_type="text/plain", status_code=500)
        if cache_key and result and result.get("status") == "OPTIMAL":
            _LAST_SOLVE_CACHE["key"] = cache_key
            _LAST_SOLVE_CACHE["result"] = result

    excel_buffer = io.BytesIO()
    if result["status"] != "OPTIMAL":
        with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
            df_msg = pd.DataFrame({'项目': ['求解状态', 'IIS 冲突信息'], '内容': [result.get("status", "INFEASIBLE"), result.get("iis", "无")]})
            df_msg.to_excel(writer, sheet_name="诊断", index=False)
        excel_buffer.seek(0)
        return Response(content=excel_buffer.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": "attachment; filename=infeasibility_diagnosis.xlsx"})

    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        for sheet_name, df in result["sheets"].items():
            df.fillna("-").astype(object).to_excel(writer, sheet_name=sheet_name[:31], index=False)
    excel_buffer.seek(0)
    return Response(content=excel_buffer.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": "attachment; filename=feed_formula_report.xlsx"})


# =====================================================================
# 【HTML 前端】
# =====================================================================
HTML_CONTENT = r"""
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>FKX 云端高级营养配方系统（CPLEX 版）</title>
<script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>
<style>
:root{--primary:#3b82f6;--emerald:#10b981;--orange:#f97316;--purple:#8b5cf6;--bg:#f3f4f6;--text:#1f2937;--border:#e5e7eb;}
*{box-sizing:border-box;margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;}
body{background:var(--bg);color:var(--text);padding:10px;font-size:14px;}
.flex{display:flex}.flex-wrap{flex-wrap:wrap}.justify-between{justify-content:space-between}.justify-center{justify-content:center}.items-center{align-items:center}
.gap-2{gap:8px}.mt-2{margin-top:8px}.mt-4{margin-top:16px}.mb-4{margin-bottom:16px}
.hidden{display:none!important}
.card{background:#fff;border-radius:8px;padding:15px;box-shadow:0 1px 3px rgba(0,0,0,.1);margin-bottom:16px;border:1px solid #f3f4f6}
.header{background:#fff;padding:15px;border-radius:8px;display:flex;align-items:center;gap:12px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.1)}
.header-icon{width:40px;height:40px;background:linear-gradient(135deg,var(--primary),var(--emerald));border-radius:8px;display:flex;align-items:center;justify-content:center;color:#fff}
.header-title{font-size:20px;font-weight:bold;color:#1e3a8a}
.controls{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-bottom:16px}
select,input[type=number],input[type=file]{padding:8px;border:1px solid var(--border);border-radius:4px;font-size:14px;outline:none}
select{background:#eff6ff;color:#1d4ed8;font-weight:bold}
.btn-green{background:#dcfce7;color:#15803d;border:1px solid #bbf7d0;padding:8px 12px;border-radius:4px;cursor:pointer;font-weight:bold}
.btn-blue{background:var(--primary);color:#fff;border:none;padding:8px 16px;border-radius:4px;cursor:pointer;font-weight:bold}
.btn-purple{background:linear-gradient(135deg,#a855f7,#6366f1);color:#fff;border:none;padding:8px 16px;border-radius:4px;cursor:pointer;font-weight:bold}
.btn-orange{background:var(--orange);color:#fff;border:none;padding:15px;border-radius:8px;cursor:pointer;font-size:18px;font-weight:bold;width:100%;margin-top:20px}
.btn-mini{background:#f1f5f9;color:#475569;border:1px solid #e2e8f0;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:bold}
.table-wrapper{overflow-x:auto;width:100%;border:1px solid var(--border);border-radius:4px;margin-top:10px}
table{width:100%;border-collapse:collapse;text-align:center;white-space:nowrap;min-width:500px}
th,td{padding:8px 6px;border:1px solid var(--border);font-size:13px}
th{background:#f8fafc;font-weight:600;color:#475569}
input[type=number]{width:100%;border:none;background:transparent;text-align:center;font-family:monospace;padding:4px}
.summary-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin-top:10px}
.summary-item{background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:10px}
.summary-item .label{font-size:11px;color:#6b7280;margin-bottom:4px}
.summary-item .val{font-size:18px;font-weight:bold;font-family:monospace}
.section-title{font-size:14px;font-weight:bold;color:#374151;border-left:4px solid var(--primary);padding-left:8px;margin-bottom:8px}
.section-title.green{border-left-color:var(--emerald)}
.mode-switch-card{background:#f8fafc;border:1px dashed #cbd5e1;border-radius:8px;padding:12px 15px}
.mode-switch-label{display:inline-flex;align-items:center;gap:8px;font-size:13px;cursor:pointer;user-select:none}
.mode-switch-label input{width:auto;padding:0;margin:0}
.text-green{color:#059669;font-weight:bold;font-family:monospace}
.text-red{color:#dc2626;font-weight:bold;font-family:monospace}
.text-gray{color:#9ca3af;font-family:monospace}
.text-blue{color:var(--primary);font-weight:bold;font-family:monospace}
.text-orange{color:var(--orange);font-weight:bold;font-family:monospace}
.basis-basic{color:#059669;font-weight:bold;font-size:12px}
.basis-bound{color:#dc2626;font-weight:bold;font-size:12px}
.basis-slack{color:#9ca3af;font-size:12px}
.msg-box{background:#fef2f2;border:1px solid #fecaca;color:#991b1b;padding:10px 12px;border-radius:6px;font-size:13px;line-height:1.5;white-space:pre-wrap}
.modal-overlay{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(15,23,42,.6);display:flex;justify-content:center;align-items:center;z-index:1000;padding:15px}
.modal-content{background:#fff;border-radius:12px;width:100%;max-width:920px;max-height:100%;display:flex;flex-direction:column;overflow:hidden}
.modal-header{display:flex;justify-content:space-between;align-items:center;padding:15px 20px;border-bottom:1px solid var(--border);background:#f8fafc}
.modal-body{padding:20px;overflow-y:auto;flex:1;min-height:0;font-size:14px;line-height:1.7;color:#334155}
.modal-footer{display:flex;padding:15px;border-top:1px solid var(--border);background:#f8fafc;gap:10px;flex-direction:column}
.close-btn{background:none;border:none;font-size:26px;cursor:pointer;color:#64748b}
.chat-user{background:#f3f4f6;border-radius:8px;padding:10px 15px;margin:15px 0 15px auto;width:fit-content;max-width:80%;text-align:left}
.chat-ai{background:#fff;border-radius:8px;padding:15px;margin:15px auto 15px 0;width:fit-content;max-width:95%;text-align:left;border:1px solid #f1f5f9;min-width:60px}
.quick-questions{display:flex;flex-wrap:wrap;gap:6px;padding:10px 15px;border-top:1px solid var(--border);background:#fafafa}
.quick-questions button{background:#fff;border:1px solid #ddd6fe;color:#6d28d9;padding:5px 10px;border-radius:14px;cursor:pointer;font-size:12px}
.cursor-blink{display:inline-block;width:6px;height:15px;background-color:var(--purple);animation:blink 1s step-end infinite;vertical-align:text-bottom;margin-left:2px}
@keyframes blink{50%{opacity:0}}
.modal-footer input[type=text],.modal-footer input[type=password]{flex:1;padding:8px 12px;border:1px solid #cbd5e1;border-radius:20px;outline:none;font-size:12px}
.modal-footer button{background:var(--purple);color:#fff;border:none;padding:8px 20px;border-radius:20px;cursor:pointer;font-weight:bold}
.ai-float-ball{position:fixed;bottom:30px;right:30px;width:56px;height:56px;background:linear-gradient(135deg,#a855f7,#6366f1);border-radius:50%;display:flex;justify-content:center;align-items:center;color:#fff;cursor:pointer;box-shadow:0 4px 12px rgba(139,92,246,.4);z-index:999}
.grid-2{display:grid;grid-template-columns:1fr;gap:16px}
@media(min-width:900px){.grid-2{grid-template-columns:1fr 1fr}.btn-orange{width:auto;padding:15px 50px}body{padding:20px}}
</style>
</head>
<body>
<header class="header">
  <div class="header-icon">
    <svg width="24" height="24" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19.428 15.428a2 2 0 00-1.022-.547l-2.387-.477a6 6 0 00-3.86.517l-.318.158a6 6 0 01-3.86.517L6.05 15.21a2 2 0 00-1.806.547M8 4h8l-1 1v5.172a2 2 0 00.586 1.414l5 5c1.26 1.26.367 3.414-1.415 3.414H4.828c-1.782 0-2.674-2.154-1.414-3.414l5-5A2 2 0 009 10.172V5L8 4z"></path></svg>
  </div>
  <h1 class="header-title">FKX 云端高级营养配方系统 · CPLEX 生产级</h1>
</header>

<div class="card">
  <div class="controls">
    <select id="recipeSelector" onchange="loadRecipe()"><option value="">-- 加载本地预设 --</option></select>
    <span style="color:#d1d5db;">|</span>
    <input type="file" id="ingFile" accept=".csv" class="hidden" onchange="handleFileSelect()">
    <input type="file" id="nutFile" accept=".csv" class="hidden" onchange="handleFileSelect()">
    <button class="btn-green" onclick="document.getElementById('ingFile').click()">1. 选原料CSV</button>
    <button class="btn-green" onclick="document.getElementById('nutFile').click()">2. 选营养CSV</button>
    <span id="uploadStatus" style="font-size:12px;color:#dc2626;font-weight:bold;margin-left:10px;"></span>
  </div>
</div>

<div class="card">
  <div class="summary-grid">
    <div class="summary-item"><div class="label">LP 最优总成本 (元/吨)</div><div class="val text-orange" id="displayCost">-</div></div>
    <div class="summary-item"><div class="label">圆整后成本 (元/吨)</div><div class="val" id="displayRoundedCost">-</div></div>
    <div class="summary-item"><div class="label">圆整损失 (元/吨)</div><div class="val" id="displayRoundLoss">-</div></div>
    <div class="summary-item"><div class="label">圆整验收</div><div class="val" id="displayRoundVerify">-</div></div>
    <div class="summary-item"><div class="label">鲁棒性最差达标率</div><div class="val" id="displayRobust">-</div></div>
    <div class="summary-item"><div class="label">可投产</div><div class="val" id="displayProduce">-</div></div>
    <div class="summary-item"><div class="label">求解模式</div><div class="val" id="displayMode" style="font-size:15px;">-</div></div>
  </div>
  <div class="flex gap-2 items-center mt-4" style="flex-wrap:wrap;">
    <button class="btn-purple" onclick="toggleAIModal()" id="aiBtn"><span id="aiBtnText">AI 深度解读</span></button>
    <button class="btn-blue" onclick="exportExcel()" id="exportBtn">导出 Excel</button>
    <span id="auxFlags" style="font-size:12px;color:#6b7280;margin-left:auto;"></span>
  </div>
</div>

<div class="grid-2">
  <div class="card">
    <h2 class="section-title">原料数据库 &amp; 配方结果</h2>
    <div class="table-wrapper"><table id="ingredientTable">
      <thead><tr><th>原料名称</th><th>价格(¥/t)</th><th>下限%</th><th>上限%</th><th>LP结果%</th><th>圆整后%</th><th>基状态</th></tr></thead>
      <tbody><tr><td colspan="7" style="color:#9ca3af;padding:20px;">请选择或上传配方数据</td></tr></tbody>
    </table></div>
  </div>
  <div class="card">
    <h2 class="section-title green">营养指标限制 &amp; 结果</h2>
    <div class="table-wrapper"><table id="nutrientTable">
      <thead><tr><th>营养素</th><th>下限</th><th>上限</th><th>实际值</th><th>状态</th><th>基状态</th></tr></thead>
      <tbody><tr><td colspan="6" style="color:#9ca3af;padding:20px;">请选择或上传配方数据</td></tr></tbody>
    </table></div>
  </div>
</div>

<div id="roundPanel" class="card hidden mt-4">
  <h2 class="section-title green">📋 圆整后验收（含悲观鲁棒边界）</h2>
  <div class="table-wrapper"><table id="roundVerifyTable">
    <thead><tr>
      <th>营养素</th><th>圆整实际</th><th>下限</th><th>上限</th>
      <th>悲观下限要求</th><th>悲观上限要求</th><th>悲观向下富余</th><th>悲观向上富余</th>
      <th>达标</th><th>贴边</th><th>向下富余(名义)</th><th>向上富余(名义)</th>
    </tr></thead><tbody></tbody>
  </table></div>
</div>

<div id="adjustPanel" class="card hidden mt-4">
  <h2 class="section-title green">🎯 数据调整建议（精确到字段与原值→建议值）</h2>
  <div class="table-wrapper"><table id="adjustTable">
    <thead><tr>
      <th>营养素</th><th>阻断方向</th><th>建议修改字段</th><th>当前原值</th><th>建议原值</th>
      <th>当前悲观富余</th><th>目标余量</th><th>替代方案</th><th>原料联动建议</th><th>联动提醒</th>
    </tr></thead><tbody></tbody>
  </table></div>
</div>

<div id="robustPanel" class="card hidden mt-4">
  <h2 class="section-title">🛡️ 鲁棒性测试（±3% 非对称扰动 × 50 场景）</h2>
  <div class="table-wrapper"><table id="robustTable">
    <thead><tr><th>营养素</th><th>达标场景数</th><th>总场景数</th><th>达标率</th><th>评价</th></tr></thead><tbody></tbody>
  </table></div>
</div>

<div id="infeasiblePanel" class="card hidden mt-4" style="border-color:#fecaca;">
  <h2 class="section-title red">⚠️ 模型不可行 · IIS 冲突信息</h2>
  <div id="infeasibleMessage" class="msg-box mt-2"></div>
</div>

<div class="mode-switch-card">
  <label class="mode-switch-label">
    <input type="checkbox" id="pessimisticMode" checked>
    <b style="color:#7c3aed;">悲观鲁棒模式</b>
    <span style="font-size:11px;color:#6b7280;">（按 ±3% 扰动安全边际求解；只有勾选后，“可投产”才会按严格标准判定）</span>
  </label>
</div>

<div class="flex justify-center mb-4">
  <button onclick="calculate()" id="calcBtn" class="btn-orange">运 行 计 算</button>
</div>

<div id="aiModal" class="modal-overlay hidden">
  <div class="modal-content">
    <div class="modal-header">
      <h3>🤖 DeepSeek 专家智能解读</h3>
      <div style="display:flex;gap:8px;align-items:center;">
        <button class="btn-mini" onclick="reAnalyze()">重新解读</button>
        <button class="btn-mini" onclick="minimizeAIModal()">—</button>
        <button class="close-btn" onclick="closeAIModal()">&times;</button>
      </div>
    </div>
    <div class="modal-body" id="aiContent"></div>
    <div class="quick-questions" id="quickQuestions">
      <button onclick="askQuick('配方是否最佳？请给出结论、核心紧约束、按理论降本额严格降序的降本路径')">配方是否最佳</button>
      <button onclick="askQuick('请逐项解释核心营养素下界影子价格及放宽极限')">解释核心影价</button>
      <button onclick="askQuick('请分析圆整验收和鲁棒性结果，是否需要调整')">圆整与鲁棒性</button>
      <button onclick="askQuick('如何调整数据才能达到投产标准？请给出具体数值')">精确调整数值</button>
    </div>
    <div class="modal-footer">
      <div style="display:flex;gap:8px;width:100%;">
        <input type="password" id="apiKeyInput" placeholder="必填：请输入您的 DeepSeek API Key (sk-...)" style="flex:1;">
        <button class="btn-mini" onclick="saveApiKey()">保存 Key</button>
      </div>
      <div style="display:flex;gap:10px;width:100%;">
        <input type="text" id="aiInput" placeholder="对配方分析有疑问？可以在这里继续追问..." onkeypress="handleEnter(event)">
        <button id="aiSendBtn" onclick="sendAIChat()">发送</button>
      </div>
    </div>
  </div>
</div>

<div id="aiFloatBall" class="ai-float-ball hidden" onclick="restoreAIModal()">🤖</div>

<script>
let ingredients=[], requirements=[], uploadedIngFile=null, uploadedNutFile=null, lastSolveResult=null, coreContextPrompt="";
let aiModalInitialized=false;
const EXTREME_THRESHOLD=100000;
function escapeHtml(s){return String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function renderMarkdown(t){try{if(window.marked)return marked.parse(t||'')}catch(e){}return '<pre>'+escapeHtml(t)+'</pre>'}
function toNumber(v,f=0){const n=Number(v);return Number.isFinite(n)?n:f}
function fmtValue(v,d=3){if(v==null||v=='-')return '-';const n=Number(v);return Number.isFinite(n)?n.toFixed(d):String(v)}
function formatPrice(v){if(v==null||v=='-')return '-';if(typeof v==='string')return v;const n=Number(v);if(!Number.isFinite(n))return String(v);if(n>=EXTREME_THRESHOLD)return '≈∞';if(n<=-EXTREME_THRESHOLD)return '-≈∞';return n}
function fmtAllow(v){if(v==null||v=='-')return '-';if(typeof v==='string')return v;const n=Number(v);return Number.isFinite(n)?n.toFixed(4):String(v)}
function basisClass(l){if(!l||l==='-')return 'text-gray';if(l==='基')return 'basis-basic';if(l==='在下界'||l==='紧下界'||l==='在上界'||l==='紧上界')return 'basis-bound';if(l==='松弛')return 'basis-slack';if(l==='固定')return 'text-blue';return 'text-gray'}

window.onload=async()=>{
  const saved=localStorage.getItem('deepseek_api_key');
  if(saved)document.getElementById('apiKeyInput').value=saved;
  try{
    const res=await fetch('/api/files'); const data=await res.json();
    const sel=document.getElementById('recipeSelector');
    (data.recipes||[]).forEach(r=>{const o=document.createElement('option');o.value=r;o.innerText=r;sel.appendChild(o)});
  }catch(e){}
};
function saveApiKey(){const k=document.getElementById('apiKeyInput').value.replace(/\s+/g,'');if(k){localStorage.setItem('deepseek_api_key',k);alert('API Key 已保存！')}else{localStorage.removeItem('deepseek_api_key');alert('已清除 Key')}}
function handleFileSelect(){const ing=document.getElementById('ingFile'),nut=document.getElementById('nutFile');if(ing.files.length)uploadedIngFile=ing.files[0];if(nut.files.length)uploadedNutFile=nut.files[0];if(uploadedIngFile)document.getElementById('uploadStatus').innerText='原料已选✅ ';if(uploadedNutFile)document.getElementById('uploadStatus').innerText+='营养已选✅';if(uploadedIngFile&&uploadedNutFile)uploadData()}
function uploadData(){const fd=new FormData();fd.append('ing_file',uploadedIngFile);fd.append('nut_file',uploadedNutFile);document.getElementById('uploadStatus').innerText='正在解析...';const xhr=new XMLHttpRequest();xhr.open('POST','/api/upload',true);xhr.onload=function(){if(xhr.status===200){try{const d=JSON.parse(xhr.responseText);if(d.status==='success'){processLoadedData(d);document.getElementById('uploadStatus').innerText='✅ 上传成功';uploadedIngFile=uploadedNutFile=null}else{alert('解析失败: '+(d.message||''));document.getElementById('uploadStatus').innerText='❌ 上传失败'}}catch(e){alert('解析异常')}}else alert('服务器错误: '+xhr.status)};xhr.onerror=function(){alert('网络请求失败！')};xhr.send(fd)}
async function loadRecipe(){const name=document.getElementById('recipeSelector').value;if(!name)return;try{const res=await fetch('/api/load',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({recipe_name:name})});const d=await res.json();if(d.status==='success'){processLoadedData(d);document.getElementById('uploadStatus').innerText='✅ 预设加载成功'}else alert('加载失败: '+(d.message||''))}catch(e){alert('请求失败: '+e.message)}}
function resetAIState(){aiModalInitialized=false;const c=document.getElementById('aiContent');if(c)c.innerHTML='';}
function hidePanelAndClear(panelId, tbodySelector){
  const p=document.getElementById(panelId);
  if(p) p.classList.add('hidden');
  const t=document.querySelector(tbodySelector);
  if(t) t.innerHTML='';
}
function processLoadedData(data){
  ingredients=(data.ingredients||[]).map(i=>({name:i['原料名称'],price:toNumber(i['价格'],0),min_limit:toNumber(i['用量下限%'],0),max_limit:toNumber(i['用量上限%'],100),...i}));
  requirements=(data.requirements||[]).map(r=>({label:r['营养素'],min:toNumber(r['下限'],0),max:toNumber(r['上限'],1e9),...r}));
  renderTables();
  hidePanelAndClear('roundPanel', '#roundVerifyTable tbody');
  hidePanelAndClear('adjustPanel', '#adjustTable tbody');
  hidePanelAndClear('robustPanel', '#robustTable tbody');
  const infP=document.getElementById('infeasiblePanel'); if(infP) infP.classList.add('hidden');
  ['displayCost','displayRoundedCost','displayRoundLoss','displayRoundVerify','displayRobust','displayProduce','displayMode'].forEach(id=>document.getElementById(id).innerText='-');
  lastSolveResult=null; coreContextPrompt="";
  resetAIState(); closeAIModal();
}
function renderTables(){
  document.querySelector('#ingredientTable tbody').innerHTML=ingredients.map((ing,i)=>`<tr><td style="text-align:left;font-weight:500;">${escapeHtml(ing.name)}</td><td><input type="number" step="1" value="${ing.price}" onchange="ingredients[${i}].price=parseFloat(this.value)"></td><td><input type="number" step="0.1" value="${ing.min_limit}" onchange="ingredients[${i}].min_limit=parseFloat(this.value)"></td><td><input type="number" step="0.1" value="${ing.max_limit}" onchange="ingredients[${i}].max_limit=parseFloat(this.value)"></td><td id="res-ing-${i}" class="text-gray">-</td><td id="rounded-ing-${i}" class="text-blue">-</td><td id="basis-ing-${i}" class="text-gray">-</td></tr>`).join('');
  document.querySelector('#nutrientTable tbody').innerHTML=requirements.map((req,i)=>`<tr><td style="text-align:left;font-weight:500;">${escapeHtml(req.label)}</td><td><input type="number" step="0.01" value="${req.min}" onchange="requirements[${i}].min=parseFloat(this.value)"></td><td><input type="number" step="0.01" value="${req.max}" onchange="requirements[${i}].max=parseFloat(this.value)"></td><td id="res-req-${i}" class="text-blue">-</td><td id="res-status-${i}">-</td><td id="basis-req-${i}" class="text-gray">-</td></tr>`).join('');
}
function buildPayload(){return{ingredients:ingredients.map(i=>{const o={"原料名称":i.name,"价格":i.price,"用量下限%":i.min_limit,"用量上限%":i.max_limit};requirements.forEach(r=>o[r.label]=i[r.label]);return o}),requirements:requirements.map(r=>({"营养素":r.label,"下限":r.min,"上限":r.max})),pessimistic_mode:document.getElementById('pessimisticMode').checked}}
async function calculate(){
  if(!ingredients.length)return alert('请先加载数据');
  const btn=document.getElementById('calcBtn');btn.innerText='计算中...';btn.disabled=true;
  try{
    const res=await fetch('/api/solve',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(buildPayload())});
    const data=await res.json();lastSolveResult=data;
    if(data.status==='success'){
      document.getElementById('infeasiblePanel').classList.add('hidden');
      document.getElementById('displayCost').innerText=toNumber(data.total_cost).toFixed(2);
      document.getElementById('displayRoundedCost').innerText=data.rounded_cost!=null?Number(data.rounded_cost).toFixed(2):'-';
      document.getElementById('displayRoundLoss').innerText=data.round_loss!=null?Number(data.round_loss).toFixed(2):'-';
      const rv=data.round_verified_ok?'✅ 通过':(data.round_verified_tol_ok?'⚠️ 容差内':'❌ 未通过');
      const rvEl=document.getElementById('displayRoundVerify');rvEl.innerText=rv;
      rvEl.className='val '+(data.round_verified_ok?'text-green':(data.round_verified_tol_ok?'text-orange':'text-red'));
      const rw=toNumber(data.robustness_worst)*100;const rb=document.getElementById('displayRobust');rb.innerText=rw.toFixed(0)+'%';rb.className='val '+(rw>=95?'text-green':(rw>=80?'text-orange':'text-red'));
      const pr=document.getElementById('displayProduce');pr.innerText=data.can_produce?'✅ 是':'❌ 否';pr.className='val '+(data.can_produce?'text-green':'text-red');
      document.getElementById('displayMode').innerText=data.pessimistic_mode?'悲观鲁棒':'名义';
      document.getElementById('auxFlags').innerText=data.aux_flags?'辅料: '+data.aux_flags:'';
      (data.recipe||[]).forEach(it=>{const idx=ingredients.findIndex(i=>i.name===it['原料名称']);if(idx>=0){document.getElementById(`res-ing-${idx}`).innerText=fmtValue(it['配方比例%'],4)+'%';document.getElementById(`rounded-ing-${idx}`).innerText=fmtValue(it['圆整后%'],4)+'%';document.getElementById(`basis-ing-${idx}`).innerText=it['基状态']||'-'}});
      (data.nutrients||[]).forEach(it=>{const idx=requirements.findIndex(r=>r.label===it['营养素']);if(idx>=0){document.getElementById(`res-req-${idx}`).innerText=fmtValue(it['实际值'],3);document.getElementById(`res-status-${idx}`).innerText=it['名义状态'];document.getElementById(`basis-req-${idx}`).innerText=it['名义基状态']||'-'}});

      if(data.round_verify && data.round_verify.length){
        const isP=!!data.pessimistic_mode;
        document.querySelector('#roundVerifyTable tbody').innerHTML=data.round_verify.map(r=>`<tr>
          <td style="text-align:left">${escapeHtml(r['营养素'])}</td><td>${fmtValue(r['实际值'],4)}</td><td>${fmtValue(r['下限'],4)}</td><td>${fmtValue(r['上限'],4)}</td>
          <td>${isP?fmtValue(r['悲观下限要求'],6):'-'}</td><td>${isP?fmtValue(r['悲观上限要求'],6):'-'}</td>
          <td>${isP?fmtValue(r['悲观向下富余'],6):'-'}</td><td>${isP?fmtValue(r['悲观向上富余'],6):'-'}</td>
          <td>${escapeHtml(r['达标'])}</td><td>${escapeHtml(r['贴边'])}</td>
          <td>${fmtValue(r['向下富余'],4)}</td><td>${fmtValue(r['向上富余'],4)}</td></tr>`).join('');
        document.getElementById('roundPanel').classList.remove('hidden');
      } else {
        hidePanelAndClear('roundPanel', '#roundVerifyTable tbody');
      }

      if(data.adjust_suggestions && data.adjust_suggestions.length){
        document.querySelector('#adjustTable tbody').innerHTML=data.adjust_suggestions.map(x=>`<tr>
          <td>${escapeHtml(x['营养素'])}</td><td>${escapeHtml(x['阻断方向'])}</td><td>${escapeHtml(x['建议修改字段'])}</td>
          <td>${escapeHtml(x['当前原值'])}</td><td class="text-orange">${escapeHtml(x['建议原值'])}</td>
          <td>${escapeHtml(x['当前悲观富余'])}</td><td>${escapeHtml(x['目标余量'])}</td>
          <td style="text-align:left;white-space:normal">${escapeHtml(x['替代方案'])}</td>
          <td style="text-align:left;white-space:normal">${escapeHtml(x['原料联动建议'])}</td>
          <td style="text-align:left;white-space:normal">${escapeHtml(x['联动提醒'])}</td></tr>`).join('');
        document.getElementById('adjustPanel').classList.remove('hidden');
      } else {
        hidePanelAndClear('adjustPanel', '#adjustTable tbody');
      }

      if(data.robustness && data.robustness.length){
        document.querySelector('#robustTable tbody').innerHTML=data.robustness.map(r=>`<tr><td>${escapeHtml(r['营养素'])}</td><td>${r['达标场景数']}</td><td>${r['总场景数']}</td><td>${(r['达标率']*100).toFixed(0)}%</td><td>${escapeHtml(r['评价'])}</td></tr>`).join('');
        document.getElementById('robustPanel').classList.remove('hidden');
      } else {
        hidePanelAndClear('robustPanel', '#robustTable tbody');
      }

      resetAIState();
      generateCoreContext(data);
      if(!document.getElementById('aiModal').classList.contains('hidden')) await showAIAnalysis(true);
    } else {
      document.getElementById('infeasibleMessage').textContent=data.message||'模型不可行';
      document.getElementById('infeasiblePanel').classList.remove('hidden');
    }
  }catch(e){alert('计算失败: '+e.message)}finally{btn.innerText='运 行 计 算';btn.disabled=false}
}

function generateCoreContext(result){
  if(!result||result.status!=='success'){coreContextPrompt='[背景] 状态: 模型不可行。';return}
  const roundedIngs=(result.recipe||[]).filter(r=>toNumber(r['圆整后%'],0)>0.0001);
  const ingLines=roundedIngs.map(r=>`${r['原料名称']} ${fmtValue(r['圆整后%'],2)}%`).join('、')||'无';
  const nutLines=(result.nutrients||[]).map(n=>`${n['营养素']}(实际=${fmtValue(n['实际值'],4)},名义状态=${n['名义状态']},基状态=${n['名义基状态']},下界影价=${fmtValue(n['下界影子价格'],4)},上界影价=${fmtValue(n['上界影子价格'],4)})`).join('；');
  const adjustLines=(result.adjust_suggestions||[]).map((x,i)=>`${i+1}. ${x['营养素']}：${x['建议修改字段']} 原值 ${x['当前原值']} → 建议 ${x['建议原值']}（当前悲观富余=${x['当前悲观富余']}，目标余量=${x['目标余量']}；${x['替代方案']}；原料建议：${x['原料联动建议']}；注意：${x['联动提醒']}）`).join('\n');
  const fails=(result.round_verify||[]).filter(r=>r['达标']!=='✅');
  const tpAdj = (result.adjust_suggestions||[]).find(x=>x['营养素']==='总磷');
  const tpDynamicRule = tpAdj
    ? `总磷当前贴上限：禁止建议单独上调磷酸氢钙；请直接引用【系统预计算的精确数据调整建议】中总磷条目的“建议原值”及“联动提醒”里的总磷上限动态值（基于磷酸氢钙当前建议步长与含磷量计算），或降低高磷原料。`
    : `总磷当前贴上限：禁止建议单独上调磷酸氢钙；如未提供动态建议，请降高磷原料或降磷酸氢钙。`;

  const forced = result.forced_bound_ingredients || [];
  const forcedLines = forced.length
    ? forced.map(f=>`${f['原料名称']}（下限${f['下限%']}%，上限${f['上限%']}%，当前配方${f['当前配方%']}%，递减成本RC=${f['递减成本']}元/吨/百分点，下限允许减少=${f['下限允许减少']}，下限允许增加=${f['下限允许增加']}，上限允许减少=${f['上限允许减少']}，上限允许增加=${f['上限允许增加']}，当前基不变理论降本=${f['当前基不变理论降本']}；${f['说明']}）`).join('；')
    : '无';
  const nearUb = result.nutrient_near_ub || [];
  const nearUbLines = nearUb.length
    ? nearUb.map(n=>`${n['营养素']}(圆整后实际值=${fmtValue(n['圆整后实际值'],4)},上限=${fmtValue(n['上限'],4)},圆整后实际/上限=${n['实际/上限']},悲观向上富余=${n['悲观向上富余']},贴边=${n['贴边']})`).join('；')
    : '无';
  const tightList = result.tight_items || [];

  coreContextPrompt=
    `[背景] 状态: 已求得最优解。\n`+
    `求解模式: ${result.pessimistic_mode?'悲观鲁棒':'名义'}；LP总成本=${result.total_cost}；圆整后=${result.rounded_cost}；圆整损失=${result.round_loss}。\n`+
    `圆整验收: ${result.round_verified_ok?'通过':(result.round_verified_tol_ok?'容差内':'未通过')}；鲁棒性最差=${(result.robustness_worst*100).toFixed(0)}%；可投产=${result.can_produce?'是':'否'}。\n`+
    `【圆整后配方构成（必须逐项完整列出，含微量原料，禁止遗漏或编造）】：${ingLines}。\n`+
    `【营养指标摘要】：${nutLines}。\n`+
    `【贴边项（需复核称量/检测误差）】：${tightList.join('、') || '无'}\n`+
    `【强制原料与副作用（必须主动提及）】：${forcedLines}\n`+
    `【营养素接近上限（必须主动提及适口性/工艺风险）】：${nearUbLines}\n`+
    `未严格通过项: ${fails.map(r=>`${r['营养素']}(达标=${r['达标']},圆整实际=${r['实际值']},悲观向下富余=${r['悲观向下富余']},悲观向上富余=${r['悲观向上富余']})`).join('；')||'无'}\n`+
    `【系统预计算的精确数据调整建议（必须逐字引用，禁止只给方向）】\n${adjustLines||'无'}\n`+
    `【强制规则】\n`+
    `1. 回答“如何调整数据达到投产标准”时，必须直接列出以上“字段 原值→建议值”的具体数值，并说明目标余量。\n`+
    `2. 禁止只给“上调/下调”方向而不给数值。\n`+
    `3. 禁止建议用石粉提高可利用磷（石粉不含磷）。\n`+
    `4. ${tpDynamicRule}\n`+
    `5. 配方构成必须严格按【圆整后配方构成】逐项列出全部圆整后>0的原料（含微量原料），禁止编造或省略。\n`+
    `6. 贴边≠阻断；阻断唯一营养侧原因是圆整验收达标≠✅。\n`+
    `7. 诊断余量必须引用悲观富余，不得用名义富余。\n`+
    `8. 输出禁止使用 Markdown 表格，只用无序列表。\n`+
    `9. 回答“配方是否最佳”时，必须使用限定语“在当前约束体系（含强制原料下限、总磷上限、可利用磷下限等）下”，不得用无限定词的“最佳可行配方”；若【强制原料与副作用】非空，必须说明其对成本的影响（RC×强制用量增量）并给出可选放宽路径；不得在强制原料仍卡下限时建议直接下调该原料比例，必须先放宽下限。\n`+
    `10. 若【营养素接近上限】非空（如盐实际/上限≥90%），必须在回答中主动列出并提示适口性/工艺风险；若【贴边项】非空，必须主动列出并提示复核称量/检测误差；不得遗漏。\n`+
    `11. 若强制原料（如下限>0且RC>5 的原料）存在，禁止声称“无需再调整即可投产”，必须提示“当前成本含强制原料溢价，可选放宽其下限以进一步降本”，并如实给出RC与允许减少量。\n`+
    `12. 强制原料降本必须受灵敏度“允许减少/增加”约束：保持当前基不变的理论降本只能按“下限允许减少×RC”估算；禁止用 RC×完整下限值（如1.3%）线性外推到远大于“下限允许减少”的数值（例如下限允许减少=0.0185时，最多省RC×0.0185，不是RC×1.3）；若要大幅下调，必须说明需放宽下限并重解复验，不可直接给线性外推降本。\n`+
    `13. 【营养素接近上限】里的“圆整后实际值/上限/实际/上限”均为圆整后口径；【营养指标摘要】里的“实际=”为名义/LP解口径；回答时必须标明口径，不得把名义实际与圆整后比例混用（例如盐名义实际0.4825与圆整后实际0.476不是同一个数，0.952是0.476/0.5）。`;
}

async function exportExcel(){if(!ingredients.length)return alert('没有数据');const btn=document.getElementById('exportBtn');btn.innerText='生成中...';btn.disabled=true;try{const res=await fetch('/api/export',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(buildPayload())});if(res.ok){const blob=await res.blob();const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='feed_formula_report.xlsx';a.click()}else alert('导出失败')}catch(e){alert(e.message)}finally{btn.innerText='导出 Excel';btn.disabled=false}}

function toggleAIModal(){
  const m=document.getElementById('aiModal');
  if(m.classList.contains('hidden')){
    const ball=document.getElementById('aiFloatBall');
    if(!ball.classList.contains('hidden')){
      restoreAIModal();
    } else {
      showAIAnalysis(false);
    }
  } else closeAIModal();
}
function closeAIModal(){
  document.getElementById('aiModal').classList.add('hidden');
  document.getElementById('aiFloatBall').classList.add('hidden');
  document.getElementById('aiBtnText').innerText='AI 深度解读';
}
function minimizeAIModal(){
  document.getElementById('aiModal').classList.add('hidden');
  document.getElementById('aiFloatBall').classList.remove('hidden');
  document.getElementById('aiBtnText').innerText='AI 深度解读';
}
function restoreAIModal(){
  document.getElementById('aiFloatBall').classList.add('hidden');
  showAIAnalysis(false);
}
async function showAIAnalysis(forceReset=false){
  if(!lastSolveResult)return alert('请先运行计算');
  document.getElementById('aiModal').classList.remove('hidden');
  document.getElementById('aiFloatBall').classList.add('hidden');
  const c=document.getElementById('aiContent');
  if(forceReset || !aiModalInitialized){
    c.innerHTML='<div class="chat-ai" id="currentAiChat"></div>';
    const md=generateLocalAnalysis(lastSolveResult);
    document.getElementById('currentAiChat').innerHTML=renderMarkdown(md);
    generateCoreContext(lastSolveResult);
    aiModalInitialized=true;
  } else {
    generateCoreContext(lastSolveResult);
  }
}
function reAnalyze(){
  if(!lastSolveResult)return alert('请先运行计算');
  showAIAnalysis(true);
}
function generateLocalAnalysis(r){if(!r||r.status!=='success')return '### ⚠️ 模型不可行';let md=`### 📊 配方深度分析\n`;md+=`- LP成本：${r.total_cost}；圆整：${r.rounded_cost}；可投产：${r.can_produce?'✅':'❌'}\n`;return md}
function askQuick(t){document.getElementById('aiInput').value=t;sendAIChat()}
function handleEnter(e){if(e.key==='Enter'){e.preventDefault();sendAIChat()}}
async function sendAIChat(){
  const input=document.getElementById('aiInput'),btn=document.getElementById('aiSendBtn'),msg=input.value.trim();
  if(!msg||!lastSolveResult)return;
  aiModalInitialized=true;
  const content=document.getElementById('aiContent');
  const ud=document.createElement('div');ud.className='chat-user';ud.textContent=msg;content.appendChild(ud);input.value='';
  const ad=document.createElement('div');ad.className='chat-ai';ad.innerHTML='<span class="cursor-blink"></span>';content.appendChild(ad);
  btn.disabled=true;
  const apiKey=(document.getElementById('apiKeyInput').value||localStorage.getItem('deepseek_api_key')||'').replace(/\s+/g,'');
  if(!apiKey){ad.innerHTML=renderMarkdown('⚠️ 请先输入 API Key');btn.disabled=false;return}
  const messages=[{role:'system',content:'你是饲料配方与线性规划专家。必须逐字引用用户背景中的系统预计算精确调整建议数值；禁止只给方向；禁止石粉提磷；禁止总磷贴上限时单独增磷酸氢钙；配方构成必须完整列出圆整后>0的所有原料；禁止使用 Markdown 表格，只用无序列表；必须遵守背景中的“强制规则”全部条款。'},{role:'user',content:coreContextPrompt+'\n\n[用户问题] '+msg}];
  try{
    const res=await fetch('/api/ai-chat-stream',{method:'POST',headers:{'Content-Type':'application/json','Accept':'text/event-stream'},body:JSON.stringify({messages,api_key:apiKey,max_tokens:8192})});
    const reader=res.body.getReader(),dec=new TextDecoder();let buf='',md='';
    while(true){const {done,value}=await reader.read();if(done)break;buf+=dec.decode(value,{stream:true});const parts=buf.split(/\r?\n\r?\n/);buf=parts.pop()||'';for(const p of parts){const line=p.trim();if(!line.startsWith('data:'))continue;const ds=line.slice(5).trim();if(!ds||ds==='[DONE]')continue;try{const d=JSON.parse(ds);if(d.error){md+='\n\n⚠️ '+d.error}else if(d.content){md+=d.content;ad.innerHTML=renderMarkdown(md)}}catch(e){}}}
    if(!md.trim())ad.innerHTML=renderMarkdown('⚠️ 未返回内容');
  }catch(e){ad.innerHTML=renderMarkdown('⚠️ 请求失败：'+e.message)}
  finally{btn.disabled=false;content.scrollTop=content.scrollHeight}
}
</script>
</body></html>
"""


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", "8000"))
    uvicorn.run(app, host="0.0.0.0", port=port, log_level="info", timeout_keep_alive=75)