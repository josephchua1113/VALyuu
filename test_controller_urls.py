"""
Tests for controller_urls.py.  Run:  python -m unittest -v test_controller_urls

Self-contained: the sample Java code is written to a temporary folder, and the end-to-end
test starts a local stand-in for Bitbucket Server (the REST repo list plus real git over
HTTP through `git http-backend`, both checking the token). Needs git on PATH.
"""
import contextlib
import io
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
import unittest
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import controller_urls as cu

# =============================================================================
# Sample Java code
# =============================================================================

SAMPLE = {
    "src/main/java/com/acme/common/ApiPaths.java": """
package com.acme.common;

public final class ApiPaths {
    public static final String API = "/api";
    public static final String V1 = API + "/v1";
    public static final String USERS = V1 + "/users";
    private String notAConstant = "/ignored";
}
""",
    "src/main/java/com/acme/api/UserController.java": """
package com.acme.api;

import com.acme.common.ApiPaths;
import com.acme.service.UserService;
import com.acme.dto.User;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

/** Handles users. @GetMapping("/fake-in-javadoc") must be ignored. */
@RestController
@RequestMapping(ApiPaths.USERS)
public class UserController {
    private static final Logger log = LoggerFactory.getLogger(UserController.class);
    private static final String BY_ID = "/{id}";
    private final UserService userService;
    private final UserMapper mapper;

    public UserController(UserService userService, UserMapper mapper) {
        this.userService = userService;
        this.mapper = mapper;
    }

    @GetMapping(BY_ID)
    public UserResponse get(@PathVariable("id") Long id) {
        log.info("get {}", id);
        String s = "userService.delete(1); { }";   // a call inside a string is not a call
        // userService.findAll();                  // nor inside a comment
        User user = userService.find(id);
        return mapper.toResponse(user);
    }

    @PostMapping
    public ResponseEntity<UserResponse> create(@Valid @RequestBody CreateUserRequest request) {
        User saved = this.userService.create(request);
        UserResponse body = mapper.toResponse(saved);
        return ResponseEntity.ok(body);
    }

    @GetMapping
    public List<UserResponse> list() {
        return userService.findAll()
                .stream()
                .map(mapper::toResponse)
                .collect(Collectors.toList());
    }

    @GetMapping("/search")
    public List<UserResponse> search(@RequestParam(value = "q", required = false) String query,
                                     @RequestHeader("X-Tenant") String tenant) {
        return helper(query);
    }

    private List<UserResponse> helper(String q) {
        return userService.search(q);
    }

    @DeleteMapping(BY_ID)
    public void delete(@PathVariable Long userId) {
        userService.delete(userId);
    }
}
""",
    "src/main/java/com/acme/api/UserMapper.java": """
package com.acme.api;

import com.acme.dto.User;

@Component
public class UserMapper {
    public UserResponse toResponse(User u) {
        return new UserResponse(u.getId(), u.getName());
    }
}
""",
    "src/main/java/com/acme/service/UserService.java": """
package com.acme.service;

import com.acme.dto.User;

public interface UserService {
    User find(Long id);
    User find(String email);
    User create(CreateUserRequest request);
    List<User> findAll();
    List<UserResponse> search(String q);
    void delete(Long id);
}
""",
    "src/main/java/com/acme/service/BaseService.java": """
package com.acme.service;

import com.acme.util.AuditLog;

public abstract class BaseService {
    protected void audit(String action) {
        AuditLog.write(action);
    }
}
""",
    "src/main/java/com/acme/service/impl/UserServiceImpl.java": """
package com.acme.service.impl;

import com.acme.service.BaseService;
import com.acme.service.UserService;
import com.acme.repo.UserRepository;
import com.acme.client.AuditClient;
import com.acme.notify.NotificationService;
import com.acme.util.Strings2;
import com.acme.dto.User;
import static com.acme.util.Strings2.normalize;

@Service
@RequiredArgsConstructor
public class UserServiceImpl extends BaseService implements UserService {
    private final UserRepository userRepository;
    private final AuditClient auditClient;
    private final NotificationService notificationService;
    private final Map<Long, User> cache = new HashMap<>();

    @Override
    public User find(Long id) {
        User cached = cache.get(id);
        return userRepository.findById(id).orElseThrow(() -> new NotFoundException(id));
    }

    @Override
    public User find(String email) {
        return userRepository.findByEmail(normalize(email));
    }

    @Override
    @Transactional
    public User create(CreateUserRequest request) {
        validate(request);
        User user = new User();
        user.setName(request.getName());
        User saved = userRepository.save(user);
        auditClient.record("create", saved.getId());
        notificationService.notify(saved);
        audit("create");
        return saved;
    }

    @Override
    public List<User> findAll() {
        return userRepository.findAll();
    }

    @Override
    public List<UserResponse> search(String q) {
        return retry(q, 3);
    }

    private List<UserResponse> retry(String q, int left) {
        if (left == 0) {
            return List.of();
        }
        return retry(q, left - 1);
    }

    @Override
    public void delete(Long id) {
        userRepository.deleteById(id);
        super.audit("delete");
    }

    private void validate(CreateUserRequest r) {
        if (Strings2.isBlank(r.getName())) {
            throw new IllegalArgumentException("name");
        }
    }
}
""",
    "src/main/java/com/acme/repo/UserRepository.java": """
package com.acme.repo;

import com.acme.dto.User;
import org.springframework.data.jpa.repository.JpaRepository;

public interface UserRepository extends JpaRepository<User, Long> {
    User findByEmail(String email);
}
""",
    "src/main/java/com/acme/client/AuditClient.java": """
package com.acme.client;

import org.springframework.web.client.RestTemplate;

@Component
public class AuditClient {
    private final RestTemplate restTemplate;

    public AuditClient(RestTemplate restTemplate) {
        this.restTemplate = restTemplate;
    }

    public void record(String action, Long id) {
        restTemplate.postForObject("/audit", action, Void.class);
    }
}
""",
    "src/main/java/com/acme/notify/NotificationService.java": """
package com.acme.notify;

import com.acme.dto.User;

public interface NotificationService {
    void notify(User user);
}
""",
    "src/main/java/com/acme/notify/EmailNotificationService.java": """
package com.acme.notify;

import com.acme.dto.User;
import org.springframework.mail.javamail.JavaMailSender;

@Service
public class EmailNotificationService implements NotificationService {
    private JavaMailSender mailSender;

    public void notify(User user) {
        mailSender.send(buildMessage(user));
    }

    private Object buildMessage(User user) {
        return null;
    }
}
""",
    "src/main/java/com/acme/notify/SmsNotificationService.java": """
package com.acme.notify;

import com.acme.dto.User;

public class SmsNotificationService implements NotificationService {
    private SmsGateway smsGateway;

    @Override
    public void notify(User user) {
        smsGateway.send(user.getPhone(), "hi");
    }
}
""",
    "src/main/java/com/acme/util/Strings2.java": """
package com.acme.util;

public final class Strings2 {
    public static String normalize(String s) {
        return s.trim().toLowerCase();
    }

    public static boolean isBlank(String s) {
        return s == null || s.isEmpty();
    }
}
""",
    "src/main/java/com/acme/util/AuditLog.java": """
package com.acme.util;

public class AuditLog {
    public static void write(String action) {
        System.out.println(action);
    }
}
""",
    "src/main/java/com/acme/dto/User.java": """
package com.acme.dto;

public class User {
    private Long id;
    private String name;
    private String phone;

    public Long getId() { return id; }
    public String getName() { return this.name; }
    public void setName(String name) { this.name = name; }
    public String getPhone() { return phone; }
}
""",
    "src/main/java/com/acme/other/UserService.java": """
package com.acme.other;

// Same simple name as com.acme.service.UserService; must never be picked for UserController
public class UserService {
    public Object find(Long id) {
        return WrongTarget.call();
    }
}
""",
    "src/main/java/com/acme/api/AccountController.java": """
package com.acme.api;

@RestController
@RequestMapping("/accounts")
public class AccountController {

    @GetMapping
    public ResponseEntity<Page<AccountResponse>> search(
            @RequestParam(value = "q", required = false) String query,
            @RequestParam int page,
            @RequestHeader("X-Tenant-Id") final String tenant,
            Pageable pageable) {
        return null;
    }

    @PostMapping("/{accountId}/transfers")
    public Mono<TransferResponse> transfer(@PathVariable String accountId,
                                           @Valid @RequestBody TransferRequest request) {
        return null;
    }

    @PostMapping(value = "/upload", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public void upload(@RequestPart("file") MultipartFile file) { }

    @RequestMapping(value = {"/{id}", "/by-number/{number}"}, method = {RequestMethod.PUT, RequestMethod.PATCH})
    public void update(@PathVariable(required = false) String id,
                       @PathVariable(name = "number", required = false) String number) { }

    @GetMapping("/generic")
    public <T extends Serializable> List<Map<String, T>> generic(@RequestBody Map<String, List<Long>> body) {
        return null;
    }
}
""",
    "src/main/java/com/acme/api/BrokenController.java": """
package com.acme.api;

@RestController
@RequestMapping("/broken/")
public class BrokenController {
    @GetMapping("/a//b") public void doubleSlash() {}
    @GetMapping("/with space") public void space() {}
    @GetMapping("/items/{id") public void unbalanced() {}
    @GetMapping("/trailing/") public void trailing() {}
    @GetMapping("/orders/{orderId}/lines/{lineId}") public void missingVar(@PathVariable String orderId) {}
    @GetMapping("/dup/{x}") public void dupOne(@PathVariable String x) {}
    @GetMapping("/dup/{y}") public void dupTwo(@PathVariable String y) {}
    @GetMapping(Missing.CONST + "/z") public void unresolved() {}
    @GetMapping("/re/{id:\\\\d+}") public void regexVar(@PathVariable Long id) {}
    @GetMapping("/map/{a}/{b}") public void mapVars(@PathVariable Map<String, String> vars) {}
}
""",
    "src/main/java/com/acme/api/HealthController.java": """
package com.acme.api;

@Path("/health")
public class HealthController {
    @GET
    public String status() { return "ok"; }
}
""",
    "web/src/UserController.ts": "export class UserController { }\n",
    "README.md": "sample\n",
}


def write_sample(root: Path, files=SAMPLE) -> Path:
    for rel, text in files.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text.lstrip("\n"), encoding="utf-8")
    return root


def chain_of(analysis, label):
    """[(depth, callee, kind, note)] for the endpoint function `label`."""
    for method, _eps, rows in analysis.chains:
        if method.label == label:
            return [(r.depth, r.callee, r.kind, r.note) for r in rows]
    raise AssertionError(f"no chain for {label}")


# =============================================================================
# Reading an .xlsx back with the standard library
# =============================================================================

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def read_xlsx(path: Path):
    def col_index(ref):
        letters = re.match(r"[A-Z]+", ref).group()
        n = 0
        for ch in letters:
            n = n * 26 + ord(ch) - 64
        return n - 1

    sheets, extras = {}, {}
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        names = [s.get("name") for s in wb.find("m:sheets", NS)]
        for i, name in enumerate(names, 1):
            root = ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))
            rows = []
            for row in root.find("m:sheetData", NS):
                values = {}
                for c in row:
                    if c.get("t") == "inlineStr":
                        text = "".join(t.text or "" for t in c.iter(f"{{{NS['m']}}}t"))
                        text = re.sub(r"_x([0-9A-F]{4})_", lambda m: chr(int(m.group(1), 16)), text)
                        values[col_index(c.get("r"))] = text
                    else:
                        values[col_index(c.get("r"))] = int(c.find("m:v", NS).text)
                width = max(values) + 1 if values else 0
                rows.append([values.get(k, "") for k in range(width)])
            header = rows[0]
            sheets[name] = [dict(zip(header, r + [""] * (len(header) - len(r)))) for r in rows[1:]]
            extras[name] = {"frozen": root.find(".//m:pane", NS) is not None,
                            "filter": root.find("m:autoFilter", NS) is not None, "header": header}
    return names, sheets, extras


# =============================================================================
# Unit tests: analysis
# =============================================================================

class AnalysisTests(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="cu-unit"))
        cls.root = write_sample(cls.tmp / "repo")
        cls.analysis = cu.analyze_repository(cls.root, "Controller", 6)
        cls.by_function = {}
        for e in cls.analysis.endpoints:
            cls.by_function.setdefault(f"{e.class_name}.{e.function}", []).append(e)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_mask_keeps_positions(self):
        src = 'a = "x//y\\"z"; /* c\n{ */ char q = \'"\'; // end {\nString t = """\n  {\n""";'
        masked = cu.mask_source(src)
        self.assertEqual(len(masked), len(src))
        self.assertEqual(masked.count("\n"), src.count("\n"))
        self.assertNotIn("{", masked)
        self.assertNotIn("x//y", masked)

    def test_controller_files_found(self):
        self.assertEqual([Path(f).name for f in self.analysis.controllers],
                         ["AccountController.java", "BrokenController.java", "HealthController.java",
                          "UserController.java"])

    def test_urls_methods_request_response(self):
        get = self.by_function["UserController.get"][0]
        self.assertEqual((get.http_method, get.url, get.response, get.request_params),
                         ("GET", "/api/v1/users/{id}", "UserResponse", "id: Long (path)"))
        create = self.by_function["UserController.create"][0]
        self.assertEqual((create.http_method, create.url, create.request_body, create.response),
                         ("POST", "/api/v1/users", "CreateUserRequest", "ResponseEntity<UserResponse>"))
        search = self.by_function["UserController.search"][0]
        self.assertEqual(search.request_params, "q: String (query, optional); X-Tenant: String (header)")
        transfer = self.by_function["AccountController.transfer"][0]
        self.assertEqual((transfer.url, transfer.request_body, transfer.request_params, transfer.response),
                         ("/accounts/{accountId}/transfers", "TransferRequest", "accountId: String (path)",
                          "Mono<TransferResponse>"))
        generic = self.by_function["AccountController.generic"][0]
        self.assertEqual((generic.request_body, generic.response),
                         ("Map<String, List<Long>>", "List<Map<String, T>>"))
        update = sorted((e.http_method, e.url) for e in self.by_function["AccountController.update"])
        self.assertEqual(update, [("PATCH", "/accounts/by-number/{number}"), ("PATCH", "/accounts/{id}"),
                                  ("PUT", "/accounts/by-number/{number}"), ("PUT", "/accounts/{id}")])

    def test_no_fake_mappings_from_comments_or_strings(self):
        urls = {e.url for e in self.analysis.endpoints}
        self.assertNotIn("/fake-in-javadoc", " ".join(urls))

    def test_chain_get(self):
        self.assertEqual(chain_of(self.analysis, "UserController.get"), [
            (1, "UserServiceImpl.find", "repo code",
             "via UserService.find; one of 2 overloads that fit this call"),
            (2, "UserRepository.findById", "no code in repo", ""),
            (1, "UserServiceImpl.find", "repo code",
             "via UserService.find; one of 2 overloads that fit this call"),
            (2, "UserRepository.findByEmail", "no code in repo", ""),
            (2, "Strings2.normalize", "repo code", ""),
            (1, "UserMapper.toResponse", "repo code", ""),
        ])

    def test_chain_create(self):
        self.assertEqual(chain_of(self.analysis, "UserController.create"), [
            (1, "UserServiceImpl.create", "repo code", "via UserService.create"),
            (2, "UserServiceImpl.validate", "repo code", ""),
            (3, "Strings2.isBlank", "repo code", ""),
            (2, "UserRepository.save", "no code in repo", ""),
            (2, "AuditClient.record", "repo code", ""),
            (3, "RestTemplate.postForObject", "external", ""),
            (2, "EmailNotificationService.notify", "repo code",
             "via NotificationService.notify (1 of 2 implementations)"),
            (3, "JavaMailSender.send", "external", ""),
            (3, "EmailNotificationService.buildMessage", "repo code", ""),
            (2, "SmsNotificationService.notify", "repo code",
             "via NotificationService.notify (1 of 2 implementations)"),
            (3, "SmsGateway.send", "external", ""),
            (2, "BaseService.audit", "repo code", ""),
            (3, "AuditLog.write", "repo code", ""),
            (1, "UserMapper.toResponse", "repo code", ""),
        ])

    def test_chain_list_method_reference_and_chained_calls(self):
        self.assertEqual(chain_of(self.analysis, "UserController.list"), [
            (1, "UserServiceImpl.findAll", "repo code", "via UserService.findAll"),
            (2, "UserRepository.findAll", "no code in repo", ""),
            (1, "UserMapper.toResponse", "repo code", ""),
        ])

    def test_chain_private_helper_and_recursion(self):
        self.assertEqual(chain_of(self.analysis, "UserController.search"), [
            (1, "UserController.helper", "repo code", ""),
            (2, "UserServiceImpl.search", "repo code", "via UserService.search"),
            (3, "UserServiceImpl.retry", "repo code", ""),
            (4, "UserServiceImpl.retry", "repo code", "calls back into itself; not followed again"),
        ])

    def test_chain_super_call(self):
        self.assertEqual(chain_of(self.analysis, "UserController.delete"), [
            (1, "UserServiceImpl.delete", "repo code", "via UserService.delete"),
            (2, "UserRepository.deleteById", "no code in repo", ""),
            (2, "BaseService.audit", "repo code", ""),
            (3, "AuditLog.write", "repo code", ""),
        ])

    def test_imported_class_wins_over_same_name_elsewhere(self):
        callees = {r.callee for _m, _e, rows in self.analysis.chains for r in rows}
        self.assertNotIn("WrongTarget.call", callees)

    def test_endpoint_calls_column(self):
        get = self.by_function["UserController.get"][0]
        self.assertEqual(get.calls, "UserServiceImpl.find, UserRepository.findById, UserRepository.findByEmail, "
                                    "Strings2.normalize, UserMapper.toResponse")

    def test_call_depth_limit(self):
        shallow = cu.analyze_repository(self.root, "Controller", 1)
        self.assertEqual(chain_of(shallow, "UserController.search"), [
            (1, "UserController.helper", "repo code", "deeper calls not followed (call depth limit)")])

    def test_broken_paths(self):
        found = sorted((b.problem, b.endpoint.function, b.details) for b in self.analysis.broken)
        # regexVar ({id:\d+}), mapVars (@PathVariable Map) and update (optional variables) are fine
        self.assertEqual(found, [
            ("Duplicate endpoint", "dupOne",
             "also mapped by BrokenController.dupTwo (src/main/java/com/acme/api/BrokenController.java:12)"),
            ("Duplicate endpoint", "dupTwo",
             "also mapped by BrokenController.dupOne (src/main/java/com/acme/api/BrokenController.java:11)"),
            ("Malformed URL", "doubleSlash", "double slash //"),
            ("Malformed URL", "space", "contains a space"),
            ("Malformed URL", "trailing", "ends with /"),
            ("Malformed URL", "unbalanced", "unbalanced { }"),
            ("Path variable mismatch", "delete", "{id} in the URL has no @PathVariable; "
                                                 "@PathVariable userId is not in the URL"),
            ("Path variable mismatch", "missingVar", "{lineId} in the URL has no @PathVariable"),
            ("Unresolved constant", "unresolved", "constant not found: Missing.CONST"),
        ])

    def test_endpoint_count(self):
        counts = {}
        for e in self.analysis.endpoints:
            counts[e.class_name] = counts.get(e.class_name, 0) + 1
        self.assertEqual(counts, {"AccountController": 8, "BrokenController": 10, "UserController": 5})


# =============================================================================
# Unit tests: workbook
# =============================================================================

class WorkbookTests(unittest.TestCase):

    def test_round_trip_special_text_and_long_cells(self):
        tmp = Path(tempfile.mkdtemp(prefix="cu-xlsx"))
        try:
            book = cu.Workbook()
            rows = book.add_sheet("Tab & <one>", ["A", "B", "C"], [10, 10, 10])
            rows.append(["x < y & z", 42, "  indented"])
            rows.append(["ctrl\x01char", "", "literal _x0041_ text"])
            rows.append(["é ü 中文", 7, "z" * 40000])
            book.save(tmp / "t.xlsx")
            names, sheets, extras = read_xlsx(tmp / "t.xlsx")
            self.assertEqual(names, ["Tab & <one>"])
            data = sheets["Tab & <one>"]
            self.assertEqual(data[0], {"A": "x < y & z", "B": 42, "C": "  indented"})
            self.assertEqual(data[1]["A"], "ctrl\x01char")
            self.assertEqual(data[1]["C"], "literal _x0041_ text")  # stored as _x005F_x0041_
            self.assertEqual(data[2]["A"], "é ü 中文")
            self.assertLessEqual(len(data[2]["C"]), cu.MAX_CELL)
            self.assertTrue(data[2]["C"].endswith("[cut: longer than an Excel cell allows]"))
            self.assertTrue(extras["Tab & <one>"]["frozen"] and extras["Tab & <one>"]["filter"])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_report_tabs(self):
        tmp = Path(tempfile.mkdtemp(prefix="cu-report"))
        try:
            analysis = cu.analyze_repository(write_sample(tmp / "repo"), "Controller")
            report = cu.Report(tmp / "out.xlsx")
            report.add_analysis("PAY", "api", analysis)
            report.save()
            names, sheets, extras = read_xlsx(tmp / "out.xlsx")
            self.assertEqual(names, ["Endpoints", "Broken paths"])
            self.assertEqual(extras["Endpoints"]["header"],
                             ["Project Name / Repo name", "Class", "Function", "HTTP method", "URL",
                              "Request body", "Response"])
            self.assertEqual(extras["Broken paths"]["header"], cu.BROKEN_COLUMNS)
            self.assertEqual(len(sheets["Endpoints"]), len(analysis.endpoints))
            self.assertEqual(len(sheets["Broken paths"]), len(analysis.broken))
            create = next(r for r in sheets["Endpoints"] if r["Function"] == "create")
            self.assertEqual(create, {"Project Name / Repo name": "PAY/api",
                                      "Class": "UserController", "Function": "create", "HTTP method": "POST",
                                      "URL": "/api/v1/users", "Request body": "CreateUserRequest",
                                      "Response": "ResponseEntity<UserResponse>"})
            self.assertFalse(any(r["Class"] == "HealthController" for r in sheets["Endpoints"]),
                             "a controller without URL mappings gets no row")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_call_chain_not_run_by_default(self):
        tmp = Path(tempfile.mkdtemp(prefix="cu-nochain"))
        try:
            analysis = cu.analyze_repository(write_sample(tmp / "repo"), "Controller")
            self.assertEqual(analysis.chains, [])
            self.assertEqual(len(analysis.endpoints), 23)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


# =============================================================================
# End-to-end test with a local Bitbucket stand-in
# =============================================================================

TOKEN1, TOKEN2 = "tok-one-AAAA1111", "tok-two-BBBB2222"


class FakeBitbucket:

    def __init__(self, root: Path):
        self.repos_root = root / "server-repos"
        self.lists = {}
        self.evil_hits, self.auth_seen = [], []
        outer = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def do_GET(self):
                outer.auth_seen.append(self.headers.get("Authorization", ""))
                return self.rest() if self.path.startswith("/rest/") else self.git()

            def do_POST(self):
                outer.auth_seen.append(self.headers.get("Authorization", ""))
                return self.git()

            def send_json(self, status, obj):
                body = json.dumps(obj).encode()
                self.send_response(status)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def rest(self):
                u = urllib.parse.urlsplit(self.path)
                q = dict(urllib.parse.parse_qsl(u.query))
                key = u.path.split("/")[5]
                if key == "REDIR":
                    self.send_response(302)
                    self.send_header("Location", f"http://127.0.0.1:{outer.evil_port}/steal")
                    self.send_header("Content-Length", "0")
                    self.end_headers()
                    return
                if self.headers.get("Authorization") != "Bearer " + (TOKEN2 if key == "PROJ2" else TOKEN1):
                    return self.send_json(401, {"errors": [{"message": "Authentication failed."}]})
                if key not in outer.lists:
                    return self.send_json(404, {"errors": [{"message": f"Project {key} does not exist."}]})
                items = [{"slug": s} for s in outer.lists[key]]
                start = int(q["start"])
                end = min(len(items), start + 2)  # 2 per page, so paging is always used
                page = {"values": items[start:end], "isLastPage": end >= len(items), "start": start}
                if end < len(items):
                    page["nextPageStart"] = end
                self.send_json(200, page)

            def git(self):
                u = urllib.parse.urlsplit(self.path)
                if "/slow.git/" in u.path:
                    time.sleep(6)
                expected = TOKEN2 if "/proj2/" in u.path else TOKEN1
                if self.headers.get("Authorization") != "Bearer " + expected:
                    self.send_response(401)
                    self.send_header("WWW-Authenticate", 'Basic realm="Bitbucket"')
                    self.send_header("Content-Length", "0")
                    self.end_headers()
                    return
                length = int(self.headers.get("Content-Length") or 0)
                body = self.rfile.read(length) if length else b""
                env = dict(os.environ, GIT_PROJECT_ROOT=str(outer.repos_root), GIT_HTTP_EXPORT_ALL="1",
                           PATH_INFO=u.path[len("/scm"):], REQUEST_METHOD=self.command, QUERY_STRING=u.query,
                           REMOTE_ADDR="127.0.0.1", REMOTE_USER="tester", CONTENT_LENGTH=str(len(body)))
                for h, e in (("Content-Type", "CONTENT_TYPE"), ("Content-Encoding", "HTTP_CONTENT_ENCODING"),
                             ("Git-Protocol", "GIT_PROTOCOL")):
                    if self.headers.get(h):
                        env[e] = self.headers[h]
                out = subprocess.run(["git", "http-backend"], input=body, env=env, capture_output=True).stdout
                sep, sep_len = out.find(b"\r\n\r\n"), 4
                if sep < 0:
                    sep, sep_len = out.find(b"\n\n"), 2
                status, headers = 200, []
                for line in out[:sep].decode("latin-1").splitlines():
                    k, _, v = line.partition(":")
                    if k.lower() == "status":
                        status = int(v.split()[0])
                    elif k:
                        headers.append((k, v.strip()))
                payload = out[sep + sep_len:]
                self.send_response(status)
                for k, v in headers:
                    self.send_header(k, v)
                self.send_header("Content-Length", str(len(payload)))
                self.end_headers()
                self.wfile.write(payload)

        class Evil(BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def do_GET(self):
                outer.evil_hits.append(self.headers.get("Authorization", ""))
                self.send_response(200)
                self.end_headers()

        self.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.evil = ThreadingHTTPServer(("127.0.0.1", 0), Evil)
        self.port, self.evil_port = self.server.server_address[1], self.evil.server_address[1]
        for s in (self.server, self.evil):
            threading.Thread(target=s.serve_forever, daemon=True).start()

    def stop(self):
        self.server.shutdown()
        self.evil.shutdown()

    def add_repo(self, name, branch="master", files=None):
        src = Path(tempfile.mkdtemp(prefix="cu-src"))
        run = lambda *c: subprocess.run(c, cwd=src, check=True, capture_output=True)  # noqa: E731
        run("git", "init", "-q", "-b", branch)
        run("git", "config", "user.email", "t@t")
        run("git", "config", "user.name", "t")
        run("git", "config", "core.autocrlf", "false")
        write_sample(src, files or {"README.md": "x\n"})
        run("git", "add", "-A")
        run("git", "commit", "-q", "-m", "c1")
        bare = self.repos_root / f"{name}.git"
        bare.parent.mkdir(parents=True, exist_ok=True)
        run("git", "clone", "-q", "--bare", str(src), str(bare))
        shutil.rmtree(src, ignore_errors=True)

    def add_commit(self, name, files):
        src = Path(tempfile.mkdtemp(prefix="cu-push"))
        run = lambda *c: subprocess.run(c, cwd=src, check=True, capture_output=True)  # noqa: E731
        run("git", "clone", "-q", str(self.repos_root / f"{name}.git"), ".")
        run("git", "config", "user.email", "t@t")
        run("git", "config", "user.name", "t")
        write_sample(src, files)
        run("git", "add", "-A")
        run("git", "commit", "-q", "-m", "more")
        run("git", "push", "-q", "origin", "HEAD")
        shutil.rmtree(src, ignore_errors=True)

    def add_empty_repo(self, name):
        bare = self.repos_root / f"{name}.git"
        bare.parent.mkdir(parents=True, exist_ok=True)
        subprocess.run(["git", "init", "-q", "--bare", str(bare)], check=True)


class EndToEndTests(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp(prefix="cu-e2e"))
        cls.bb = FakeBitbucket(cls.tmp)
        cls.bb.add_repo("proj1/alpha", files=SAMPLE)
        cls.bb.add_repo("proj1/beta", branch="main", files=SAMPLE)
        cls.bb.add_empty_repo("proj1/empty")
        cls.bb.add_repo("proj1/docs")
        cls.bb.add_repo("proj1/slow")
        cls.bb.add_repo("proj2/solo", files=SAMPLE)
        cls.bb.lists["PROJ1"] = ["alpha", "beta", "empty", "docs", "slow"]
        cls.saved = {k: getattr(cu, k) for k in ("BITBUCKET_URL", "BITBUCKET_TOKEN", "BASE_DIR", "PROJECT_REPOS",
                                                   "OUTPUT_FILE", "FETCH_TIMEOUT", "BRANCH",
                                                   "DELETE_WORK_FOLDER")}

    @classmethod
    def tearDownClass(cls):
        for k, v in cls.saved.items():
            setattr(cu, k, v)
        cls.bb.stop()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def configure(self, **settings):
        cu.BITBUCKET_URL = f"http://127.0.0.1:{self.bb.port}/"
        cu.BASE_DIR = str(self.tmp / "work")
        cu.OUTPUT_FILE = str(self.tmp / "out" / "api_endpoints.xlsx")
        cu.FETCH_TIMEOUT, cu.BRANCH, cu.DELETE_WORK_FOLDER = 3, "master", True
        for k, v in settings.items():
            setattr(cu, k, v)

    @staticmethod
    def run_main():
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = cu.main()
        return code, buf.getvalue()

    def test_settings_problems_stop_the_run(self):
        self.configure(BITBUCKET_TOKEN="", PROJECT_REPOS=["PROJ1"])
        code, out = self.run_main()
        self.assertEqual(code, 2)
        self.assertIn("BITBUCKET_TOKEN is empty", out)
        self.configure(BITBUCKET_TOKEN={"PROJ1": TOKEN1}, PROJECT_REPOS=["PROJ1", "PROJ2/solo"])
        self.assertIn("no token for project PROJ2", self.run_main()[1])
        self.configure(BITBUCKET_TOKEN=TOKEN1, PROJECT_REPOS=["PROJ1", "../etc"])
        self.assertIn("is not", self.run_main()[1])
        self.configure(BITBUCKET_TOKEN=TOKEN1, PROJECT_REPOS=["PROJ1"], DELETE_WORK_FOLDER="no")
        self.assertIn("DELETE_WORK_FOLDER must be True or False", self.run_main()[1])
        self.configure(BITBUCKET_TOKEN=TOKEN1, PROJECT_REPOS=["PROJ1"], OUTPUT_FILE="report.csv")
        self.assertIn("must end with .xlsx", self.run_main()[1])

    def test_full_run(self):
        work = self.tmp / "work" / "_work"
        (work / "leftover").mkdir(parents=True, exist_ok=True)
        (work / "leftover" / cu.MARKER_FILE).write_text("x")
        (work / "leftover" / "junk.txt").write_text("x")
        (work / "not-ours").mkdir(exist_ok=True)
        (work / "not-ours" / "keep.txt").write_text("keep")

        self.configure(BITBUCKET_TOKEN={"proj1": TOKEN1, "PROJ2": TOKEN2, "REDIR": TOKEN1, "NOPE": TOKEN1},
                       PROJECT_REPOS="PROJ1, PROJ1/alpha, PROJ2/solo, NOPE, REDIR")
        code, out = self.run_main()

        self.assertEqual(code, 1, out)
        self.assertNotIn(TOKEN1, out)
        self.assertNotIn(TOKEN2, out)
        self.assertIn("listed more than once", out)
        self.assertEqual(self.bb.evil_hits, [], "redirect must not be followed")
        self.assertTrue(all(a in ("", "Bearer " + TOKEN1, "Bearer " + TOKEN2) for a in self.bb.auth_seen))
        self.assertFalse((work / "leftover").exists())
        self.assertTrue((work / "not-ours" / "keep.txt").exists())
        self.assertEqual(sorted(p.name for p in work.iterdir()), ["not-ours"])

        xlsx = Path(cu.OUTPUT_FILE)
        with zipfile.ZipFile(xlsx) as z:
            raw = b"".join(z.read(n) for n in z.namelist())
        self.assertNotIn(TOKEN1.encode(), raw)
        self.assertNotIn(TOKEN2.encode(), raw)

        names, sheets, _ = read_xlsx(xlsx)
        self.assertEqual(names, ["Endpoints", "Broken paths"])

        # Repo results are in the summary printed at the end
        summary = out[out.index("Success:"):]
        self.assertIn("Success: 3   Skipped: 2   Failed: 3", summary)
        self.assertIn("SKIPPED  PROJ1/beta: branch master not found", summary)
        self.assertIn("SKIPPED  PROJ1/empty", summary)
        self.assertIn("FAILED  PROJ1/slow", summary)
        self.assertIn("FETCH_TIMEOUT", summary)
        self.assertIn("FAILED  NOPE: HTTP 404", summary)
        self.assertIn("Project NOPE does not exist", summary)
        self.assertIn("redirect not followed", summary)
        self.assertIn("SUCCESS: no *Controller.java files found", out)  # PROJ1/docs

        by_repo = {}
        for r in sheets["Endpoints"]:
            by_repo.setdefault(r["Project Name / Repo name"], []).append(r)
        self.assertEqual(sorted(by_repo), ["PROJ1/alpha", "PROJ2/solo"])
        self.assertEqual(len(by_repo["PROJ1/alpha"]), 23)
        self.assertEqual(len(by_repo["PROJ2/solo"]), 23)
        transfer = next(r for r in by_repo["PROJ1/alpha"] if r["Function"] == "transfer")
        self.assertEqual(transfer, {"Project Name / Repo name": "PROJ1/alpha",
                                    "Class": "AccountController", "Function": "transfer", "HTTP method": "POST",
                                    "URL": "/accounts/{accountId}/transfers", "Request body": "TransferRequest",
                                    "Response": "Mono<TransferResponse>"})
        broken = [r for r in sheets["Broken paths"] if (r["Project"], r["Repo"]) == ("PROJ1", "alpha")]
        self.assertEqual(len(broken), 9)

    def test_keep_and_reuse_work_folder(self):
        self.bb.add_repo("proj1/kept", files=SAMPLE)
        folder = self.tmp / "work" / "_work" / "PROJ1_kept"
        self.configure(BITBUCKET_TOKEN=TOKEN1, PROJECT_REPOS=["PROJ1/kept"], DELETE_WORK_FOLDER=False,
                       OUTPUT_FILE=str(self.tmp / "out" / "kept.xlsx"))

        code, out = self.run_main()
        self.assertEqual(code, 0, out)
        self.assertTrue((folder / cu.MARKER_FILE).is_file(), "folder kept")
        self.assertTrue((folder / "repo" / ".git").is_dir(), ".git kept so the folder can be reused")
        self.assertTrue((folder / "repo" / "src/main/java/com/acme/api/UserController.java").is_file())
        self.assertNotIn("using the folder kept", out)
        (folder / "repo" / "stray.txt").write_text("left behind")  # removed when the folder is reused

        # A new commit on the server; the second run reuses the folder and sees it
        self.bb.add_commit("proj1/kept", {"src/main/java/com/acme/api/PingController.java":
                                          '@RestController\nclass PingController {\n'
                                          '  @GetMapping("/ping") String ping() { return "ok"; }\n}\n'})
        code, out = self.run_main()
        self.assertEqual(code, 0, out)
        self.assertIn("using the folder kept by an earlier run", out)
        self.assertFalse((folder / "repo" / "stray.txt").exists())
        _, sheets, _ = read_xlsx(Path(cu.OUTPUT_FILE))
        urls = {r["URL"] for r in sheets["Endpoints"]}
        self.assertIn("/ping", urls)
        self.assertEqual(len(sheets["Endpoints"]), 24)

        # Back to DELETE_WORK_FOLDER = True: the kept folder is cleaned up
        self.configure(BITBUCKET_TOKEN=TOKEN1, PROJECT_REPOS=["PROJ1/kept"],
                       OUTPUT_FILE=str(self.tmp / "out" / "kept.xlsx"))
        code, out = self.run_main()
        self.assertEqual(code, 0, out)
        self.assertFalse(folder.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
