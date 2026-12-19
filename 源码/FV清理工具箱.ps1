<#
================================================================================
  FV清理工具箱（FV Cleanup Toolbox）  v6.0.0 · Edizione Italiana
  开发设计者：jiang mengfan（蒋梦梵）
  运行环境：Windows 10 / 11（x64 / x86），Windows PowerShell 5.1 引擎，兼容 PowerShell 7
  开源许可：GNU Affero General Public License v3.0（AGPL-3.0）
            可自由使用、修改、分发（含商业场景）；分发修改后的衍生版本、或将修改版本
            作为网络服务对外提供时，必须公开全部源代码并继续使用 AGPL-3.0 协议；
            不允许闭源、私有化后商用；本软件按原样提供，不附带任何担保。
            协议原文：https://www.gnu.org/licenses/agpl-3.0.html
--------------------------------------------------------------------------------
  界面风格（v6 新增）：
    意式文艺复兴 / 欧式游戏菜单风格「磨砂玻璃」界面：深祖母绿夜色渐变、金箔光晕、
    教堂玫瑰窗线稿、织锦暗纹、金线画框；卡片与按钮均为半透明磨砂象牙玻璃 + 金边高光。
    主页大圆形「电脑检测工具」按钮居中，左右两列快捷功能对称排布。
--------------------------------------------------------------------------------
  功能概览：
    1. 系统概况检测        操作系统 / CPU / 内存 / 开机时长 / 设备类型
    2. 磁盘与 U 盘检测      各分区容量使用率 / 可移动磁盘识别 / 可选安全清理与扫描
    3. 网络与安全检测       IP、网关、DNS、外网连通、防火墙、杀毒软件、Defender 快扫
    4. 系统优化诊断（只读） 启动项 / 进程 / 服务 / 临时文件占用 / 便携设备识别
    5. 接口与端口探测       常用外部接口连通性与延迟 / 本机监听端口与风险提示
    6. 快速清理 / 深度清理  自选清理项 + 清理前统计 + 二次确认（防误删）
    7. 更新系统 / 更新驱动  仅联机检查并给出结果，不在后台私自安装
    8. 报告管理             TXT + XLSX 双格式报告，仅管理本工具报告目录内的文件
    9. 系统信息 / 今日天气  系统信息弹窗可另存 TXT；天气基于 IP 定位，多接口回退
   10. 首页快捷入口        天气 / 系统信息 / 报告中心 / 打开资料文件夹 / 系统清理 /
                            接口与端口 / 检查更新 / 复制系统摘要（8 个快捷功能）
   11. 首次运行自动生成    「FV清理工具箱资料」文件夹（开发者与许可、License.txt、
                            功能与问题、接口与端口、使用说明、config.json）
--------------------------------------------------------------------------------
  说明：本文件即完整源代码，关键函数前均带有中文注释说明其功能与防呆设计。
================================================================================
#>
param(
    [switch]$SelfTest
)

# ============================================================================
# 一、全局变量与基础环境
# ============================================================================
$global:AppName     = 'FV清理工具箱'
$global:AppVersion  = '6.0.0'
$global:Developer   = 'jiang mengfan（蒋梦梵）'
$global:AgplText = @'
                    GNU AFFERO GENERAL PUBLIC LICENSE
                       Version 3, 19 November 2007

 Copyright (C) 2007 Free Software Foundation, Inc. <https://fsf.org/>
 Everyone is permitted to copy and distribute verbatim copies
 of this license document, but changing it is not allowed.

                            Preamble

  The GNU Affero General Public License is a free, copyleft license for
software and other kinds of works, specifically designed to ensure
cooperation with the community in the case of network server software.

  The licenses for most software and other practical works are designed
to take away your freedom to share and change the works.  By contrast,
our General Public Licenses are intended to guarantee your freedom to
share and change all versions of a program--to make sure it remains free
software for all its users.

  When we speak of free software, we are referring to freedom, not
price.  Our General Public Licenses are designed to make sure that you
have the freedom to distribute copies of free software (and charge for
them if you wish), that you receive source code or can get it if you
want it, that you can change the software or use pieces of it in new
free programs, and that you know you can do these things.

  Developers that use our General Public Licenses protect your rights
with two steps: (1) assert copyright on the software, and (2) offer
you this License which gives you legal permission to copy, distribute
and/or modify the software.

  A secondary benefit of defending all users' freedom is that
improvements made in alternate versions of the program, if they
receive widespread use, become available for other developers to
incorporate.  Many developers of free software are heartened and
encouraged by the resulting cooperation.  However, in the case of
software used on network servers, this result may fail to come about.
The GNU General Public License permits making a modified version and
letting the public access it on a server without ever releasing its
source code to the public.

  The GNU Affero General Public License is designed specifically to
ensure that, in such cases, the modified source code becomes available
to the community.  It requires the operator of a network server to
provide the source code of the modified version running there to the
users of that server.  Therefore, public use of a modified version, on
a publicly accessible server, gives the public access to the source
code of the modified version.

  An older license, called the Affero General Public License and
published by Affero, was designed to accomplish similar goals.  This is
a different license, not a version of the Affero GPL, but Affero has
released a new version of the Affero GPL which permits relicensing under
this license.

  The precise terms and conditions for copying, distribution and
modification follow.

                       TERMS AND CONDITIONS

  0. Definitions.

  "This License" refers to version 3 of the GNU Affero General Public License.

  "Copyright" also means copyright-like laws that apply to other kinds of
works, such as semiconductor masks.

  "The Program" refers to any copyrightable work licensed under this
License.  Each licensee is addressed as "you".  "Licensees" and
"recipients" may be individuals or organizations.

  To "modify" a work means to copy from or adapt all or part of the work
in a fashion requiring copyright permission, other than the making of an
exact copy.  The resulting work is called a "modified version" of the
earlier work or a work "based on" the earlier work.

  A "covered work" means either the unmodified Program or a work based
on the Program.

  To "propagate" a work means to do anything with it that, without
permission, would make you directly or secondarily liable for
infringement under applicable copyright law, except executing it on a
computer or modifying a private copy.  Propagation includes copying,
distribution (with or without modification), making available to the
public, and in some countries other activities as well.

  To "convey" a work means any kind of propagation that enables other
parties to make or receive copies.  Mere interaction with a user through
a computer network, with no transfer of a copy, is not conveying.

  An interactive user interface displays "Appropriate Legal Notices"
to the extent that it includes a convenient and prominently visible
feature that (1) displays an appropriate copyright notice, and (2)
tells the user that there is no warranty for the work (except to the
extent that warranties are provided), that licensees may convey the
work under this License, and how to view a copy of this License.  If
the interface presents a list of user commands or options, such as a
menu, a prominent item in the list meets this criterion.

  1. Source Code.

  The "source code" for a work means the preferred form of the work
for making modifications to it.  "Object code" means any non-source
form of a work.

  A "Standard Interface" means an interface that either is an official
standard defined by a recognized standards body, or, in the case of
interfaces specified for a particular programming language, one that
is widely used among developers working in that language.

  The "System Libraries" of an executable work include anything, other
than the work as a whole, that (a) is included in the normal form of
packaging a Major Component, but which is not part of that Major
Component, and (b) serves only to enable use of the work with that
Major Component, or to implement a Standard Interface for which an
implementation is available to the public in source code form.  A
"Major Component", in this context, means a major essential component
(kernel, window system, and so on) of the specific operating system
(if any) on which the executable work runs, or a compiler used to
produce the work, or an object code interpreter used to run it.

  The "Corresponding Source" for a work in object code form means all
the source code needed to generate, install, and (for an executable
work) run the object code and to modify the work, including scripts to
control those activities.  However, it does not include the work's
System Libraries, or general-purpose tools or generally available free
programs which are used unmodified in performing those activities but
which are not part of the work.  For example, Corresponding Source
includes interface definition files associated with source files for
the work, and the source code for shared libraries and dynamically
linked subprograms that the work is specifically designed to require,
such as by intimate data communication or control flow between those
subprograms and other parts of the work.

  The Corresponding Source need not include anything that users
can regenerate automatically from other parts of the Corresponding
Source.

  The Corresponding Source for a work in source code form is that
same work.

  2. Basic Permissions.

  All rights granted under this License are granted for the term of
copyright on the Program, and are irrevocable provided the stated
conditions are met.  This License explicitly affirms your unlimited
permission to run the unmodified Program.  The output from running a
covered work is covered by this License only if the output, given its
content, constitutes a covered work.  This License acknowledges your
rights of fair use or other equivalent, as provided by copyright law.

  You may make, run and propagate covered works that you do not
convey, without conditions so long as your license otherwise remains
in force.  You may convey covered works to others for the sole purpose
of having them make modifications exclusively for you, or provide you
with facilities for running those works, provided that you comply with
the terms of this License in conveying all material for which you do
not control copyright.  Those thus making or running the covered works
for you must do so exclusively on your behalf, under your direction
and control, on terms that prohibit them from making any copies of
your copyrighted material outside their relationship with you.

  Conveying under any other circumstances is permitted solely under
the conditions stated below.  Sublicensing is not allowed; section 10
makes it unnecessary.

  3. Protecting Users' Legal Rights From Anti-Circumvention Law.

  No covered work shall be deemed part of an effective technological
measure under any applicable law fulfilling obligations under article
11 of the WIPO copyright treaty adopted on 20 December 1996, or
similar laws prohibiting or restricting circumvention of such
measures.

  When you convey a covered work, you waive any legal power to forbid
circumvention of technological measures to the extent such circumvention
is effected by exercising rights under this License with respect to
the covered work, and you disclaim any intention to limit operation or
modification of the work as a means of enforcing, against the work's
users, your or third parties' legal rights to forbid circumvention of
technological measures.

  4. Conveying Verbatim Copies.

  You may convey verbatim copies of the Program's source code as you
receive it, in any medium, provided that you conspicuously and
appropriately publish on each copy an appropriate copyright notice;
keep intact all notices stating that this License and any
non-permissive terms added in accord with section 7 apply to the code;
keep intact all notices of the absence of any warranty; and give all
recipients a copy of this License along with the Program.

  You may charge any price or no price for each copy that you convey,
and you may offer support or warranty protection for a fee.

  5. Conveying Modified Source Versions.

  You may convey a work based on the Program, or the modifications to
produce it from the Program, in the form of source code under the
terms of section 4, provided that you also meet all of these conditions:

    a) The work must carry prominent notices stating that you modified
    it, and giving a relevant date.

    b) The work must carry prominent notices stating that it is
    released under this License and any conditions added under section
    7.  This requirement modifies the requirement in section 4 to
    "keep intact all notices".

    c) You must license the entire work, as a whole, under this
    License to anyone who comes into possession of a copy.  This
    License will therefore apply, along with any applicable section 7
    additional terms, to the whole of the work, and all its parts,
    regardless of how they are packaged.  This License gives no
    permission to license the work in any other way, but it does not
    invalidate such permission if you have separately received it.

    d) If the work has interactive user interfaces, each must display
    Appropriate Legal Notices; however, if the Program has interactive
    interfaces that do not display Appropriate Legal Notices, your
    work need not make them do so.

  A compilation of a covered work with other separate and independent
works, which are not by their nature extensions of the covered work,
and which are not combined with it such as to form a larger program,
in or on a volume of a storage or distribution medium, is called an
"aggregate" if the compilation and its resulting copyright are not
used to limit the access or legal rights of the compilation's users
beyond what the individual works permit.  Inclusion of a covered work
in an aggregate does not cause this License to apply to the other
parts of the aggregate.

  6. Conveying Non-Source Forms.

  You may convey a covered work in object code form under the terms
of sections 4 and 5, provided that you also convey the
machine-readable Corresponding Source under the terms of this License,
in one of these ways:

    a) Convey the object code in, or embodied in, a physical product
    (including a physical distribution medium), accompanied by the
    Corresponding Source fixed on a durable physical medium
    customarily used for software interchange.

    b) Convey the object code in, or embodied in, a physical product
    (including a physical distribution medium), accompanied by a
    written offer, valid for at least three years and valid for as
    long as you offer spare parts or customer support for that product
    model, to give anyone who possesses the object code either (1) a
    copy of the Corresponding Source for all the software in the
    product that is covered by this License, on a durable physical
    medium customarily used for software interchange, for a price no
    more than your reasonable cost of physically performing this
    conveying of source, or (2) access to copy the
    Corresponding Source from a network server at no charge.

    c) Convey individual copies of the object code with a copy of the
    written offer to provide the Corresponding Source.  This
    alternative is allowed only occasionally and noncommercially, and
    only if you received the object code with such an offer, in accord
    with subsection 6b.

    d) Convey the object code by offering access from a designated
    place (gratis or for a charge), and offer equivalent access to the
    Corresponding Source in the same way through the same place at no
    further charge.  You need not require recipients to copy the
    Corresponding Source along with the object code.  If the place to
    copy the object code is a network server, the Corresponding Source
    may be on a different server (operated by you or a third party)
    that supports equivalent copying facilities, provided you maintain
    clear directions next to the object code saying where to find the
    Corresponding Source.  Regardless of what server hosts the
    Corresponding Source, you remain obligated to ensure that it is
    available for as long as needed to satisfy these requirements.

    e) Convey the object code using peer-to-peer transmission, provided
    you inform other peers where the object code and Corresponding
    Source of the work are being offered to the general public at no
    charge under subsection 6d.

  A separable portion of the object code, whose source code is excluded
from the Corresponding Source as a System Library, need not be
included in conveying the object code work.

  A "User Product" is either (1) a "consumer product", which means any
tangible personal property which is normally used for personal, family,
or household purposes, or (2) anything designed or sold for incorporation
into a dwelling.  In determining whether a product is a consumer product,
doubtful cases shall be resolved in favor of coverage.  For a particular
product received by a particular user, "normally used" refers to a
typical or common use of that class of product, regardless of the status
of the particular user or of the way in which the particular user
actually uses, or expects or is expected to use, the product.  A product
is a consumer product regardless of whether the product has substantial
commercial, industrial or non-consumer uses, unless such uses represent
the only significant mode of use of the product.

  "Installation Information" for a User Product means any methods,
procedures, authorization keys, or other information required to install
and execute modified versions of a covered work in that User Product from
a modified version of its Corresponding Source.  The information must
suffice to ensure that the continued functioning of the modified object
code is in no case prevented or interfered with solely because
modification has been made.

  If you convey an object code work under this section in, or with, or
specifically for use in, a User Product, and the conveying occurs as
part of a transaction in which the right of possession and use of the
User Product is transferred to the recipient in perpetuity or for a
fixed term (regardless of how the transaction is characterized), the
Corresponding Source conveyed under this section must be accompanied
by the Installation Information.  But this requirement does not apply
if neither you nor any third party retains the ability to install
modified object code on the User Product (for example, the work has
been installed in ROM).

  The requirement to provide Installation Information does not include a
requirement to continue to provide support service, warranty, or updates
for a work that has been modified or installed by the recipient, or for
the User Product in which it has been modified or installed.  Access to a
network may be denied when the modification itself materially and
adversely affects the operation of the network or violates the rules and
protocols for communication across the network.

  Corresponding Source conveyed, and Installation Information provided,
in accord with this section must be in a format that is publicly
documented (and with an implementation available to the public in
source code form), and must require no special password or key for
unpacking, reading or copying.

  7. Additional Terms.

  "Additional permissions" are terms that supplement the terms of this
License by making exceptions from one or more of its conditions.
Additional permissions that are applicable to the entire Program shall
be treated as though they were included in this License, to the extent
that they are valid under applicable law.  If additional permissions
apply only to part of the Program, that part may be used separately
under those permissions, but the entire Program remains governed by
this License without regard to the additional permissions.

  When you convey a copy of a covered work, you may at your option
remove any additional permissions from that copy, or from any part of
it.  (Additional permissions may be written to require their own
removal in certain cases when you modify the work.)  You may place
additional permissions on material, added by you to a covered work,
for which you have or can give appropriate copyright permission.

  Notwithstanding any other provision of this License, for material you
add to a covered work, you may (if authorized by the copyright holders of
that material) supplement the terms of this License with terms:

    a) Disclaiming warranty or limiting liability differently from the
    terms of sections 15 and 16 of this License; or

    b) Requiring preservation of specified reasonable legal notices or
    author attributions in that material or in the Appropriate Legal
    Notices displayed by works containing it; or

    c) Prohibiting misrepresentation of the origin of that material, or
    requiring that modified versions of such material be marked in
    reasonable ways as different from the original version; or

    d) Limiting the use for publicity purposes of names of licensors or
    authors of the material; or

    e) Declining to grant rights under trademark law for use of some
    trade names, trademarks, or service marks; or

    f) Requiring indemnification of licensors and authors of that
    material by anyone who conveys the material (or modified versions of
    it) with contractual assumptions of liability to the recipient, for
    any liability that these contractual assumptions directly impose on
    those licensors and authors.

  All other non-permissive additional terms are considered "further
restrictions" within the meaning of section 10.  If the Program as you
received it, or any part of it, contains a notice stating that it is
governed by this License along with a term that is a further
restriction, you may remove that term.  If a license document contains
a further restriction but permits relicensing or conveying under this
License, you may add to a covered work material governed by the terms
of that license document, provided that the further restriction does
not survive such relicensing or conveying.

  If you add terms to a covered work in accord with this section, you
must place, in the relevant source files, a statement of the
additional terms that apply to those files, or a notice indicating
where to find the applicable terms.

  Additional terms, permissive or non-permissive, may be stated in the
form of a separately written license, or stated as exceptions;
the above requirements apply either way.

  8. Termination.

  You may not propagate or modify a covered work except as expressly
provided under this License.  Any attempt otherwise to propagate or
modify it is void, and will automatically terminate your rights under
this License (including any patent licenses granted under the third
paragraph of section 11).

  However, if you cease all violation of this License, then your
license from a particular copyright holder is reinstated (a)
provisionally, unless and until the copyright holder explicitly and
finally terminates your license, and (b) permanently, if the copyright
holder fails to notify you of the violation by some reasonable means
prior to 60 days after the cessation.

  Moreover, your license from a particular copyright holder is
reinstated permanently if the copyright holder notifies you of the
violation by some reasonable means, this is the first time you have
received notice of violation of this License (for any work) from that
copyright holder, and you cure the violation prior to 30 days after
your receipt of the notice.

  Termination of your rights under this section does not terminate the
licenses of parties who have received copies or rights from you under
this License.  If your rights have been terminated and not permanently
reinstated, you do not qualify to receive new licenses for the same
material under section 10.

  9. Acceptance Not Required for Having Copies.

  You are not required to accept this License in order to receive or
run a copy of the Program.  Ancillary propagation of a covered work
occurring solely as a consequence of using peer-to-peer transmission
to receive a copy likewise does not require acceptance.  However,
nothing other than this License grants you permission to propagate or
modify any covered work.  These actions infringe copyright if you do
not accept this License.  Therefore, by modifying or propagating a
covered work, you indicate your acceptance of this License to do so.

  10. Automatic Licensing of Downstream Recipients.

  Each time you convey a covered work, the recipient automatically
receives a license from the original licensors, to run, modify and
propagate that work, subject to this License.  You are not responsible
for enforcing compliance by third parties with this License.

  An "entity transaction" is a transaction transferring control of an
organization, or substantially all assets of one, or subdividing an
organization, or merging organizations.  If propagation of a covered
work results from an entity transaction, each party to that
transaction who receives a copy of the work also receives whatever
licenses to the work the party's predecessor in interest had or could
give under the previous paragraph, plus a right to possession of the
Corresponding Source of the work from the predecessor in interest, if
the predecessor has it or can get it with reasonable efforts.

  You may not impose any further restrictions on the exercise of the
rights granted or affirmed under this License.  For example, you may
not impose a license fee, royalty, or other charge for exercise of
rights granted under this License, and you may not initiate litigation
(including a cross-claim or counterclaim in a lawsuit) alleging that
any patent claim is infringed by making, using, selling, offering for
sale, or importing the Program or any portion of it.

  11. Patents.

  A "contributor" is a copyright holder who authorizes use under this
License of the Program or a work on which the Program is based.  The
work thus licensed is called the contributor's "contributor version".

  A contributor's "essential patent claims" are all patent claims
owned or controlled by the contributor, whether already acquired or
hereafter acquired, that would be infringed by some manner, permitted
by this License, of making, using, or selling its contributor version,
but do not include claims that would be infringed only as a
consequence of further modification of the contributor version.  For
purposes of this definition, "control" includes the right to grant
patent sublicenses in a manner consistent with the requirements of
this License.

  Each contributor grants you a non-exclusive, worldwide, royalty-free
patent license under the contributor's essential patent claims, to
make, use, sell, offer for sale, import and otherwise run, modify and
propagate the contents of its contributor version.

  In the following three paragraphs, a "patent license" is any express
agreement or commitment, however denominated, not to enforce a patent
(such as an express permission to practice a patent or covenant not to
sue for patent infringement).  To "grant" such a patent license to a
party means to make such an agreement or commitment not to enforce a
patent against the party.

  If you convey a covered work, knowingly relying on a patent license,
and the Corresponding Source of the work is not available for anyone
to copy, free of charge and under the terms of this License, through a
publicly available network server or other readily accessible means,
then you must either (1) cause the Corresponding Source to be so
available, or (2) arrange to deprive yourself of the benefit of the
patent license for this particular work, or (3) arrange, in a manner
consistent with the requirements of this License, to extend the patent
license to downstream recipients.  "Knowingly relying" means you have
actual knowledge that, but for the patent license, your conveying the
covered work in a country, or your recipient's use of the covered work
in a country, would infringe one or more identifiable patents in that
country that you have reason to believe are valid.

  If, pursuant to or in connection with a single transaction or
arrangement, you convey, or propagate by procuring conveyance of, a
covered work, and grant a patent license to some of the parties
receiving the covered work authorizing them to use, propagate, modify
or convey a specific copy of the covered work, then the patent license
you grant is automatically extended to all recipients of the covered
work and works based on it.

  A patent license is "discriminatory" if it does not include within
the scope of its coverage, prohibits the exercise of, or is
conditioned on the non-exercise of one or more of the rights that are
specifically granted under this License.  You may not convey a covered
work if you are a party to an arrangement with a third party that is
in the business of distributing software, under which you make payment
to the third party based on the extent of your activity of conveying
the work, and under which the third party grants, to any of the
parties who would receive the covered work from you, a discriminatory
patent license (a) in connection with copies of the covered work
conveyed by you (or copies made from those copies), or (b) primarily
for and in connection with specific products or compilations that
contain the covered work, unless you entered into that arrangement,
or that patent license was granted, prior to 28 March 2007.

  Nothing in this License shall be construed as excluding or limiting
any implied license or other defenses to infringement that may
otherwise be available to you under applicable patent law.

  12. No Surrender of Others' Freedom.

  If conditions are imposed on you (whether by court order, agreement or
otherwise) that contradict the conditions of this License, they do not
excuse you from the conditions of this License.  If you cannot convey a
covered work so as to satisfy simultaneously your obligations under this
License and any other pertinent obligations, then as a consequence you may
not convey it at all.  For example, if you agree to terms that obligate you
to collect a royalty for further conveying from those to whom you convey
the Program, the only way you could satisfy both those terms and this
License would be to refrain entirely from conveying the Program.

  13. Remote Network Interaction; Use with the GNU General Public License.

  Notwithstanding any other provision of this License, if you modify the
Program, your modified version must prominently offer all users
interacting with it remotely through a computer network (if your version
supports such interaction) an opportunity to receive the Corresponding
Source of your version by providing access to the Corresponding Source
from a network server at no charge, through some standard or customary
means of facilitating copying of software.  This Corresponding Source
shall include the Corresponding Source for any work covered by version 3
of the GNU General Public License that is incorporated pursuant to the
following paragraph.

  Notwithstanding any other provision of this License, you have
permission to link or combine any covered work with a work licensed
under version 3 of the GNU General Public License into a single
combined work, and to convey the resulting work.  The terms of this
License will continue to apply to the part which is the covered work,
but the work with which it is combined will remain governed by version
3 of the GNU General Public License.

  14. Revised Versions of this License.

  The Free Software Foundation may publish revised and/or new versions of
the GNU Affero General Public License from time to time.  Such new versions
will be similar in spirit to the present version, but may differ in detail to
address new problems or concerns.

  Each version is given a distinguishing version number.  If the
Program specifies that a certain numbered version of the GNU Affero General
Public License "or any later version" applies to it, you have the
option of following the terms and conditions either of that numbered
version or of any later version published by the Free Software
Foundation.  If the Program does not specify a version number of the
GNU Affero General Public License, you may choose any version ever published
by the Free Software Foundation.

  If the Program specifies that a proxy can decide which future
versions of the GNU Affero General Public License can be used, that proxy's
public statement of acceptance of a version permanently authorizes you
to choose that version for the Program.

  Later license versions may give you additional or different
permissions.  However, no additional obligations are imposed on any
author or copyright holder as a result of your choosing to follow a
later version.

  15. Disclaimer of Warranty.

  THERE IS NO WARRANTY FOR THE PROGRAM, TO THE EXTENT PERMITTED BY
APPLICABLE LAW.  EXCEPT WHEN OTHERWISE STATED IN WRITING THE COPYRIGHT
HOLDERS AND/OR OTHER PARTIES PROVIDE THE PROGRAM "AS IS" WITHOUT WARRANTY
OF ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING, BUT NOT LIMITED TO,
THE IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR
PURPOSE.  THE ENTIRE RISK AS TO THE QUALITY AND PERFORMANCE OF THE PROGRAM
IS WITH YOU.  SHOULD THE PROGRAM PROVE DEFECTIVE, YOU ASSUME THE COST OF
ALL NECESSARY SERVICING, REPAIR OR CORRECTION.

  16. Limitation of Liability.

  IN NO EVENT UNLESS REQUIRED BY APPLICABLE LAW OR AGREED TO IN WRITING
WILL ANY COPYRIGHT HOLDER, OR ANY OTHER PARTY WHO MODIFIES AND/OR CONVEYS
THE PROGRAM AS PERMITTED ABOVE, BE LIABLE TO YOU FOR DAMAGES, INCLUDING ANY
GENERAL, SPECIAL, INCIDENTAL OR CONSEQUENTIAL DAMAGES ARISING OUT OF THE
USE OR INABILITY TO USE THE PROGRAM (INCLUDING BUT NOT LIMITED TO LOSS OF
DATA OR DATA BEING RENDERED INACCURATE OR LOSSES SUSTAINED BY YOU OR THIRD
PARTIES OR A FAILURE OF THE PROGRAM TO OPERATE WITH ANY OTHER PROGRAMS),
EVEN IF SUCH HOLDER OR OTHER PARTY HAS BEEN ADVISED OF THE POSSIBILITY OF
SUCH DAMAGES.

  17. Interpretation of Sections 15 and 16.

  If the disclaimer of warranty and limitation of liability provided
above cannot be given local legal effect according to their terms,
reviewing courts shall apply local law that most closely approximates
an absolute waiver of all civil liability in connection with the
Program, unless a warranty or assumption of liability accompanies a
copy of the Program in return for a fee.

                     END OF TERMS AND CONDITIONS

            How to Apply These Terms to Your New Programs

  If you develop a new program, and you want it to be of the greatest
possible use to the public, the best way to achieve this is to make it
free software which everyone can redistribute and change under these terms.

  To do so, attach the following notices to the program.  It is safest
to attach them to the start of each source file to most effectively
state the exclusion of warranty; and each file should have at least
the "copyright" line and a pointer to where the full notice is found.

    <one line to give the program's name and a brief idea of what it does.>
    Copyright (C) <year>  <name of author>

    This program is free software: you can redistribute it and/or modify
    it under the terms of the GNU Affero General Public License as published by
    the Free Software Foundation, either version 3 of the License, or
    (at your option) any later version.

    This program is distributed in the hope that it will be useful,
    but WITHOUT ANY WARRANTY; without even the implied warranty of
    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
    GNU Affero General Public License for more details.

    You should have received a copy of the GNU Affero General Public License
    along with this program.  If not, see <https://www.gnu.org/licenses/>.

Also add information on how to contact you by electronic and paper mail.

  If your software can interact with users remotely through a computer
network, you should also make sure that it provides a way for users to
get its source.  For example, if your program is a web application, its
interface could display a "Source" link that leads users to an archive
of the code.  There are many ways you could offer source, and different
solutions will be better for different programs; see section 13 for the
specific requirements.

  You should also get your employer (if you work as a programmer) or school,
if any, to sign a "copyright disclaimer" for the program, if necessary.
For more information on this, and how to apply and follow the GNU AGPL, see
<https://www.gnu.org/licenses/>.
'@
$global:isBusy      = $false
$global:isAdmin     = $false
$global:silentMode  = $false
$global:uiBuilt     = $false
$global:currentPage = 'main'
$global:baseDir     = $null
$global:dataDir     = $null
$global:FullSourceText = $null   # 运行时由 exe 内嵌传入的完整源代码文本（AGPL-3.0 开源交付）
$global:reportDir   = $null
$global:logDir      = $null
$global:config      = $null
$global:appMutex    = $null
$global:report      = New-Object System.Collections.Generic.List[string]
$global:reportData  = New-Object System.Collections.Generic.List[object]
$global:lastReportFile = $null
$global:rtbLog      = $null
$global:progressBar = $null
$global:lblStatus   = $null
$global:actionButtons = @()
$global:toolGrid    = $null
$global:toolBtnPanel = $null
$global:toolFooterPanel = $null
$global:toolTip     = $null

# 加载 WinForms 与压缩库（XLSX 导出需要 Zip）
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch {}

# 强制启用 TLS 1.2，避免旧版 .NET 访问 HTTPS 接口失败
try {
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
} catch {}

# ============================================================================
# 二、通用小工具函数
# ============================================================================

# 记录未捕获异常到「日志」文件夹（不会因为写日志失败而中断主流程）
function Write-ErrorLog {
    param([string]$Context, $ErrorRecord)
    try {
        $logDir = Ensure-DataSubDir $global:logDir
        if (-not $logDir) { return }
        $file = Join-Path $logDir ("错误日志_" + (Get-Date -Format 'yyyyMMdd') + ".log")
        $msg = ''
        if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) {
            $msg = $ErrorRecord.Exception.Message
            if ($ErrorRecord.ScriptStackTrace) { $msg += "`r`n" + $ErrorRecord.ScriptStackTrace }
        } else {
            $msg = [string]$ErrorRecord
        }
        $line = "[{0}] [{1}] {2}`r`n" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Context, $msg
        [System.IO.File]::AppendAllText($file, $line, (New-Object System.Text.UTF8Encoding($false)))
    } catch {}
}

# 将字节数格式化为易读文本
function Format-Size {
    param([double]$Bytes = 0)
    if ($Bytes -lt 0) { $Bytes = 0 }
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N2} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N1} KB' -f ($Bytes / 1KB)) }
    return ('{0:N0} B' -f $Bytes)
}

# 以 UTF-8（带 BOM）写入文本文件，保证记事本/Excel 正确识别中文
function Write-Utf8File {
    param([string]$Path, [string]$Text)
    $enc = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($Path, [string]$Text, $enc)
}

# 按需创建资料主文件夹下的子文件夹（“报告”“日志”等），启动时不预先创建
function Ensure-DataSubDir {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    try {
        if (-not (Test-Path -LiteralPath $Path)) { New-Item -ItemType Directory -Path $Path -Force -ErrorAction Stop | Out-Null }
    } catch {}
    return $Path
}

# 获取完整源代码文本：优先使用 exe 内嵌的源码文本；源码目录直接运行时回退读取/拼接
function Get-RuntimeFullSourceText {
    try {
        if ($global:FullSourceText) { return [string]$global:FullSourceText }
        $v = Get-Variable -Name 'FV_FULL_SOURCE_TEXT' -Scope Global -ErrorAction SilentlyContinue
        if ($v -and $v.Value) { $global:FullSourceText = [string]$v.Value; return $global:FullSourceText }
        if ($PSScriptRoot) {
            $cand = Join-Path (Split-Path -Parent $PSScriptRoot) 'FV清理工具箱_完整源代码.txt'
            if (Test-Path -LiteralPath $cand) {
                $t = [System.IO.File]::ReadAllText($cand, [System.Text.Encoding]::UTF8)
                if ($t.Length -gt 1000) { $global:FullSourceText = $t; return $t }
            }
            $parts = @()
            $parts += '================================================================================'
            $parts += '  FV清理工具箱 v6.0.0 · 完整源代码（开发设计者：jiang mengfan，AGPL-3.0）'
            $parts += '================================================================================'
            foreach ($f in @('FV清理工具箱.ps1', '启动器模板.cs', 'IconBuilder.cs', 'FvUiTheme.cs')) {
                $fp = Join-Path $PSScriptRoot $f
                if (Test-Path -LiteralPath $fp) {
                    $parts += ('=' * 78); $parts += (' 文件：' + $f); $parts += ('=' * 78)
                    $parts += [System.IO.File]::ReadAllText($fp, [System.Text.Encoding]::UTF8)
                }
            }
            if ($parts.Count -gt 3) { $global:FullSourceText = ($parts -join "`r`n"); return $global:FullSourceText }
        }
    } catch {}
    return $null
}

# 确认弹窗：默认按钮为「否」（防呆），除非显式指定 -DefaultYes
function Confirm-Action {
    param([string]$Message, [string]$Title = '确认操作', [switch]$DefaultYes)
    if ($global:silentMode) { return $false }
    $defaultBtn = [System.Windows.Forms.MessageBoxDefaultButton]::Button2
    if ($DefaultYes) { $defaultBtn = [System.Windows.Forms.MessageBoxDefaultButton]::Button1 }
    $r = [System.Windows.Forms.MessageBox]::Show($Message, $Title, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question, $defaultBtn)
    return ($r -eq [System.Windows.Forms.DialogResult]::Yes)
}

# 信息提示弹窗（静默模式改为文本输出）
function Show-InfoBox {
    param([string]$Message, [string]$Title = $global:AppName)
    if ($global:silentMode) { Write-Output "[INFO] ${Title}: $Message"; return }
    [void][System.Windows.Forms.MessageBox]::Show($Message, $Title, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
}

# 警告提示弹窗
function Show-WarningBox {
    param([string]$Message, [string]$Title = $global:AppName)
    if ($global:silentMode) { Write-Output "[WARN] ${Title}: $Message"; return }
    [void][System.Windows.Forms.MessageBox]::Show($Message, $Title, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
}

# 错误提示弹窗
function Show-ErrorBox {
    param([string]$Message, [string]$Title = $global:AppName)
    if ($global:silentMode) { Write-Output "[ERROR] ${Title}: $Message"; return }
    [void][System.Windows.Forms.MessageBox]::Show($Message, $Title, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
}

# 安全读取 CIM/WMI 数据：优先 Get-CimInstance，失败回退 Get-WmiObject，异常不抛出
function Get-CimSafe {
    param([string]$ClassName, [string]$ClassNameSpace = 'root\cimv2')
    $result = @()
    try {
        $result = @(Get-CimInstance -ClassName $ClassName -Namespace $ClassNameSpace -ErrorAction Stop)
    } catch {
        try {
            if (Get-Command Get-WmiObject -ErrorAction SilentlyContinue) {
                $result = @(Get-WmiObject -Class $ClassName -Namespace $ClassNameSpace -ErrorAction Stop)
            }
        } catch { $result = @() }
    }
    return $result
}

# TCP 端口连通性测试（带超时，不会长时间卡住界面）
function Test-TcpPort {
    param([string]$TargetHost, [int]$Port, [int]$TimeoutMs = 2500, [switch]$Measure)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $client = New-Object System.Net.Sockets.TcpClient
    $ok = $false
    try {
        $iar = $client.BeginConnect($TargetHost, $Port, $null, $null)
        $waited = $iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false)
        if ($waited -and $client.Connected) { $client.EndConnect($iar); $ok = $true }
    } catch { $ok = $false }
    finally {
        try { $client.Close() } catch {}
        try { $client.Dispose() } catch {}
    }
    $sw.Stop()
    if ($Measure) { return [PSCustomObject]@{ Ok = $ok; Ms = [int]$sw.ElapsedMilliseconds } }
    return $ok
}

# 在后台静默运行控制台命令（CreateNoWindow），绝不弹出 cmd / 控制台窗口
function Invoke-HiddenCommand {
    param([string]$FilePath, [string]$Arguments = '', [int]$TimeoutMs = 30000)
    $proc = $null
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $FilePath
        $psi.Arguments = $Arguments
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Hidden
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $proc = New-Object System.Diagnostics.Process
        $proc.StartInfo = $psi
        [void]$proc.Start()
        $outTask = $proc.StandardOutput.ReadToEndAsync()
        $errTask = $proc.StandardError.ReadToEndAsync()
        if (-not $proc.WaitForExit($TimeoutMs)) {
            try { $proc.Kill() } catch {}
            return [PSCustomObject]@{ Ok = $false; ExitCode = -1; Output = ''; Error = 'timeout' }
        }
        $out = ''; $err = ''
        try { $out = $outTask.Result } catch {}
        try { $err = $errTask.Result } catch {}
        return [PSCustomObject]@{ Ok = ($proc.ExitCode -eq 0); ExitCode = $proc.ExitCode; Output = $out; Error = $err }
    } catch {
        return [PSCustomObject]@{ Ok = $false; ExitCode = -1; Output = ''; Error = $_.Exception.Message }
    } finally {
        try { if ($proc) { $proc.Dispose() } } catch {}
    }
}

# 统一 HTTP 请求（带超时与 UA），供天气/IP 定位接口使用
function Invoke-WebText {
    param([string]$Url, [int]$TimeoutSec = 8, [switch]$AsJson, [string]$UserAgent = 'Mozilla/5.0 FVToolbox/5.0')
    $headers = @{ 'User-Agent' = $UserAgent; 'Accept' = '*/*' }
    if ($AsJson) {
        return Invoke-RestMethod -Uri $Url -TimeoutSec $TimeoutSec -Headers $headers -UseBasicParsing -ErrorAction Stop
    }
    return Invoke-WebRequest -Uri $Url -TimeoutSec $TimeoutSec -Headers $headers -UseBasicParsing -ErrorAction Stop
}

# ============================================================================
# 三、数据目录、介绍文档与配置（首次运行自动生成）
# ============================================================================

# 获取程序所在目录（exe 模式由内嵌启动器传入 FV_EXE_PATH；脚本模式取脚本目录）
function Get-AppBaseDir {
    if ($env:FV_EXE_PATH -and (Test-Path -LiteralPath $env:FV_EXE_PATH)) { return (Split-Path -Parent $env:FV_EXE_PATH) }
    if ($PSCommandPath) { return (Split-Path -Parent $PSCommandPath) }
    try { return ([string][AppDomain]::CurrentDomain.BaseDirectory).TrimEnd('\') } catch { return (Get-Location).Path }
}

# 创建「FV清理工具箱资料」文件夹：优先程序同目录，不可写则回退到「文档」目录
function Ensure-DataFolder {
    $candidates = @()
    if ($global:baseDir) { $candidates += (Join-Path $global:baseDir 'FV清理工具箱资料') }
    $docs = [Environment]::GetFolderPath('MyDocuments')
    if ($docs) { $candidates += (Join-Path $docs 'FV清理工具箱资料') }
    foreach ($c in $candidates) {
        try {
            if (-not (Test-Path -LiteralPath $c)) { New-Item -ItemType Directory -Path $c -Force -ErrorAction Stop | Out-Null }
            $probe = Join-Path $c '.write_probe'
            [System.IO.File]::WriteAllText($probe, 'ok')
            Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
            return $c
        } catch { continue }
    }
    return $null
}

# 默认配置（阈值与自定义端点均可由用户在 config.json 中修改，提升灵活性）
function Get-DefaultConfig {
    return @{
        MemoryWarnPercent      = 85
        DiskWarnPercent        = 75
        DiskCriticalPercent    = 90
        StartupWarnCount       = 20
        EndpointTimeoutMs      = 2500
        WeatherTimeoutSec      = 8
        DefenderScanTimeoutSec = 180
        EnableDefenderScan     = $true
        EnableUdiskDeepClean   = $true
        CustomEndpoints        = @()
    }
}

# 读取并校验 config.json；损坏或越界时自动回退默认值，绝不因此崩溃
function Initialize-Config {
    $cfg = Get-DefaultConfig
    $path = Join-Path $global:dataDir 'config.json'
    if (-not (Test-Path -LiteralPath $path)) {
        $json = @'
{
  "MemoryWarnPercent": 85,
  "DiskWarnPercent": 75,
  "DiskCriticalPercent": 90,
  "StartupWarnCount": 20,
  "EndpointTimeoutMs": 2500,
  "WeatherTimeoutSec": 8,
  "DefenderScanTimeoutSec": 180,
  "EnableDefenderScan": true,
  "EnableUdiskDeepClean": true,
  "CustomEndpoints": [
    "www.qq.com:443|腾讯主站（自定义端点示例，可自行增删）"
  ]
}
'@
        try { Write-Utf8File -Path $path -Text $json } catch {}
        $cfg.CustomEndpoints = @('www.qq.com:443|腾讯主站（自定义端点示例，可自行增删）')
    } else {
        try {
            $raw = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
            $cfg.MemoryWarnPercent      = Read-ConfigInt $raw 'MemoryWarnPercent' 85 50 99
            $cfg.DiskWarnPercent        = Read-ConfigInt $raw 'DiskWarnPercent' 75 30 95
            $cfg.DiskCriticalPercent    = Read-ConfigInt $raw 'DiskCriticalPercent' 90 50 99
            $cfg.StartupWarnCount       = Read-ConfigInt $raw 'StartupWarnCount' 20 5 200
            $cfg.EndpointTimeoutMs      = Read-ConfigInt $raw 'EndpointTimeoutMs' 2500 300 15000
            $cfg.WeatherTimeoutSec      = Read-ConfigInt $raw 'WeatherTimeoutSec' 8 2 30
            $cfg.DefenderScanTimeoutSec = Read-ConfigInt $raw 'DefenderScanTimeoutSec' 180 30 1800
            $cfg.EnableDefenderScan     = Read-ConfigBool $raw 'EnableDefenderScan' $true
            $cfg.EnableUdiskDeepClean   = Read-ConfigBool $raw 'EnableUdiskDeepClean' $true
            $eps = @()
            $p = $raw.PSObject.Properties['CustomEndpoints']
            if ($p -and $p.Value) {
                foreach ($e in @($p.Value)) {
                    $s = ([string]$e).Trim()
                    if ($s -match '^[^\s:|]+:\d{1,5}(\|.*)?$') {
                        if ($s -notmatch '\|') { $s = $s + '|自定义端点' }
                        $eps += $s
                    }
                }
            }
            $cfg.CustomEndpoints = $eps
            if ($cfg.DiskCriticalPercent -le $cfg.DiskWarnPercent) { $cfg.DiskCriticalPercent = [Math]::Min(99, $cfg.DiskWarnPercent + 10) }
        } catch {
            $cfg = Get-DefaultConfig
        }
    }
    $global:config = $cfg
}

function Read-ConfigInt {
    param($Obj, [string]$Name, [int]$Default, [int]$Min, [int]$Max)
    try {
        $p = $Obj.PSObject.Properties[$Name]
        if ($p -and $null -ne $p.Value) {
            $v = [int]$p.Value
            if ($v -lt $Min) { $v = $Min }
            if ($v -gt $Max) { $v = $Max }
            return $v
        }
    } catch {}
    return $Default
}

function Read-ConfigBool {
    param($Obj, [string]$Name, [bool]$Default)
    try {
        $p = $Obj.PSObject.Properties[$Name]
        if ($p -and $null -ne $p.Value) {
            if ($p.Value -is [bool]) { return [bool]$p.Value }
            $s = ([string]$p.Value).ToLowerInvariant()
            if ($s -eq 'true' -or $s -eq '1') { return $true }
            if ($s -eq 'false' -or $s -eq '0') { return $false }
        }
    } catch {}
    return $Default
}

# 生成/刷新资料文件夹内的介绍文档（每次启动覆盖为本版本最新说明，不删除用户其他文件）
function Write-IntroFiles {
    try {
        # ---------- 01 开发者与开源许可 ----------
        $doc1 = @'
================================================================================
       FV清理工具箱（FV Cleanup Toolbox）  v6.0.0 · Edizione Italiana
================================================================================

一、开发设计者
  开发设计者：jiang mengfan（蒋梦梵）
  软件名称  ：FV清理工具箱
  当前版本  ：v6.0.0（意式磨砂玻璃界面版）
  运行平台  ：Windows 10 / Windows 11

二、开源许可说明（GNU AGPL-3.0）
  FV清理工具箱
  Copyright (C) jiang mengfan

  本项目采用 GNU Affero General Public License v3.0 (AGPL-3.0) 协议分发。
  你可以自由使用、修改、分发本项目，包括用于商业场景。

  核心约束：
  1. 如果你分发修改后的衍生版本，必须公开衍生版本的全部源代码，并且继续使用 AGPL-3.0 协议；
  2. 如果你将修改后的版本作为网络服务对外提供使用，同样必须公开衍生版本的全部源代码，继续使用 AGPL-3.0 协议。

  不允许将基于本项目修改而来的衍生作品闭源、私有化后商用。
  本软件按原样提供，不附带任何担保。

  协议原文：
  https://www.gnu.org/licenses/agpl-3.0.html
  本资料文件夹内的「License.txt」为 GNU AGPL-3.0 官方英文原文（完整条款）。

三、界面设计说明（v6.0.0 新增）
  整体采用意式文艺复兴 / 欧式游戏菜单风格的磨砂玻璃界面：
  - 深祖母绿夜色渐变背景 + 金箔暖光 + 陶土色余晖；
  - 教堂玫瑰窗金线线稿与织锦菱形暗纹；
  - 半透明磨砂象牙玻璃卡片 / 按钮 + 古金描边 + 顶部柔光与斜向霜纹；
  - 结合《王者荣耀》《英雄联盟》《迷你世界》等游戏主菜单式的大圆主按钮与圆形徽章入口卡片；
  - 主页面大圆形「电脑检测工具」按钮位于窗口正中心，左右两列 8 个快捷功能对称排布；
  - 垃圾清理弹窗参考火绒清理界面：清晰清单 + 大小统计 + 全选/清空 + 一键立即清理。

四、图标与代码签名信息
  图标底图：用户提供的花卉照片（已裁剪并绘制文字「FV」与「jiang mengfan FV」）
  图片底层元数据（PNG iTXt）：Author=jiang mengfan（蒋梦梵）、Copyright、
      Signature=jiang mengfan FV、License=GNU AGPL-3.0 等
  像素微调整（LSB 隐写）：在图标蓝色通道最低位嵌入签名「jiang mengfan FV」，
      每个像素仅改变 ±1，肉眼不可察觉；读取方式见「02_功能说明与可能的问题.txt」
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '01_开发者与开源许可.txt') -Text $doc1
        # 写入 GNU AGPL-3.0 官方英文原文（完整条款）
        try {
            if ($global:AgplText) {
                Write-Utf8File -Path (Join-Path $global:dataDir 'License.txt') -Text $global:AgplText
            }
        } catch {}

        # ---------- 02 功能说明与可能的问题 ----------
        $doc2 = @'
================================================================================
                     FV清理工具箱 · 功能说明与可能的问题
================================================================================

一、功能总览
  1. 系统概况：操作系统、品牌型号、设备类型、供电类型、开机时间、运行时长、
     CPU 型号/核心/使用率、内存容量与使用率。
  2. 磁盘与U盘：各固定分区容量与使用率预警；识别可移动磁盘（支持用户确认后
     仅清理其 Temp/tmp 并调用 Windows Defender 扫描，绝不删除个人文件）。
  3. 网络与安全：IP/网关/DNS、外网连通性测试（TCP 443/80）、防火墙状态、
     已安装杀毒软件、Defender 快速扫描（可选）；外网不通时提供「基础网络修复」
     与「重置 Winsock」二次确认，默认不做任何修改。
  4. 系统优化（只读诊断）：开机启动项、进程/服务数量、进程名统计、
     临时文件与回收站占用统计、手机/MTP 设备识别（出于安全只识别不删除）。
  5. 接口与端口：常用外部接口连通性与延迟、本机监听端口及风险提示、
     支持在 config.json 中添加自定义端点。
  6. 快速清理 / 深度清理：弹窗自选清理项（回收站、用户临时文件、系统临时文件、
     系统预读文件、Internet 临时缓存），先统计可释放空间，再二次确认后执行，
     逐项显示成功/失败数量。
  7. 更新系统 / 更新驱动：仅调用 Windows Update 联机「检查」，列出可用更新，
     不会在后台自动下载安装；确认后打开系统更新设置由用户手动操作。
  8. 报告管理：每次检测自动保存 TXT + XLSX 双格式报告到「报告」文件夹；
     报告管理仅列出、删除本工具生成的报告文件，不触碰桌面其他文件。
  9. 系统信息 / 今日天气：系统信息可另存 TXT；天气通过 IP 定位，多接口依次回退，
     支持保存天气分析报告。
 10. 首页快捷入口（v6 新增）：大圆按钮居中，左侧天气 / 系统信息 / 报告中心 /
     打开资料文件夹；右侧系统清理 / 接口与端口 / 检查更新 / 复制系统摘要。
 11. 首次运行只生成一个主文件夹「FV清理工具箱资料」，启动时内含：开源协议声明.txt、
     脚本须知.txt、完整源代码_开源.txt、01~04 介绍文档、License.txt（AGPL-3.0 官方原文）
     与 config.json；子文件夹（如「报告」「日志」）不预先创建，按实际运行按需生成。

二、界面与体验设计（v6.0.0「Edizione Italiana」）
  - 磨砂玻璃材质：磨砂象牙玻璃卡片与按钮、柔和阴影、金边高光、斜向霜纹；
  - 欧式意大利风格：深祖母绿夜色、古金与陶土红配色、教堂玫瑰窗线稿、金线画框；
  - 游戏菜单质感：借鉴《王者荣耀》《英雄联盟》《迷你世界》等游戏主菜单的「起始/开始」
    大圆按钮与带圆形徽章的入口卡片布局，融合意式磨砂玻璃与金箔质感；
  - 主页面中心大圆按钮「电脑检测工具」，左右两列 8 个徽章玻璃按钮对称分布，窗口缩放自动适配；
  - 工具页顶部玻璃标题栏 + 一键全检大按钮 + 5×2 玻璃功能按钮 + 玻璃日志区与进度条；
  - 垃圾清理弹窗参考火绒清理界面：清晰清单（复选框 + 名称/说明 + 右侧大小与项数）、
    支持全选/清空、底部实时合计已选项目与预计释放空间、「立即清理」一键操作；
  - 弹窗（系统信息 / 天气 / 清理 / 报告管理）统一为深色祖母绿 + 金色标题 + 玻璃内容卡片；
  - 直接启动：启动阶段不弹出命令提示符窗口、也不弹出权限询问框，直接进入主界面；
    非管理员时右上角提供可选「管理员模式」按钮（或右键 exe 以管理员身份运行）；
  - 无黑窗运行：exe 为 Windows GUI 子系统；后台调用 ipconfig / netsh 等命令均使用
    CreateNoWindow 静默执行，不弹出命令提示符窗口。

三、防呆与稳定性设计（对应「稳定性 92%、灵活性 97%」的设计目标）
  - 单实例互斥：重复打开会提示，避免多个窗口同时清理/扫描互相干扰。
  - 全局忙碌锁：任务执行期间所有功能按钮锁定并显示等待光标，防止重复点击。
  - 危险操作默认「否」：清理、网络修复、Winsock 重置、U盘清理等均二次确认，
    确认框默认按钮为「否」。
  - 清理保护：绝不删除程序自身目录/资料目录；只删除白名单目录内的内容；
    回收站清空后不可恢复，已在确认框中明确提示。
  - 检测与清理分离：系统优化只做只读诊断，不会像旧版本那样在检测时自动清空回收站。
  - 所有模块独立 try/catch：单个模块出错不影响其他模块，错误写入「日志」文件夹。
  - 纯 .NET 生成 XLSX：不依赖电脑是否安装 Excel/WPS。
  - 所有网络请求带超时与回退，所有 CIM/WMI 查询有异常保护。
  - 可配置：阈值、超时、开关、自定义端点都在 config.json，改配置无需改代码。
  - 文件全部 UTF-8（带 BOM）写出，避免中文乱码。

三、可能存在的问题与限制（请知悉）
  1. 天气与 IP 定位接口（ipwho.is、ip-api.com、myip.ipip.net、wttr.in）均为
     第三方公共服务，可能超时、限流或字段变化；失败时会提示并自动尝试备用接口。
  2. Windows Update 联机搜索首次可能耗时 1~3 分钟，期间窗口可能短暂无响应属正常。
  3. Defender 扫描需要系统存在 MpCmdRun.exe 且未被第三方杀软接管；扫描默认不执行，
     需要用户确认，等待超时后扫描可能仍在后台继续运行。
  4. 非管理员模式下：系统临时文件、ipconfig /renew、Winsock 重置、Defender 扫描、
     部分启动项信息可能不可用或失败，日志中会给出提示。
  5. 清理临时文件时，正在被占用的文件会自动跳过并计入「失败/跳过」数量，属正常现象。
  6. 手机/MTP 设备仅识别不清理，避免误删手机个人数据；U盘清理需要用户明确确认。
  7. 更新检查只负责「检查并列出」，不会代为安装驱动或系统补丁。
  8. 旧版针对「承载网络（hostednetwork）」的自动热点已移除（现代网卡大多不支持），
     改为打开 Windows 自带「移动热点」设置页面，更稳定可靠。
  9. 配置项格式错误时程序会自动回退默认值，不会崩溃，但你的错误配置不会生效。
 10. 本工具为本地辅助工具，检测结果仅供参考，不构成任何专业维修或安全保证。

四、配置文件 config.json 说明
  MemoryWarnPercent      内存使用率达到该百分比时提示偏高（默认 85，范围 50~99）
  DiskWarnPercent        磁盘使用率达到该百分比时提示偏紧（默认 75，范围 30~95）
  DiskCriticalPercent    磁盘使用率达到该百分比时红色严重预警（默认 90）
  StartupWarnCount       开机启动项超过该数量时提醒（默认 20）
  EndpointTimeoutMs      接口连通性测试超时毫秒数（默认 2500）
  WeatherTimeoutSec      天气/IP 接口超时秒数（默认 8）
  DefenderScanTimeoutSec Defender 扫描最长等待秒数（默认 180）
  EnableDefenderScan     是否在「网络与安全」里询问执行快速扫描（true/false）
  EnableUdiskDeepClean   是否在检测到 U 盘时询问深度清理（true/false）
  CustomEndpoints        自定义端点数组，格式："主机:端口|说明"

五、图标像素微调整（LSB 隐写）签名读取说明
  适用文件：图标文件夹中的「FV清理工具箱_图标.png」（256×256，32 位 ARGB）
  嵌入位置：从不透明像素第 9 个像素开始，按行优先顺序取蓝色通道最低位（LSB）
  数据结构：4 字节魔数 "JMFV" + 1 字节版本(1) + 2 字节大端长度 + UTF-8 正文
            + 4 字节大端 CRC32；正文为：
            "jiang mengfan FV | FV清理工具箱 | Copyright (c) jiang mengfan"
  同时写入 PNG iTXt 元数据：Title / Author / Copyright / Software / Comment /
            Signature / License，可用 ExifTool 或支持 PNG 元数据的看图工具查看。
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '02_功能说明与可能的问题.txt') -Text $doc2

        # ---------- 03 可尝试的接口与端口 ----------
        $doc3 = @'
================================================================================
                  FV清理工具箱 · 可尝试的接口与端口参考
================================================================================

一、可尝试的外部接口（本工具已使用 / 可自行替换）
  接口              地址                                    协议/端口    用途
  ipwho.is          https://ipwho.is/                       HTTPS/443    IP 定位（主）
  ip-api.com        http://ip-api.com/json/                 HTTP/80      IP 定位（备用1）
  myip.ipip.net     http://myip.ipip.net                    HTTP/80      IP 归属（备用2）
  wttr.in           https://wttr.in/?format=j1&lang=zh-cn   HTTPS/443    实时天气 JSON（主）
  wttr.in (HTTP)    http://wttr.in/?format=j1               HTTP/80      天气（备用）
  中国天气网        https://www.weather.com.cn/             HTTPS/443    天气参考网页
  Windows 更新      https://update.microsoft.com/           HTTPS/443    系统/驱动更新服务
  百度              https://www.baidu.com/                  HTTPS/443    外网连通性基准（主）
  百度 (HTTP)       http://www.baidu.com/                   HTTP/80      外网连通性基准（备）
  微软官网          https://www.microsoft.com/              HTTPS/443    外网参考
  自定义端点        在 config.json 的 CustomEndpoints 中按 "主机:端口|说明" 添加

二、可尝试的公共 DNS（TCP/UDP 53）
  223.5.5.5          阿里公共 DNS
  119.29.29.29       腾讯 DNSPod 公共 DNS
  114.114.114.114    114 DNS
  8.8.8.8            Google Public DNS
  1.1.1.1            Cloudflare DNS
  测试示例：nslookup www.baidu.com 223.5.5.5

三、本机常见端口（工具「接口端口」会列出实际监听情况与风险提示）
  端口        协议     说明
  135          TCP      RPC 端点映射（Windows 基础服务）
  139 / 445    TCP      NetBIOS / SMB 文件共享（对外网暴露风险高）
  3389         TCP      远程桌面（如非必要建议关闭或限制来源）
  5040 / 7680  TCP      传递优化（Windows 更新 P2P 缓存）
  5357 / 5358  TCP      WSD 网络发现与打印服务
  1900         UDP      SSDP / UPnP 发现
  5353         UDP      mDNS
  5900         TCP      VNC 远程控制（如出现请确认来源）
  5985 / 5986  TCP      WinRM 远程管理
  53           UDP/TCP  DNS 客户端
  67 / 68      UDP      DHCP 客户端
  80 / 443     TCP      HTTP / HTTPS 客户端常用端口
  22           TCP      SSH（如本机运行相关服务）
  21 / 23      TCP      FTP / Telnet（明文协议，不建议启用）

四、常用排查命令
  netstat -ano                         查看本机端口监听与连接
  Get-NetTCPConnection -State Listen    PowerShell 查看监听端口
  ipconfig /all                        查看 IP、网关、DNS
  ipconfig /flushdns                   刷新 DNS 缓存
  ping www.baidu.com                   测试基础连通性
  Test-NetConnection www.baidu.com -Port 443    PowerShell 测试端口
  netsh advfirewall show allprofiles   查看防火墙状态
  netsh wlan show interfaces           查看无线网卡状态
  ms-settings:network-mobilehotspot    打开 Windows 移动热点设置

五、提醒
  1. 以上外部接口均为公开免费服务，请勿高频请求；若需商用请自行确认接口条款。
  2. 不要随意把 135/139/445/3389/5900 等端口映射到公网。
  3. 使用公共 Wi-Fi 时，本工具的连通性测试仅做 TCP 连接判断，不发送任何个人文件。
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '03_可尝试的接口与端口.txt') -Text $doc3

        # ---------- 04 使用说明 ----------
        $doc4 = @'
================================================================================
                        FV清理工具箱 v6.0.0 · 使用说明
================================================================================

1. 启动
   双击「FV清理工具箱.exe」即可直接进入图形界面（不弹出命令提示符，也不弹出权限询问框）。
   默认以当前权限运行；如需完整功能，可点击主界面右上角「管理员模式」按钮，
   或右键 exe 选择「以管理员身份运行」。

2. 资料文件夹（运行时只生成一个主文件夹）
   程序启动时仅在本文件夹生成一个主文件夹「FV清理工具箱资料」，启动时包含：
     开源协议声明.txt           —— AGPL-3.0（APLv3）开源协议声明与核心约束
     脚本须知.txt               —— 开发设计者 jiang mengfan、脚本功能、文件夹生成规则
     完整源代码_开源.txt        —— 本项目完整源代码（带功能注释，AGPL-3.0 开源交付）
     01_开发者与开源许可.txt   —— 开发设计者与 AGPL-3.0 开源许可核心约束说明
     License.txt                —— GNU AGPL-3.0 官方英文原文（完整条款）
     02_功能说明与可能的问题.txt —— 全部功能、界面设计、防呆机制、可能问题、配置说明
     03_可尝试的接口与端口.txt  —— 可尝试的外部接口、公共 DNS、本机端口、排查命令
     04_使用说明.txt            —— 本文件
     config.json               —— 可修改的阈值、开关与自定义端点
   子文件夹不会在启动时预先创建，数量由具体运行决定：
     报告\                     —— 仅在生成检测报告时按需创建，保存 TXT 与 XLSX 报告
     日志\                     —— 仅在记录错误日志时按需创建

3. 主页（意式磨砂玻璃界面）
   - 正中心大圆形「电脑检测工具」按钮：点击进入工具页。
   - 左侧快捷按钮：今日天气 / 系统信息 / 报告中心 / 打开资料文件夹。
   - 右侧快捷按钮：系统清理 / 接口与端口 / 检查更新 / 复制系统摘要。
   - 底部玻璃信息栏显示版本、开发设计者、AGPL-3.0 许可与资料目录。

4. 工具页
   - 一键全检：依次执行 5 个检测模块，生成 TXT + XLSX 报告并询问是否打开报告目录。
   - 系统概况 / 磁盘与U盘 / 网络与安全 / 系统优化 / 接口端口：单独检测对应模块。
   - 快速清理 / 深度清理：弹出自选清理项窗口，确认后执行。
   - 更新系统 / 更新驱动：仅联机检查更新，不会自动安装。
   - 报告管理：打开报告文件夹、删除本工具生成的报告（不会碰其他文件）。

5. 防误操作提示
   - 任务执行期间按钮会锁定，请等待状态栏恢复「就绪」后再操作。
   - 清理、网络修复、Winsock 重置、U盘清理等确认框默认选中「否」。
   - 不带参数直接运行 exe 即可。
   - 可选命令行参数：
       -SelfTest   静默自检模式：不弹窗，自动验证核心功能并输出自检结果
       -NoElevate  兼容保留：启动时本来就不会弹出权限询问框
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '04_使用说明.txt') -Text $doc4

        # ---------- 开源协议声明 ----------
        $docLicenseDecl = @'
================================================================================
          FV清理工具箱 · 开源协议声明（GNU AGPL-3.0 / APLv3）
================================================================================
软件名称  ：FV清理工具箱（FV Cleanup Toolbox） v6.0.0
开发设计者：jiang mengfan（蒋梦梵）
版权声明  ：Copyright (C) jiang mengfan

一、协议类型
  本项目采用 GNU Affero General Public License v3.0 协议开源分发。
  该协议通常简写为 AGPL-3.0（亦写作 APLv3）。
  协议官方原文：https://www.gnu.org/licenses/agpl-3.0.html
  本资料文件夹内的「License.txt」为 GNU AGPL-3.0 官方英文原文（完整条款）。

二、你可以自由
  1. 使用、运行、研究本项目；
  2. 修改、复制、分发本项目，包括用于商业场景。

三、必须遵守的核心约束
  1. 如果你分发本软件或修改后的衍生版本，必须公开衍生版本的全部源代码，
     并且继续使用 AGPL-3.0 协议；
  2. 如果你将修改后的版本作为网络服务对外提供使用，同样必须公开衍生版本的
     全部源代码，并继续使用 AGPL-3.0 协议；
  3. 不允许将基于本项目修改而来的衍生作品闭源、私有化后商用；
  4. 必须保留原作者署名（jiang mengfan）与本协议声明。

四、免责声明
  本软件按原样提供，不附带任何明示或暗示的担保；使用本软件产生的风险由使用者自行承担。
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '开源协议声明.txt') -Text $docLicenseDecl

        # ---------- 脚本须知 ----------
        $docScriptNotice = @'
================================================================================
                         FV清理工具箱 · 脚本须知
================================================================================
软件名称  ：FV清理工具箱（FV Cleanup Toolbox） v6.0.0
开发设计者：jiang mengfan（蒋梦梵）
开源协议  ：GNU AGPL-3.0（APLv3）

一、设计开发作者
  jiang mengfan（蒋梦梵）—— 本脚本/软件的设计、开发与维护者。

二、脚本功能
  1. 系统概况：操作系统、品牌型号、CPU、内存、开机时间与运行时长；
  2. 磁盘与U盘：固定磁盘容量与使用率预警；识别可移动磁盘，经用户确认后
     仅清理其 Temp/tmp 并调用 Windows Defender 扫描，不删除个人文件；
  3. 网络与安全：IP/网关/DNS、外网连通性、防火墙、杀毒软件、Defender 扫描，
     外网异常时提供经二次确认的基础网络修复与 Winsock 重置；
  4. 系统优化（只读诊断）：开机启动项、进程/服务统计、临时文件与回收站占用、
     手机/MTP 设备识别（只识别不删除）；
  5. 接口与端口：常用外部接口连通性与延迟、本机监听端口与风险提示；
  6. 快速清理 / 深度清理：回收站、用户临时文件、系统临时文件、系统预读文件、
     Internet 临时缓存；支持自选项目、全选/清空、统计大小并二次确认后清理；
  7. 更新系统 / 更新驱动：仅联机检查，不自动安装；
  8. 报告管理：自动保存 TXT + XLSX 报告，支持查看目录、打开目录与删除本工具报告；
  9. 系统信息 / 今日天气 / 复制系统摘要：查看、另存 TXT 或复制到剪贴板；
 10. 一键全检：依次执行 5 个检测模块并生成 TXT + XLSX 检测报告。

三、文件夹生成规则（重要说明）
  1. 本脚本/程序每次运行，只会在程序所在目录生成「一个主文件夹」：
       FV清理工具箱资料\
  2. 启动时主文件夹内只写入文件（说明文档、开源协议声明、脚本须知、
     完整源代码_开源.txt、License.txt、config.json），不预先创建子文件夹。
  3. 子文件夹不预先创建，数量由具体运行决定，按需生成，例如：
       - 实际生成检测报告时，才会创建「报告」子文件夹；
       - 实际记录错误日志时，才会创建「日志」子文件夹；
     如果本次运行没有产生报告或错误日志，则不会出现相应子文件夹。
  4. 除「FV清理工具箱资料」这一个主文件夹外，程序不会在程序目录外另建主文件夹；
     所有生成内容都保存在该主文件夹内。

四、运行说明
  双击 FV清理工具箱.exe 即可直接以图形界面运行，不弹出命令提示符窗口。
  可选命令行参数：
       -SelfTest   静默自检，不弹窗，输出自检结果
       -NoElevate  兼容保留（程序默认直接以当前权限启动，不弹权限询问框）
================================================================================
'@
        Write-Utf8File -Path (Join-Path $global:dataDir '脚本须知.txt') -Text $docScriptNotice

        # ---------- 完整源代码（AGPL-3.0 开源交付，随程序运行生成） ----------
        try {
            $fullSrcRuntime = Get-RuntimeFullSourceText
            if ($fullSrcRuntime) {
                Write-Utf8File -Path (Join-Path $global:dataDir '完整源代码_开源.txt') -Text $fullSrcRuntime
            }
        } catch { Write-ErrorLog 'WriteFullSource' $_ }
    } catch { Write-ErrorLog 'WriteIntroFiles' $_ }
}

# 初始化数据目录结构（启动时只生成一个主文件夹，子文件夹按实际运行按需生成）
function Initialize-DataEnvironment {
    $global:baseDir = Get-AppBaseDir
    $global:dataDir = Ensure-DataFolder
    if ($global:dataDir) {
        $global:reportDir = Join-Path $global:dataDir '报告'
        $global:logDir    = Join-Path $global:dataDir '日志'
        # 注意：这里不预创建「报告」「日志」子文件夹，保持启动时只有一个主文件夹
        Write-IntroFiles
        Initialize-Config
    } else {
        $global:config = Get-DefaultConfig
        $global:dataDir = Join-Path $env:TEMP 'FV清理工具箱资料'
        $global:reportDir = Join-Path $global:dataDir '报告'
        $global:logDir = Join-Path $global:dataDir '日志'
        try { $global:dataDir = Ensure-DataSubDir $global:dataDir } catch {}
        Write-IntroFiles
    }
}

# ============================================================================
# 四、日志、进度与报告基础函数
# ============================================================================

# 向工具页日志框追加一行（不同颜色），并泵送消息保持界面响应
function Write-Log {
    param([string]$Message = '', [string]$Color = 'Black')
    try {
        if ($global:rtbLog -and -not $global:rtbLog.IsDisposed) {
            if ($global:rtbLog.TextLength -gt 400000) { $global:rtbLog.Clear() }
            # 深色磨砂日志区适配：把原本为白底设计的颜色映射为高对比暖色系
            $logColorMap = @{
                'Black'      = [System.Drawing.Color]::FromArgb(237, 228, 211)
                'White'      = [System.Drawing.Color]::FromArgb(245, 237, 224)
                'Gray'       = [System.Drawing.Color]::FromArgb(156, 170, 160)
                'DarkGray'   = [System.Drawing.Color]::FromArgb(176, 188, 178)
                'Green'      = [System.Drawing.Color]::FromArgb(158, 214, 172)
                'DarkGreen'  = [System.Drawing.Color]::FromArgb(158, 214, 172)
                'Red'        = [System.Drawing.Color]::FromArgb(242, 142, 124)
                'DarkRed'    = [System.Drawing.Color]::FromArgb(242, 142, 124)
                'Blue'       = [System.Drawing.Color]::FromArgb(134, 190, 236)
                'DarkBlue'   = [System.Drawing.Color]::FromArgb(134, 190, 236)
                'Yellow'     = [System.Drawing.Color]::FromArgb(236, 200, 132)
                'DarkOrange' = [System.Drawing.Color]::FromArgb(236, 200, 132)
                'Orange'     = [System.Drawing.Color]::FromArgb(236, 200, 132)
            }
            $c = [System.Drawing.Color]::Empty
            if ($logColorMap.ContainsKey($Color)) { $c = $logColorMap[$Color] }
            else { $c = [System.Drawing.Color]::FromName($Color) }
            if ($c.IsEmpty) { $c = [System.Drawing.Color]::FromArgb(237, 228, 211) }
            $global:rtbLog.SelectionStart = $global:rtbLog.TextLength
            $global:rtbLog.SelectionLength = 0
            $global:rtbLog.SelectionColor = $c
            $global:rtbLog.AppendText($Message + "`r`n")
            $global:rtbLog.SelectionColor = [System.Drawing.Color]::FromArgb(237, 228, 211)
            $global:rtbLog.ScrollToCaret()
        }
    } catch {}
    if ($global:uiBuilt -and $global:mainForm -and -not $global:mainForm.IsDisposed) {
        try { [System.Windows.Forms.Application]::DoEvents() } catch {}
    }
}

# 更新底部进度条（0~100 自动限幅）
function Update-Progress {
    param([int]$Percent)
    try {
        if ($Percent -lt 0) { $Percent = 0 }
        if ($Percent -gt 100) { $Percent = 100 }
        if ($global:progressBar -and -not $global:progressBar.IsDisposed) { $global:progressBar.Value = $Percent }
        if ($global:uiBuilt) { [System.Windows.Forms.Application]::DoEvents() }
    } catch {}
}

# 更新底部状态文字与颜色
function Set-Status {
    param([string]$Text, [string]$ColorName = 'DarkGreen')
    try {
        if ($global:lblStatus -and -not $global:lblStatus.IsDisposed) {
            $global:lblStatus.Text = $Text
            $statusMap = @{
                'DarkGreen'  = [System.Drawing.Color]::FromArgb(168, 220, 182)
                'Green'      = [System.Drawing.Color]::FromArgb(168, 220, 182)
                'Red'        = [System.Drawing.Color]::FromArgb(246, 154, 138)
                'DarkRed'    = [System.Drawing.Color]::FromArgb(246, 154, 138)
                'DarkOrange' = [System.Drawing.Color]::FromArgb(240, 206, 142)
                'Orange'     = [System.Drawing.Color]::FromArgb(240, 206, 142)
                'Blue'       = [System.Drawing.Color]::FromArgb(150, 202, 242)
                'DarkBlue'   = [System.Drawing.Color]::FromArgb(150, 202, 242)
                'Black'      = [System.Drawing.Color]::FromArgb(245, 237, 224)
            }
            if ($statusMap.ContainsKey($ColorName)) { $global:lblStatus.ForeColor = $statusMap[$ColorName] }
            else {
                $c = [System.Drawing.Color]::FromName($ColorName)
                if (-not $c.IsEmpty) { $global:lblStatus.ForeColor = $c }
            }
        }
        if ($global:uiBuilt) { [System.Windows.Forms.Application]::DoEvents() }
    } catch {}
}

# 清空日志框
function Clear-Log {
    try { if ($global:rtbLog -and -not $global:rtbLog.IsDisposed) { $global:rtbLog.Clear() } } catch {}
}

# 初始化一份新报告
function Init-Report {
    $global:report = New-Object System.Collections.Generic.List[string]
    $global:reportData = New-Object System.Collections.Generic.List[object]
    $global:report.Add('=' * 78)
    $global:report.Add('                          FV清理工具箱 - 检测报告')
    $global:report.Add('            开发设计者：jiang mengfan（蒋梦梵）  v' + $global:AppVersion)
    $global:report.Add('=' * 78)
    $global:report.Add("  检查时间：$(Get-Date -Format 'yyyy年MM月dd日 HH点mm分ss秒')")
    $global:report.Add("  计算机名：$env:COMPUTERNAME    当前用户：$env:USERNAME")
    $global:report.Add('=' * 78)
    $global:report.Add('')
}

# 追加一行到报告，同时显示在日志框
function Add-ReportLine {
    param([string]$Line = '', [string]$Color = 'Black')
    $global:report.Add([string]$Line)
    Write-Log $Line $Color
}

# 追加一条结构化数据（用于 XLSX 导出）
function Add-ReportData {
    param([string]$Category, [string]$Item, [string]$Result, [int]$Order = 0)
    $global:reportData.Add([PSCustomObject]@{
        序号 = 0
        分类 = $Category
        项目 = $Item
        结果 = $Result
        Order = $Order
    })
}

# 保存文本报告到「报告」文件夹，返回完整路径
function Save-TextReport {
    param([string]$Name, [string]$Text)
    if (-not $global:reportDir) { return $null }
    if (-not $PSBoundParameters.ContainsKey('Text')) { $Text = ($global:report -join "`r`n") }
    [void](Ensure-DataSubDir $global:reportDir)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $safeName = ($Name -replace '[\\/:*?"<>|]', '_')
    $file = Join-Path $global:reportDir ("${safeName}_${stamp}.txt")
    Write-Utf8File -Path $file -Text $Text
    $global:lastReportFile = $file
    return $file
}

# 清理 XML 非法字符并转义，供 XLSX 单元格文本使用
function ConvertTo-XlsxText {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $s = [string]$Text
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    if ($s.Length -gt 32000) { $s = $s.Substring(0, 32000) }
    return [System.Security.SecurityElement]::Escape($s)
}

# 纯 .NET 生成 XLSX（OpenXML + Zip），不依赖 Excel/WPS
function Export-ReportToXlsx {
    param([string]$ReportName = '检测报告', [string]$SheetName = '检测结果')
    if (-not $global:reportDir) { return $null }
    [void](Ensure-DataSubDir $global:reportDir)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $safeName = ($ReportName -replace '[\\/:*?"<>|]', '_')
    $file = Join-Path $global:reportDir ("${safeName}_${stamp}.xlsx")
    $safeSheet = ($SheetName -replace '[\\/:*?\[\]]', '_')
    if ($safeSheet.Length -gt 31) { $safeSheet = $safeSheet.Substring(0, 31) }
    if ([string]::IsNullOrWhiteSpace($safeSheet)) { $safeSheet = '检测结果' }

    $rows = @($global:reportData | Sort-Object Order, 分类)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="20"/><cols><col min="1" max="1" width="8" customWidth="1"/><col min="2" max="2" width="16" customWidth="1"/><col min="3" max="4" width="30" customWidth="1"/><col min="4" max="4" width="72" customWidth="1"/></cols><sheetData>')

    $titleText = ConvertTo-XlsxText ("FV清理工具箱 - " + $ReportName)
    $timeText  = ConvertTo-XlsxText ("生成时间：" + (Get-Date -Format 'yyyy年MM月dd日 HH点mm分ss秒') + "    开发设计者：jiang mengfan（蒋梦梵）")
    [void]$sb.Append('<row r="1" ht="34" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>' + $titleText + '</t></is></c><c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="1"/></row>')
    [void]$sb.Append('<row r="2" ht="22" customHeight="1"><c r="A2" s="0" t="inlineStr"><is><t>' + $timeText + '</t></is></c><c r="B2" s="0"/><c r="C2" s="0"/><c r="D2" s="0"/></row>')
    [void]$sb.Append('<row r="3" ht="6" customHeight="1"/>')
    $headers = @('序号', '分类', '项目', '结果')
    [void]$sb.Append('<row r="4" ht="24" customHeight="1">')
    $colLetters = @('A', 'B', 'C', 'D')
    for ($c = 0; $c -lt 4; $c++) {
        [void]$sb.Append('<c r="' + $colLetters[$c] + '4" s="1" t="inlineStr"><is><t>' + $headers[$c] + '</t></is></c>')
    }
    [void]$sb.Append('</row>')

    $rowNo = 5
    $idx = 1
    foreach ($d in $rows) {
        $style = 0
        $resText = [string]$d.结果
        if ($resText -match '⚠|❌|🔴|🟡|不足|异常|偏高|过多|失败|风险|警告') { $style = 2 }
        elseif ($resText -match '✅|良好|充裕|正常|启用|完成|通过|成功') { $style = 3 }
        $vCat = ConvertTo-XlsxText ([string]$d.分类)
        $vItem = ConvertTo-XlsxText ([string]$d.项目)
        $vRes = ConvertTo-XlsxText $resText
        [void]$sb.Append('<row r="' + $rowNo + '">')
        [void]$sb.Append('<c r="A' + $rowNo + '" s="' + $style + '"><v>' + $idx + '</v></c>')
        [void]$sb.Append('<c r="B' + $rowNo + '" s="' + $style + '" t="inlineStr"><is><t>' + $vCat + '</t></is></c>')
        [void]$sb.Append('<c r="C' + $rowNo + '" s="' + $style + '" t="inlineStr"><is><t>' + $vItem + '</t></is></c>')
        [void]$sb.Append('<c r="D' + $rowNo + '" s="' + $style + '" t="inlineStr"><is><t xml:space="preserve">' + $vRes + '</t></is></c>')
        [void]$sb.Append('</row>')
        $rowNo++
        $idx++
    }
    [void]$sb.Append('</sheetData><mergeCells count="2"><mergeCell ref="A1:D1"/><mergeCell ref="A2:D2"/></mergeCells></worksheet>')
    $sheetXml = $sb.ToString()

    $workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + (ConvertTo-XlsxText $safeSheet) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'
    $workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
    $stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="4"><font><sz val="11"/><name val="微软雅黑"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="微软雅黑"/></font><font><b/><sz val="11"/><color rgb="FFC00000"/><name val="微软雅黑"/></font><font><sz val="11"/><color rgb="FF008000"/><name val="微软雅黑"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF4472C4"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyBorder="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="3" fillId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

    $parts = @(
        @{ Name = '[Content_Types].xml'; Text = $contentTypes },
        @{ Name = '_rels/.rels'; Text = $rootRels },
        @{ Name = 'xl/workbook.xml'; Text = $workbookXml },
        @{ Name = 'xl/_rels/workbook.xml.rels'; Text = $workbookRels },
        @{ Name = 'xl/styles.xml'; Text = $stylesXml },
        @{ Name = 'xl/worksheets/sheet1.xml'; Text = $sheetXml }
    )
    try {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
        $enc = New-Object System.Text.UTF8Encoding($false)
        $zip = [System.IO.Compression.ZipFile]::Open($file, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($p in $parts) {
                $entry = $zip.CreateEntry($p.Name)
                $s = $entry.Open()
                try {
                    $bytes = $enc.GetBytes([string]$p.Text)
                    $s.Write($bytes, 0, $bytes.Length)
                } finally { $s.Dispose() }
            }
        } finally { $zip.Dispose() }
        $global:lastReportFile = $file
        return $file
    } catch {
        Write-ErrorLog 'Export-ReportToXlsx' $_
        return $null
    }
}

# ============================================================================
# 五、检测模块（全部只读，不改动系统设置）
# ============================================================================

# 采集系统概况快照（供「系统概况检测」和「查看系统信息」弹窗共用）
function Get-SystemSnapshot {
    $snap = @{
        OSName = '未知'; OSArch = '未知'; Manufacturer = '未知'; Model = '未知'; DeviceType = '未知'
        HasBattery = $false; BootTime = '未知'; Uptime = '未知'; CpuName = '未知'; Cores = 0; Logical = 0
        CpuLoad = $null; TotalGB = 0.0; UsedGB = 0.0; FreeGB = 0.0; MemPercent = 0.0; MemWarn = $false; MemOk = $false
    }
    try {
        $os = @(Get-CimSafe 'Win32_OperatingSystem') | Select-Object -First 1
        $freeKB = 0.0
        if ($os) {
            if ($os.Caption) { $snap.OSName = ([string]$os.Caption) -replace '^Microsoft\s+', '' }
            if ($os.OSArchitecture) { $snap.OSArch = [string]$os.OSArchitecture }
            if ($os.FreePhysicalMemory) { try { $freeKB = [double]$os.FreePhysicalMemory } catch { $freeKB = 0.0 } }
            $rawBoot = $os.LastBootUpTime
            $bootDt = $null
            if ($rawBoot -is [datetime]) { $bootDt = $rawBoot }
            elseif ($rawBoot) { try { $bootDt = [System.Management.ManagementDateTimeConverter]::ToDateTime([string]$rawBoot) } catch { $bootDt = $null } }
            if ($bootDt) {
                $snap.BootTime = $bootDt.ToString('yyyy-MM-dd HH:mm:ss')
                $up = (Get-Date) - $bootDt
                if ($up.TotalSeconds -ge 0) { $snap.Uptime = "$($up.Days)天 $($up.Hours)小时 $($up.Minutes)分钟" }
            }
        }
        $cs = @(Get-CimSafe 'Win32_ComputerSystem') | Select-Object -First 1
        if ($cs) {
            if ($cs.Manufacturer) { $snap.Manufacturer = ([string]$cs.Manufacturer).Trim() }
            if ($cs.Model) { $snap.Model = ([string]$cs.Model).Trim() }
            if ($snap.Manufacturer -match 'To Be Filled|OEM|兼容|公模|System manufacturer|Default string') {
                $snap.DeviceType = '公模机（兼容机/组装机）'
            } else {
                $snap.DeviceType = "品牌机（$($snap.Manufacturer)）"
            }
            if ($cs.TotalPhysicalMemory) {
                try { $snap.TotalGB = [math]::Round(([double]$cs.TotalPhysicalMemory) / 1GB, 2) } catch {}
            }
        }
        $batt = @(Get-CimSafe 'Win32_Battery')
        if ($batt.Count -gt 0) { $snap.HasBattery = $true }
        if ($snap.TotalGB -gt 0) {
            $snap.FreeGB = [math]::Round($freeKB / 1MB, 2)
            if ($snap.FreeGB -lt 0) { $snap.FreeGB = 0 }
            $snap.UsedGB = [math]::Round($snap.TotalGB - $snap.FreeGB, 2)
            if ($snap.UsedGB -lt 0) { $snap.UsedGB = 0 }
            $snap.MemPercent = [math]::Round(($snap.UsedGB / $snap.TotalGB) * 100, 1)
            if ($snap.MemPercent -ge [double]$global:config.MemoryWarnPercent) { $snap.MemWarn = $true } else { $snap.MemOk = $true }
        }
        $cpus = @(Get-CimSafe 'Win32_Processor')
        if ($cpus.Count -gt 0) {
            $names = @(); $cores = 0; $logical = 0; $loadSum = 0; $loadCnt = 0
            foreach ($c in $cpus) {
                if ($c.Name) { $names += ([string]$c.Name).Trim() }
                $cores += [int]$c.NumberOfCores
                $logical += [int]$c.NumberOfLogicalProcessors
                if ($null -ne $c.LoadPercentage) { try { $loadSum += [int]$c.LoadPercentage; $loadCnt++ } catch {} }
            }
            $snap.CpuName = ($names -join ' / ')
            if ([string]::IsNullOrWhiteSpace($snap.CpuName)) { $snap.CpuName = '未知' }
            $snap.Cores = $cores
            $snap.Logical = $logical
            if ($loadCnt -gt 0) { $snap.CpuLoad = [Math]::Min(100, [int][math]::Round($loadSum / $loadCnt, 0)) }
        }
    } catch { Write-ErrorLog 'Get-SystemSnapshot' $_ }
    return [PSCustomObject]$snap
}

# 模块 1：系统概况检测
function Scan-SystemInfo {
    Write-Log "`n[系统概况] 开始检测..." 'Blue'
    Set-Status '正在检测系统概况...' 'DarkOrange'
    Update-Progress 5
    try {
        $s = Get-SystemSnapshot
        Add-ReportLine '【系统概况】'
        Add-ReportLine "  操作系统：$($s.OSName)（$($s.OSArch)）"
        Add-ReportData -Category '系统概况' -Item '操作系统' -Result "$($s.OSName)（$($s.OSArch)）" -Order 1
        Add-ReportLine "  品牌型号：$($s.Manufacturer) $($s.Model)"
        Add-ReportData -Category '系统概况' -Item '品牌型号' -Result "$($s.Manufacturer) $($s.Model)" -Order 2
        Add-ReportLine "  设备类型：$($s.DeviceType)"
        Add-ReportData -Category '系统概况' -Item '设备类型' -Result $s.DeviceType -Order 3
        if ($s.HasBattery) { $power = '笔记本电脑（检测到电池）' } else { $power = '台式电脑或工作站（无电池）' }
        Add-ReportLine "  供电类型：$power"
        Add-ReportData -Category '系统概况' -Item '供电类型' -Result $power -Order 4
        Add-ReportLine "  上次开机：$($s.BootTime)"
        Add-ReportData -Category '系统概况' -Item '上次开机时间' -Result $s.BootTime -Order 5
        Add-ReportLine "  已运行时间：$($s.Uptime)"
        Add-ReportData -Category '系统概况' -Item '已运行时间' -Result $s.Uptime -Order 6
        Update-Progress 30
        Add-ReportLine "  CPU型号：$($s.CpuName)"
        Add-ReportData -Category '系统概况' -Item 'CPU型号' -Result $s.CpuName -Order 7
        Add-ReportLine "  CPU核心：物理 $($s.Cores) 个，逻辑 $($s.Logical) 个"
        Add-ReportData -Category '系统概况' -Item 'CPU核心数' -Result "物理 $($s.Cores) 个，逻辑 $($s.Logical) 个" -Order 8
        if ($null -ne $s.CpuLoad) {
            Add-ReportLine "  CPU使用率：$($s.CpuLoad)%"
            Add-ReportData -Category '系统概况' -Item 'CPU使用率' -Result "$($s.CpuLoad)%" -Order 9
        }
        Update-Progress 65
        if ($s.TotalGB -gt 0) {
            Add-ReportLine "  内存容量：$($s.TotalGB) GB（已用 $($s.UsedGB) GB，$($s.MemPercent)%，空闲 $($s.FreeGB) GB）"
            Add-ReportData -Category '系统概况' -Item '内存容量' -Result "$($s.TotalGB) GB（已用 $($s.UsedGB) GB，$($s.MemPercent)%，空闲 $($s.FreeGB) GB）" -Order 10
            if ($s.MemWarn) {
                Add-ReportLine "  ⚠️ 内存使用率偏高（阈值 $($global:config.MemoryWarnPercent)%）" 'DarkOrange'
                Add-ReportData -Category '系统概况' -Item '内存状态' -Result '⚠️ 内存使用率偏高' -Order 11
            } else {
                Add-ReportLine '  ✅ 内存状态良好' 'DarkGreen'
                Add-ReportData -Category '系统概况' -Item '内存状态' -Result '✅ 内存状态良好' -Order 11
            }
        } else {
            Add-ReportLine '  ⚠️ 无法获取内存容量信息' 'DarkOrange'
            Add-ReportData -Category '系统概况' -Item '内存状态' -Result '⚠️ 无法获取内存容量信息' -Order 11
        }
        Update-Progress 100
        Add-ReportLine "`n✅ 系统概况检测完成！" 'DarkGreen'
        Set-Status '系统概况检测完成' 'DarkGreen'
    } catch {
        Write-ErrorLog 'Scan-SystemInfo' $_
        Add-ReportLine "⚠️ 系统概况检测出错：$($_.Exception.Message)" 'Red'
        Add-ReportData -Category '系统概况' -Item '检测状态' -Result "⚠️ 检测出错：$($_.Exception.Message)" -Order 99
        Set-Status '系统概况检测出错' 'Red'
    }
}

# 模块 2：磁盘与 U 盘检测（可选深度处理前必须用户确认）
function Scan-DiskAndUSB {
    Write-Log "`n[磁盘与U盘] 开始检测..." 'Blue'
    Set-Status '正在检测磁盘与U盘...' 'DarkOrange'
    Update-Progress 5
    $diskOrder = 20
    try {
        Add-ReportLine '【磁盘空间】'
        $disks = @(Get-CimSafe 'Win32_LogicalDisk')
        $fixed = @($disks | Where-Object { $_.DriveType -eq 3 })
        if ($fixed.Count -eq 0) {
            Add-ReportLine '  ⚠️ 未检测到固定磁盘' 'DarkOrange'
            Add-ReportData -Category '磁盘与U盘' -Item '固定磁盘' -Result '⚠️ 未检测到固定磁盘' -Order $diskOrder; $diskOrder++
        }
        foreach ($disk in $fixed) {
            try {
                $d = [string]$disk.DeviceID
                $sizeBytes = 0.0; $freeBytes = 0.0
                if ($null -ne $disk.Size) { $sizeBytes = [double]$disk.Size }
                if ($null -ne $disk.FreeSpace) { $freeBytes = [double]$disk.FreeSpace }
                if ($sizeBytes -le 0) {
                    $diskResult = "$d 盘：无法获取容量（磁盘可能未就绪）"
                    Add-ReportLine "  $diskResult" 'DarkOrange'
                    Add-ReportData -Category '磁盘与U盘' -Item "$d 磁盘空间" -Result $diskResult -Order $diskOrder
                } else {
                    $size = [math]::Round($sizeBytes / 1GB, 2)
                    $free = [math]::Round($freeBytes / 1GB, 2); if ($free -lt 0) { $free = 0 }
                    $used = [math]::Round($size - $free, 2); if ($used -lt 0) { $used = 0 }
                    $pct = [math]::Round(($used / $size) * 100, 1)
                    $warn = ' ✅ 空间充裕'
                    if ($pct -ge [double]$global:config.DiskCriticalPercent) { $warn = ' 🔴 空间严重不足！' }
                    elseif ($pct -ge [double]$global:config.DiskWarnPercent) { $warn = ' 🟡 空间偏紧' }
                    $diskResult = "$d 盘：$size GB，已用 $used GB，剩 $free GB（$pct%）$warn"
                    Add-ReportLine "  $diskResult"
                    Add-ReportData -Category '磁盘与U盘' -Item "$d 磁盘空间" -Result $diskResult -Order $diskOrder
                }
            } catch { Write-ErrorLog 'Scan-DiskAndUSB.Disk' $_ }
            $diskOrder++
        }
        Update-Progress 40
        Add-ReportLine "`n【U盘检测】"
        $removable = @($disks | Where-Object { $_.DriveType -eq 2 })
        $usbWithMedia = @()
        if ($removable.Count -eq 0) {
            Add-ReportLine '  未检测到可移动U盘。'
            Add-ReportData -Category '磁盘与U盘' -Item 'U盘检测' -Result '未检测到可移动U盘' -Order $diskOrder
            $diskOrder++
        } else {
            foreach ($u in $removable) {
                try {
                    $letter = [string]$u.DeviceID
                    $sizeBytes = 0.0; $freeBytes = 0.0
                    if ($null -ne $u.Size) { $sizeBytes = [double]$u.Size }
                    if ($null -ne $u.FreeSpace) { $freeBytes = [double]$u.FreeSpace }
                    if ($sizeBytes -gt 0) {
                        $size = [math]::Round($sizeBytes / 1GB, 2)
                        $free = [math]::Round($freeBytes / 1GB, 2)
                        $usbInfo = "发现U盘：$letter（容量 $size GB，剩余 $free GB）"
                        $usbWithMedia += $letter
                    } else {
                        $usbInfo = "发现可移动设备：$letter（未插入存储介质或读卡器为空）"
                    }
                    Add-ReportLine "  ✅ $usbInfo" 'DarkGreen'
                    Add-ReportData -Category '磁盘与U盘' -Item "U盘 $letter" -Result "✅ $usbInfo" -Order $diskOrder
                } catch { Write-ErrorLog 'Scan-DiskAndUSB.Usb' $_ }
                $diskOrder++
            }
        }
        Update-Progress 65
        if ($usbWithMedia.Count -gt 0 -and $global:config.EnableUdiskDeepClean) {
            $askText = "检测到可移动磁盘：$($usbWithMedia -join '、')。`n`n是否仅清理其 Temp / tmp 临时文件夹，并调用 Windows Defender 扫描该盘？`n（不会删除您的个人文件；默认选择「否」跳过）"
            if (Confirm-Action $askText 'U盘深度处理') {
                Add-ReportLine "`n【U盘清理与扫描】"
                $defenderPath = Join-Path $env:ProgramFiles 'Windows Defender\MpCmdRun.exe'
                foreach ($letter in $usbWithMedia) {
                    Write-Log "  正在处理 $letter ..." 'Blue'
                    foreach ($sub in @('Temp', 'tmp', 'Windows\Temp')) {
                        $folder = "$letter\$sub"
                        try {
                            if (Test-Path -LiteralPath $folder) {
                                $items = @(Get-ChildItem -LiteralPath $folder -Force -ErrorAction SilentlyContinue)
                                foreach ($it in $items) {
                                    try { Remove-Item -LiteralPath $it.FullName -Recurse -Force -ErrorAction Stop } catch {}
                                }
                                Add-ReportLine "    已清理临时目录：$folder"
                            }
                        } catch { Write-ErrorLog 'Scan-DiskAndUSB.Clean' $_ }
                    }
                    try {
                        $rb = "$letter\`$Recycle.bin"
                        if (Test-Path -LiteralPath $rb) {
                            $items = @(Get-ChildItem -LiteralPath $rb -Force -ErrorAction SilentlyContinue)
                            foreach ($it in $items) {
                                try { Remove-Item -LiteralPath $it.FullName -Recurse -Force -ErrorAction Stop } catch {}
                            }
                            Add-ReportLine '    已清理 U盘回收站'
                        }
                    } catch {}
                    if (Test-Path -LiteralPath $defenderPath) {
                        try {
                            Add-ReportLine '    正在调用 Windows Defender 扫描（最长等待 300 秒）...'
                            $proc = Start-Process -FilePath $defenderPath -ArgumentList @('-Scan', '-ScanType', '3', '-File', $letter) -WindowStyle Hidden -PassThru
                            if ($proc.WaitForExit(300000)) {
                                Add-ReportLine "    Defender 扫描完成（退出码：$($proc.ExitCode)）"
                            } else {
                                Add-ReportLine '    Defender 扫描仍在后台运行，已跳过等待'
                            }
                        } catch {
                            Add-ReportLine "    ⚠️ 调用 Defender 扫描失败：$($_.Exception.Message)" 'Red'
                        }
                    } else {
                        Add-ReportLine '    未找到 Windows Defender，跳过病毒扫描'
                    }
                    Add-ReportLine "  ✅ $letter 处理完成" 'DarkGreen'
                    Add-ReportData -Category '磁盘与U盘' -Item "U盘 $letter 深度处理" -Result '✅ 已按确认项完成清理与扫描' -Order $diskOrder
                    $diskOrder++
                }
            } else {
                Add-ReportLine '  已跳过U盘深度处理（未做任何删除）'
                Add-ReportData -Category '磁盘与U盘' -Item 'U盘深度处理' -Result '用户跳过' -Order $diskOrder
                $diskOrder++
            }
        }
        Update-Progress 100
        Add-ReportLine "`n✅ 磁盘与U盘检测完成！" 'DarkGreen'
        Set-Status '磁盘与U盘检测完成' 'DarkGreen'
    } catch {
        Write-ErrorLog 'Scan-DiskAndUSB' $_
        Add-ReportLine "⚠️ 磁盘与U盘检测出错：$($_.Exception.Message)" 'Red'
        Add-ReportData -Category '磁盘与U盘' -Item '检测状态' -Result "⚠️ 检测出错：$($_.Exception.Message)" -Order 99
        Set-Status '磁盘与U盘检测出错' 'Red'
    }
}

# 模块 3：网络与安全检测（修复类操作全部需用户二次确认）
function Scan-NetworkAndSecurity {
    Write-Log "`n[网络与安全] 开始检测..." 'Blue'
    Set-Status '正在检测网络与安全...' 'DarkOrange'
    Update-Progress 5
    $netOrder = 40
    try {
        Add-ReportLine '【网络连接】'
        $adapters = @(Get-CimSafe 'Win32_NetworkAdapterConfiguration' | Where-Object { $_.IPEnabled -eq $true })
        $primary = $null
        foreach ($a in $adapters) { if ($a.DefaultIPGateway) { $primary = $a; break } }
        if (-not $primary -and $adapters.Count -gt 0) { $primary = $adapters[0] }
        if ($primary) {
            $ipList = @($primary.IPAddress | Where-Object { $_ -match '^\d{1,3}(\.\d{1,3}){3}$' })
            $ip = '未知'
            if ($ipList.Count -gt 0) { $ip = [string]$ipList[0] }
            $gw = '无网关'
            if ($primary.DefaultIPGateway -and @($primary.DefaultIPGateway).Count -gt 0) { $gw = [string]@($primary.DefaultIPGateway)[0] }
            $dns = '无DNS'
            if ($primary.DNSServerSearchOrder -and @($primary.DNSServerSearchOrder).Count -gt 0) { $dns = (@($primary.DNSServerSearchOrder) -join ', ') }
            Add-ReportLine "  IP地址：$ip"
            Add-ReportLine "  默认网关：$gw"
            Add-ReportLine "  DNS服务器：$dns"
            if ($adapters.Count -gt 1) { Add-ReportLine "  （检测到 $($adapters.Count) 个已启用适配器，以上为主适配器）" }
            Add-ReportData -Category '网络与安全' -Item 'IP地址' -Result $ip -Order $netOrder; $netOrder++
            Add-ReportData -Category '网络与安全' -Item '默认网关' -Result $gw -Order $netOrder; $netOrder++
            Add-ReportData -Category '网络与安全' -Item 'DNS服务器' -Result $dns -Order $netOrder; $netOrder++
        } else {
            Add-ReportLine '  ⚠️ 未检测到有效网络适配器' 'DarkOrange'
            Add-ReportData -Category '网络与安全' -Item '网络适配器' -Result '⚠️ 未检测到有效网络适配器' -Order $netOrder; $netOrder++
        }

        # 外网连通性：优先 TCP 443，其次 TCP 80，带超时
        $netOk = $false; $latency = 0
        $r1 = Test-TcpPort 'www.baidu.com' 443 3000 -Measure
        if ($r1.Ok) { $netOk = $true; $latency = $r1.Ms }
        else {
            $r2 = Test-TcpPort 'www.baidu.com' 80 3000 -Measure
            if ($r2.Ok) { $netOk = $true; $latency = $r2.Ms }
        }
        if ($netOk) {
            Add-ReportLine "  外网连通：✅ 正常（延迟 $latency ms）" 'DarkGreen'
            Add-ReportData -Category '网络与安全' -Item '外网连通性' -Result "✅ 正常（延迟 $latency ms）" -Order $netOrder; $netOrder++
        } else {
            Add-ReportLine '  外网连通：❌ 异常' 'Red'
            Add-ReportData -Category '网络与安全' -Item '外网连通性' -Result '❌ 异常' -Order $netOrder; $netOrder++
        }
        Update-Progress 30

        # 外网异常时的修复流程（全部先确认，默认不修改）
        if (-not $netOk) {
            Write-Log "`n检测到外网连接异常。" 'Red'
            $doBasic = Confirm-Action "检测到外网连接异常。`n`n是否执行【基础网络修复】？`n将依次执行：刷新 DNS 缓存 → 重新获取 IP 地址（ipconfig /renew）。`n`n默认选择「否」，不做任何修改。" '网络修复'
            if ($doBasic) {
                if (-not $global:isAdmin) {
                    Show-WarningBox '当前不是管理员模式，无法执行基础网络修复。请以管理员身份重新启动本工具后再试。' '权限不足'
                    Add-ReportLine '  ⚠️ 基础网络修复需要管理员权限，已跳过' 'DarkOrange'
                    Add-ReportData -Category '网络与安全' -Item '网络修复' -Result '⚠️ 需要管理员权限，已跳过' -Order $netOrder; $netOrder++
                } else {
                    try {
                        Write-Log '  执行：刷新 DNS 缓存 (ipconfig /flushdns)' 'Blue'
                        [void](Invoke-HiddenCommand -FilePath 'ipconfig.exe' -Arguments '/flushdns' -TimeoutMs 15000)
                        Write-Log '  执行：重新获取 IP 地址 (ipconfig /renew)，可能需要数秒...' 'Blue'
                        [void](Invoke-HiddenCommand -FilePath 'ipconfig.exe' -Arguments '/renew' -TimeoutMs 60000)
                        Start-Sleep -Seconds 1
                        $after = Test-TcpPort 'www.baidu.com' 443 3000 -Measure
                        if (-not $after.Ok) { $after = Test-TcpPort 'www.baidu.com' 80 3000 -Measure }
                        if ($after.Ok) {
                            $netOk = $true
                            Add-ReportLine "  ✅ 网络已恢复！（延迟 $($after.Ms) ms）" 'DarkGreen'
                            Add-ReportData -Category '网络与安全' -Item '网络修复' -Result '✅ 基础修复后网络已恢复' -Order $netOrder; $netOrder++
                        } else {
                            Add-ReportLine '  ⚠️ 基础修复后网络仍未恢复，请手动检查网线/路由器/宽带欠费等' 'DarkOrange'
                            Add-ReportData -Category '网络与安全' -Item '网络修复' -Result '⚠️ 基础修复后仍未恢复' -Order $netOrder; $netOrder++
                        }
                    } catch {
                        Write-ErrorLog 'NetworkRepair' $_
                        Add-ReportLine "  ⚠️ 网络修复过程出错：$($_.Exception.Message)" 'Red'
                        Add-ReportData -Category '网络与安全' -Item '网络修复' -Result "⚠️ 出错：$($_.Exception.Message)" -Order $netOrder; $netOrder++
                    }
                }
            } else {
                Add-ReportLine '  已跳过基础网络修复（未做任何修改）'
                Add-ReportData -Category '网络与安全' -Item '网络修复' -Result '用户跳过' -Order $netOrder; $netOrder++
            }

            if (-not $netOk -and $global:isAdmin) {
                $doWinsock = Confirm-Action "基础修复后网络仍未恢复。`n`n是否尝试重置 Winsock 目录？`n注意：重置后需要重启电脑才能完全生效，且可能影响个别 VPN / 代理软件。`n默认选择「否」。" '高级网络修复'
                if ($doWinsock) {
                    try {
                        Write-Log '  执行：netsh winsock reset' 'Blue'
                        [void](Invoke-HiddenCommand -FilePath 'netsh.exe' -Arguments 'winsock reset' -TimeoutMs 20000)
                        Add-ReportLine '  ⚠️ Winsock 已重置，请重启电脑后生效' 'DarkOrange'
                        Add-ReportData -Category '网络与安全' -Item 'Winsock重置' -Result '⚠️ 已重置，需重启电脑生效' -Order $netOrder; $netOrder++
                    } catch {
                        Write-ErrorLog 'WinsockReset' $_
                        Add-ReportLine "  ⚠️ Winsock 重置失败：$($_.Exception.Message)" 'Red'
                        Add-ReportData -Category '网络与安全' -Item 'Winsock重置' -Result "⚠️ 失败：$($_.Exception.Message)" -Order $netOrder; $netOrder++
                    }
                }
            }

            if (-not $netOk) {
                $openHotspot = Confirm-Action "是否打开 Windows『移动热点』设置页面？`n（可在其中手动开启电脑热点，供手机连接共享网络）" '个人热点' -DefaultYes
                if ($openHotspot) {
                    try {
                        Start-Process 'ms-settings:network-mobilehotspot' -ErrorAction Stop
                        Add-ReportLine '  已打开 Windows 移动热点设置页面'
                        Add-ReportData -Category '网络与安全' -Item '个人热点' -Result '已打开系统移动热点设置页面' -Order $netOrder; $netOrder++
                    } catch {
                        Add-ReportLine '  ⚠️ 无法打开移动热点设置页面，请手动在 设置→网络和Internet→移动热点 中开启' 'DarkOrange'
                        Add-ReportData -Category '网络与安全' -Item '个人热点' -Result '⚠️ 无法打开设置页面' -Order $netOrder; $netOrder++
                    }
                }
            }
        }
        Update-Progress 45

        Add-ReportLine "`n【防火墙状态】"
        $fwDone = $false
        try {
            $profiles = @(Get-NetFirewallProfile -ErrorAction Stop)
            if ($profiles.Count -gt 0) {
                foreach ($p in $profiles) {
                    $name = [string]$p.Name
                    switch ($name) {
                        'Domain'  { $name = '域网络' }
                        'Private' { $name = '专用网络' }
                        'Public'  { $name = '公用网络' }
                    }
                    if ($p.Enabled) { $status = '✅ 已启用'; Add-ReportLine "  $name：$status" 'DarkGreen' }
                    else { $status = '⚠️ 已禁用（建议开启）'; Add-ReportLine "  $name：$status" 'DarkOrange' }
                    Add-ReportData -Category '网络与安全' -Item "防火墙-$name" -Result $status -Order $netOrder; $netOrder++
                }
                $fwDone = $true
            }
        } catch { $fwDone = $false }
        if (-not $fwDone) {
            try {
                $fwRes = Invoke-HiddenCommand -FilePath 'netsh.exe' -Arguments 'advfirewall show allprofiles' -TimeoutMs 15000
                $fwText = [string]$fwRes.Output
                if ($fwText.Trim().Length -gt 0) {
                    $firstLines = @($fwText -split "`r?`n" | Where-Object { $_.Trim().Length -gt 0 } | Select-Object -First 6)
                    Add-ReportLine ('  ' + ($firstLines -join ' | '))
                    Add-ReportData -Category '网络与安全' -Item '防火墙状态' -Result (($firstLines -join ' | ') -replace '\s+', ' ') -Order $netOrder; $netOrder++
                } else {
                    Add-ReportLine '  ⚠️ 无法获取防火墙状态' 'DarkOrange'
                    Add-ReportData -Category '网络与安全' -Item '防火墙状态' -Result '⚠️ 无法获取' -Order $netOrder; $netOrder++
                }
            } catch {
                Add-ReportLine '  ⚠️ 无法获取防火墙状态' 'DarkOrange'
                Add-ReportData -Category '网络与安全' -Item '防火墙状态' -Result '⚠️ 无法获取' -Order $netOrder; $netOrder++
            }
        }
        Update-Progress 60

        Add-ReportLine "`n【杀毒软件】"
        $av = @(Get-CimSafe -ClassName 'AntiVirusProduct' -ClassNameSpace 'root\securitycenter2')
        if ($av.Count -gt 0) {
            $avNames = @()
            foreach ($a in $av) {
                $nm = [string]$a.displayName
                if (-not [string]::IsNullOrWhiteSpace($nm)) { Add-ReportLine "  已安装：$nm"; $avNames += $nm }
            }
            if ($avNames.Count -gt 0) {
                Add-ReportData -Category '网络与安全' -Item '杀毒软件' -Result ("已安装：" + ($avNames -join '、')) -Order $netOrder; $netOrder++
            } else {
                Add-ReportLine '  ⚠️ 未检测到杀毒软件' 'DarkOrange'
                Add-ReportData -Category '网络与安全' -Item '杀毒软件' -Result '⚠️ 未检测到杀毒软件' -Order $netOrder; $netOrder++
            }
        } else {
            Add-ReportLine '  ⚠️ 未检测到杀毒软件（或系统不支持安全中心查询）' 'DarkOrange'
            Add-ReportData -Category '网络与安全' -Item '杀毒软件' -Result '⚠️ 未检测到杀毒软件' -Order $netOrder; $netOrder++
        }
        Update-Progress 70

        Add-ReportLine "`n【安全扫描】"
        $defenderPath = Join-Path $env:ProgramFiles 'Windows Defender\MpCmdRun.exe'
        if (-not (Test-Path -LiteralPath $defenderPath)) {
            Add-ReportLine '  未找到 Windows Defender，跳过自动扫描'
            $scanNote = '未找到 Windows Defender'
            if (Get-Process -Name 'HipsMain','HipsDaemon' -ErrorAction SilentlyContinue) {
                Add-ReportLine '  检测到火绒安全软件，建议在火绒中手动全盘扫描'
                $scanNote += '，检测到火绒，建议手动扫描'
            }
            Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result $scanNote -Order $netOrder; $netOrder++
        } elseif (-not $global:config.EnableDefenderScan) {
            Add-ReportLine '  已按配置关闭 Defender 快速扫描'
            Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result '已按配置关闭' -Order $netOrder; $netOrder++
        } else {
            $doScan = Confirm-Action "是否调用 Windows Defender 执行快速安全扫描？`n（可能需要 1~5 分钟，默认选择「否」跳过）" '安全扫描'
            if ($doScan) {
                try {
                    Write-Log '  正在调用 Windows Defender 快速扫描，请稍候...' 'Blue'
                    $timeoutSec = [int]$global:config.DefenderScanTimeoutSec
                    $proc = Start-Process -FilePath $defenderPath -ArgumentList @('-Scan', '-ScanType', '1') -WindowStyle Hidden -PassThru
                    if ($proc.WaitForExit($timeoutSec * 1000)) {
                        $code = $proc.ExitCode
                        if ($code -eq 0) {
                            Add-ReportLine '  ✅ 未发现威胁' 'DarkGreen'
                            Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result '✅ 未发现威胁' -Order $netOrder; $netOrder++
                        } elseif ($code -eq 2) {
                            Add-ReportLine '  ⚠️ 发现威胁并已处理' 'DarkOrange'
                            Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result '⚠️ 发现威胁并已处理' -Order $netOrder; $netOrder++
                        } else {
                            Add-ReportLine "  ⚠️ 扫描完成，但返回码为 $code（可能未完全成功）" 'DarkOrange'
                            Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result "⚠️ 扫描返回码 $code" -Order $netOrder; $netOrder++
                        }
                    } else {
                        Add-ReportLine "  ⚠️ 等待超过 $timeoutSec 秒，Defender 可能仍在后台扫描" 'DarkOrange'
                        Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result "⚠️ 等待超时（$timeoutSec 秒），扫描可能仍在后台进行" -Order $netOrder; $netOrder++
                    }
                } catch {
                    Write-ErrorLog 'DefenderScan' $_
                    Add-ReportLine "  ⚠️ 调用 Defender 扫描失败：$($_.Exception.Message)" 'Red'
                    Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result "⚠️ 调用失败：$($_.Exception.Message)" -Order $netOrder; $netOrder++
                }
            } else {
                Add-ReportLine '  用户跳过安全扫描'
                Add-ReportData -Category '网络与安全' -Item '安全扫描' -Result '用户跳过' -Order $netOrder; $netOrder++
            }
        }
        Update-Progress 100
        Add-ReportLine "`n✅ 网络与安全检测完成！" 'DarkGreen'
        Set-Status '网络与安全检测完成' 'DarkGreen'
    } catch {
        Write-ErrorLog 'Scan-NetworkAndSecurity' $_
        Add-ReportLine "⚠️ 网络与安全检测出错：$($_.Exception.Message)" 'Red'
        Add-ReportData -Category '网络与安全' -Item '检测状态' -Result "⚠️ 检测出错：$($_.Exception.Message)" -Order 99
        Set-Status '网络与安全检测出错' 'Red'
    }
}

# 统计指定目录下的文件数量与总字节数（只读）
function Get-PathStats {
    param([string]$Path, [string]$Filter = '*')
    $count = 0; [double]$bytes = 0
    try {
        if ($Path -and (Test-Path -LiteralPath $Path)) {
            $items = @(Get-ChildItem -LiteralPath $Path -Filter $Filter -Recurse -Force -File -ErrorAction SilentlyContinue)
            $count = $items.Count
            foreach ($it in $items) { try { $bytes += [double]$it.Length } catch {} }
        }
    } catch {}
    return [PSCustomObject]@{ Count = $count; Bytes = $bytes }
}

# 通过 Shell 命名空间统计回收站项目数量与大小（只读）
function Get-RecycleBinStats {
    $count = 0; [double]$bytes = 0; $ok = $false
    try {
        $shell = New-Object -ComObject Shell.Application
        try {
            $bin = $shell.NameSpace(10)
            if ($bin) {
                foreach ($it in $bin.Items()) {
                    $count++
                    try { $bytes += [double]$it.Size } catch {}
                }
                $ok = $true
            }
        } finally {
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) } catch {}
        }
    } catch {}
    return [PSCustomObject]@{ Count = $count; Bytes = $bytes; Ok = $ok }
}

# 模块 4：系统优化诊断（只读！不会自动清理任何文件）
function Scan-Optimize {
    Write-Log "`n[系统优化] 开始诊断（只读模式，不会自动删除任何文件）..." 'Blue'
    Set-Status '正在执行系统优化诊断...' 'DarkOrange'
    Update-Progress 5
    $optOrder = 60
    try {
        Add-ReportLine '【开机启动项】'
        $startups = @(Get-CimSafe 'Win32_StartupCommand')
        if ($startups.Count -eq 0) {
            Add-ReportLine '  无任何开机启动项'
            Add-ReportData -Category '系统优化' -Item '开机启动项' -Result '无' -Order $optOrder; $optOrder++
        } else {
            Add-ReportLine "  共 $($startups.Count) 个开机自启项："
            $shown = 0
            foreach ($s in $startups) {
                if ($shown -ge 30) { Add-ReportLine "  ... 还有 $($startups.Count - 30) 个未显示"; break }
                Add-ReportLine "    $([string]$s.Caption)"
                $shown++
            }
            $startupMsg = "$($startups.Count) 个"
            if ($startups.Count -gt [int]$global:config.StartupWarnCount) {
                $startupMsg = "⚠️ $($startups.Count) 个（超过 $($global:config.StartupWarnCount) 个，建议手动禁用不必要项）"
                Add-ReportLine "  $startupMsg" 'DarkOrange'
            }
            Add-ReportData -Category '系统优化' -Item '开机启动项' -Result $startupMsg -Order $optOrder; $optOrder++
        }
        Update-Progress 25

        Add-ReportLine "`n【系统负载】"
        $allProcs = @(Get-Process -ErrorAction SilentlyContinue)
        $procCount = $allProcs.Count
        $svcCount = 0
        try { $svcCount = @(Get-Service -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Running' }).Count } catch {}
        Add-ReportLine "  当前运行进程数：$procCount"
        Add-ReportLine "  已启动系统服务数：$svcCount"
        Add-ReportData -Category '系统优化' -Item '运行进程数' -Result "$procCount 个" -Order $optOrder; $optOrder++
        Add-ReportData -Category '系统优化' -Item '运行服务数' -Result "$svcCount 个" -Order $optOrder; $optOrder++
        Update-Progress 45

        Add-ReportLine "`n【临时文件占用统计（只读）】"
        $userTempPath = [System.IO.Path]::GetTempPath()
        $sysTempPath = Join-Path $env:SystemRoot 'Temp'
        $prefetchPath = Join-Path $env:SystemRoot 'Prefetch'
        $rb = Get-RecycleBinStats
        $tempUser = Get-PathStats $userTempPath
        $tempSys = Get-PathStats $sysTempPath
        $pf = Get-PathStats $prefetchPath '*.pf'
        if ($rb.Ok) { Add-ReportLine "  回收站：$($rb.Count) 项，约 $(Format-Size $rb.Bytes)" } else { Add-ReportLine '  回收站：无法统计（可尝试以管理员身份运行）' }
        Add-ReportLine "  用户临时文件夹：$($tempUser.Count) 个文件，约 $(Format-Size $tempUser.Bytes)"
        Add-ReportLine "  系统临时文件夹：$($tempSys.Count) 个文件，约 $(Format-Size $tempSys.Bytes)"
        Add-ReportLine "  系统预读文件：$($pf.Count) 个，约 $(Format-Size $pf.Bytes)"
        Add-ReportLine '  提示：如需清理，请返回并点击「快速清理 / 深度清理」，勾选项目并确认后执行。'
        Add-ReportData -Category '系统优化' -Item '回收站占用' -Result ("约 " + (Format-Size $rb.Bytes) + "（$($rb.Count) 项）") -Order $optOrder; $optOrder++
        Add-ReportData -Category '系统优化' -Item '用户临时文件占用' -Result ("$($tempUser.Count) 个，约 " + (Format-Size $tempUser.Bytes)) -Order $optOrder; $optOrder++
        Add-ReportData -Category '系统优化' -Item '系统临时文件占用' -Result ("$($tempSys.Count) 个，约 " + (Format-Size $tempSys.Bytes)) -Order $optOrder; $optOrder++
        Update-Progress 70

        Add-ReportLine "`n【进程统计】"
        $groups = @($allProcs | Group-Object -Property ProcessName | Sort-Object -Property Count -Descending | Select-Object -First 10)
        if ($groups.Count -gt 0) {
            Add-ReportLine '  按程序名统计（数量最多的前 10 个）：'
            foreach ($g in $groups) { Add-ReportLine "    $($g.Name) : $($g.Count) 个" }
            $topText = (@($groups | ForEach-Object { "$($_.Name)×$($_.Count)" }) -join '、')
            Add-ReportData -Category '系统优化' -Item '进程数量Top10' -Result $topText -Order $optOrder; $optOrder++
        } else {
            Add-ReportLine '  无法获取进程列表'
        }
        Update-Progress 85

        Add-ReportLine "`n【手机/便携设备检测（仅识别，不清理）】"
        $found = @()
        try {
            $shell = New-Object -ComObject Shell.Application
            try {
                $ns = $shell.NameSpace(17)
                if ($ns) {
                    foreach ($item in $ns.Items()) {
                        $found += ("$([string]$item.Name)（$([string]$item.Type)）")
                    }
                }
            } finally {
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) } catch {}
            }
        } catch { Write-ErrorLog 'PhoneDetect' $_ }
        if ($found.Count -gt 0) {
            Add-ReportLine "  检测到便携设备：$($found -join '；')"
            Add-ReportLine '  出于数据安全考虑，本工具只识别不删除手机内任何文件。'
            Add-ReportData -Category '系统优化' -Item '便携设备' -Result ("检测到：" + ($found -join '；') + "（仅识别不清理）") -Order $optOrder; $optOrder++
        } else {
            Add-ReportLine '  未检测到手机/便携设备'
            Add-ReportData -Category '系统优化' -Item '便携设备' -Result '未检测到' -Order $optOrder; $optOrder++
        }
        Update-Progress 100
        Add-ReportLine "`n✅ 系统优化诊断完成！" 'DarkGreen'
        Set-Status '系统优化诊断完成' 'DarkGreen'
    } catch {
        Write-ErrorLog 'Scan-Optimize' $_
        Add-ReportLine "⚠️ 系统优化诊断出错：$($_.Exception.Message)" 'Red'
        Add-ReportData -Category '系统优化' -Item '检测状态' -Result "⚠️ 检测出错：$($_.Exception.Message)" -Order 99
        Set-Status '系统优化诊断出错' 'Red'
    }
}

# 模块 5：接口与端口探测（外部接口 TCP 连通性 + 本机监听端口）
function Scan-EndpointPorts {
    Write-Log "`n[接口与端口] 开始探测..." 'Blue'
    Set-Status '正在探测接口与端口...' 'DarkOrange'
    Update-Progress 5
    $epOrder = 80
    try {
        Add-ReportLine '【外部接口连通性（TCP 探测，带超时）】'
        $endpoints = @(
            @{ HostName = 'www.baidu.com';      Port = 443; Label = '百度主站 HTTPS（外网基准）' },
            @{ HostName = 'www.baidu.com';      Port = 80;  Label = '百度主站 HTTP（备用基准）' },
            @{ HostName = 'www.weather.com.cn'; Port = 80;  Label = '中国天气网 HTTP' },
            @{ HostName = 'wttr.in';            Port = 443; Label = 'wttr.in 天气接口 HTTPS' },
            @{ HostName = 'wttr.in';            Port = 80;  Label = 'wttr.in 天气接口 HTTP' },
            @{ HostName = 'ipwho.is';           Port = 443; Label = 'ipwho.is IP 定位 HTTPS' },
            @{ HostName = 'ip-api.com';         Port = 80;  Label = 'ip-api.com IP 定位 HTTP' },
            @{ HostName = 'myip.ipip.net';      Port = 80;  Label = 'myip.ipip.net IP 归属 HTTP' },
            @{ HostName = 'update.microsoft.com'; Port = 443; Label = 'Windows 更新服务 HTTPS' },
            @{ HostName = 'www.microsoft.com';  Port = 443; Label = '微软官网 HTTPS' },
            @{ HostName = '223.5.5.5';          Port = 53;  Label = '阿里公共 DNS（TCP 53）' },
            @{ HostName = '119.29.29.29';       Port = 53;  Label = '腾讯公共 DNS（TCP 53）' },
            @{ HostName = '114.114.114.114';    Port = 53;  Label = '114 公共 DNS（TCP 53）' }
        )
        foreach ($ce in @($global:config.CustomEndpoints)) {
            try {
                $parts = ([string]$ce) -split '\|'
                if ($parts.Count -ge 2) {
                    $hp = $parts[0] -split ':'
                    $portNum = 0
                    if ($hp.Count -eq 2 -and [int]::TryParse($hp[1], [ref]$portNum) -and $portNum -ge 1 -and $portNum -le 65535) {
                        $endpoints += @{ HostName = $hp[0]; Port = $portNum; Label = ($parts[1] + '（自定义）') }
                    }
                }
            } catch {}
        }
        $timeoutMs = [int]$global:config.EndpointTimeoutMs
        $okCount = 0; $totalCount = 0
        foreach ($ep in $endpoints) {
            $totalCount++
            $res = Test-TcpPort -TargetHost $ep.HostName -Port $ep.Port -TimeoutMs $timeoutMs -Measure
            $target = "$($ep.HostName):$($ep.Port)"
            if ($res.Ok) {
                $okCount++
                $txt = "$($ep.Label) [$target]：✅ 可连接（$($res.Ms) ms）"
                Add-ReportLine "  $txt" 'DarkGreen'
                Add-ReportData -Category '接口与端口' -Item ("接口 " + $target) -Result ("✅ 可连接（$($res.Ms) ms）" + " - " + $ep.Label) -Order $epOrder
            } else {
                $txt = "$($ep.Label) [$target]：❌ 无法连接（超时 ${timeoutMs}ms）"
                Add-ReportLine "  $txt" 'DarkOrange'
                Add-ReportData -Category '接口与端口' -Item ("接口 " + $target) -Result ("❌ 无法连接" + " - " + $ep.Label) -Order $epOrder
            }
            $epOrder++
            if ($totalCount % 3 -eq 0) { Update-Progress ([int](5 + ($totalCount / [double]$endpoints.Count) * 45)) }
        }
        Add-ReportLine "  汇总：$okCount / $totalCount 个外部接口可连接"
        Add-ReportData -Category '接口与端口' -Item '外部接口汇总' -Result "$okCount / $totalCount 个可连接" -Order $epOrder; $epOrder++
        Update-Progress 55

        Add-ReportLine "`n【本机监听端口】"
        $listeners = @()
        try { $listeners = @(Get-NetTCPConnection -State Listen -ErrorAction Stop) } catch { $listeners = @() }
        $portMap = @{}
        if ($listeners.Count -gt 0) {
            foreach ($l in $listeners) {
                try {
                    $port = [int]$l.LocalPort
                    $addr = [string]$l.LocalAddress
                    $pidVal = [int]$l.OwningProcess
                    if (-not $portMap.ContainsKey($port)) { $portMap[$port] = @{ Port = $port; Addresses = @(); Pids = @() } }
                    if ($addr -and ($portMap[$port].Addresses -notcontains $addr)) { $portMap[$port].Addresses += $addr }
                    if ($pidVal -gt 0 -and ($portMap[$port].Pids -notcontains $pidVal)) { $portMap[$port].Pids += $pidVal }
                } catch {}
            }
        } else {
            # 回退方案：解析 netstat -ano
            try {
                $lines = @(& netstat -ano -p tcp 2>$null)
                foreach ($ln in $lines) {
                    if ($ln -match '^\s*TCP\s+(\S+):(\d+)\s+(\S+)\s+LISTENING\s+(\d+)\s*$') {
                        $addr = $Matches[1]; $port = [int]$Matches[2]; $pidVal = [int]$Matches[4]
                        if (-not $portMap.ContainsKey($port)) { $portMap[$port] = @{ Port = $port; Addresses = @(); Pids = @() } }
                        if ($portMap[$port].Addresses -notcontains $addr) { $portMap[$port].Addresses += $addr }
                        if ($pidVal -gt 0 -and ($portMap[$port].Pids -notcontains $pidVal)) { $portMap[$port].Pids += $pidVal }
                    }
                }
            } catch { Write-ErrorLog 'NetstatFallback' $_ }
        }
        $riskPorts = @{ 21 = 'FTP 明文'; 23 = 'Telnet 明文'; 135 = 'RPC'; 139 = 'NetBIOS'; 445 = 'SMB 文件共享'; 3389 = '远程桌面'; 5900 = 'VNC 远程控制'; 5985 = 'WinRM'; 5986 = 'WinRM HTTPS' }
        $procNameCache = @{}
        $entries = @()
        foreach ($k in $portMap.Keys) {
            $info = $portMap[$k]
            $names = @()
            foreach ($procId in $info.Pids) {
                if (-not $procNameCache.ContainsKey($procId)) {
                    $nm = ''
                    try { $p = Get-Process -Id $procId -ErrorAction SilentlyContinue; if ($p) { $nm = $p.ProcessName } } catch {}
                    $procNameCache[$procId] = $nm
                }
                if ($procNameCache[$procId]) { $names += $procNameCache[$procId] }
            }
            $exposed = @($info.Addresses | Where-Object { $_ -eq '0.0.0.0' -or $_ -eq '::' }).Count -gt 0
            $risk = ''
            if ($riskPorts.ContainsKey([int]$info.Port)) { $risk = $riskPorts[[int]$info.Port] }
            $entries += [PSCustomObject]@{
                Port = [int]$info.Port
                AddressText = ($info.Addresses -join '/')
                ProcNames = ($names -join ',')
                Exposed = $exposed
                Risk = $risk
            }
        }
        $sorted = @($entries | Sort-Object Port)
        if ($sorted.Count -eq 0) {
            Add-ReportLine '  未获取到 TCP 监听端口（可能权限不足或系统命令不可用）' 'DarkOrange'
            Add-ReportData -Category '接口与端口' -Item '本机监听端口' -Result '⚠️ 未获取到监听端口信息' -Order $epOrder; $epOrder++
        } else {
            Add-ReportLine "  共发现 $($sorted.Count) 个不同的 TCP 监听端口："
            $shown = 0
            foreach ($en in $sorted) {
                if ($shown -ge 40) { Add-ReportLine "  ... 还有 $($sorted.Count - 40) 个端口未显示"; break }
                $line = "    端口 $($en.Port)：$($en.AddressText)  进程：$($en.ProcNames)"
                if ($en.Exposed) { $line += '  [对外监听]' }
                if ($en.Risk) { $line += "  ⚠️ 风险提示：$($en.Risk)" }
                if ($en.Risk -and $en.Exposed) { Add-ReportLine $line 'DarkOrange' } else { Add-ReportLine $line }
                $shown++
            }
            $riskList = @($sorted | Where-Object { $_.Risk -and $_.Exposed } | ForEach-Object { "$($_.Port)($($_.Risk))" })
            $riskSummary = '无高风险对外监听端口'
            if ($riskList.Count -gt 0) { $riskSummary = '⚠️ 发现需关注端口：' + ($riskList -join '、') }
            Add-ReportLine "  $riskSummary"
            Add-ReportData -Category '接口与端口' -Item '监听端口数量' -Result "$($sorted.Count) 个监听端口" -Order $epOrder; $epOrder++
            Add-ReportData -Category '接口与端口' -Item '端口风险提示' -Result $riskSummary -Order $epOrder; $epOrder++
            foreach ($en in @($sorted | Where-Object { $_.Risk })) {
                Add-ReportData -Category '接口与端口' -Item ("端口 $($en.Port)") -Result ($en.AddressText + ' | 进程：' + $en.ProcNames + ' | ' + $en.Risk + $(if ($en.Exposed) { ' | 对外监听' } else { ' | 仅本机' })) -Order $epOrder
                $epOrder++
            }
        }
        Update-Progress 100
        Add-ReportLine "`n✅ 接口与端口探测完成！" 'DarkGreen'
        Set-Status '接口与端口探测完成' 'DarkGreen'
    } catch {
        Write-ErrorLog 'Scan-EndpointPorts' $_
        Add-ReportLine "⚠️ 接口与端口探测出错：$($_.Exception.Message)" 'Red'
        Add-ReportData -Category '接口与端口' -Item '检测状态' -Result "⚠️ 检测出错：$($_.Exception.Message)" -Order 99
        Set-Status '接口与端口探测出错' 'Red'
    }
}

# ============================================================================
# 六、天气与 IP 定位（多接口回退，不依赖单一服务）
# ============================================================================

# 获取 IP 归属地：ipwho.is → ip-api.com → myip.ipip.net 依次尝试
function Get-IpLocation {
    $timeout = [int]$global:config.WeatherTimeoutSec
    try {
        $j = Invoke-RestMethod -Uri 'https://ipwho.is/' -TimeoutSec $timeout -UseBasicParsing -ErrorAction Stop
        if ($j -and $j.ip -and $j.success -ne $false) {
            return [PSCustomObject]@{ IP = [string]$j.ip; City = [string]$j.city; Region = [string]$j.region; Country = [string]$j.country; Source = 'ipwho.is' }
        }
    } catch {}
    try {
        $j = Invoke-RestMethod -Uri 'http://ip-api.com/json/?lang=zh-CN&fields=status,country,regionName,city,query' -TimeoutSec $timeout -UseBasicParsing -ErrorAction Stop
        if ($j -and $j.status -eq 'success' -and $j.query) {
            return [PSCustomObject]@{ IP = [string]$j.query; City = [string]$j.city; Region = [string]$j.regionName; Country = [string]$j.country; Source = 'ip-api.com' }
        }
    } catch {}
    try {
        $resp = Invoke-WebRequest -Uri 'http://myip.ipip.net' -TimeoutSec $timeout -UseBasicParsing -ErrorAction Stop
        $content = [string]$resp.Content
        $ip = ''
        if ($content -match '(\d{1,3}(?:\.\d{1,3}){3})') { $ip = $Matches[1] }
        $parts = @()
        if ($content -match '来自于[：:]\s*(.+)') { $parts = @($Matches[1].Trim() -split '\s+') }
        $region = ''; $city = ''; $country = ''
        if ($parts.Count -ge 1) { $country = $parts[0] }
        if ($parts.Count -ge 2) { $region = $parts[1] }
        if ($parts.Count -ge 3) { $city = $parts[2] }
        if ($ip) {
            return [PSCustomObject]@{ IP = $ip; City = $city; Region = $region; Country = $country; Source = 'myip.ipip.net' }
        }
    } catch {}
    return $null
}

# 获取实时天气（wttr.in JSON，中文描述，失败自动切换备用地址）
function Get-WeatherInfo {
    param([string]$City)
    $timeout = [int]$global:config.WeatherTimeoutSec
    $urls = @()
    if ($City -and $City -match '^[\w\u4e00-\u9fa5\- ]+$') {
        $urls += ('https://wttr.in/' + [Uri]::EscapeDataString($City) + '?format=j1&lang=zh-cn')
    }
    $urls += 'https://wttr.in/?format=j1&lang=zh-cn'
    $urls += 'https://wttr.in/?format=j1'
    $json = $null; $usedUrl = ''
    foreach ($u in $urls) {
        try {
            $r = Invoke-RestMethod -Uri $u -TimeoutSec $timeout -Headers @{ 'User-Agent' = 'curl/8.0 FVToolbox' } -UseBasicParsing -ErrorAction Stop
            if ($r -and $r.current_condition) { $json = $r; $usedUrl = $u; break }
        } catch { continue }
    }
    if (-not $json) { return $null }
    try {
        $cur = @($json.current_condition)[0]
        $desc = ''
        if ($cur.lang_zh) {
            $zh = @($cur.lang_zh)
            if ($zh.Count -gt 0 -and $zh[0].value) { $desc = [string]$zh[0].value }
        }
        if (-not $desc -and $cur.weatherDesc) {
            $wd = @($cur.weatherDesc)
            if ($wd.Count -gt 0) { $desc = [string]$wd[0].value }
        }
        if (-not $desc) { $desc = '未知' }
        $cityName = $City; $regionName = ''; $countryName = ''
        if ($json.nearest_area) {
            $area = @($json.nearest_area)[0]
            if ($area.areaName) { $a = @($area.areaName); if ($a.Count -gt 0 -and $a[0].value) { $cityName = [string]$a[0].value } }
            if ($area.region) { $rg = @($area.region); if ($rg.Count -gt 0 -and $rg[0].value) { $regionName = [string]$rg[0].value } }
            if ($area.country) { $ct = @($area.country); if ($ct.Count -gt 0 -and $ct[0].value) { $countryName = [string]$ct[0].value } }
        }
        $maxT = ''; $minT = ''
        $days = @($json.weather)
        if ($days.Count -gt 0) { $maxT = [string]$days[0].maxtempC; $minT = [string]$days[0].mintempC }
        return [PSCustomObject]@{
            City = $cityName; Region = $regionName; Country = $countryName
            Desc = $desc
            Temp = ([string]$cur.temp_C); FeelsLike = ([string]$cur.FeelsLikeC)
            Wind = ("$($cur.winddir16Point) $($cur.windspeedKmph) km/h")
            Humidity = ("$($cur.humidity)%"); Pressure = ("$($cur.pressure) hPa"); Visibility = ("$($cur.visibility) km")
            MaxTemp = $maxT; MinTemp = $minT; SourceUrl = $usedUrl
        }
    } catch { return $null }
}

# ============================================================================
# 七、清理模块（自选项目 + 清理前统计 + 二次确认 + 保护名单）
# ============================================================================

# 清理项目定义（Key / 名称 / 说明）
function Get-CleanupDefs {
    return @(
        @{ Key = 'RecycleBin'; Name = '清空回收站'; Desc = '永久删除回收站中的全部项目（不可恢复）' },
        @{ Key = 'UserTemp';   Name = '清理用户临时文件'; Desc = '当前用户的临时文件夹' },
        @{ Key = 'SystemTemp'; Name = '清理系统临时文件'; Desc = 'Windows 系统临时文件夹（建议管理员）' },
        @{ Key = 'Prefetch';   Name = '清理系统预读文件 (*.pf)'; Desc = 'Windows 预读缓存文件，系统会按需重建' },
        @{ Key = 'IECache';    Name = '清理 Internet 临时缓存'; Desc = '调用系统组件清理 IE/旧版网络缓存' }
    )
}

# 统计某个清理项当前可清理的数量与大小
function Measure-CleanupTarget {
    param([string]$Key)
    switch ($Key) {
        'RecycleBin' {
            $st = Get-RecycleBinStats
            return @{ Count = $st.Count; Bytes = $st.Bytes }
        }
        'UserTemp' {
            $st = Get-PathStats ([System.IO.Path]::GetTempPath())
            return @{ Count = $st.Count; Bytes = $st.Bytes }
        }
        'SystemTemp' {
            $st = Get-PathStats (Join-Path $env:SystemRoot 'Temp')
            return @{ Count = $st.Count; Bytes = $st.Bytes }
        }
        'Prefetch' {
            $st = Get-PathStats (Join-Path $env:SystemRoot 'Prefetch') '*.pf'
            return @{ Count = $st.Count; Bytes = $st.Bytes }
        }
        'IECache' {
            $p = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\INetCache'
            $st = Get-PathStats $p
            return @{ Count = $st.Count; Bytes = $st.Bytes }
        }
    }
    return @{ Count = 0; Bytes = 0.0 }
}

# 删除目录内容（带保护名单：绝不删除本工具目录；逐项捕获错误并统计）
function Remove-FolderContentsSafe {
    param([string]$Path, [string]$Filter = '*', [switch]$FilesOnly)
    $removed = 0; $failed = 0; [double]$bytes = 0
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) {
        return [PSCustomObject]@{ Removed = 0; Failed = 0; Bytes = 0.0; Note = '目录不存在' }
    }
    if ($Path.TrimEnd('\').Length -le 3) {
        return [PSCustomObject]@{ Removed = 0; Failed = 0; Bytes = 0.0; Note = '安全保护：拒绝操作盘符根目录' }
    }
    $items = @()
    try {
        if ($FilesOnly) { $items = @(Get-ChildItem -LiteralPath $Path -Filter $Filter -File -Force -ErrorAction SilentlyContinue) }
        else { $items = @(Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue) }
    } catch {}
    $protectData = ''
    try { if ($global:dataDir) { $protectData = [System.IO.Path]::GetFullPath($global:dataDir).TrimEnd('\') + '\' } } catch {}
    foreach ($it in $items) {
        try {
            $full = [System.IO.Path]::GetFullPath($it.FullName)
            if ($protectData -and $full.StartsWith($protectData, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($global:baseDir) {
                $bd = [System.IO.Path]::GetFullPath($global:baseDir).TrimEnd('\')
                if ($full.Equals($bd, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            }
            [double]$sz = 0
            try {
                if ($it.PSIsContainer) {
                    $sub = @(Get-ChildItem -LiteralPath $it.FullName -Recurse -Force -File -ErrorAction SilentlyContinue)
                    foreach ($sf in $sub) { try { $sz += [double]$sf.Length } catch {} }
                } else { $sz = [double]$it.Length }
            } catch {}
            Remove-Item -LiteralPath $it.FullName -Recurse -Force -ErrorAction Stop
            $removed++
            $bytes += $sz
        } catch { $failed++ }
    }
    return [PSCustomObject]@{ Removed = $removed; Failed = $failed; Bytes = $bytes; Note = '' }
}

# 执行单个清理项
function Invoke-CleanupByKey {
    param([string]$Key)
    try {
        switch ($Key) {
            'RecycleBin' {
                $st = Get-RecycleBinStats
                try {
                    Clear-RecycleBin -Force -Confirm:$false -ErrorAction Stop
                    return [PSCustomObject]@{ Removed = $st.Count; Failed = 0; Bytes = $st.Bytes; Note = '回收站已清空' }
                } catch {
                    return [PSCustomObject]@{ Removed = 0; Failed = 1; Bytes = 0.0; Note = ('清空失败：' + $_.Exception.Message) }
                }
            }
            'UserTemp' {
                $r = Remove-FolderContentsSafe -Path ([System.IO.Path]::GetTempPath())
                return $r
            }
            'SystemTemp' {
                $r = Remove-FolderContentsSafe -Path (Join-Path $env:SystemRoot 'Temp')
                return $r
            }
            'Prefetch' {
                $r = Remove-FolderContentsSafe -Path (Join-Path $env:SystemRoot 'Prefetch') -Filter '*.pf' -FilesOnly
                return $r
            }
            'IECache' {
                try {
                    Start-Process -FilePath 'rundll32.exe' -ArgumentList 'InetCpl.cpl,ClearMyTracksByProcess 8' -WindowStyle Hidden -Wait -ErrorAction Stop
                    return [PSCustomObject]@{ Removed = 0; Failed = 0; Bytes = 0.0; Note = '已调用系统组件清理 Internet 临时缓存' }
                } catch {
                    return [PSCustomObject]@{ Removed = 0; Failed = 1; Bytes = 0.0; Note = ('调用失败：' + $_.Exception.Message) }
                }
            }
        }
    } catch {
        Write-ErrorLog "Cleanup[$Key]" $_
        return [PSCustomObject]@{ Removed = 0; Failed = 1; Bytes = 0.0; Note = $_.Exception.Message }
    }
    return [PSCustomObject]@{ Removed = 0; Failed = 0; Bytes = 0.0; Note = '未知清理项' }
}

# 清理选择窗口：Preset = Quick（回收站+用户临时）/ Deep（其余 4 项）/ Custom（默认前两项）
# 刷新清理对话框底部统计（火绒风格：实时显示已选项目数与预计释放空间）
function Update-CleanupDialogTotal {
    param($Dialog)
    try {
        $ctx = $Dialog.Tag
        if (-not $ctx) { return }
        $sel = @($ctx.Checks | Where-Object { $_.Checked })
        [double]$bytes = 0.0
        foreach ($c in $sel) { $bytes += [double]$c.Tag.Stats.Bytes }
        if ($ctx.TotalLabel) { $ctx.TotalLabel.Text = "已选择 $($sel.Count) 项，预计可释放约 $(Format-Size $bytes)" }
    } catch {}
}

# 垃圾清理对话框（参考火绒安全清理界面布局 + 本项目意式磨砂视觉）
function Show-CleanupDialog {
    param([string]$Preset = 'Custom')
    $defs = Get-CleanupDefs
    $checkedKeys = @('RecycleBin', 'UserTemp')
    if ($Preset -eq 'Deep') { $checkedKeys = @('RecycleBin', 'UserTemp', 'SystemTemp', 'Prefetch', 'IECache') }
    Set-Status '正在统计可清理项目大小...' 'DarkOrange'
    $stats = @{}
    foreach ($d in $defs) {
        try { $stats[$d.Key] = Measure-CleanupTarget -Key $d.Key } catch { $stats[$d.Key] = @{ Count = 0; Bytes = 0.0 } }
    }
    if ($global:silentMode) { return }

    $dlg = New-FvDialog -Title '垃圾清理' -Width 700 -Height 654
    $dlg.KeyPreview = $true
    $dlg.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { try { $s.Close() } catch {} } })

    # 顶部标题与批量选择
    $lblTitle = New-FvGoldLabel -Text '垃圾清理' -X 26 -Y 13 -Width 220 -Height 34 -FontSize 18
    $dlg.Controls.Add($lblTitle)
    $lblSub = New-FvSoftLabel -Text '扫描完成 · 勾选需要清理的项目，点击「立即清理」一键释放空间' -X 26 -Y 48 -Width 470 -Height 20 -FontSize 9
    $dlg.Controls.Add($lblSub)

    $btnAllSel = New-GlassButton -Text '全选' -Width 72 -Height 32 -Accent 'Gold' -FontSize 9 -Radius 12
    $btnAllSel.Location = New-Object System.Drawing.Point(516, 20)
    $dlg.Controls.Add($btnAllSel)
    $btnNoneSel = New-GlassButton -Text '清空' -Width 72 -Height 32 -Accent 'Ghost' -FontSize 9 -Radius 12
    $btnNoneSel.Location = New-Object System.Drawing.Point(594, 20)
    $dlg.Controls.Add($btnNoneSel)

    # 清理项目列表卡片：每行 = 复选框 + 名称/说明 + 右侧大小/项数
    $listCard = New-GlassCard -Radius 18 -FillAlpha 16 -Accent 'Gold' -NoShadow
    $listCard.Location = New-Object System.Drawing.Point(22, 78)
    $listCard.Size = New-Object System.Drawing.Size(640, 392)
    $dlg.Controls.Add($listCard)

    $checkList = @()
    $y = 12
    $rowH = 74
    foreach ($d in $defs) {
        $st = $stats[$d.Key]

        $chk = New-Object System.Windows.Forms.CheckBox
        $chk.Text = ''
        $chk.Location = New-Object System.Drawing.Point(18, ($y + 25))
        $chk.Size = New-Object System.Drawing.Size(22, 24)
        $chk.BackColor = $dlg.BackColor
        $chk.ForeColor = [FvUi.Palette]::Ivory
        $chk.Checked = ($checkedKeys -contains $d.Key)
        $chk.TabIndex = $checkList.Count
        $chk.Tag = @{ Key = $d.Key; Name = $d.Name; Desc = $d.Desc; Stats = $st }
        $chk.Add_CheckedChanged({ try { Update-CleanupDialogTotal $this.FindForm() } catch {} })
        $listCard.Controls.Add($chk)
        $checkList += $chk

        $lblName = New-Object System.Windows.Forms.Label
        $lblName.Text = [string]$d.Name
        $lblName.Location = New-Object System.Drawing.Point(50, ($y + 11))
        $lblName.Size = New-Object System.Drawing.Size(320, 25)
        $lblName.Font = New-Object System.Drawing.Font('Microsoft YaHei', 11, [System.Drawing.FontStyle]::Bold)
        $lblName.ForeColor = [FvUi.Palette]::Ivory
        $lblName.BackColor = [System.Drawing.Color]::Transparent
        $listCard.Controls.Add($lblName)

        $lblDesc = New-Object System.Windows.Forms.Label
        $lblDesc.Text = [string]$d.Desc
        $lblDesc.Location = New-Object System.Drawing.Point(50, ($y + 39))
        $lblDesc.Size = New-Object System.Drawing.Size(350, 22)
        $lblDesc.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8.7)
        $lblDesc.ForeColor = [FvUi.Palette]::Sage
        $lblDesc.BackColor = [System.Drawing.Color]::Transparent
        $listCard.Controls.Add($lblDesc)

        $lblSize = New-Object System.Windows.Forms.Label
        $lblSize.Text = "约 $(Format-Size $st.Bytes)"
        $lblSize.Location = New-Object System.Drawing.Point(416, ($y + 13))
        $lblSize.Size = New-Object System.Drawing.Size(200, 24)
        $lblSize.Font = New-Object System.Drawing.Font('Microsoft YaHei', 11, [System.Drawing.FontStyle]::Bold)
        $lblSize.ForeColor = [FvUi.Palette]::GoldBright
        $lblSize.BackColor = [System.Drawing.Color]::Transparent
        $lblSize.TextAlign = 'MiddleRight'
        $listCard.Controls.Add($lblSize)

        $lblCount = New-Object System.Windows.Forms.Label
        $lblCount.Text = "$($st.Count) 项"
        $lblCount.Location = New-Object System.Drawing.Point(416, ($y + 40))
        $lblCount.Size = New-Object System.Drawing.Size(200, 20)
        $lblCount.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8.5)
        $lblCount.ForeColor = [FvUi.Palette]::Sage
        $lblCount.BackColor = [System.Drawing.Color]::Transparent
        $lblCount.TextAlign = 'MiddleRight'
        $listCard.Controls.Add($lblCount)

        $y += $rowH
        if ($y -lt ($rowH * $defs.Count)) {
            $sep = New-Object System.Windows.Forms.Panel
            $sep.Location = New-Object System.Drawing.Point(22, ($y - 2))
            $sep.Size = New-Object System.Drawing.Size(596, 1)
            $sep.BackColor = [System.Drawing.Color]::FromArgb(70, 206, 170, 102)
            $listCard.Controls.Add($sep)
        }
    }

    # 底部提示、合计统计与操作按钮
    $lblTip = New-FvSoftLabel -Text '提示：回收站清空后不可恢复；正在被占用的文件会自动跳过。开始前还会再次确认。' -X 26 -Y 484 -Width 640 -Height 22 -FontSize 8.5
    $dlg.Controls.Add($lblTip)

    $lblTotal = New-FvGoldLabel -Text '' -X 26 -Y 512 -Width 360 -Height 28 -FontSize 11.5
    $dlg.Controls.Add($lblTotal)

    $btnStart = New-GlassButton -Text '立即清理' -SubText '需再次确认' -Width 180 -Height 54 -Accent 'Terracotta' -FontSize 12 -Radius 16
    $btnStart.Location = New-Object System.Drawing.Point(388, 536)
    $dlg.Controls.Add($btnStart)

    $btnCancel = New-GlassButton -Text '取消' -Width 96 -Height 54 -Accent 'Ghost' -FontSize 10.5 -Radius 16
    $btnCancel.Location = New-Object System.Drawing.Point(578, 536)
    $btnCancel.Add_Click({ try { $this.FindForm().Close() } catch {} })
    $dlg.Controls.Add($btnCancel)

    $dlg.CancelButton = $null

    $dlg.Tag = @{ Checks = $checkList; TotalLabel = $lblTotal; TipLabel = $lblTip }

    $btnAllSel.Add_Click({
        try {
            $ctx = $this.FindForm().Tag
            foreach ($c in $ctx.Checks) { $c.Checked = $true }
            Update-CleanupDialogTotal $this.FindForm()
        } catch {}
    })
    $btnNoneSel.Add_Click({
        try {
            $ctx = $this.FindForm().Tag
            foreach ($c in $ctx.Checks) { $c.Checked = $false }
            Update-CleanupDialogTotal $this.FindForm()
        } catch {}
    })

    $btnStart.Add_Click({
        try {
            $form = $this.FindForm()
            $ctx = $form.Tag
            $selected = @($ctx.Checks | Where-Object { $_.Checked })
            if ($selected.Count -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show($form, '请至少勾选一个清理项目。', $global:AppName, 'OK', 'Information')
                return
            }
            $lines = @()
            $totalBytes = 0.0
            foreach ($c in $selected) {
                $t = $c.Tag
                $totalBytes += [double]$t.Stats.Bytes
                $lines += "• $($t.Name)（约 $(Format-Size $t.Stats.Bytes)，$($t.Stats.Count) 项）"
            }
            $msg = "即将清理以下项目：`n`n" + ($lines -join "`n") + "`n`n预计可释放约 $(Format-Size $totalBytes)。`n回收站清空后不可恢复，是否继续？"
            $ok = Confirm-Action $msg '清理确认'
            if (-not $ok) { return }

            Write-Log "`n========== 开始执行清理 ==========" 'Blue'
            $totalRemoved = 0; $totalFailed = 0; [double]$totalFreed = 0.0
            $idx = 0
            $countSel = $selected.Count
            foreach ($c in $selected) {
                $t = $c.Tag
                $idx++
                Write-Log "  [$idx/$countSel] $($t.Name) ..." 'Blue'
                if ($ctx.TipLabel) { $ctx.TipLabel.Text = "正在清理：$($t.Name) ..." }
                try { [System.Windows.Forms.Application]::DoEvents() } catch {}
                $res = Invoke-CleanupByKey -Key $t.Key
                $totalRemoved += [int]$res.Removed
                $totalFailed += [int]$res.Failed
                $totalFreed += [double]$res.Bytes
                if ($res.Note) { Write-Log "    $($res.Note)" 'Gray' }
                Write-Log "    删除成功 $($res.Removed) 项，跳过/失败 $($res.Failed) 项，释放约 $(Format-Size $res.Bytes)" 'DarkGreen'
            }
            $summary = "✅ 清理完成！共删除 $totalRemoved 项，跳过/失败 $totalFailed 项，释放约 $(Format-Size $totalFreed)。"
            Write-Log "`n$summary" 'DarkGreen'
            Set-Status "清理完成（释放约 $(Format-Size $totalFreed)）" 'DarkGreen'
            [void][System.Windows.Forms.MessageBox]::Show($form, $summary, '清理完成', 'OK', 'Information')
            try { $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() } catch {}
        } catch {
            Write-ErrorLog 'CleanupDialog.Start' $_
            [void][System.Windows.Forms.MessageBox]::Show($this.FindForm(), "清理过程中出现异常：`n" + $_.Exception.Message, $global:AppName, 'OK', 'Warning')
        }
    })

    Update-CleanupDialogTotal $dlg
    [void]$dlg.ShowDialog($global:mainForm)
    try { $dlg.Dispose() } catch {}
    Set-Status '就绪' 'DarkGreen'
}

# 八、系统更新 / 驱动更新（只检查不自动安装）
# ============================================================================

function Check-OnlineUpdates {
    param([string]$UpdateType = '系统')
    Write-Log "`n正在联机检查 $UpdateType 更新（首次可能需要 1~3 分钟，请耐心等待）..." 'Blue'
    Set-Status "正在检查 $UpdateType 更新..." 'DarkOrange'
    $session = $null; $searcher = $null
    try {
        try {
            $session = New-Object -ComObject Microsoft.Update.Session
            $searcher = $session.CreateUpdateSearcher()
        } catch {
            Write-Log "⚠️ 当前系统不支持自动更新检测，请手动打开 设置→Windows 更新 进行检查。" 'Red'
            Add-ReportLine "⚠️ 无法创建 Windows Update 会话：$($_.Exception.Message)" 'Red'
            Set-Status '不支持自动更新检测' 'Red'
            return
        }
        $criteria = "IsInstalled=0 and Type='Software' and IsHidden=0"
        if ($UpdateType -eq '驱动') { $criteria = "IsInstalled=0 and Type='Driver'" }
        try {
            $searchResult = $searcher.Search($criteria)
        } catch {
            Write-Log "⚠️ 检查更新失败：$($_.Exception.Message)" 'Red'
            Write-Log '  请检查网络连接，或手动打开 设置→Windows 更新 查看。' 'Gray'
            Set-Status '检查更新失败' 'Red'
            return
        }
        $updates = $searchResult.Updates
        $count = 0
        try { $count = [int]$updates.Count } catch { $count = 0 }
        if ($count -eq 0) {
            Write-Log "✅ 您的 $UpdateType 无需更新，均为最新。" 'DarkGreen'
            Add-ReportLine "✅ $UpdateType 更新检查：未发现可用更新" 'DarkGreen'
            Set-Status "$UpdateType 已是最新" 'DarkGreen'
            return
        }
        Write-Log "发现 $count 个 $UpdateType 更新：" 'DarkOrange'
        $maxShow = [Math]::Min(10, $count)
        for ($i = 0; $i -lt $maxShow; $i++) {
            try {
                $title = [string]$updates.Item($i).Title
                Write-Log "  [$($i + 1)] $title" 'Black'
            } catch {}
        }
        if ($count -gt $maxShow) { Write-Log "  ... 还有 $($count - $maxShow) 个更新未显示" 'Gray' }
        Write-Log '  本工具只做检查，不会在后台自动下载或安装更新。' 'Gray'
        Set-Status "发现 $count 个 $UpdateType 更新" 'DarkOrange'
        $open = Confirm-Action "发现 $count 个 $UpdateType 更新。`n`n本工具不会自动安装，是否打开 Windows 更新设置页面，由您手动确认并安装？" '更新检查' -DefaultYes
        if ($open) {
            try { Start-Process 'ms-settings:windowsupdate' -ErrorAction Stop; Write-Log '  已打开 Windows 更新设置页面。' 'Green' }
            catch { Write-Log '  ⚠️ 无法打开更新设置页面，请手动打开 设置→Windows 更新。' 'DarkOrange' }
        } else {
            Write-Log '  已关闭检查，未打开更新设置页面。' 'Gray'
        }
    } catch {
        Write-ErrorLog "CheckUpdates[$UpdateType]" $_
        Write-Log "⚠️ 检查更新出错：$($_.Exception.Message)" 'Red'
        Set-Status '检查更新出错' 'Red'
    } finally {
        try { if ($searcher) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($searcher) } } catch {}
        try { if ($session) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($session) } } catch {}
        Update-Progress 100
    }
}

# ============================================================================
# 九、界面构建与交互（WinForms）
# ============================================================================

# 初始化意式磨砂玻璃界面组件库（运行时编译 C# 绘制组件，源码见 源码\FvUiTheme.cs）
$global:uiToolkitReady = $false
function Initialize-FvUiToolkit {
    if ($global:uiToolkitReady) { return }
    $uiCode = @'
// ============================================================================
// FV清理工具箱 · 意式磨砂玻璃界面组件库（FvUiTheme）
// 开发设计者：jiang mengfan（蒋梦梵）
// 设计风格：意式文艺复兴 / 欧式游戏菜单 · 深祖母绿 + 象牙白 + 古金 + 陶土红
// 说明：本文件会在运行时由主脚本通过 Add-Type 动态编译；同时保留为本项目源码文件。
// ============================================================================
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace FvUi
{
    // 原生窗口外观辅助：为 Win10 1809+ / Win11 开启深色标题栏，与祖母绿界面统一
    public static class FvNative
    {
        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        public static void EnableDarkTitleBar(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            try { int v = 1; DwmSetWindowAttribute(hwnd, 20, ref v, 4); } catch { }
            try { int v2 = 1; DwmSetWindowAttribute(hwnd, 19, ref v2, 4); } catch { }
        }
    }

    public static class Palette
    {
        public static readonly Color Night = Color.FromArgb(8, 22, 20);
        public static readonly Color Emerald0 = Color.FromArgb(11, 36, 32);
        public static readonly Color Emerald1 = Color.FromArgb(19, 61, 53);
        public static readonly Color Emerald2 = Color.FromArgb(27, 84, 72);
        public static readonly Color WarmDark = Color.FromArgb(36, 28, 23);
        public static readonly Color Ivory = Color.FromArgb(245, 237, 224);
        public static readonly Color IvorySoft = Color.FromArgb(216, 218, 207);
        public static readonly Color Sage = Color.FromArgb(160, 184, 169);
        public static readonly Color Gold = Color.FromArgb(206, 170, 102);
        public static readonly Color GoldBright = Color.FromArgb(240, 214, 156);
        public static readonly Color GoldDark = Color.FromArgb(126, 94, 48);
        public static readonly Color Terracotta = Color.FromArgb(192, 98, 68);
        public static readonly Color TerracottaDark = Color.FromArgb(128, 52, 38);
        public static readonly Color Venetian = Color.FromArgb(150, 46, 42);
        public static readonly Color Steel = Color.FromArgb(52, 108, 108);
        public static readonly Color LogBg = Color.FromArgb(8, 24, 21);
        public static readonly Color FieldBg = Color.FromArgb(8, 24, 21);
    }

    public enum FvAccent
    {
        Emerald,
        Terracotta,
        Gold,
        Steel,
        Crimson,
        Ghost
    }

    public static class AccentColors
    {
        public static void Get(FvAccent a, out Color c0, out Color c1, out Color rim)
        {
            switch (a)
            {
                case FvAccent.Terracotta:
                    c0 = Color.FromArgb(214, 116, 82); c1 = Color.FromArgb(146, 58, 42); rim = Palette.GoldBright; break;
                case FvAccent.Gold:
                    c0 = Color.FromArgb(176, 134, 68); c1 = Color.FromArgb(112, 80, 36); rim = Palette.GoldBright; break;
                case FvAccent.Steel:
                    c0 = Color.FromArgb(64, 124, 122); c1 = Color.FromArgb(32, 74, 76); rim = Color.FromArgb(168, 214, 206); break;
                case FvAccent.Crimson:
                    c0 = Color.FromArgb(176, 66, 58); c1 = Color.FromArgb(108, 34, 34); rim = Color.FromArgb(236, 168, 140); break;
                case FvAccent.Ghost:
                    c0 = Color.FromArgb(54, 88, 79); c1 = Color.FromArgb(28, 54, 48); rim = Palette.Gold; break;
                default:
                    c0 = Color.FromArgb(38, 112, 96); c1 = Color.FromArgb(16, 54, 47); rim = Palette.Gold; break;
            }
        }
    }

    public static class Primitives
    {
        public static GraphicsPath RoundRect(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float r = Math.Max(0.1f, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2f));
            float d = r * 2f;
            path.AddArc(rect.X, rect.Y, d, d, 180f, 90f);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270f, 90f);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0f, 90f);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        public static Color Lighten(Color c, int amount)
        {
            return Color.FromArgb(c.A, Math.Min(255, c.R + amount), Math.Min(255, c.G + amount), Math.Min(255, c.B + amount));
        }

        public static Color Darken(Color c, int amount)
        {
            return Color.FromArgb(c.A, Math.Max(0, c.R - amount), Math.Max(0, c.G - amount), Math.Max(0, c.B - amount));
        }

        public static void DrawSpaced(Graphics g, string text, Font font, Brush brush, float centerX, float y, float spacing)
        {
            if (string.IsNullOrEmpty(text)) return;
            StringFormat sf = new StringFormat(StringFormat.GenericTypographic);
            sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
            float total = 0f;
            int i;
            for (i = 0; i < text.Length; i++)
            {
                string s = text[i].ToString();
                float w = g.MeasureString(s, font, 1000, sf).Width;
                total += w + (i < text.Length - 1 ? spacing : 0f);
            }
            float x = centerX - total / 2f;
            for (i = 0; i < text.Length; i++)
            {
                string s = text[i].ToString();
                float w = g.MeasureString(s, font, 1000, sf).Width;
                g.DrawString(s, font, brush, x, y, sf);
                x += w + spacing;
            }
            sf.Dispose();
        }

        public static void DrawDiamond(Graphics g, Brush b, float cx, float cy, float r)
        {
            PointF[] pts = new PointF[]
            {
                new PointF(cx, cy - r), new PointF(cx + r * 0.78f, cy),
                new PointF(cx, cy + r), new PointF(cx - r * 0.78f, cy)
            };
            g.FillPolygon(b, pts);
        }
    }

    // 主页 / 工具页的意式磨砂背景（祖母绿渐变 + 金箔光晕 + 教堂玫瑰窗线稿 + 花纹边框）
    public class FvRootPanel : Panel
    {
        public string Variant { get; set; }

        public FvRootPanel()
        {
            Variant = "main";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Palette.Emerald0;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            PaintBackdrop(e.Graphics, ClientRectangle, Variant == null ? "main" : Variant);
        }

        static void PaintRadial(Graphics g, PointF c, float r, Color center, Color edge)
        {
            if (r <= 1f) return;
            using (GraphicsPath gp = new GraphicsPath())
            {
                gp.AddEllipse(c.X - r, c.Y - r, r * 2f, r * 2f);
                using (PathGradientBrush pgb = new PathGradientBrush(gp))
                {
                    pgb.CenterColor = center;
                    pgb.SurroundColors = new Color[] { edge };
                    pgb.FocusScales = new PointF(0.12f, 0.12f);
                    g.FillPath(pgb, gp);
                }
            }
        }

        static void DrawRoseWindow(Graphics g, PointF c, float r, int alpha)
        {
            using (Pen pen = new Pen(Color.FromArgb(alpha, Palette.GoldBright), 1.1f))
            {
                g.DrawEllipse(pen, c.X - r, c.Y - r, r * 2f, r * 2f);
                g.DrawEllipse(pen, c.X - r * 0.84f, c.Y - r * 0.84f, r * 1.68f, r * 1.68f);
                g.DrawEllipse(pen, c.X - r * 0.36f, c.Y - r * 0.36f, r * 0.72f, r * 0.72f);
                int petals = 16;
                int i;
                for (i = 0; i < petals; i++)
                {
                    double ang = i * Math.PI * 2.0 / petals;
                    float x1 = c.X + (float)(Math.Cos(ang) * r * 0.36f);
                    float y1 = c.Y + (float)(Math.Sin(ang) * r * 0.36f);
                    float x2 = c.X + (float)(Math.Cos(ang) * r * 0.84f);
                    float y2 = c.Y + (float)(Math.Sin(ang) * r * 0.84f);
                    g.DrawLine(pen, x1, y1, x2, y2);
                    double ang2 = (i + 0.5) * Math.PI * 2.0 / petals;
                    float px = c.X + (float)(Math.Cos(ang2) * r * 0.70f);
                    float py = c.Y + (float)(Math.Sin(ang2) * r * 0.70f);
                    g.DrawEllipse(pen, px - r * 0.10f, py - r * 0.10f, r * 0.20f, r * 0.20f);
                }
            }
        }

        static void DrawCornerFlourish(Graphics g, PointF p, float sx, float sy)
        {
            using (Pen pen = new Pen(Color.FromArgb(170, Palette.Gold), 1.5f))
            {
                PointF[] pts = new PointF[]
                {
                    new PointF(p.X + 10f * sx, p.Y), new PointF(p.X + 16f * sx, p.Y + 6f * sy),
                    new PointF(p.X + 10f * sx, p.Y + 12f * sy), new PointF(p.X + 4f * sx, p.Y + 6f * sy)
                };
                g.DrawPolygon(pen, pts);
                using (SolidBrush sb = new SolidBrush(Color.FromArgb(205, Palette.GoldBright)))
                    g.FillEllipse(sb, p.X + 10f * sx - 2f, p.Y + 6f * sy - 2f, 4f, 4f);
                using (Pen cp = new Pen(Color.FromArgb(105, Palette.Gold), 1.2f))
                {
                    g.DrawArc(cp, p.X + 20f * sx - (sx < 0 ? 22f : 0f), p.Y + 22f * sy - (sy < 0 ? 22f : 0f), 22f, 22f, sx > 0 ? 180f : 270f, 90f);
                    g.DrawArc(cp, p.X + 22f * sx - (sx > 0 ? 0f : 24f), p.Y + 20f * sy - (sy > 0 ? 0f : 24f), 24f, 24f, sx > 0 ? 270f : 0f, 90f);
                }
            }
        }

        public static void PaintBackdrop(Graphics g, Rectangle b, string variant)
        {
            if (b.Width <= 0 || b.Height <= 0) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            using (LinearGradientBrush lg = new LinearGradientBrush(new Rectangle(b.X, b.Y, b.Width, b.Height + 1), Palette.Night, Palette.WarmDark, 90f))
            {
                ColorBlend cb = new ColorBlend(4);
                cb.Colors = new Color[]
                {
                    Color.FromArgb(8, 22, 20), Color.FromArgb(14, 50, 44),
                    Color.FromArgb(18, 60, 52), Color.FromArgb(36, 28, 23)
                };
                cb.Positions = new float[] { 0f, 0.42f, 0.68f, 1f };
                lg.InterpolationColors = cb;
                g.FillRectangle(lg, b);
            }

            PaintRadial(g, new PointF(b.Width * 0.84f, b.Height * 0.12f), b.Width * 0.56f, Color.FromArgb(96, 224, 168, 96), Color.FromArgb(0, 224, 168, 96));
            PaintRadial(g, new PointF(b.Width * 0.08f, b.Height * 0.90f), b.Width * 0.54f, Color.FromArgb(82, 190, 92, 62), Color.FromArgb(0, 190, 92, 62));
            PaintRadial(g, new PointF(b.Width * 0.50f, b.Height * 0.01f), b.Width * 0.46f, Color.FromArgb(40, 150, 210, 190), Color.FromArgb(0, 150, 210, 190));

            // 织锦菱形暗纹
            using (Pen lat = new Pen(Color.FromArgb(11, 226, 200, 146), 1f))
            {
                int step = 48;
                int x;
                for (x = -b.Height; x < b.Width; x += step)
                {
                    g.DrawLine(lat, x, b.Y, x + b.Height, b.Bottom);
                    g.DrawLine(lat, x + b.Height, b.Y, x, b.Bottom);
                }
            }

            // 意大利教堂玫瑰窗（主页面居中背景，工具页移至右下）
            float rw = Math.Min(b.Width, b.Height) * (variant == "tool" ? 0.50f : 0.44f);
            PointF center = variant == "tool" ? new PointF(b.Width * 0.87f, b.Height * 0.80f) : new PointF(b.Width * 0.50f, b.Height * 0.53f);
            DrawRoseWindow(g, center, rw, variant == "tool" ? 16 : 22);

            // 顶部拱券线条
            using (Pen arcPen = new Pen(Color.FromArgb(38, Palette.Gold), 1.2f))
            {
                int i;
                for (i = 0; i < 3; i++)
                {
                    float rad = b.Width * (0.33f + i * 0.06f);
                    g.DrawArc(arcPen, b.Width / 2f - rad, -rad * 0.82f, rad * 2f, rad * 1.2f, 202f, 136f);
                }
            }

            // 金线双层画框
            using (GraphicsPath fp = Primitives.RoundRect(new RectangleF(14.5f, 14.5f, b.Width - 29f, b.Height - 29f), 16f))
            using (Pen p1 = new Pen(Color.FromArgb(115, Palette.Gold), 1.2f)) g.DrawPath(p1, fp);
            using (GraphicsPath fp2 = Primitives.RoundRect(new RectangleF(20f, 20f, b.Width - 40f, b.Height - 40f), 12f))
            using (Pen p2 = new Pen(Color.FromArgb(42, Palette.GoldBright), 1f)) g.DrawPath(p2, fp2);

            DrawCornerFlourish(g, new PointF(20f, 20f), 1f, 1f);
            DrawCornerFlourish(g, new PointF(b.Width - 20f, 20f), -1f, 1f);
            DrawCornerFlourish(g, new PointF(20f, b.Height - 20f), 1f, -1f);
            DrawCornerFlourish(g, new PointF(b.Width - 20f, b.Height - 20f), -1f, -1f);
        }
    }

    // 磨砂玻璃卡片（半透明象牙玻璃 + 高光 + 金边 + 轻阴影）
    public class FvGlassCard : Panel
    {
        public int Radius { get; set; }
        public Color AccentColor { get; set; }
        public int FillAlpha { get; set; }
        public bool DrawShadow { get; set; }

        public FvGlassCard()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Radius = 20;
            AccentColor = Palette.Gold;
            FillAlpha = 40;
            DrawShadow = true;
        }

        public static void PaintGlass(Graphics g, RectangleF rect, int radius, Color accent, int fillAlpha, bool shadow)
        {
            if (rect.Width <= 2f || rect.Height <= 2f) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            RectangleF r = new RectangleF(rect.X + 0.5f, rect.Y + 0.5f, rect.Width - 1.5f, rect.Height - 1.5f);
            if (shadow)
            {
                int i;
                for (i = 4; i >= 1; i--)
                {
                    using (GraphicsPath sp = Primitives.RoundRect(new RectangleF(r.X, r.Y + i * 0.8f, r.Width, r.Height), radius + i))
                    using (SolidBrush sb = new SolidBrush(Color.FromArgb(9, 0, 0, 0))) g.FillPath(sb, sp);
                }
            }
            using (GraphicsPath path = Primitives.RoundRect(r, radius))
            {
                int a0 = Math.Min(132, fillAlpha + 14);
                int a1 = Math.Max(4, fillAlpha - 12);
                using (LinearGradientBrush lg = new LinearGradientBrush(r, Color.FromArgb(a0, 240, 234, 218), Color.FromArgb(a1, 168, 198, 188), 100f))
                    g.FillPath(lg, path);

                g.SetClip(path);
                RectangleF sheenR = new RectangleF(r.X, r.Y, r.Width, Math.Max(2f, r.Height * 0.5f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sheenR, Color.FromArgb(Math.Min(34, a0 / 2), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillRectangle(sheen, sheenR);
                // 磨砂斜纹
                using (Pen streak = new Pen(Color.FromArgb(7, 255, 255, 255), 1f))
                {
                    float x;
                    for (x = r.X - r.Height; x < r.Right; x += 44f)
                        g.DrawLine(streak, x, r.Bottom, x + r.Height, r.Y);
                }
                g.ResetClip();

                using (Pen pen = new Pen(Color.FromArgb(160, accent), 1.25f)) g.DrawPath(pen, path);
                using (GraphicsPath ip = Primitives.RoundRect(new RectangleF(r.X + 3f, r.Y + 3f, r.Width - 6f, r.Height - 6f), Math.Max(2f, radius - 2.5f)))
                using (Pen inner = new Pen(Color.FromArgb(36, 255, 255, 255), 1f)) g.DrawPath(inner, ip);
            }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            PaintGlass(e.Graphics, new RectangleF(0f, 0f, Width, Height), Radius, AccentColor, FillAlpha, DrawShadow);
        }
    }

    // 主页意式大标题（金箔渐变大字 FV + 象牙白中文 + 金线菱形分隔 + 副标题）
    public class FvHeroTitle : Control
    {
        public string Brand { get; set; }
        public string MainLatin { get; set; }
        public string MainChinese { get; set; }
        public string Subtitle { get; set; }

        public FvHeroTitle()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            Brand = "FIRENZE  ·  DIGITAL WORKSHOP  ·  EDIZIONE ITALIANA";
            MainLatin = "FV";
            MainChinese = "清理工具箱";
            Subtitle = "电脑健康检测  ·  安全清理  ·  网络诊断  ·  接口端口探测";
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            float cx = Width / 2f;

            using (Font fb = new Font("Palatino Linotype", 9.5f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush bg = new SolidBrush(Color.FromArgb(225, Palette.Gold)))
                Primitives.DrawSpaced(g, Brand, fb, bg, cx, 2f, 2.2f);

            using (Font fLatin = new Font("Palatino Linotype", 62f, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Pixel))
            using (Font fCn = new Font("Microsoft YaHei", 38f, FontStyle.Bold, GraphicsUnit.Pixel))
            {
                SizeF sL = g.MeasureString(MainLatin, fLatin);
                SizeF sC = g.MeasureString(MainChinese, fCn);
                float gap = 6f;
                float total = sL.Width + gap + sC.Width;
                float x = cx - total / 2f;
                float yLatin = 20f;
                float yCn = 40f;

                using (SolidBrush sh = new SolidBrush(Color.FromArgb(120, 0, 0, 0)))
                {
                    g.DrawString(MainLatin, fLatin, sh, x + 2.5f, yLatin + 3f);
                    g.DrawString(MainChinese, fCn, sh, x + sL.Width + gap + 2.5f, yCn + 3f);
                }
                using (LinearGradientBrush gb = new LinearGradientBrush(new RectangleF(x, yLatin, sL.Width, sL.Height + 10f), Palette.GoldBright, Palette.GoldDark, 90f))
                    g.DrawString(MainLatin, fLatin, gb, x, yLatin);
                using (SolidBrush iv = new SolidBrush(Palette.Ivory))
                    g.DrawString(MainChinese, fCn, iv, x + sL.Width + gap, yCn);
            }

            float oy = 95f;
            using (Pen gp = new Pen(Color.FromArgb(180, Palette.Gold), 1.2f))
            {
                g.DrawLine(gp, cx - 190f, oy, cx - 22f, oy);
                g.DrawLine(gp, cx + 22f, oy, cx + 190f, oy);
            }
            using (SolidBrush gb2 = new SolidBrush(Palette.GoldBright))
            {
                Primitives.DrawDiamond(g, gb2, cx, oy, 6f);
                g.FillEllipse(gb2, cx - 198f, oy - 2.5f, 5f, 5f);
                g.FillEllipse(gb2, cx + 193f, oy - 2.5f, 5f, 5f);
            }

            using (Font fs = new Font("Microsoft YaHei", 11f, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush sb = new SolidBrush(Palette.Sage))
            {
                StringFormat sf = new StringFormat();
                sf.Alignment = StringAlignment.Center;
                g.DrawString(Subtitle, fs, sb, cx, oy + 10f, sf);
                sf.Dispose();
            }
        }
    }

    // 磨砂玻璃按钮：支持胶囊/大圆两种形态、主副文字、悬停高亮、按下反馈、焦点框、禁用变暗
    // 继承 Control 而不是 Button，确保 BackColor=Transparent 时能正确透出父级磨砂背景（不出现黑底）
    public class FvButton : Control
    {
        public FvAccent Accent { get; set; }
        public string SubText { get; set; }
        public string Badge { get; set; }
        public bool Circle { get; set; }
        public int Radius { get; set; }

        bool _hover;
        bool _down;

        public FvButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor | ControlStyles.Selectable, true);
            BackColor = Color.Transparent;
            Font = new Font("Microsoft YaHei", 10.5f, FontStyle.Bold);
            ForeColor = Palette.Ivory;
            Cursor = Cursors.Hand;
            Accent = FvAccent.Emerald;
            SubText = "";
            Badge = "";
            Radius = 16;
            Circle = false;
            TabStop = true;
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) { _down = true; Focus(); Invalidate(); }
            base.OnMouseDown(e);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            bool fire = _down && e.Button == MouseButtons.Left && ClientRectangle.Contains(e.Location);
            _down = false;
            Invalidate();
            base.OnMouseUp(e);
            if (fire && Enabled) OnClick(EventArgs.Empty);
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                e.Handled = true;
                Invalidate();
                OnClick(EventArgs.Empty);
            }
            base.OnKeyDown(e);
        }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }

        protected override void OnPaint(PaintEventArgs pe)
        {
            Graphics g = pe.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            Color c0, c1, rim;
            AccentColors.Get(Accent, out c0, out c1, out rim);
            float alpha = Enabled ? 1f : 0.42f;
            if (Circle) PaintCircle(g, c0, c1, rim, alpha);
            else PaintPill(g, c0, c1, rim, alpha);
        }

        void PaintPill(Graphics g, Color c0, Color c1, Color rim, float alpha)
        {
            float w = Width, h = Height;
            if (w < 4f || h < 4f) return;
            RectangleF r = new RectangleF(1.5f, 1.5f, w - 3f, h - 4f);
            using (GraphicsPath sp = Primitives.RoundRect(new RectangleF(r.X, r.Y + 3f, r.Width, r.Height), Radius))
            using (SolidBrush sb = new SolidBrush(Color.FromArgb((int)(55 * alpha), 0, 0, 0))) g.FillPath(sb, sp);

            using (GraphicsPath path = Primitives.RoundRect(r, Radius))
            {
                Color top = _hover ? Primitives.Lighten(c0, 24) : c0;
                Color bot = _hover ? Primitives.Lighten(c1, 16) : c1;
                if (_down) { top = Primitives.Darken(c0, 18); bot = Primitives.Darken(c1, 16); }
                using (LinearGradientBrush lg = new LinearGradientBrush(r, Color.FromArgb((int)(alpha * 235), top), Color.FromArgb((int)(alpha * 240), bot), 90f))
                    g.FillPath(lg, path);

                g.SetClip(path);
                RectangleF sr = new RectangleF(r.X, r.Y, r.Width, Math.Max(2f, r.Height * 0.5f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sr, Color.FromArgb((int)(alpha * 46), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillRectangle(sheen, sr);
                using (Pen streak = new Pen(Color.FromArgb((int)(alpha * 16), 255, 255, 255), 1f))
                {
                    g.DrawLine(streak, r.X + r.Width * 0.15f, r.Bottom, r.X + r.Width * 0.55f, r.Y);
                    g.DrawLine(streak, r.X + r.Width * 0.25f, r.Bottom, r.X + r.Width * 0.65f, r.Y);
                }
                g.ResetClip();

                Color rimC = _hover ? Primitives.Lighten(rim, 25) : rim;
                using (Pen p = new Pen(Color.FromArgb((int)(alpha * 210), rimC), _hover ? 1.8f : 1.25f)) g.DrawPath(p, path);
                using (GraphicsPath inPath = Primitives.RoundRect(new RectangleF(r.X + 3f, r.Y + 3f, r.Width - 6f, r.Height - 6f), Math.Max(3f, Radius - 3f)))
                using (Pen ip = new Pen(Color.FromArgb((int)(alpha * 42), 255, 255, 255), 1f)) g.DrawPath(ip, inPath);

                bool hasBadge = !string.IsNullOrEmpty(Badge) && !Circle;
                if (hasBadge)
                {
                    // 游戏菜单风格：左侧圆形徽章（金色描边 + 渐变底 + 单字标识）
                    float bx = r.X + 34f, by = r.Y + r.Height / 2f, br = 19f;
                    using (SolidBrush bsh = new SolidBrush(Color.FromArgb((int)(alpha * 80), 0, 0, 0)))
                        g.FillEllipse(bsh, bx - br + 1f, by - br + 2.5f, br * 2f, br * 2f);
                    RectangleF mbR = new RectangleF(bx - br, by - br, br * 2f, br * 2f);
                    using (LinearGradientBrush mb = new LinearGradientBrush(mbR, Primitives.Lighten(rim, 22), Primitives.Darken(rim, 46), 90f))
                        g.FillEllipse(mb, mbR);
                    using (Pen bp = new Pen(Color.FromArgb((int)(alpha * 240), Palette.GoldBright), 1.6f))
                        g.DrawEllipse(bp, bx - br, by - br, br * 2f, br * 2f);
                    using (Pen bp2 = new Pen(Color.FromArgb((int)(alpha * 110), 255, 255, 255), 1f))
                        g.DrawEllipse(bp2, bx - br + 3.5f, by - br + 3.5f, br * 2f - 7f, br * 2f - 7f);
                    StringFormat bsf = new StringFormat();
                    bsf.Alignment = StringAlignment.Center;
                    bsf.LineAlignment = StringAlignment.Center;
                    using (Font bf = new Font("Microsoft YaHei", 13f, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (SolidBrush bgb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Night)))
                        g.DrawString(Badge, bf, bgb, new RectangleF(bx - br, by - br - 1f, br * 2f, br * 2f), bsf);
                    bsf.Dispose();
                }
                else if (!string.IsNullOrEmpty(SubText))
                {
                    float mx = r.X + 18f, my = r.Y + r.Height / 2f;
                    using (SolidBrush mb = new SolidBrush(Color.FromArgb((int)(alpha * 225), Primitives.Lighten(rim, 28))))
                        Primitives.DrawDiamond(g, mb, mx, my, 5f);
                }
            }

            if (Focused)
            {
                using (GraphicsPath fp = Primitives.RoundRect(new RectangleF(r.X + 2f, r.Y + 2f, r.Width - 4f, r.Height - 4f), Math.Max(3f, Radius - 2f)))
                using (Pen pen = new Pen(Color.FromArgb(125, Palette.GoldBright), 1f))
                {
                    pen.DashStyle = DashStyle.Dot;
                    g.DrawPath(pen, fp);
                }
            }

            bool hasSub = !string.IsNullOrEmpty(SubText);
            bool hasBadge2 = !string.IsNullOrEmpty(Badge) && !Circle;
            bool leftAlign = hasBadge2;
            float tx = r.X + (hasBadge2 ? 62f : (hasSub ? 14f : 0f));
            float tw = r.Width - (hasBadge2 ? 74f : (hasSub ? 22f : 8f));
            StringFormat sf = new StringFormat();
            sf.Alignment = leftAlign ? StringAlignment.Near : StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;
            sf.Trimming = StringTrimming.EllipsisCharacter;
            using (SolidBrush tb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Ivory)))
            {
                RectangleF tr = new RectangleF(tx, r.Y + (hasSub ? 5f : 0f), tw, hasSub ? r.Height * 0.50f : r.Height);
                g.DrawString(Text, Font, tb, tr, sf);
                if (hasSub)
                {
                    RectangleF sr2 = new RectangleF(tx, r.Y + r.Height * 0.54f, tw, r.Height * 0.36f);
                    float subPx = Math.Max(8.5f, Math.Min(11f, Font.Size * 0.72f));
                    using (Font sfnt = new Font("Microsoft YaHei", subPx, FontStyle.Regular, GraphicsUnit.Pixel))
                    using (SolidBrush sb2 = new SolidBrush(Color.FromArgb((int)(alpha * 210), Palette.GoldBright)))
                        g.DrawString(SubText, sfnt, sb2, sr2, sf);
                }
            }
            sf.Dispose();
        }

        void PaintCircle(Graphics g, Color c0, Color c1, Color rim, float alpha)
        {
            float s = Math.Min(Width, Height) - 4f;
            if (s < 10f) return;
            float ox = (Width - s) / 2f, oy = (Height - s) / 2f;

            // 悬停金环光晕
            int gi;
            for (gi = 3; gi >= 1; gi--)
            {
                using (Pen gl = new Pen(Color.FromArgb(_hover ? (80 / gi) : (34 / gi), Palette.GoldBright), 2f))
                    g.DrawEllipse(gl, ox + 1f - gi * 2.4f, oy + 1f - gi * 2.4f, s - 2f + gi * 4.8f, s - 2f + gi * 4.8f);
            }
            using (SolidBrush sh = new SolidBrush(Color.FromArgb(85, 0, 0, 0)))
                g.FillEllipse(sh, ox + 3f, oy + 7f, s - 2f, s - 2f);

            Color top = _hover ? Primitives.Lighten(c0, 22) : c0;
            Color bot = _hover ? Primitives.Lighten(c1, 14) : c1;
            if (_down) { top = Primitives.Darken(c0, 20); bot = Primitives.Darken(c1, 18); }

            RectangleF disc = new RectangleF(ox + 11f, oy + 11f, s - 22f, s - 22f);
            using (GraphicsPath dp = new GraphicsPath())
            {
                dp.AddEllipse(disc);
                using (LinearGradientBrush lg = new LinearGradientBrush(disc, Color.FromArgb((int)(alpha * 245), top), Color.FromArgb((int)(alpha * 250), bot), 65f))
                    g.FillPath(lg, dp);
                g.SetClip(dp);
                RectangleF sheenR = new RectangleF(disc.X + 8f, disc.Y + 5f, disc.Width - 16f, Math.Max(2f, disc.Height * 0.52f));
                using (LinearGradientBrush sheen = new LinearGradientBrush(sheenR, Color.FromArgb((int)(alpha * 52), 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                    g.FillEllipse(sheen, sheenR);
                // 磨砂斜向高光带
                using (Pen streak = new Pen(Color.FromArgb((int)(alpha * 15), 255, 255, 255), 1.2f))
                {
                    int k;
                    for (k = -2; k <= 2; k++)
                        g.DrawLine(streak, disc.X + disc.Width * (0.28f + k * 0.07f), disc.Bottom, disc.X + disc.Width * (0.58f + k * 0.07f), disc.Y);
                }
                g.ResetClip();
                using (Pen ip = new Pen(Color.FromArgb((int)(alpha * 200), Palette.Gold), 1.5f))
                    g.DrawEllipse(ip, disc.X + 7f, disc.Y + 7f, disc.Width - 14f, disc.Height - 14f);
                using (Pen ip2 = new Pen(Color.FromArgb((int)(alpha * 70), Palette.GoldBright), 1f))
                    g.DrawEllipse(ip2, disc.X + 14f, disc.Y + 14f, disc.Width - 28f, disc.Height - 28f);
            }

            using (Pen ring1 = new Pen(Color.FromArgb((int)(alpha * 235), _hover ? Primitives.Lighten(rim, 24) : rim), 2.4f))
                g.DrawEllipse(ring1, ox + 4f, oy + 4f, s - 8f, s - 8f);
            using (Pen ring2 = new Pen(Color.FromArgb((int)(alpha * 150), Palette.GoldBright), 1.2f))
                g.DrawEllipse(ring2, ox + 9f, oy + 9f, s - 18f, s - 18f);

            using (SolidBrush db = new SolidBrush(Color.FromArgb((int)(alpha * 240), Palette.GoldBright)))
            {
                float cx = Width / 2f, cy = Height / 2f, rr = s / 2f - 4f;
                Primitives.DrawDiamond(g, db, cx, cy - rr, 5.5f);
                Primitives.DrawDiamond(g, db, cx, cy + rr, 5.5f);
                Primitives.DrawDiamond(g, db, cx - rr, cy, 5.5f);
                Primitives.DrawDiamond(g, db, cx + rr, cy, 5.5f);
            }

            float scale = Math.Max(0.5f, s / 300f);
            float mainPx = Math.Max(20f, 34f * scale);
            float subPx = Math.Max(9f, 11.5f * scale);
            StringFormat sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;
            using (Font fMain = new Font("Microsoft YaHei", mainPx, FontStyle.Bold, GraphicsUnit.Pixel))
            using (Font fSub = new Font("Microsoft YaHei", subPx, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush tb = new SolidBrush(Color.FromArgb((int)(alpha * 255), Palette.Ivory)))
            using (SolidBrush sb2 = new SolidBrush(Color.FromArgb((int)(alpha * 230), Palette.GoldBright)))
            using (SolidBrush shb = new SolidBrush(Color.FromArgb((int)(alpha * 135), 0, 0, 0)))
            {
                RectangleF tr = new RectangleF(ox + 20f, oy + s * 0.13f, s - 40f, s * 0.52f);
                RectangleF trSh = new RectangleF(tr.X + 2f, tr.Y + 2.5f, tr.Width, tr.Height);
                g.DrawString(Text, fMain, shb, trSh, sf);
                g.DrawString(Text, fMain, tb, tr, sf);
                if (!string.IsNullOrEmpty(SubText))
                {
                    RectangleF sr = new RectangleF(ox + 22f, oy + s * 0.68f, s - 44f, s * 0.16f);
                    g.DrawString(SubText, fSub, sb2, sr, sf);
                }
            }
            sf.Dispose();
        }
    }

    // 磨砂玻璃进度条（金→陶土渐变 + 百分比）
    public class FvProgressBar : Control
    {
        int _value;
        public int Value
        {
            get { return _value; }
            set
            {
                int v = Math.Max(0, Math.Min(100, value));
                if (v != _value) { _value = v; Invalidate(); }
            }
        }

        public FvProgressBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (Width < 8 || Height < 4) return;
            RectangleF r = new RectangleF(1f, 1f, Width - 3f, Height - 3f);
            using (GraphicsPath track = Primitives.RoundRect(r, r.Height / 2f))
            {
                using (SolidBrush tb = new SolidBrush(Color.FromArgb(195, 6, 20, 17))) g.FillPath(tb, track);
                using (Pen bp = new Pen(Color.FromArgb(125, Palette.Gold), 1f)) g.DrawPath(bp, track);
                if (_value > 0)
                {
                    float fillW = Math.Max(r.Height, r.Width * (_value / 100f));
                    if (fillW > r.Width) fillW = r.Width;
                    RectangleF fr = new RectangleF(r.X, r.Y, fillW, r.Height);
                    using (GraphicsPath fp = Primitives.RoundRect(fr, r.Height / 2f))
                    {
                        g.SetClip(track);
                        using (LinearGradientBrush lg = new LinearGradientBrush(fr, Palette.GoldBright, Palette.Terracotta, 0f))
                            g.FillPath(lg, fp);
                        using (Pen glint = new Pen(Color.FromArgb(105, 255, 255, 255), 1f))
                            g.DrawLine(glint, fr.X + 4f, fr.Y + 2.5f, Math.Max(fr.X + 5f, fr.Right - 4f), fr.Y + 2.5f);
                        g.ResetClip();
                    }
                }
            }
            if (Height >= 16)
            {
                using (Font f = new Font("Segoe UI", 7.5f, FontStyle.Bold))
                using (SolidBrush sb = new SolidBrush(Palette.Ivory))
                {
                    StringFormat sf = new StringFormat();
                    sf.Alignment = StringAlignment.Far;
                    sf.LineAlignment = StringAlignment.Center;
                    g.DrawString(_value + "%", f, sb, new RectangleF(0f, 0f, Width - 8f, Height), sf);
                    sf.Dispose();
                }
            }
        }
    }
}
'@
    Add-Type -TypeDefinition $uiCode -ReferencedAssemblies @('System.Drawing', 'System.Windows.Forms') -ErrorAction Stop
    $global:uiToolkitReady = $true
}

# 根据主题强调色创建磨砂玻璃按钮（支持胶囊 / 大圆两种形态与主副文字）
function New-GlassButton {
    param(
        [string]$Text,
        [string]$SubText = '',
        [int]$Width = 200,
        [int]$Height = 56,
        [ValidateSet('Emerald','Terracotta','Gold','Steel','Crimson','Ghost')][string]$Accent = 'Emerald',
        [double]$FontSize = 10.5,
        [int]$Radius = 16,
        [string]$Badge = '',
        [switch]$Circle
    )
    $btn = New-Object FvUi.FvButton
    $btn.Text = $Text
    $btn.SubText = $SubText
    $btn.Badge = $Badge
    $btn.Size = New-Object System.Drawing.Size($Width, $Height)
    $btn.Accent = [FvUi.FvAccent]$Accent
    $btn.Radius = $Radius
    $btn.Circle = [bool]$Circle
    $btn.Font = New-Object System.Drawing.Font('Microsoft YaHei', [float]$FontSize, [System.Drawing.FontStyle]::Bold)
    $btn.BackColor = [System.Drawing.Color]::Transparent
    return $btn
}

# 创建磨砂玻璃卡片（半透明象牙玻璃 + 金边）
function New-GlassCard {
    param([int]$Radius = 20, [int]$FillAlpha = 40, [string]$Accent = 'Gold', [switch]$NoShadow)
    $card = New-Object FvUi.FvGlassCard
    $card.Radius = $Radius
    $card.FillAlpha = $FillAlpha
    switch ($Accent) {
        'Terracotta' { $card.AccentColor = [FvUi.Palette]::Terracotta }
        'Steel'      { $card.AccentColor = [FvUi.Palette]::Steel }
        'Ivory'      { $card.AccentColor = [FvUi.Palette]::IvorySoft }
        default      { $card.AccentColor = [FvUi.Palette]::Gold }
    }
    $card.DrawShadow = (-not $NoShadow)
    $card.BackColor = [System.Drawing.Color]::Transparent
    return $card
}

# 创建与主界面统一风格的深色玻璃弹窗（深祖母绿底 + 顶部金线）
function New-FvDialog {
    param([string]$Title, [int]$Width = 620, [int]$Height = 470)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "$Title - $($global:AppName)"
    $dlg.Size = New-Object System.Drawing.Size($Width, $Height)
    $dlg.StartPosition = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.ShowInTaskbar = $false
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(14, 42, 37)
    $dlg.ForeColor = [FvUi.Palette]::Ivory
    $dlg.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9.5)
    $dlg.Add_HandleCreated({ try { [FvUi.FvNative]::EnableDarkTitleBar($this.Handle) } catch {} })
    $dlg.Add_Shown({ try { [FvUi.FvNative]::EnableDarkTitleBar($this.Handle); $this.Refresh() } catch {} })
    $topLine = New-Object System.Windows.Forms.Panel
    $topLine.Dock = [System.Windows.Forms.DockStyle]::Top
    $topLine.Height = 3
    $topLine.BackColor = [FvUi.Palette]::Gold
    $dlg.Controls.Add($topLine)
    return $dlg
}

# 创建弹窗内的深色只读文本框
function New-FvDialogTextBox {
    param([string]$Text = '', [double]$FontSize = 10.5, [switch]$Mono)
    $txt = New-Object System.Windows.Forms.RichTextBox
    $txt.ReadOnly = $true
    $txt.BorderStyle = 'None'
    $txt.BackColor = [FvUi.Palette]::FieldBg
    $txt.ForeColor = [FvUi.Palette]::Ivory
    if ($Mono) { $txt.Font = New-Object System.Drawing.Font('Consolas', [float]$FontSize) }
    else { $txt.Font = New-Object System.Drawing.Font('Microsoft YaHei', [float]$FontSize) }
    $txt.Text = $Text
    $txt.DetectUrls = $false
    return $txt
}

# 创建弹窗内的磨砂玻璃文本卡片（返回卡片，卡片.Tag 为内部文本框）
function New-FvTextCard {
    param([string]$Text = '', [int]$X = 0, [int]$Y = 0, [int]$Width = 560, [int]$Height = 340, [double]$FontSize = 10.5, [switch]$Mono)
    $card = New-GlassCard -Radius 18 -FillAlpha 18 -Accent 'Gold' -NoShadow
    $card.Location = New-Object System.Drawing.Point($X, $Y)
    $card.Size = New-Object System.Drawing.Size($Width, $Height)
    $txt = New-FvDialogTextBox -Text $Text -FontSize $FontSize -Mono:$Mono
    $txt.Location = New-Object System.Drawing.Point(14, 14)
    $txt.Size = New-Object System.Drawing.Size([Math]::Max(40, $Width - 28), [Math]::Max(40, $Height - 28))
    $txt.Anchor = 'Top,Bottom,Left,Right'
    $card.Controls.Add($txt)
    $card.Tag = $txt
    return $card
}

# 创建弹窗内的金色小标题标签
function New-FvGoldLabel {
    param([string]$Text, [int]$X = 0, [int]$Y = 0, [int]$Width = 400, [int]$Height = 28, [double]$FontSize = 13)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Text
    $lbl.Location = New-Object System.Drawing.Point($X, $Y)
    $lbl.Size = New-Object System.Drawing.Size($Width, $Height)
    $lbl.Font = New-Object System.Drawing.Font('Microsoft YaHei', [float]$FontSize, [System.Drawing.FontStyle]::Bold)
    $lbl.ForeColor = [FvUi.Palette]::GoldBright
    $lbl.BackColor = [System.Drawing.Color]::Transparent
    return $lbl
}

# 创建弹窗内的浅色说明标签
function New-FvSoftLabel {
    param([string]$Text = '', [int]$X = 0, [int]$Y = 0, [int]$Width = 400, [int]$Height = 20, [double]$FontSize = 8.5)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $Text
    $lbl.Location = New-Object System.Drawing.Point($X, $Y)
    $lbl.Size = New-Object System.Drawing.Size($Width, $Height)
    $lbl.Font = New-Object System.Drawing.Font('Microsoft YaHei', [float]$FontSize)
    $lbl.ForeColor = [FvUi.Palette]::Sage
    $lbl.BackColor = [System.Drawing.Color]::Transparent
    return $lbl
}

# 启用/禁用工具页全部功能按钮（忙碌锁防重复点击）
function Set-ActionButtonsEnabled {
    param([bool]$Enabled)
    foreach ($b in @($global:actionButtons)) {
        try { if ($b -and -not $b.IsDisposed) { $b.Enabled = $Enabled } } catch {}
    }
}

# 统一动作包装器：忙碌锁 + 等待光标 + 异常捕获 + 恢复按钮
function Invoke-UiAction {
    param([scriptblock]$Action)
    if ($global:isBusy) {
        Show-InfoBox '当前已有任务正在执行，请等待完成后再操作。' '请稍候'
        return
    }
    $global:isBusy = $true
    $prevCursor = $null
    try { $prevCursor = $global:mainForm.Cursor; $global:mainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor } catch {}
    Set-ActionButtonsEnabled $false
    try {
        & $Action
    } catch {
        Write-ErrorLog 'UiAction' $_
        Write-Log ("`n⚠️ 操作出现异常：" + $_.Exception.Message) 'Red'
        Set-Status '执行出错（详情见日志）' 'Red'
        Show-ErrorBox ("操作出现异常，已记录到日志。`n`n" + $_.Exception.Message) '运行异常'
    } finally {
        $global:isBusy = $false
        Set-ActionButtonsEnabled $true
        try { if ($prevCursor) { $global:mainForm.Cursor = $prevCursor } } catch {}
    }
}

# 获取本工具报告目录内、且符合命名规则的文件（报告管理只管理这些文件）
function Get-AppReportFiles {
    if (-not $global:reportDir -or -not (Test-Path -LiteralPath $global:reportDir)) { return @() }
    $pattern = '^(健康体检报告|系统概况报告|磁盘与U盘报告|网络与安全报告|系统优化报告|接口与端口报告|天气分析报告|系统信息)_\d{8}_\d{6}\.(txt|xlsx)$'
    try {
        return @(Get-ChildItem -LiteralPath $global:reportDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $pattern } | Sort-Object Name -Descending)
    } catch { return @() }
}

# 报告管理对话框：查看/打开报告目录/删除本工具生成的报告
function Show-ReportManager {
    Set-Status '正在读取报告列表...' 'DarkOrange'
    $files = @(Get-AppReportFiles)
    [double]$totalBytes = 0
    foreach ($f in $files) { try { $totalBytes += [double]$f.Length } catch {} }
    if ($global:silentMode) { return }

    $dlg = New-FvDialog -Title '报告管理' -Width 640 -Height 520

    $lblTitle = New-FvGoldLabel -Text "报告文件（共 $($files.Count) 个，约 $(Format-Size $totalBytes)）" -X 24 -Y 16 -Width 580 -Height 30 -FontSize 12.5
    $dlg.Controls.Add($lblTitle)

    $listCard = New-GlassCard -Radius 18 -FillAlpha 18 -Accent 'Gold' -NoShadow
    $listCard.Location = New-Object System.Drawing.Point(18, 52)
    $listCard.Size = New-Object System.Drawing.Size(590, 322)
    $dlg.Controls.Add($listCard)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Location = New-Object System.Drawing.Point(12, 12)
    $listBox.Size = New-Object System.Drawing.Size(566, 298)
    $listBox.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9.5)
    $listBox.BackColor = [FvUi.Palette]::FieldBg
    $listBox.ForeColor = [FvUi.Palette]::Ivory
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $listBox.IntegralHeight = $false
    $listBox.HorizontalScrollbar = $true
    if ($files.Count -eq 0) {
        [void]$listBox.Items.Add('（暂无报告文件，执行任意检测后会自动生成）')
    } else {
        foreach ($f in $files) { [void]$listBox.Items.Add(("{0}    ({1})" -f $f.Name, (Format-Size $f.Length))) }
    }
    $listCard.Controls.Add($listBox)

    $lblInfo = New-FvSoftLabel -Text "报告目录：$($global:reportDir)" -X 22 -Y 382 -Width 590 -Height 20 -FontSize 8.5
    $lblInfo.AutoEllipsis = $true
    $dlg.Controls.Add($lblInfo)

    $btnOpen = New-GlassButton -Text '打开报告文件夹' -Width 158 -Height 42 -Accent 'Steel' -FontSize 10
    $btnOpen.Location = New-Object System.Drawing.Point(20, 408)
    $dlg.Controls.Add($btnOpen)

    $btnDelete = New-GlassButton -Text '删除全部报告' -Width 140 -Height 42 -Accent 'Crimson' -FontSize 10
    $btnDelete.Location = New-Object System.Drawing.Point(188, 408)
    $dlg.Controls.Add($btnDelete)

    $btnClose = New-GlassButton -Text '关闭' -Width 96 -Height 42 -Accent 'Ghost' -FontSize 10
    $btnClose.Location = New-Object System.Drawing.Point(500, 408)
    $dlg.Controls.Add($btnClose)

    $btnOpen.Add_Click({
        try { [void](Ensure-DataSubDir $global:reportDir); Start-Process 'explorer.exe' -ArgumentList ('"' + $global:reportDir + '"') } catch { Show-WarningBox '无法打开报告文件夹，请手动前往：' + $global:reportDir }
    })
    $btnClose.Add_Click({ try { $this.FindForm().Close() } catch {} })

    $btnDelete.Tag = @{ Form = $dlg; ListBox = $listBox; Title = $lblTitle }
    $btnDelete.Add_Click({
        try {
            $form = $this.FindForm()
            $current = @(Get-AppReportFiles)
            if ($current.Count -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show('没有可删除的报告文件。', $global:AppName, 'OK', 'Information')
                return
            }
            $ok = Confirm-Action "确定要删除本工具生成的 $($current.Count) 个报告文件吗？`n`n删除后不可恢复（不会影响报告目录之外的任何文件）。`n默认选择「否」。" '删除报告确认'
            if (-not $ok) { return }
            $deleted = 0; $failed = 0
            foreach ($f in $current) {
                try { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop; $deleted++ } catch { $failed++ }
            }
            $msg = "已删除 $deleted 个报告文件，失败 $failed 个。"
            Write-Log "`n🗑️ $msg" 'Green'
            Set-Status $msg 'DarkGreen'
            [void][System.Windows.Forms.MessageBox]::Show($msg, '删除完成', 'OK', 'Information')
            try { $form.Close() } catch {}
        } catch {
            Write-ErrorLog 'ReportManager.Delete' $_
            [void][System.Windows.Forms.MessageBox]::Show("删除失败：" + $_.Exception.Message, $global:AppName, 'OK', 'Warning')
        }
    })

    [void]$dlg.ShowDialog($global:mainForm)
    try { $dlg.Dispose() } catch {}
    Set-Status '就绪' 'DarkGreen'
}

# 系统信息弹窗（查看并可按需保存 TXT）
function Show-SystemInfoDialog {
    Set-Status '正在读取系统信息...' 'DarkOrange'
    $s = Get-SystemSnapshot
    $lines = @()
    $lines += "========== FV清理工具箱 · 系统信息 =========="
    $lines += "生成时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    $lines += ''
    $lines += "操作系统：$($s.OSName)（$($s.OSArch)）"
    $lines += "品牌型号：$($s.Manufacturer) $($s.Model)"
    $lines += "设备类型：$($s.DeviceType)"
    if ($s.HasBattery) { $lines += '供电类型：笔记本电脑（有电池）' } else { $lines += '供电类型：台式电脑/工作站（无电池）' }
    $lines += "上次开机：$($s.BootTime)"
    $lines += "已运行时间：$($s.Uptime)"
    $lines += "CPU型号：$($s.CpuName)"
    $lines += "CPU核心：物理 $($s.Cores) 个，逻辑 $($s.Logical) 个"
    if ($null -ne $s.CpuLoad) { $lines += "CPU使用率：$($s.CpuLoad)%" }
    if ($s.TotalGB -gt 0) {
        $lines += "内存容量：$($s.TotalGB) GB（已用 $($s.UsedGB) GB，$($s.MemPercent)%，空闲 $($s.FreeGB) GB）"
        if ($s.MemWarn) { $lines += '内存状态：⚠️ 内存使用率偏高' } else { $lines += '内存状态：✅ 内存状态良好' }
    } else {
        $lines += '内存信息：⚠️ 无法获取'
    }
    $infoText = $lines -join "`r`n"
    if ($global:silentMode) { Write-Output $infoText; return }

    $dlg = New-FvDialog -Title '系统信息' -Width 640 -Height 560

    $lblHead = New-FvGoldLabel -Text '系统信息 · SISTEMA' -X 20 -Y 14 -Width 580 -Height 30 -FontSize 12.5
    $dlg.Controls.Add($lblHead)

    $txtCard = New-FvTextCard -Text $infoText -X 18 -Y 50 -Width 590 -Height 388 -FontSize 10.5 -Mono
    $dlg.Controls.Add($txtCard)

    $lblSaved = New-FvSoftLabel -Text '' -X 20 -Y 444 -Width 590 -Height 30 -FontSize 8.5
    $lblSaved.ForeColor = [FvUi.Palette]::Gold
    $lblSaved.AutoEllipsis = $true
    $dlg.Controls.Add($lblSaved)

    $btnSave = New-GlassButton -Text '保存为 TXT 报告' -Width 176 -Height 42 -Accent 'Emerald' -FontSize 10
    $btnSave.Location = New-Object System.Drawing.Point(270, 478)
    $dlg.Controls.Add($btnSave)

    $btnClose = New-GlassButton -Text '关闭' -Width 100 -Height 42 -Accent 'Ghost' -FontSize 10
    $btnClose.Location = New-Object System.Drawing.Point(462, 478)
    $btnClose.Add_Click({ try { $this.FindForm().Close() } catch {} })
    $dlg.Controls.Add($btnClose)

    $btnSave.Tag = @{ Text = $infoText; Label = $lblSaved }
    $btnSave.Add_Click({
        try {
            $ctx = $this.Tag
            [void](Ensure-DataSubDir $global:reportDir)
            $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
            $file = Join-Path $global:reportDir "系统信息_${stamp}.txt"
            Write-Utf8File -Path $file -Text $ctx.Text
            $global:lastReportFile = $file
            $ctx.Label.Text = "已保存：$file"
            Write-Log "`n📄 系统信息已保存：$file" 'Green'
        } catch {
            Write-ErrorLog 'SaveSystemInfo' $_
            [void][System.Windows.Forms.MessageBox]::Show("保存失败：" + $_.Exception.Message, $global:AppName, 'OK', 'Warning')
        }
    })

    [void]$dlg.ShowDialog($global:mainForm)
    try { $dlg.Dispose() } catch {}
    Set-Status '就绪' 'DarkGreen'
}

# 今日天气：IP 定位 + wttr.in 实时天气，弹窗展示并可保存分析报告
function Show-Weather {
    Write-Log "`n正在获取 IP 定位..." 'Blue'
    Set-Status '正在获取 IP 定位...' 'DarkOrange'
    $loc = $null
    try { $loc = Get-IpLocation } catch { Write-ErrorLog 'GetIpLocation' $_ }
    if (-not $loc) {
        Write-Log '⚠️ IP 定位失败：请检查网络连接或稍后重试。' 'Red'
        Set-Status 'IP 定位失败' 'Red'
        Show-ErrorBox "获取 IP 归属地失败，请检查网络连接后重试。`n（已依次尝试 ipwho.is / ip-api.com / myip.ipip.net）" '获取失败'
        return
    }
    Write-Log "  IP：$($loc.IP)，归属地：$($loc.Country) $($loc.Region) $($loc.City)（来源：$($loc.Source)）" 'Black'
    Set-Status '正在获取实时天气...' 'DarkOrange'
    $w = $null
    try { $w = Get-WeatherInfo -City $loc.City } catch { Write-ErrorLog 'GetWeatherInfo' $_ }
    if (-not $w) {
        Write-Log '⚠️ 天气接口获取失败：请检查网络连接或稍后重试。' 'Red'
        Set-Status '天气获取失败' 'Red'
        Show-ErrorBox "获取天气数据失败，请检查网络连接后重试。`n（天气接口：wttr.in）" '获取失败'
        return
    }

    $nowText = Get-Date -Format 'yyyy年MM月dd日 HH点mm分ss秒'
    $displayLines = @(
        "当前城市：$($w.City) $($w.Region) $($w.Country)",
        "IP 地址：$($loc.IP)（来源：$($loc.Source)）",
        "天气状况：$($w.Desc)",
        "当前温度：$($w.Temp)°C（体感 $($w.FeelsLike)°C）",
        "今日温度：$($w.MinTemp)`°C ~ $($w.MaxTemp)°C",
        "风力风向：$($w.Wind)",
        "空气湿度：$($w.Humidity)",
        "大气压力：$($w.Pressure)",
        "能见度：$($w.Visibility)",
        "数据来源：wttr.in（$($w.SourceUrl)）"
    )
    $displayText = $displayLines -join "`r`n"
    $reportText = @"
════════════════════════════════════════════════════════════════
                    天 气 分 析 报 告
════════════════════════════════════════════════════════════════
  生成时间：$nowText
  开发设计者：jiang mengfan（蒋梦梵）
  软件名称：FV清理工具箱 v$($global:AppVersion)
  数据来源：wttr.in（基于 IP 自动定位，JSON 接口）
════════════════════════════════════════════════════════════════

  【定位信息】
  IP 地址：$($loc.IP)
  所在城市：$($w.City)
  所在地区：$($w.Region)
  所在国家：$($w.Country)
  定位接口：$($loc.Source)

  【实时天气】
  天气状况：$($w.Desc)
  当前温度：$($w.Temp)°C（体感 $($w.FeelsLike)°C）
  今日温度：$($w.MinTemp)°C ~ $($w.MaxTemp)°C
  风力风向：$($w.Wind)
  空气湿度：$($w.Humidity)
  大气压力：$($w.Pressure)
  能见度：$($w.Visibility)

  【说明】
  ✅ 已根据您的 IP 地址自动定位城市
  ✅ 天气数据来自 wttr.in 全球天气服务（JSON 接口）
  ✅ 天气数据为第三方公共服务提供，仅供参考

════════════════════════════════════════════════════════════════
"@
    Write-Log "`n🌤 今日天气（$($w.City)）：$($w.Desc)，$($w.Temp)°C，湿度 $($w.Humidity)" 'DarkGreen'
    Set-Status '天气获取成功' 'DarkGreen'
    if ($global:silentMode) { Write-Output $displayText; return }

    $dlg = New-FvDialog -Title '今日天气（基于 IP 定位）' -Width 620 -Height 544

    $lblHead = New-FvGoldLabel -Text '今日天气 · METEO' -X 20 -Y 14 -Width 560 -Height 30 -FontSize 12.5
    $dlg.Controls.Add($lblHead)

    $txtCard = New-FvTextCard -Text $displayText -X 18 -Y 48 -Width 572 -Height 358 -FontSize 10.5
    $dlg.Controls.Add($txtCard)

    $lblSaved = New-FvSoftLabel -Text '' -X 20 -Y 414 -Width 570 -Height 28 -FontSize 8.5
    $lblSaved.ForeColor = [FvUi.Palette]::Gold
    $lblSaved.AutoEllipsis = $true
    $dlg.Controls.Add($lblSaved)

    $btnSave = New-GlassButton -Text '保存天气分析报告' -Width 180 -Height 42 -Accent 'Emerald' -FontSize 10
    $btnSave.Location = New-Object System.Drawing.Point(120, 452)
    $dlg.Controls.Add($btnSave)

    $btnWeb = New-GlassButton -Text '打开中国天气网' -Width 150 -Height 42 -Accent 'Steel' -FontSize 10
    $btnWeb.Location = New-Object System.Drawing.Point(310, 452)
    $btnWeb.Add_Click({ try { Start-Process 'https://www.weather.com.cn/' } catch { Show-WarningBox '无法打开浏览器，请手动访问 weather.com.cn' } })
    $dlg.Controls.Add($btnWeb)

    $btnClose = New-GlassButton -Text '关闭' -Width 88 -Height 42 -Accent 'Ghost' -FontSize 10
    $btnClose.Location = New-Object System.Drawing.Point(470, 452)
    $btnClose.Add_Click({ try { $this.FindForm().Close() } catch {} })
    $dlg.Controls.Add($btnClose)

    $btnSave.Tag = @{ Text = $reportText; Label = $lblSaved }
    $btnSave.Add_Click({
        try {
            $ctx = $this.Tag
            [void](Ensure-DataSubDir $global:reportDir)
            $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
            $file = Join-Path $global:reportDir "天气分析报告_${stamp}.txt"
            Write-Utf8File -Path $file -Text $ctx.Text
            $global:lastReportFile = $file
            $ctx.Label.Text = "报告已保存：$file"
            Write-Log "`n📄 天气分析报告已保存：$file" 'Green'
        } catch {
            Write-ErrorLog 'SaveWeatherReport' $_
            [void][System.Windows.Forms.MessageBox]::Show("保存失败：" + $_.Exception.Message, $global:AppName, 'OK', 'Warning')
        }
    })

    [void]$dlg.ShowDialog($global:mainForm)
    try { $dlg.Dispose() } catch {}
    Set-Status '就绪' 'DarkGreen'
}

# 主页布局：窗口大小变化时重新计算标题 / 正中大圆按钮 / 左右两列快捷按钮 / 底部信息卡
function Update-MainLayout {
    try {
        if (-not $global:mainForm -or -not $global:heroTitle -or $global:heroTitle.IsDisposed) { return }
        $w = [int]$global:mainForm.ClientSize.Width
        $h = [int]$global:mainForm.ClientSize.Height
        if ($w -lt 400 -or $h -lt 360) { return }

        # 顶部意式标题
        $hero = $global:heroTitle
        $hero.Location = New-Object System.Drawing.Point(0, 14)
        $hero.Size = New-Object System.Drawing.Size($w, 128)
        $topArea = 14 + 128 + 4

        # 右上角可选「管理员模式」入口
        $adminBtn = $global:btnAdminRestart
        if ($adminBtn -and -not $adminBtn.IsDisposed) {
            $adminBtn.Location = New-Object System.Drawing.Point([Math]::Max(10, $w - 146), 8)
            $adminBtn.BringToFront()
        }

        # 底部磨砂信息卡
        $footerH = 98
        $footer = $global:mainFooterCard
        if ($footer -and -not $footer.IsDisposed) {
            $footerW = [Math]::Max(300, $w - 48)
            $footer.Location = New-Object System.Drawing.Point(24, [Math]::Max(10, $h - $footerH - 16))
            $footer.Size = New-Object System.Drawing.Size($footerW, $footerH)
            $labels = @($global:mainFooterLabels)
            for ($i = 0; $i -lt $labels.Count; $i++) {
                $lb = $labels[$i]
                if (-not $lb -or $lb.IsDisposed) { continue }
                $lb.Location = New-Object System.Drawing.Point(18, (7 + $i * 21))
                $lb.Size = New-Object System.Drawing.Size([Math]::Max(100, $footerW - 36), 20)
            }
            $footer.BringToFront()
        }
        $bottomLimit = $footer.Top - 10
        $availH = [Math]::Max(200, $bottomLimit - $topArea)

        # 正中大圆按钮：圆心严格位于窗口水平中心
        $diameter = [int][Math]::Min([Math]::Min($availH * 0.78, $w * 0.285), 320)
        if ($diameter -gt ($availH - 42)) { $diameter = [Math]::Max(150, [int]($availH - 42)) }
        if ($diameter -lt 150) { $diameter = 150 }
        $cx = $w / 2.0
        $cy = $topArea + $availH / 2.0
        $circleX = [int][Math]::Round($cx - $diameter / 2.0)
        $circleY = [int][Math]::Round($cy - $diameter / 2.0)
        if ($circleY -lt $topArea) { $circleY = $topArea }

        $circle = $global:btnCircle
        if ($circle -and -not $circle.IsDisposed) {
            if ($circle.Width -ne $diameter -or $circle.Height -ne $diameter) {
                $circle.Size = New-Object System.Drawing.Size($diameter, $diameter)
                try {
                    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
                    $path.AddEllipse(0, 0, $diameter, $diameter)
                    $circle.Region = New-Object System.Drawing.Region($path)
                } catch {}
            }
            $circle.Location = New-Object System.Drawing.Point($circleX, $circleY)
            $fs = [Math]::Max(16.0, [Math]::Min(24.0, $diameter / 13.0))
            $circle.Font = New-Object System.Drawing.Font('Microsoft YaHei', [float]$fs, [System.Drawing.FontStyle]::Bold)
        }

        $lblStart = $global:lblStart
        if ($lblStart -and -not $lblStart.IsDisposed) {
            $lx = [int][Math]::Round($cx - $lblStart.PreferredWidth / 2.0)
            $ly = [Math]::Min($bottomLimit - 24, $circleY + $diameter + 4)
            if ($ly -lt $topArea) { $ly = $topArea }
            $lblStart.Location = New-Object System.Drawing.Point([Math]::Max(10, $lx), $ly)
        }

        # 左右两列快捷按钮（每列 4 个，对称分布于圆按钮两侧）
        $sideGap = 38
        $edge = 28
        $sideW = [int][Math]::Floor(($w - $diameter) / 2.0) - $sideGap - $edge
        if ($sideW -lt 196) { $sideW = 196 }
        if ($sideW -gt 340) { $sideW = 340 }
        $btnH = 60; $vgap = 12
        $colTotal = $btnH * 4 + $vgap * 3
        $colTop = [int][Math]::Round($cy - $colTotal / 2.0)
        if ($colTop -lt $topArea) { $colTop = $topArea }
        if ($colTop + $colTotal -gt $bottomLimit) { $colTop = [Math]::Max($topArea, $bottomLimit - $colTotal) }

        $leftX = $circleX - $sideGap - $sideW
        if ($leftX -lt 24) { $leftX = 24 }
        $rightX = $circleX + $diameter + $sideGap
        if ($rightX + $sideW -gt $w - 24) { $rightX = $w - 24 - $sideW }

        $leftBtns = @($global:mainLeftButtons)
        for ($i = 0; $i -lt $leftBtns.Count; $i++) {
            $b = $leftBtns[$i]
            if (-not $b -or $b.IsDisposed) { continue }
            $b.Size = New-Object System.Drawing.Size($sideW, $btnH)
            $b.Location = New-Object System.Drawing.Point($leftX, ($colTop + $i * ($btnH + $vgap)))
            $b.Font = New-Object System.Drawing.Font('Microsoft YaHei', 11, [System.Drawing.FontStyle]::Bold)
        }
        $rightBtns = @($global:mainRightButtons)
        for ($i = 0; $i -lt $rightBtns.Count; $i++) {
            $b = $rightBtns[$i]
            if (-not $b -or $b.IsDisposed) { continue }
            $b.Size = New-Object System.Drawing.Size($sideW, $btnH)
            $b.Location = New-Object System.Drawing.Point($rightX, ($colTop + $i * ($btnH + $vgap)))
            $b.Font = New-Object System.Drawing.Font('Microsoft YaHei', 11, [System.Drawing.FontStyle]::Bold)
        }
    } catch { Write-ErrorLog 'UpdateMainLayout' $_ }
}

# 打开「FV清理工具箱资料」文件夹
function Open-DataFolder {
    try {
        if (-not $global:dataDir -or -not (Test-Path -LiteralPath $global:dataDir)) {
            Show-WarningBox '资料文件夹尚未生成，请稍后重试。'
            return
        }
        Start-Process 'explorer.exe' -ArgumentList ('"' + $global:dataDir + '"')
    } catch {
        Write-ErrorLog 'OpenDataFolder' $_
        Show-WarningBox ("无法打开资料文件夹，请手动前往：`n" + $global:dataDir)
    }
}

# 复制系统摘要到剪贴板（首页快捷功能）
function Copy-SystemSummary {
    try {
        $s = Get-SystemSnapshot
        $lines = @()
        $lines += '========== FV清理工具箱 · 系统摘要 =========='
        $lines += ("生成时间：{0}  |  版本：v{1}  |  开发设计者：{2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $global:AppVersion, $global:Developer)
        $lines += ("操作系统：{0}（{1}）" -f $s.OSName, $s.OSArch)
        $lines += ("设备型号：{0} {1}  |  设备类型：{2}" -f $s.Manufacturer, $s.Model, $s.DeviceType)
        $lines += ("CPU：{0}  |  物理核心 {1} / 逻辑核心 {2}" -f $s.CpuName, $s.Cores, $s.Logical)
        if ($null -ne $s.CpuLoad) { $lines += ("CPU 使用率：{0}%" -f $s.CpuLoad) }
        if ($s.TotalGB -gt 0) { $lines += ("内存：{0} GB（已用 {1} GB，{2}%，空闲 {3} GB）" -f $s.TotalGB, $s.UsedGB, $s.MemPercent, $s.FreeGB) }
        else { $lines += '内存：无法获取' }
        $lines += ("已运行时间：{0}  |  上次开机：{1}" -f $s.Uptime, $s.BootTime)
        try {
            $disks = @(Get-CimSafe -ClassName 'Win32_LogicalDisk' | Where-Object { [string]$_.DriveType -eq '3' })
            $di = 0
            foreach ($d in $disks) {
                if ($di -ge 4) { break }
                try {
                    $size = [double]$d.Size; $free = [double]$d.FreeSpace
                    if ($size -gt 0) {
                        $usedP = [Math]::Round((($size - $free) / $size) * 100, 1)
                        $lines += ("磁盘 {0}：总计 {1}，可用 {2}（已用 {3}%）" -f $d.DeviceID, (Format-Size $size), (Format-Size $free), $usedP)
                    }
                } catch {}
                $di++
            }
        } catch {}
        $text = $lines -join "`r`n"
        if ($global:silentMode) { Write-Output $text; return }
        try {
            [System.Windows.Forms.Clipboard]::SetDataObject($text, $true, 5, 120)
        } catch {
            Start-Sleep -Milliseconds 180
            [System.Windows.Forms.Clipboard]::SetDataObject($text, $true, 5, 120)
        }
        if ($global:lblStatus -and -not $global:lblStatus.IsDisposed) { Set-Status '系统摘要已复制到剪贴板' 'DarkGreen' }
        [void][System.Windows.Forms.MessageBox]::Show("已复制系统摘要到剪贴板，可直接粘贴到聊天或文档中。`n`n" + $text, '已复制', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
    } catch {
        Write-ErrorLog 'CopySystemSummary' $_
        Show-ErrorBox ("复制系统摘要失败：" + $_.Exception.Message) '复制失败'
    }
}

# 首页快捷动作：先进入工具页（让日志/状态栏可见）再执行指定功能
function Start-ToolQuickAction {
    param([scriptblock]$Action)
    Build-ToolPage
    Invoke-UiAction $Action
}

# 构建主页（意式磨砂玻璃 · 大圆按钮居中 · 左右两列快捷功能）
function Build-MainPage {
    if (-not $global:mainForm) { return }
    $global:currentPage = 'main'
    $global:rtbLog = $null
    $global:progressBar = $null
    $global:lblStatus = $null
    $global:lblToolTitle = $null
    $global:lblSubTitle = $null
    $global:actionButtons = @()
    $global:toolButtons = @()
    $global:mainForm.Controls.Clear()
    $global:mainForm.BackColor = [System.Drawing.Color]::FromArgb(10, 30, 27)

    $root = New-Object FvUi.FvRootPanel
    $root.Variant = 'main'
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $global:mainRoot = $root
    $global:mainForm.Controls.Add($root)

    # 顶部意式标题（金箔 FV + 象牙白中文 + 金线菱形）
    $hero = New-Object FvUi.FvHeroTitle
    $global:heroTitle = $hero
    $root.Controls.Add($hero)

    # 正中心大圆按钮
    $btnCircle = New-GlassButton -Text '电脑检测工具' -SubText 'ENTRA · 点击进入工具台' -Width 300 -Height 300 -Accent 'Terracotta' -FontSize 24 -Circle
    $global:btnCircle = $btnCircle
    $btnCircle.Add_Click({ Build-ToolPage })
    $root.Controls.Add($btnCircle)

    $lblStart = New-Object System.Windows.Forms.Label
    $lblStart.Text = '—  点击进入工具页  —'
    $lblStart.Font = New-Object System.Drawing.Font('Microsoft YaHei', 10, [System.Drawing.FontStyle]::Bold)
    $lblStart.ForeColor = [FvUi.Palette]::GoldBright
    $lblStart.BackColor = [System.Drawing.Color]::Transparent
    $lblStart.AutoSize = $true
    $global:lblStart = $lblStart
    $root.Controls.Add($lblStart)

    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.AutoPopDelay = 8000; $tip.InitialDelay = 300; $tip.ReshowDelay = 100
    $global:mainTip = $tip

    # 非管理员模式下右上角显示可选的「管理员模式」入口（启动不弹窗，由用户主动提权）
    $global:btnAdminRestart = $null
    if (-not $global:isAdmin) {
        $btnAdmin = New-GlassButton -Text '管理员模式' -Width 124 -Height 36 -Accent 'Gold' -FontSize 9.5 -Radius 12
        $btnAdmin.Add_Click({ Restart-AsAdmin })
        $tip.SetToolTip($btnAdmin, '可选：以管理员身份重新启动，获得完整功能（系统临时文件清理 / 网络修复 / 安全扫描）')
        $root.Controls.Add($btnAdmin)
        $global:btnAdminRestart = $btnAdmin
    }

    # 左侧快捷功能：天气 / 系统信息 / 报告中心 / 打开资料文件夹
    $leftDefs = @(
        @{ Text = '今日天气'; Badge = '天'; SubText = 'METEO · 基于 IP 自动定位'; Accent = 'Steel'; Tool = '查看今日天气（IP 定位 + wttr.in）'; Action = { Invoke-UiAction { Show-Weather } } },
        @{ Text = '系统信息'; Badge = '系'; SubText = 'SISTEMA · 硬件 / 内存 / 运行时间'; Accent = 'Emerald'; Tool = '查看系统信息并可另存 TXT'; Action = { Invoke-UiAction { Show-SystemInfoDialog } } },
        @{ Text = '报告中心'; Badge = '报'; SubText = 'ARCHIVIO · 查看与管理检测报告'; Accent = 'Gold'; Tool = '管理本工具生成的报告文件'; Action = { Invoke-UiAction { Show-ReportManager } } },
        @{ Text = '打开资料文件夹'; Badge = '夹'; SubText = 'CARTELLA · 说明 / 许可 / 配置'; Accent = 'Ghost'; Tool = '在资源管理器中打开 FV清理工具箱资料'; Action = { Open-DataFolder } }
    )
    $leftBtns = @()
    foreach ($def in $leftDefs) {
        $b = New-GlassButton -Text $def.Text -Badge $def.Badge -SubText $def.SubText -Width 300 -Height 60 -Accent $def.Accent -FontSize 11 -Radius 18
        $b.Add_Click($def.Action)
        $root.Controls.Add($b)
        $tip.SetToolTip($b, $def.Tool)
        $leftBtns += $b
    }
    $global:mainLeftButtons = $leftBtns

    # 右侧快捷功能：系统清理 / 接口与端口 / 检查更新 / 复制系统摘要
    $rightDefs = @(
        @{ Text = '系统清理'; Badge = '清'; SubText = 'PULIZIA · 快速 / 深度清理'; Accent = 'Terracotta'; Tool = '打开清理项目选择窗口（含二次确认）'; Action = { Start-ToolQuickAction { Show-CleanupDialog -Preset 'Quick' } } },
        @{ Text = '接口与端口'; Badge = '网'; SubText = 'RETE · 外网连通性 / 本机监听'; Accent = 'Steel'; Tool = '检测外部接口连通性与本机监听端口'; Action = { Start-ToolQuickAction { Invoke-SingleScan -ModuleKey 'Endpoint' -ReportName '接口与端口报告' } } },
        @{ Text = '检查更新'; Badge = '更'; SubText = 'AGGIORNA · 仅检查系统更新'; Accent = 'Gold'; Tool = '联机检查 Windows 更新，不自动安装'; Action = { Start-ToolQuickAction { Check-OnlineUpdates -UpdateType '系统' } } },
        @{ Text = '复制系统摘要'; Badge = '摘'; SubText = 'COPIA · 一键复制到剪贴板'; Accent = 'Emerald'; Tool = '把系统摘要复制到剪贴板，方便粘贴分享'; Action = { Copy-SystemSummary } }
    )
    $rightBtns = @()
    foreach ($def in $rightDefs) {
        $b = New-GlassButton -Text $def.Text -Badge $def.Badge -SubText $def.SubText -Width 300 -Height 60 -Accent $def.Accent -FontSize 11 -Radius 18
        $b.Add_Click($def.Action)
        $root.Controls.Add($b)
        $tip.SetToolTip($b, $def.Tool)
        $rightBtns += $b
    }
    $global:mainRightButtons = $rightBtns

    # 底部磨砂玻璃信息卡（版本 / 开发者 / AGPL-3.0 / 目录 / 运行模式）
    $footer = New-GlassCard -Radius 20 -FillAlpha 28 -Accent 'Gold'
    $global:mainFooterCard = $footer
    $root.Controls.Add($footer)

    $modeText = '标准用户模式（部分功能受限）'
    if ($global:isAdmin) { $modeText = '管理员模式（完整功能）' }
    $footerTexts = @(
        ("{0}  v{1}  ·  Edizione Italiana   |   开发设计者：{2}   |   运行模式：{3}" -f $global:AppName, $global:AppVersion, $global:Developer, $modeText),
        '开源许可：GNU Affero General Public License v3.0（AGPL-3.0）· 可自由使用、修改、分发（含商业场景）',
        '核心约束：分发衍生版本或作为网络服务提供时，须公开全部源代码并继续使用 AGPL-3.0；不允许闭源、私有化后商用 · 按原样提供，不附带担保',
        ("资料目录：{0}   |   仅在本地运行，不上传任何个人文件" -f $global:dataDir)
    )
    $footerColors = @([FvUi.Palette]::Ivory, [FvUi.Palette]::GoldBright, [FvUi.Palette]::Sage, [FvUi.Palette]::Sage)
    $footerLabels = @()
    for ($i = 0; $i -lt $footerTexts.Count; $i++) {
        $lb = New-Object System.Windows.Forms.Label
        $lb.Text = $footerTexts[$i]
        $lb.Font = New-Object System.Drawing.Font('Microsoft YaHei', $(if ($i -eq 0) { 9.2 } elseif ($i -eq 1) { 8.2 } else { 7.9 }), $(if ($i -eq 0) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }))
        $lb.ForeColor = $footerColors[$i]
        $lb.BackColor = [System.Drawing.Color]::Transparent
        $lb.AutoSize = $false
        $lb.AutoEllipsis = $true
        $lb.TextAlign = 'MiddleLeft'
        $footer.Controls.Add($lb)
        $footerLabels += $lb
    }
    $global:mainFooterLabels = $footerLabels

    Update-MainLayout
}

# 工具页布局：标题栏 / 一键全检 + 5×2 功能网格 / 日志卡 / 底部状态卡 自适应窗口
function Update-ToolLayout {
    try {
        if (-not $global:toolRoot -or $global:toolRoot.IsDisposed) { return }
        $w = [int]$global:toolRoot.ClientSize.Width
        $h = [int]$global:toolRoot.ClientSize.Height
        if ($w -lt 500 -or $h -lt 400) { return }
        $pad = 24
        $innerW = [Math]::Max(440, $w - $pad * 2)

        # 顶部标题卡
        $hdr = $global:toolHeaderCard
        if ($hdr -and -not $hdr.IsDisposed) {
            $hdr.Location = New-Object System.Drawing.Point($pad, 16)
            $hdr.Size = New-Object System.Drawing.Size($innerW, 66)
            if ($global:btnBack -and -not $global:btnBack.IsDisposed) { $global:btnBack.Location = New-Object System.Drawing.Point(14, 15) }
            if ($global:lblToolTitle -and -not $global:lblToolTitle.IsDisposed) { $global:lblToolTitle.Location = New-Object System.Drawing.Point(138, 5) }
            if ($global:lblToolSub -and -not $global:lblToolSub.IsDisposed) { $global:lblToolSub.Location = New-Object System.Drawing.Point(140, 39) }
            if ($global:lblMode -and -not $global:lblMode.IsDisposed) {
                $global:lblMode.Location = New-Object System.Drawing.Point([Math]::Max(420, $innerW - 336), 22)
                $global:lblMode.Size = New-Object System.Drawing.Size(320, 22)
            }
        }

        # 功能按钮区
        $areaTop = 96
        $btnAll = $global:btnToolAll
        if ($btnAll -and -not $btnAll.IsDisposed) {
            $btnAll.Location = New-Object System.Drawing.Point($pad, $areaTop)
            $btnAll.Size = New-Object System.Drawing.Size(238, 124)
        }
        $gridX = $pad + 238 + 14
        $gridW = [Math]::Max(300, $pad + $innerW - $gridX)
        $colGap = 8; $rowGap = 10
        $cellW = [int][Math]::Floor(($gridW - $colGap * 4) / 5)
        $cellH = 57
        $btns = @($global:toolButtons)
        for ($i = 0; $i -lt $btns.Count; $i++) {
            $b = $btns[$i]
            if (-not $b -or $b.IsDisposed) { continue }
            $col = $i % 5
            $row = [int][Math]::Floor($i / 5)
            $b.Location = New-Object System.Drawing.Point(($gridX + $col * ($cellW + $colGap)), ($areaTop + $row * ($cellH + $rowGap)))
            $b.Size = New-Object System.Drawing.Size($cellW, $cellH)
        }

        # 日志卡
        $logTop = $areaTop + 124 + 14
        $footH = 84
        $footTop = $h - $footH - 18
        $logH = [Math]::Max(150, $footTop - $logTop - 12)
        $logCard = $global:toolLogCard
        if ($logCard -and -not $logCard.IsDisposed) {
            $logCard.Location = New-Object System.Drawing.Point($pad, $logTop)
            $logCard.Size = New-Object System.Drawing.Size($innerW, $logH)
            if ($global:lblLogHead -and -not $global:lblLogHead.IsDisposed) { $global:lblLogHead.Location = New-Object System.Drawing.Point(18, 9) }
            if ($global:rtbLog -and -not $global:rtbLog.IsDisposed) {
                $global:rtbLog.Location = New-Object System.Drawing.Point(14, 34)
                $global:rtbLog.Size = New-Object System.Drawing.Size([Math]::Max(100, $innerW - 28), [Math]::Max(60, $logH - 48))
            }
        }

        # 底部状态卡
        $foot = $global:toolFooterCard
        if ($foot -and -not $foot.IsDisposed) {
            $foot.Location = New-Object System.Drawing.Point($pad, $footTop)
            $foot.Size = New-Object System.Drawing.Size($innerW, $footH)
            if ($global:lblStatus -and -not $global:lblStatus.IsDisposed) { $global:lblStatus.Location = New-Object System.Drawing.Point(18, 7) }
            if ($global:lblToolFooter -and -not $global:lblToolFooter.IsDisposed) { $global:lblToolFooter.Location = New-Object System.Drawing.Point(18, 29) }
            if ($global:progressBar -and -not $global:progressBar.IsDisposed) {
                $global:progressBar.Location = New-Object System.Drawing.Point(18, 54)
                $global:progressBar.Size = New-Object System.Drawing.Size([Math]::Max(100, $innerW - 36), 18)
            }
        }
    } catch {}
}

# 构建工具页（意式磨砂玻璃风格）
function Build-ToolPage {
    if (-not $global:mainForm) { return }
    $global:currentPage = 'tool'
    $global:actionButtons = @()
    $global:toolButtons = @()
    $global:rtbLog = $null
    $global:progressBar = $null
    $global:lblStatus = $null
    $global:mainForm.Controls.Clear()

    $root = New-Object FvUi.FvRootPanel
    $root.Variant = 'tool'
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $global:toolRoot = $root
    $global:mainForm.Controls.Add($root)
    $root.Add_Resize({ if ($global:currentPage -eq 'tool') { Update-ToolLayout } })

    # ---- 顶部玻璃标题栏 ----
    $header = New-GlassCard -Radius 18 -FillAlpha 34 -Accent 'Gold'
    $global:toolHeaderCard = $header
    $root.Controls.Add($header)

    $btnBack = New-GlassButton -Text '‹ 返回主页' -Width 112 -Height 36 -Accent 'Ghost' -FontSize 9.5 -Radius 12
    $global:btnBack = $btnBack
    $btnBack.Add_Click({ Build-MainPage })
    $header.Controls.Add($btnBack)

    $lblToolTitle = New-Object System.Windows.Forms.Label
    $lblToolTitle.Text = '电脑检测工具'
    $lblToolTitle.Font = New-Object System.Drawing.Font('Microsoft YaHei', 16, [System.Drawing.FontStyle]::Bold)
    $lblToolTitle.ForeColor = [FvUi.Palette]::Ivory
    $lblToolTitle.BackColor = [System.Drawing.Color]::Transparent
    $lblToolTitle.AutoSize = $true
    $global:lblToolTitle = $lblToolTitle
    $header.Controls.Add($lblToolTitle)

    $lblToolSub = New-Object System.Windows.Forms.Label
    $lblToolSub.Text = 'STRUMENTI  ·  检测 / 清理 / 更新 / 报告'
    $lblToolSub.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8.5)
    $lblToolSub.ForeColor = [FvUi.Palette]::Gold
    $lblToolSub.BackColor = [System.Drawing.Color]::Transparent
    $lblToolSub.AutoSize = $true
    $global:lblToolSub = $lblToolSub
    $header.Controls.Add($lblToolSub)

    $lblMode = New-Object System.Windows.Forms.Label
    $lblMode.AutoSize = $false
    $lblMode.Width = 320; $lblMode.Height = 22
    $lblMode.TextAlign = 'MiddleRight'
    $lblMode.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9)
    $lblMode.ForeColor = [FvUi.Palette]::Sage
    $lblMode.BackColor = [System.Drawing.Color]::Transparent
    $modeText = '标准用户模式（部分功能受限）'
    if ($global:isAdmin) { $modeText = '管理员模式（完整功能）' }
    $lblMode.Text = "$modeText  ·  v$($global:AppVersion)"
    $global:lblMode = $lblMode
    $header.Controls.Add($lblMode)

    # ---- 一键全检（左侧大按钮） ----
    $btnAll = New-GlassButton -Text '一键全检' -SubText 'TUTTI · 全部 5 个检测模块' -Width 238 -Height 124 -Accent 'Terracotta' -FontSize 16 -Radius 20
    $global:btnToolAll = $btnAll
    $btnAll.Add_Click({ Invoke-UiAction { Invoke-FullScan } })
    $root.Controls.Add($btnAll)
    $global:actionButtons += $btnAll

    # ---- 5×2 磨砂玻璃功能按钮 ----
    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.AutoPopDelay = 8000; $tip.InitialDelay = 300; $tip.ReshowDelay = 100
    $global:toolTip = $tip
    $defs = @(
        @{ Text = '系统概况';   Accent = 'Emerald';    Tool = '检测操作系统、CPU、内存、开机时间等系统信息'; Action = { Invoke-UiAction { Invoke-SingleScan -ModuleKey 'System' -ReportName '系统概况报告' } } },
        @{ Text = '磁盘与U盘';  Accent = 'Emerald';    Tool = '检测各磁盘分区使用率与可移动U盘';           Action = { Invoke-UiAction { Invoke-SingleScan -ModuleKey 'Disk' -ReportName '磁盘与U盘报告' } } },
        @{ Text = '网络与安全'; Accent = 'Steel';      Tool = '检测IP/网关/DNS/外网/防火墙/杀毒与安全扫描'; Action = { Invoke-UiAction { Invoke-SingleScan -ModuleKey 'Network' -ReportName '网络与安全报告' } } },
        @{ Text = '系统优化';   Accent = 'Emerald';    Tool = '只读诊断启动项、进程、临时文件占用与便携设备'; Action = { Invoke-UiAction { Invoke-SingleScan -ModuleKey 'Optimize' -ReportName '系统优化报告' } } },
        @{ Text = '接口端口';   Accent = 'Steel';      Tool = '探测常用外部接口连通性与本机监听端口风险';   Action = { Invoke-UiAction { Invoke-SingleScan -ModuleKey 'Endpoint' -ReportName '接口与端口报告' } } },
        @{ Text = '快速清理';   Accent = 'Terracotta'; Tool = '自选清理项（默认回收站+用户临时文件），需二次确认'; Action = { Invoke-UiAction { Show-CleanupDialog -Preset 'Quick' } } },
        @{ Text = '深度清理';   Accent = 'Crimson';    Tool = '自选清理项（默认含系统临时与预读文件），需二次确认'; Action = { Invoke-UiAction { Show-CleanupDialog -Preset 'Deep' } } },
        @{ Text = '更新系统';   Accent = 'Gold';       Tool = '联机检查 Windows 系统更新，不自动安装';       Action = { Invoke-UiAction { Check-OnlineUpdates -UpdateType '系统' } } },
        @{ Text = '更新驱动';   Accent = 'Gold';       Tool = '联机检查驱动更新，不自动安装';               Action = { Invoke-UiAction { Check-OnlineUpdates -UpdateType '驱动' } } },
        @{ Text = '报告管理';   Accent = 'Ghost';      Tool = '打开报告文件夹或删除本工具生成的报告文件';   Action = { Invoke-UiAction { Show-ReportManager } } }
    )
    $btns = @()
    foreach ($def in $defs) {
        $b = New-GlassButton -Text $def.Text -Width 130 -Height 57 -Accent $def.Accent -FontSize 10.5 -Radius 14
        $b.Add_Click($def.Action)
        $root.Controls.Add($b)
        $tip.SetToolTip($b, $def.Tool)
        $global:actionButtons += $b
        $btns += $b
    }
    $global:toolButtons = $btns

    # ---- 日志卡 ----
    $logCard = New-GlassCard -Radius 18 -FillAlpha 22 -Accent 'Gold'
    $global:toolLogCard = $logCard
    $root.Controls.Add($logCard)

    $lblLogHead = New-Object System.Windows.Forms.Label
    $lblLogHead.Text = 'REGISTRO  ·  运行日志'
    $lblLogHead.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8.5, [System.Drawing.FontStyle]::Bold)
    $lblLogHead.ForeColor = [FvUi.Palette]::Gold
    $lblLogHead.BackColor = [System.Drawing.Color]::Transparent
    $lblLogHead.AutoSize = $true
    $global:lblLogHead = $lblLogHead
    $logCard.Controls.Add($lblLogHead)

    $rtb = New-Object System.Windows.Forms.RichTextBox
    $rtb.ReadOnly = $true
    $rtb.BackColor = [FvUi.Palette]::LogBg
    $rtb.ForeColor = [FvUi.Palette]::Ivory
    $rtb.Font = New-Object System.Drawing.Font('Consolas', 10)
    $rtb.WordWrap = $false
    $rtb.ScrollBars = 'Both'
    $rtb.BorderStyle = 'None'
    $rtb.DetectUrls = $false
    $global:rtbLog = $rtb
    $logCard.Controls.Add($rtb)

    # ---- 底部状态卡 ----
    $foot = New-GlassCard -Radius 18 -FillAlpha 28 -Accent 'Gold'
    $global:toolFooterCard = $foot
    $root.Controls.Add($foot)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = '就绪，请选择检测或清理功能。'
    $lblStatus.Font = New-Object System.Drawing.Font('Microsoft YaHei', 10, [System.Drawing.FontStyle]::Bold)
    $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(168, 220, 182)
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $lblStatus.AutoSize = $true
    $global:lblStatus = $lblStatus
    $foot.Controls.Add($lblStatus)

    $lblToolFooter = New-Object System.Windows.Forms.Label
    $lblToolFooter.Text = '提示：任务执行期间按钮会自动锁定以避免重复点击；检测报告自动保存到本地报告目录。'
    $lblToolFooter.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8.5)
    $lblToolFooter.ForeColor = [FvUi.Palette]::Sage
    $lblToolFooter.BackColor = [System.Drawing.Color]::Transparent
    $lblToolFooter.AutoSize = $true
    $global:lblToolFooter = $lblToolFooter
    $foot.Controls.Add($lblToolFooter)

    $pb = New-Object FvUi.FvProgressBar
    $pb.Value = 0
    $pb.Height = 18
    $global:progressBar = $pb
    $foot.Controls.Add($pb)

    Update-ToolLayout
}

# ============================================================================
# 十、业务流程：单模块检测 / 一键全检
# ============================================================================

# 单模块检测：执行对应模块 → 保存 TXT 与 XLSX 报告
function Invoke-SingleScan {
    param([string]$ModuleKey, [string]$ReportName)
    Clear-Log
    Init-Report
    Update-Progress 0
    switch ($ModuleKey) {
        'System'   { Scan-SystemInfo;           Update-Progress 100 }
        'Disk'     { Scan-DiskAndUSB;           Update-Progress 100 }
        'Network'  { Scan-NetworkAndSecurity;   Update-Progress 100 }
        'Optimize' { Scan-Optimize;             Update-Progress 100 }
        'Endpoint' { Scan-EndpointPorts;        Update-Progress 100 }
        default    { Write-Log "⚠️ 未知模块：$ModuleKey" 'Red'; return }
    }
    $txt = $null; $xlsx = $null
    try { $txt = Save-TextReport -Name $ReportName } catch { Write-ErrorLog 'SaveTextReport' $_ }
    try { $xlsx = Export-ReportToXlsx -ReportName $ReportName -SheetName $ReportName } catch { Write-ErrorLog 'ExportXlsx' $_ }
    if ($txt) { Write-Log "`n📄 文本报告已保存：$txt" 'Green' }
    if ($xlsx) { Write-Log "📊 表格报告已保存：$xlsx" 'Green' }
    if (-not $xlsx) { Write-Log '⚠️ 表格报告生成失败，文本报告不受影响。' 'DarkOrange' }
    Set-Status "检测完成，报告已保存到：$($global:reportDir)" 'DarkGreen'
}

# 一键全检：依次执行 5 个模块 → 保存 TXT + XLSX → 询问是否打开报告所在文件夹
function Invoke-FullScan {
    Clear-Log
    Init-Report
    Update-Progress 0
    Scan-SystemInfo
    Update-Progress 20
    Scan-DiskAndUSB
    Update-Progress 38
    Scan-NetworkAndSecurity
    Update-Progress 58
    Scan-Optimize
    Update-Progress 78
    Scan-EndpointPorts
    Update-Progress 92
    $txt = $null; $xlsx = $null
    try { $txt = Save-TextReport -Name '健康体检报告' } catch { Write-ErrorLog 'SaveTextReport' $_ }
    try { $xlsx = Export-ReportToXlsx -ReportName '健康体检报告' -SheetName '体检报告' } catch { Write-ErrorLog 'ExportXlsx' $_ }
    Update-Progress 100
    Write-Log "`n================ 一键全检完成 ================" 'Blue'
    if ($txt) { Write-Log "📄 文本报告：$txt" 'Green' }
    if ($xlsx) { Write-Log "📊 表格报告：$xlsx" 'Green' }
    Set-Status '一键全检完成！' 'DarkGreen'
    if ($global:silentMode) { return }
    $msg = "一键全检完成！`n`n文本报告：$txt`n表格报告：$xlsx`n`n是否打开报告所在文件夹？"
    $open = Confirm-Action $msg '全检完成' -DefaultYes
    if ($open) {
        try {
            if ($txt) { Start-Process 'explorer.exe' -ArgumentList ('/select,"' + $txt + '"') }
            else { Start-Process 'explorer.exe' -ArgumentList ('"' + $global:reportDir + '"') }
        } catch {
            try { Start-Process 'explorer.exe' -ArgumentList ('"' + $global:reportDir + '"') } catch {}
        }
    }
}

# ============================================================================
# 十一、应用初始化（互斥锁、管理员权限、界面启动）
# ============================================================================

# 释放单实例互斥锁
function Release-AppMutex {
    try { if ($global:appMutex) { $global:appMutex.ReleaseMutex() } } catch {}
    try { if ($global:appMutex) { $global:appMutex.Dispose() } } catch {}
    $global:appMutex = $null
}

# 初始化应用：数据目录 → 单实例 → 管理员权限询问
function Initialize-App {
    Initialize-DataEnvironment

    # 单实例互斥：防止重复打开多个窗口互相干扰
    try {
        $createdNew = $false
        $mutex = New-Object System.Threading.Mutex($true, 'Local\FV_Cleanup_Toolbox_SingleInstance', [ref]$createdNew)
        if (-not $createdNew) {
            Show-InfoBox "FV清理工具箱已经在运行中，请不要重复打开多个窗口。`n请切换回已打开的窗口继续使用。" '重复运行提示'
            try { $mutex.Dispose() } catch {}
            return $false
        }
        $global:appMutex = $mutex
    } catch { Write-ErrorLog 'Mutex' $_ }

    # 管理员权限判断与询问（取消 UAC 不报错，继续以普通权限运行）
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        $global:isAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { $global:isAdmin = $false }

    # v6：启动阶段不再弹出权限询问框，直接以当前权限启动界面（与常见桌面软件一致）；
    # 非管理员时主界面右上角提供可选的「管理员模式」按钮，由用户主动触发 UAC 提权。
    return $true
}

# 用户主动点击「管理员模式」时请求提权重启（提权后原窗口关闭）
function Restart-AsAdmin {
    try {
        if ($global:isAdmin) { Show-InfoBox '当前已经是管理员模式，无需重复提权。' '权限提示'; return }
        $relaunched = $false
        try {
            if ($env:FV_EXE_PATH -and (Test-Path -LiteralPath $env:FV_EXE_PATH)) {
                Start-Process -FilePath $env:FV_EXE_PATH -Verb RunAs
                $relaunched = $true
            } elseif ($PSCommandPath) {
                Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', ('"' + $PSCommandPath + '"')) -Verb RunAs -WindowStyle Hidden
                $relaunched = $true
            }
        } catch {
            Show-InfoBox '未获得管理员权限（可能取消了 UAC 提示）。也可右键 exe 选择「以管理员身份运行」。' '权限提示'
            return
        }
        if ($relaunched) {
            Release-AppMutex
            try { if ($global:mainForm -and -not $global:mainForm.IsDisposed) { $global:mainForm.Close() } } catch {}
            [System.Windows.Forms.Application]::Exit()
        }
    } catch { Write-ErrorLog 'RestartAsAdmin' $_ }
}

# ============================================================================
# 十二、自检模式（-SelfTest）：不弹窗，自动验证核心功能并输出结果
# ============================================================================
function Invoke-SelfTest {
    $global:silentMode = $true
    $lines = New-Object System.Collections.Generic.List[string]
    $pass = 0; $fail = 0
    function Add-Check { param([string]$Name, [bool]$Ok, [string]$Detail = '')
        if ($Ok) { $script:__stPass++ } else { $script:__stFail++ }
        $script:__stLines.Add(("[{0}] {1} {2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $Detail))
    }
    $script:__stPass = 0; $script:__stFail = 0; $script:__stLines = $lines

    Initialize-DataEnvironment
    Add-Check '资料文件夹已生成' ([bool]($global:dataDir -and (Test-Path -LiteralPath $global:dataDir))) $global:dataDir
    $startupSubDirs = @()
    try { $startupSubDirs = @(Get-ChildItem -LiteralPath $global:dataDir -Directory -ErrorAction SilentlyContinue) } catch {}
    Add-Check '启动只生成一个主文件夹（未预创建子文件夹）' ($startupSubDirs.Count -eq 0) ("当前子文件夹数：" + $startupSubDirs.Count)
    foreach ($doc in @('开源协议声明.txt', '脚本须知.txt', '完整源代码_开源.txt', '01_开发者与开源许可.txt', '02_功能说明与可能的问题.txt', '03_可尝试的接口与端口.txt', '04_使用说明.txt', 'License.txt', 'config.json')) {
        $p = Join-Path $global:dataDir $doc
        Add-Check "介绍文件 $doc" (Test-Path -LiteralPath $p) $p
    }
    try {
        $declText = Get-Content -LiteralPath (Join-Path $global:dataDir '开源协议声明.txt') -Raw -Encoding UTF8
        Add-Check '开源协议声明为 AGPL-3.0（APLv3）并含作者' (($declText -match 'AGPL-3\.0') -and ($declText -match 'APLv3') -and ($declText -match 'jiang mengfan')) ''
    } catch { Add-Check '开源协议声明为 AGPL-3.0（APLv3）并含作者' $false $_.Exception.Message }
    try {
        $noticeText = Get-Content -LiteralPath (Join-Path $global:dataDir '脚本须知.txt') -Raw -Encoding UTF8
        Add-Check '脚本须知含作者/功能/只生成一个主文件夹说明' (($noticeText -match 'jiang mengfan') -and ($noticeText -match '脚本功能') -and ($noticeText -match '一个主文件夹') -and ($noticeText -match '子文件夹')) ''
    } catch { Add-Check '脚本须知含作者/功能/只生成一个主文件夹说明' $false $_.Exception.Message }
    try {
        $srcFile = Join-Path $global:dataDir '完整源代码_开源.txt'
        $srcLen = (Get-Item -LiteralPath $srcFile).Length
        Add-Check '运行时生成开源完整源代码 txt' ($srcLen -gt 100000) ("$srcLen bytes")
    } catch { Add-Check '运行时生成开源完整源代码 txt' $false $_.Exception.Message }
    $docText = ''
    try { $docText = Get-Content -LiteralPath (Join-Path $global:dataDir '01_开发者与开源许可.txt') -Raw -Encoding UTF8 } catch {}
    Add-Check '许可文档包含 jiang mengfan' ($docText -match 'jiang mengfan') ''
    Add-Check '许可文档采用 AGPL-3.0' ($docText -match 'AGPL-3\.0') ''
    Add-Check '许可文档包含网络服务开源约束' (($docText -match '网络服务') -and ($docText -match '全部源代码')) ''
    try {
        $licText = Get-Content -LiteralPath (Join-Path $global:dataDir 'License.txt') -Raw -Encoding UTF8
        Add-Check 'License.txt 为 AGPL-3.0 官方原文' (($licText -match 'GNU AFFERO GENERAL PUBLIC LICENSE') -and ($licText.Length -gt 20000)) ''
    } catch { Add-Check 'License.txt 为 AGPL-3.0 官方原文' $false $_.Exception.Message }

    try { Init-Report; Scan-SystemInfo; Add-Check '系统概况检测' ($global:reportData.Count -gt 0) ("$($global:reportData.Count) 条") } catch { Add-Check '系统概况检测' $false $_.Exception.Message }
    try { Scan-DiskAndUSB; Add-Check '磁盘与U盘检测' $true '' } catch { Add-Check '磁盘与U盘检测' $false $_.Exception.Message }
    try { Scan-Optimize; Add-Check '系统优化诊断' $true '' } catch { Add-Check '系统优化诊断' $false $_.Exception.Message }
    try { Scan-NetworkAndSecurity; Add-Check '网络与安全检测' $true '' } catch { Add-Check '网络与安全检测' $false $_.Exception.Message }
    try { Scan-EndpointPorts; Add-Check '接口与端口探测' $true '' } catch { Add-Check '接口与端口探测' $false $_.Exception.Message }

    $txtFile = $null; $xlsxFile = $null
    try { $txtFile = Save-TextReport -Name '健康体检报告' } catch {}
    Add-Check '生成TXT报告' ([bool]($txtFile -and (Test-Path -LiteralPath $txtFile) -and ((Get-Item -LiteralPath $txtFile).Length -gt 200))) $txtFile
    try { $xlsxFile = Export-ReportToXlsx -ReportName '健康体检报告' -SheetName '体检报告' } catch {}
    Add-Check '生成XLSX报告' ([bool]($xlsxFile -and (Test-Path -LiteralPath $xlsxFile) -and ((Get-Item -LiteralPath $xlsxFile).Length -gt 500))) $xlsxFile
    if ($xlsxFile -and (Test-Path -LiteralPath $xlsxFile)) {
        try {
            $zip = [System.IO.Compression.ZipFile]::OpenRead($xlsxFile)
            $names = @($zip.Entries | ForEach-Object { $_.FullName })
            $zip.Dispose()
            $need = @('[Content_Types].xml', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/styles.xml')
            $missing = @($need | Where-Object { $names -notcontains $_ })
            Add-Check 'XLSX压缩包结构完整' ($missing.Count -eq 0) ($names -join ', ')
        } catch { Add-Check 'XLSX压缩包结构完整' $false $_.Exception.Message }
    } else { Add-Check 'XLSX压缩包结构完整' $false '文件不存在' }

    try {
        $loc = Get-IpLocation
        Add-Check 'IP定位接口（多接口回退）' ([bool]$loc) $(if ($loc) { "$($loc.IP) $($loc.City) <- $($loc.Source)" } else { '全部接口失败' })
    } catch { Add-Check 'IP定位接口（多接口回退）' $false $_.Exception.Message }
    try {
        $t = Test-TcpPort -TargetHost 'www.baidu.com' -Port 443 -TimeoutMs 3000 -Measure
        Add-Check 'TCP端口探测函数' ([bool]$t.Ok) ("延迟 $($t.Ms) ms")
    } catch { Add-Check 'TCP端口探测函数' $false $_.Exception.Message }

    $lines.Add('')
    $lines.Add(("SUMMARY: PASS={0} FAIL={1}" -f $script:__stPass, $script:__stFail))
    try { Write-Utf8File -Path (Join-Path $global:dataDir '自检结果.txt') -Text ($lines -join "`r`n") } catch {}
    return $lines
}

# ============================================================================
# 十三、入口
# ============================================================================
$global:argLine = [string]$env:FV_ARGS
$isSelfTest = $SelfTest.IsPresent -or ($global:argLine -match '(?i)(^|\s)-selftest(\s|$)')
if ($isSelfTest) {
    $stLines = Invoke-SelfTest
    Write-Output ($stLines -join "`r`n")
    return
}

if (Initialize-App) {
    try {
        # 初始化意式磨砂玻璃界面组件库（仅 GUI 模式加载，-SelfTest 不受影响）
        Initialize-FvUiToolkit
        $global:mainForm = New-Object System.Windows.Forms.Form
        $global:mainForm.Text = "$($global:AppName)  v$($global:AppVersion)  ·  Edizione Italiana"
        $global:mainForm.Size = New-Object System.Drawing.Size(1160, 800)
        $global:mainForm.MinimumSize = New-Object System.Drawing.Size(1040, 700)
        $global:mainForm.StartPosition = 'CenterScreen'
        $global:mainForm.BackColor = [System.Drawing.Color]::FromArgb(10, 30, 27)
        $global:mainForm.ForeColor = [FvUi.Palette]::Ivory
        $global:mainForm.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9)
        $global:mainForm.Add_HandleCreated({ try { [FvUi.FvNative]::EnableDarkTitleBar($this.Handle) } catch {} })
        # 设置窗口图标（exe 内嵌图标 / 源码目录图标）
        try {
            if ($env:FV_EXE_PATH -and (Test-Path -LiteralPath $env:FV_EXE_PATH)) {
                $global:mainForm.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon($env:FV_EXE_PATH)
            } elseif ($PSCommandPath) {
                $icoPath = Join-Path (Split-Path -Parent (Split-Path -Parent $PSCommandPath)) '图标\FV清理工具箱.ico'
                if (Test-Path -LiteralPath $icoPath) { $global:mainForm.Icon = New-Object System.Drawing.Icon($icoPath) }
            }
        } catch {}

        # 窗口尺寸变化时自适应布局
        $global:mainForm.Add_Resize({
            if ($global:currentPage -eq 'main') { Update-MainLayout } else { Update-ToolLayout }
        })
        # 关闭窗口前：若任务正在执行，先确认（默认「否」，防止误关中断清理）
        $global:mainForm.Add_FormClosing({
            param($sender, $e)
            if ($global:isBusy) {
                $r = [System.Windows.Forms.MessageBox]::Show(
                    "有任务正在执行，确定要退出吗？`n强制退出可能导致当前扫描或清理中断。",
                    '退出确认',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Warning,
                    [System.Windows.Forms.MessageBoxDefaultButton]::Button2)
                if ($r -ne [System.Windows.Forms.DialogResult]::Yes) { $e.Cancel = $true }
            }
        })

        Build-MainPage
        $global:uiBuilt = $true
        [void]$global:mainForm.ShowDialog()
    } catch {
        Write-ErrorLog 'MainUi' $_
        [void][System.Windows.Forms.MessageBox]::Show("程序运行异常：`n" + $_.Exception.Message, $global:AppName, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    } finally {
        $global:uiBuilt = $false
        try { if ($global:mainForm) { $global:mainForm.Dispose() } } catch {}
        Release-AppMutex
    }
}